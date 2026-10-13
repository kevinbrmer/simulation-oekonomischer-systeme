"""Notion-Export für Seiten des Moduls „Simulation ökonomischer Systeme“.

Create-only: Seiten werden nur angelegt, wenn der Titel im Modul noch fehlt.
Jeder Write wird im Journal protokolliert und anschließend zurückgelesen.

Frontmatter je Markdown-Datei:
    title: Seitentitel (Pflicht)
    durchfuehrung: Option von „Moduldurchführung“ (Pflicht)
    datenbank: inhalte (Standard) oder aufgaben
    status: Option von „Status“ (Standard „Not started“)

Unterstützt Überschriften, Listen, ❓-Callouts (`> `), Markdown-Tabellen
und Bilder (`![Text](relativer/pfad.png)`, Upload über die Notion-File-API).

Aufruf:
    python3 -m tools.notion_sos plan  notion/v1-intro
    python3 -m tools.notion_sos apply notion/v1-intro
    python3 -m tools.notion_sos verify notion/v1-intro
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import time
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import requests
from dotenv import dotenv_values

ENV_PATH = Path("/home/kb/.hermes/.env")
API = "https://api.notion.com/v1/"
NOTION_VERSION = "2025-09-03"
MODULE_PAGE_ID = "3b372010-5302-8019-a25c-e14cf512a39d"
JOURNAL = Path(__file__).resolve().parent.parent / "reports" / "notion-journal.jsonl"
MAX_TEXT = 1900
MAX_KINDER = 100
BOLD = re.compile(r"\*\*(.+?)\*\*")
BILD = re.compile(r"^!\[(.*?)\]\((.+?)\)$")


@dataclass(frozen=True)
class Ziel:
    database_id: str
    data_source_id: str
    relation: str


ZIELE: dict[str, Ziel] = {
    "inhalte": Ziel("dd453167-a682-4bcf-bb11-979b339f8838", "c45bbbd1-21e6-41b2-a57e-0ffbc89871f2", "Module"),
    "aufgaben": Ziel("bca8816f-29e4-47c3-8cd9-7bba9c62bcf8", "45b9e689-baeb-4848-8cf5-10ca54d207bf", "Classes"),
}
# Rückwärtskompatibel für bestehende Aufrufer
DB_INHALTE = ZIELE["inhalte"].database_id
DS_INHALTE = ZIELE["inhalte"].data_source_id


@dataclass(frozen=True)
class Seite:
    datei: Path
    titel: str
    durchfuehrung: str
    bloecke: list[dict[str, Any]]
    ziel: str = "inhalte"
    status: str = "Not started"


def rich_text(text: str) -> list[dict[str, Any]]:
    """Wandelt **fett** in Notion-Annotationen um und teilt lange Segmente."""
    teile: list[dict[str, Any]] = []
    pos = 0
    for treffer in BOLD.finditer(text):
        if treffer.start() > pos:
            teile.extend(_segment(text[pos : treffer.start()], False))
        teile.extend(_segment(treffer.group(1), True))
        pos = treffer.end()
    if pos < len(text):
        teile.extend(_segment(text[pos:], False))
    return teile


def _segment(text: str, fett: bool) -> list[dict[str, Any]]:
    return [
        {"type": "text", "text": {"content": text[i : i + MAX_TEXT]}, "annotations": {"bold": fett}}
        for i in range(0, len(text), MAX_TEXT)
    ]


def _block(typ: str, text: str, **extra: Any) -> dict[str, Any]:
    return {"object": "block", "type": typ, typ: {"rich_text": rich_text(text), **extra}}


def _zellen(zeile: str) -> list[str]:
    return [z.strip() for z in zeile.strip().strip("|").split("|")]


def _tabelle(zeilen: list[str]) -> dict[str, Any]:
    daten = [_zellen(z) for z in zeilen if not re.fullmatch(r"\|?[\s:|-]+\|?", z.strip())]
    breite = len(daten[0])
    if any(len(r) != breite for r in daten):
        raise ValueError(f"Tabelle mit uneinheitlicher Spaltenzahl: {daten[0]}")
    return {
        "object": "block",
        "type": "table",
        "table": {
            "table_width": breite,
            "has_column_header": True,
            "has_row_header": False,
            "children": [
                {"object": "block", "type": "table_row", "table_row": {"cells": [rich_text(z) for z in r]}} for r in daten
            ],
        },
    }


def parse(datei: Path) -> Seite:
    roh = datei.read_text(encoding="utf-8")
    kopf, _, rumpf = roh.removeprefix("---\n").partition("\n---\n")
    meta = dict(zeile.split(": ", 1) for zeile in kopf.splitlines() if ": " in zeile)
    bloecke: list[dict[str, Any]] = []
    zeilen = [z.rstrip() for z in rumpf.splitlines()]
    i = 0
    while i < len(zeilen):
        zeile = zeilen[i]
        i += 1
        if not zeile:
            continue
        if zeile.startswith("|"):
            gruppe = [zeile]
            while i < len(zeilen) and zeilen[i].startswith("|"):
                gruppe.append(zeilen[i])
                i += 1
            bloecke.append(_tabelle(gruppe))
        elif bild := BILD.match(zeile):
            pfad = (datei.parent / bild.group(2)).resolve()
            if not pfad.is_file():
                raise ValueError(f"{datei}: Bild fehlt: {pfad}")
            bloecke.append({"object": "block", "type": "image", "_lokal": str(pfad), "_caption": bild.group(1)})
        elif zeile.startswith("## "):
            bloecke.append(_block("heading_2", zeile[3:]))
        elif zeile.startswith("- "):
            bloecke.append(_block("bulleted_list_item", zeile[2:]))
        elif re.match(r"^\d+\. ", zeile):
            bloecke.append(_block("numbered_list_item", zeile.split(". ", 1)[1]))
        elif zeile.startswith("> "):
            text = zeile[2:].removeprefix("❓ ").strip()
            bloecke.append(
                _block("callout", text, icon={"type": "emoji", "emoji": "❓"}, color="yellow_background")
            )
        else:
            bloecke.append(_block("paragraph", zeile))
    if "title" not in meta or "durchfuehrung" not in meta:
        raise ValueError(f"{datei}: Frontmatter title/durchfuehrung fehlt")
    ziel = meta.get("datenbank", "inhalte").strip()
    if ziel not in ZIELE:
        raise ValueError(f"{datei}: unbekannte Datenbank {ziel}")
    return Seite(
        datei, meta["title"].strip(), meta["durchfuehrung"].strip(), bloecke, ziel, meta.get("status", "Not started").strip()
    )


def plain(block: dict[str, Any]) -> str:
    inhalt = block.get(block["type"], {})
    if block["type"] == "image":
        return "".join(t.get("plain_text", t.get("text", {}).get("content", "")) for t in inhalt.get("caption", [])) or block.get("_caption", "")
    return "".join(t.get("plain_text", t.get("text", {}).get("content", "")) for t in inhalt.get("rich_text", []))


def zellen_text(rows: list[dict[str, Any]]) -> list[list[str]]:
    return [
        ["".join(t.get("plain_text", t.get("text", {}).get("content", "")) for t in zelle) for zelle in r["table_row"]["cells"]]
        for r in rows
    ]


class Notion:
    def __init__(self) -> None:
        self._key = dotenv_values(ENV_PATH).get("NOTION_API_KEY") or ""
        if not self._key:
            raise SystemExit("NOTION_API_KEY fehlt")
        self._s = requests.Session()
        self._s.headers.update(
            {"Authorization": f"Bearer {self._key}", "Notion-Version": NOTION_VERSION, "Content-Type": "application/json"}
        )

    def call(self, methode: str, pfad: str, body: dict[str, Any] | None = None) -> dict[str, Any]:
        for versuch in range(4):
            r = self._s.request(methode, API + pfad, json=body, timeout=60)
            if r.status_code == 429 or r.status_code >= 500:
                time.sleep(2 ** versuch)
                continue
            daten: dict[str, Any] = r.json()
            if r.status_code != 200:
                meldung = str(daten.get("message", "")).replace(self._key, "[REDACTED]")
                raise RuntimeError(f"{methode} {pfad}: HTTP {r.status_code} {daten.get('code')} {meldung}")
            time.sleep(0.35)
            return daten
        raise RuntimeError(f"{methode} {pfad}: wiederholt 429/5xx")

    def hochladen(self, pfad: Path) -> str:
        """Lädt eine Datei über die Notion-File-API hoch und liefert die Upload-ID."""
        anlage = self.call("POST", "file_uploads", {"filename": pfad.name, "content_type": "image/png"})
        r = requests.post(
            anlage["upload_url"],
            headers={"Authorization": f"Bearer {self._key}", "Notion-Version": NOTION_VERSION},
            files={"file": (pfad.name, pfad.read_bytes(), "image/png")},
            timeout=120,
        )
        if r.status_code != 200 or r.json().get("status") != "uploaded":
            meldung = r.text.replace(self._key, "[REDACTED]")[:300]
            raise RuntimeError(f"Upload {pfad.name}: HTTP {r.status_code} {meldung}")
        return str(anlage["id"])

    def modul_titel(self, ziel: Ziel = ZIELE["inhalte"]) -> dict[str, str]:
        titel: dict[str, str] = {}
        body: dict[str, Any] = {"filter": {"property": ziel.relation, "relation": {"contains": MODULE_PAGE_ID}}, "page_size": 100}
        while True:
            d = self.call("POST", f"data_sources/{ziel.data_source_id}/query", body)
            for seite in d["results"]:
                name = "".join(t["plain_text"] for t in seite["properties"]["Name"]["title"])
                if name in titel:
                    raise SystemExit(f"Duplikat im Modul: {name}")
                titel[name] = seite["id"]
            if not d.get("has_more"):
                return titel
            body["start_cursor"] = d["next_cursor"]

    def kinder(self, block_id: str) -> list[dict[str, Any]]:
        ergebnis: list[dict[str, Any]] = []
        cursor = ""
        while True:
            d = self.call("GET", f"blocks/{block_id}/children?page_size=100" + (f"&start_cursor={cursor}" if cursor else ""))
            ergebnis.extend(d["results"])
            if not d.get("has_more"):
                return ergebnis
            cursor = d["next_cursor"]


def schema_gate(n: Notion, seiten: list[Seite]) -> None:
    fehler: list[str] = []
    for name in sorted({s.ziel for s in seiten}):
        ziel = ZIELE[name]
        props = n.call("GET", f"data_sources/{ziel.data_source_id}")["properties"]
        erwartet = {"Name": "title", ziel.relation: "relation", "Status": "status", "Moduldurchführung": "select"}
        fehler += [f"{name}.{k}: erwartet {v}, ist {props.get(k, {}).get('type')}" for k, v in erwartet.items() if props.get(k, {}).get("type") != v]
        if fehler:
            continue
        optionen = {o["name"] for o in props["Moduldurchführung"]["select"]["options"]}
        status = {o["name"] for o in props["Status"]["status"]["options"]}
        for s in (s for s in seiten if s.ziel == name):
            if s.durchfuehrung not in optionen:
                fehler.append(f"{name}: Option fehlt: {s.durchfuehrung}")
            if s.status not in status:
                fehler.append(f"{name}: Status fehlt: {s.status}")
    if fehler:
        raise SystemExit("Schema-Gate fehlgeschlagen: " + "; ".join(fehler))


def journal(eintrag: dict[str, Any]) -> None:
    JOURNAL.parent.mkdir(parents=True, exist_ok=True)
    eintrag = {"zeit": datetime.now(timezone.utc).isoformat(), **eintrag}
    with JOURNAL.open("a", encoding="utf-8") as f:
        f.write(json.dumps(eintrag, ensure_ascii=False) + "\n")


def payload(s: Seite, bloecke: list[dict[str, Any]] | None = None) -> dict[str, Any]:
    ziel = ZIELE[s.ziel]
    kinder = s.bloecke if bloecke is None else bloecke
    return {
        "parent": {"database_id": ziel.database_id},
        "properties": {
            "Name": {"title": [{"type": "text", "text": {"content": s.titel}}]},
            ziel.relation: {"relation": [{"id": MODULE_PAGE_ID}]},
            "Status": {"status": {"name": s.status}},
            "Moduldurchführung": {"select": {"name": s.durchfuehrung}},
        },
        "children": kinder[:MAX_KINDER],
    }


def mit_uploads(n: Notion, bloecke: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Ersetzt lokale Bildplatzhalter durch hochgeladene Notion-Bildblöcke."""
    fertig: list[dict[str, Any]] = []
    for b in bloecke:
        if b["type"] == "image" and "_lokal" in b:
            upload_id = n.hochladen(Path(b["_lokal"]))
            fertig.append(
                {
                    "object": "block",
                    "type": "image",
                    "image": {"type": "file_upload", "file_upload": {"id": upload_id}, "caption": rich_text(b["_caption"])},
                }
            )
        else:
            fertig.append(b)
    return fertig


def pruefe(n: Notion, s: Seite, page_id: str) -> list[str]:
    seite = n.call("GET", f"pages/{page_id}")
    p = seite["properties"]
    ziel = ZIELE[s.ziel]
    abw: list[str] = []
    if "".join(t["plain_text"] for t in p["Name"]["title"]) != s.titel:
        abw.append("Titel")
    if [r["id"] for r in p[ziel.relation]["relation"]] != [MODULE_PAGE_ID]:
        abw.append("Modulrelation")
    if (p["Moduldurchführung"]["select"] or {}).get("name") != s.durchfuehrung:
        abw.append("Moduldurchführung")
    if (p["Status"]["status"] or {}).get("name") != s.status:
        abw.append("Status")
    live_bloecke = n.kinder(page_id)
    live = [(b["type"], plain(b)) for b in live_bloecke]
    soll = [(b["type"], plain(b)) for b in s.bloecke]
    if live != soll:
        abw.append(f"Blöcke: live {len(live)}, soll {len(soll)}")
        return abw
    for lb, sb in zip(live_bloecke, s.bloecke):
        if sb["type"] == "table" and zellen_text(n.kinder(lb["id"])) != zellen_text(sb["table"]["children"]):
            abw.append(f"Tabelleninhalt ab Zeile {zellen_text(sb['table']['children'])[0][0]!r}")
        if sb["type"] == "image" and lb["image"].get("type") != "file":
            abw.append(f"Bild ohne Datei: {sb.get('_caption')}")
    return abw


def anlegen(n: Notion, s: Seite) -> dict[str, Any]:
    """Legt die Seite an und hängt Blöcke jenseits der ersten 100 in Paketen an."""
    bloecke = mit_uploads(n, s.bloecke)
    neu = n.call("POST", "pages", payload(s, bloecke))
    journal({"aktion": "create", "titel": s.titel, "page_id": neu["id"], "url": neu["url"], "datei": s.datei.name, "ziel": s.ziel})
    for start in range(MAX_KINDER, len(bloecke), MAX_KINDER):
        paket = bloecke[start : start + MAX_KINDER]
        n.call("PATCH", f"blocks/{neu['id']}/children", {"children": paket})
        journal({"aktion": "append", "page_id": neu["id"], "von": start, "anzahl": len(paket)})
    return neu


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("aktion", choices=["plan", "apply", "verify"])
    ap.add_argument("ordner", type=Path)
    a = ap.parse_args(argv)
    seiten = [parse(d) for d in sorted(a.ordner.glob("*.md"))]
    if a.aktion == "plan" and not ENV_PATH.exists():
        for s in seiten:
            print(f"{s.titel} | {s.durchfuehrung} | {len(s.bloecke)} Blöcke")
        return 0
    n = Notion()
    schema_gate(n, seiten)
    vorhanden: dict[str, str] = {}
    for name in sorted({s.ziel for s in seiten}):
        vorhanden.update(n.modul_titel(ZIELE[name]))
    if a.aktion == "plan":
        for s in seiten:
            zustand = "vorhanden" if s.titel in vorhanden else "neu"
            bilder = sum(b["type"] == "image" for b in s.bloecke)
            print(f"[{zustand}] {s.ziel}: {s.titel} | {s.durchfuehrung} | {s.status} | {len(s.bloecke)} Blöcke, {bilder} Bilder")
        return 0
    if a.aktion == "apply":
        for s in seiten:
            if s.titel in vorhanden:
                print(f"übersprungen (existiert): {s.titel}")
                continue
            try:
                neu = anlegen(n, s)
            except RuntimeError as fehler:
                journal({"aktion": "create", "titel": s.titel, "ergebnis": "fehler", "fehler": str(fehler)})
                raise
            abw = pruefe(n, s, neu["id"])
            journal({"aktion": "readback", "page_id": neu["id"], "abweichungen": abw})
            print(f"angelegt: {s.titel} -> {neu['url']} | Readback {'OK' if not abw else abw}")
            vorhanden[s.titel] = neu["id"]
        return 0
    fehler = 0
    for s in seiten:
        if s.titel not in vorhanden:
            print(f"FEHLT: {s.titel}")
            fehler += 1
            continue
        abw = pruefe(n, s, vorhanden[s.titel])
        fehler += bool(abw)
        print(f"{'OK' if not abw else 'ABWEICHUNG ' + str(abw)}: {s.titel}")
    print(f"Modul-Einträge gesamt: {len(vorhanden)}, keine Titel-Duplikate")
    return 1 if fehler else 0


if __name__ == "__main__":
    sys.exit(main())
