"""Prüft eine .twb gegen die Schemaregeln, die Tableau Desktop beim Laden erzwingt.

Tableau Cloud akzeptiert Arbeitsmappen, die Tableau Desktop ablehnt. Das
Schema liegt nicht als Datei vor. Die Regeln stammen aus den
Desktop-Fehlermeldungen (Tableau Desktop 2025.2, Fehlercode D2E8DA72) und aus
den Beispielmappen „Superstore“ und „World Indicators“.

Aufruf:
    python3 -m tools.twb_struktur_check <arbeitsmappe.twb|.twbx>
"""

from __future__ import annotations

import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

# Inhaltsmodelle aus den Desktop-Fehlermeldungen, als Regex über die Kindfolge
MODELS: dict[str, str] = {
    # '(((layout-options?)|(repository-location?)),table,simple-id)'
    # Meldung nennt '((layout-options?)|(repository-location?))'. Die Beispielmappen,
    # die Desktop lädt, enthalten beide nacheinander, deshalb '*'.
    "worksheet": r"(layout-options |repository-location )*table simple-id ",
    # '(((layout-options?)|(repository-location?)),style,size?,datasources,
    #   datasource-dependencies*,zones,devicelayouts,simple-id)'
    "dashboard": r"(layout-options |repository-location )*style (size )?datasources "
                 r"(datasource-dependencies )*zones devicelayouts simple-id ",
    # Story nach „World Indicators“: ohne datasources und devicelayouts
    "storyboard": r"(layout-options |repository-location )*style (size )?zones simple-id ",
    # 'slices' erlaubt nur '(column+)'
    "slices": r"(column )+",
}


def load(path: Path) -> ET.Element:
    if path.suffix == ".twbx":
        with zipfile.ZipFile(path) as z:
            name = next(n for n in z.namelist() if n.endswith(".twb") and "/" not in n)
            return ET.fromstring(z.read(name))
    return ET.parse(path).getroot()


def check(root: ET.Element) -> list[str]:
    errors: list[str] = []
    targets: list[tuple[str, ET.Element]] = []
    targets += [("worksheet", w) for w in root.iterfind("worksheets/worksheet")]
    for d in root.iterfind("dashboards/dashboard"):
        targets.append(("storyboard" if d.get("type") == "storyboard" else "dashboard", d))
    targets += [("slices", s) for s in root.iter("slices")]
    for model, el in targets:
        seq = "".join(c.tag + " " for c in el)
        if not re.fullmatch(MODELS[model], seq):
            errors.append(f"{model} '{el.get('name', '')}': Kinder [{seq.strip()}] passen nicht zu {MODELS[model]!r}")
    return errors


def main(argv: list[str]) -> int:
    if len(argv) != 2:
        print(__doc__)
        return 2
    errors = check(load(Path(argv[1])))
    for e in errors:
        print("FEHLER", e)
    print("OK" if not errors else f"{len(errors)} Befunde")
    return 1 if errors else 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
