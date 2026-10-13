"""Tableau-Tutorial „Get Started with Tableau Desktop“ nachgerechnet.

Führt die Excel-Vorbereitung (Intro-Folie 22, Aufgaben a–d) und die
Analysen der Tutorial-Schritte 2–7 auf dem offiziellen Superstore-Datensatz
von Tableau Public aus. Jede Sicht des Tutorials wird als Diagramm erzeugt,
jeder Befund numerisch geprüft.

Aufruf:
    python3 -m tools.tableau_tutorial <superstore.xls> <ausgabeordner>
"""

from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import pandas as pd  # noqa: E402

LOSS_STATES: list[str] = ["Tennessee", "North Carolina", "Florida"]
FOCUS_SUBCATS: list[str] = ["Bookcases", "Machines", "Tables"]
RED_BLUE = "RdBu"


def _round(value: float) -> float:
    return round(float(value), 2)


def excel_aufgaben(df: pd.DataFrame) -> dict[str, Any]:
    """Intro-Folie 22: Orientierung im Datensatz (a–d)."""
    spalten = {chr(ord("A") + i): name for i, name in enumerate(df.columns)}
    # Excel-Zeile 1 = Kopfzeile, Zeile 3–5 = Datensätze mit Index 1–3
    zeilen_3_5 = df.iloc[1:4].copy()
    zeilen_3_5["Order Date"] = zeilen_3_5["Order Date"].dt.strftime("%Y-%m-%d")
    zeilen_3_5["Ship Date"] = zeilen_3_5["Ship Date"].dt.strftime("%Y-%m-%d")
    iphone = df[df["Product Name"].str.contains("Apple iPhone 5", case=False, na=False)]
    jahre = df.groupby(df["Order Date"].dt.year)["Sales"].sum()
    return {
        "a_zeilen": int(len(df)),
        "a_spalten": int(df.shape[1]),
        "a_spaltenkoepfe": spalten,
        "a_zeitraum": [df["Order Date"].min().strftime("%Y-%m-%d"), df["Order Date"].max().strftime("%Y-%m-%d")],
        "a_auspraegungen": {
            "Order ID": int(df["Order ID"].nunique()),
            "Customer ID": int(df["Customer ID"].nunique()),
            "Product ID": int(df["Product ID"].nunique()),
            "Category": sorted(df["Category"].unique().tolist()),
            "Sub-Category": int(df["Sub-Category"].nunique()),
            "Region": sorted(df["Region"].unique().tolist()),
            "State/Province": int(df["State/Province"].nunique()),
            "City": int(df["City"].nunique()),
            "Segment": sorted(df["Segment"].unique().tolist()),
            "Ship Mode": sorted(df["Ship Mode"].unique().tolist()),
        },
        "b_zeilen_3_bis_5": json.loads(zeilen_3_5.to_json(orient="records", force_ascii=False)),
        "c_iphone_produktnamen": sorted(iphone["Product Name"].unique().tolist()),
        "c_iphone_zeilen": int(len(iphone)),
        "c_iphone_kunden": int(iphone["Customer ID"].nunique()),
        "c_iphone_umsatz": _round(iphone["Sales"].sum()),
        "c_iphone_menge": int(iphone["Quantity"].sum()),
        "c_iphone_gewinn": _round(iphone["Profit"].sum()),
        "c_iphone_jahre": sorted(int(j) for j in iphone["Order Date"].dt.year.unique()),
        "d_umsatz_je_jahr": {int(j): _round(v) for j, v in jahre.items()},
        "d_umsatz_gesamt": _round(df["Sales"].sum()),
    }


def schritt2(df: pd.DataFrame, out: Path) -> dict[str, Any]:
    """Umsatz je Jahr und Kategorie, Wachstum der Kategorien."""
    tab = df.pivot_table(index=df["Order Date"].dt.year, columns="Category", values="Sales", aggfunc="sum")
    wachstum = ((tab.iloc[-1] / tab.iloc[0]) - 1) * 100
    fig, ax = plt.subplots(1, 2, figsize=(13, 4.5))
    jahr = df.groupby(df["Order Date"].dt.year)["Sales"].sum()
    ax[0].plot(jahr.index.astype(str), jahr.values, marker="o")
    ax[0].set_title("Schritt 2a: SUM(Sales) je YEAR(Order Date)")
    tab.plot(kind="bar", ax=ax[1], title="Schritt 2b: Sales je Jahr und Category")
    for a in ax:
        a.set_xlabel("Jahr")
        a.set_ylabel("Sales (USD)")
    fig.tight_layout()
    fig.savefig(out / "schritt-2-umsatz-je-jahr-und-kategorie.png", dpi=130)
    plt.close(fig)
    return {
        "umsatz_je_jahr_kategorie": {str(j): {k: _round(v) for k, v in row.items()} for j, row in tab.iterrows()},
        "wachstum_erstes_bis_letztes_jahr_prozent": {k: _round(v) for k, v in wachstum.items()},
    }


def schritt3(df: pd.DataFrame, out: Path) -> dict[str, Any]:
    """Gewinn nach Unterkategorie, Fokus auf drei Unterkategorien und Region."""
    sub = df.groupby("Sub-Category")[["Sales", "Profit"]].sum().sort_values("Profit")
    fokus = df[df["Sub-Category"].isin(FOCUS_SUBCATS)]
    region = fokus.pivot_table(index="Region", columns="Sub-Category", values="Profit", aggfunc="sum")
    sued = fokus[fokus["Region"] == "South"].pivot_table(
        index=fokus["Order Date"].dt.year, columns="Sub-Category", values="Profit", aggfunc="sum"
    )
    fig, ax = plt.subplots(1, 2, figsize=(13, 5))
    sub["Profit"].plot(kind="barh", ax=ax[0], color=["#c0392b" if v < 0 else "#2471a3" for v in sub["Profit"]], title="Schritt 3: Profit je Sub-Category (alle Jahre)")
    region.plot(kind="bar", ax=ax[1], title="Sales by Product/Region: Profit der Fokusgruppen je Region")
    ax[1].axhline(0, color="black", linewidth=0.8)
    for a in ax:
        a.set_xlabel("")
    fig.tight_layout()
    fig.savefig(out / "schritt-3-profit-unterkategorie-region.png", dpi=130)
    plt.close(fig)
    return {
        "verlust_unterkategorien": {k: _round(v) for k, v in sub["Profit"].items() if v < 0},
        "profit_fokus_je_region": {r: {k: _round(v) for k, v in row.items()} for r, row in region.iterrows()},
        "profit_fokus_sueden_je_jahr": {str(j): {k: _round(v) for k, v in row.items()} for j, row in sued.iterrows()},
    }


def schritt4(df: pd.DataFrame, out: Path) -> dict[str, Any]:
    """Süden auf Bundesstaatsebene: Umsatz vs. Gewinn (Ersatz für die Flächenkarte)."""
    sued = df[df["Region"] == "South"].groupby("State/Province")[["Sales", "Profit"]].sum().sort_values("Sales", ascending=False)
    fig, ax = plt.subplots(1, 2, figsize=(13, 4.5))
    sued["Sales"].plot(kind="bar", ax=ax[0], color="#2471a3", title="Schritt 4a: Sales je Staat im Süden")
    sued["Profit"].plot(kind="bar", ax=ax[1], color=["#c0392b" if v < 0 else "#2471a3" for v in sued["Profit"]], title="Schritt 4b: Profit je Staat im Süden")
    ax[1].axhline(0, color="black", linewidth=0.8)
    fig.tight_layout()
    fig.savefig(out / "schritt-4-sueden-umsatz-vs-gewinn.png", dpi=130)
    plt.close(fig)
    return {
        "sueden_je_staat": {s: {"Sales": _round(r.Sales), "Profit": _round(r.Profit)} for s, r in sued.iterrows()},
        "verlust_staaten": sorted(s for s, v in sued["Profit"].items() if v < 0),
    }


def schritt5(df: pd.DataFrame, out: Path) -> dict[str, Any]:
    """Drill-down in den drei Verlust-Staaten bis Stadt, PLZ und Unterkategorie."""
    drei = df[df["State/Province"].isin(LOSS_STATES)]
    staedte = drei.groupby(["State/Province", "City"])["Profit"].sum().sort_values()
    bottom5 = staedte.head(5)
    jax = drei[drei["City"] == "Jacksonville"].groupby(["State/Province", "Postal Code"])["Profit"].sum()
    b5_namen = [c for _, c in bottom5.index]
    b5 = drei[drei["City"].isin(b5_namen)]
    # falsches Jacksonville (NC) ausschließen
    b5 = b5[~((b5["City"] == "Jacksonville") & (b5["State/Province"] == "North Carolina"))]
    sub = b5.groupby("Sub-Category")["Profit"].sum().sort_values()
    drei_sub = drei.groupby("Sub-Category")["Profit"].sum()
    ohne = drei[~drei["Sub-Category"].isin(["Binders", "Machines", "Tables"])].groupby("State/Province")["Profit"].sum()
    rest = df[~df["State/Province"].isin(LOSS_STATES)].groupby("Sub-Category")["Profit"].sum()
    fig, ax = plt.subplots(1, 2, figsize=(13, 4.5))
    labels = [f"{c} ({s})" for s, c in bottom5.index]
    ax[0].barh(labels, bottom5.values, color="#c0392b")
    ax[0].set_title("Schritt 5a: Bottom 5 Städte nach Profit")
    sub.plot(kind="barh", ax=ax[1], color=["#c0392b" if v < 0 else "#2471a3" for v in sub], title="Schritt 5b: Profit je Sub-Category (Bottom 5)")
    fig.tight_layout()
    fig.savefig(out / "schritt-5-drilldown-bottom5.png", dpi=130)
    plt.close(fig)
    return {
        "bottom5_staedte": {f"{c}, {s}": _round(v) for (s, c), v in bottom5.items()},
        "jacksonville_nach_staat_plz": {f"{s} {int(p)}": _round(v) for (s, p), v in jax.items()},
        "bottom5_ohne_jacksonville_nc_je_unterkategorie": {k: _round(v) for k, v in sub.items()},
        "drei_staaten_binders_machines_tables": {k: _round(drei_sub[k]) for k in ["Binders", "Machines", "Tables"]},
        "drei_staaten_ohne_binders_machines_tables": {k: _round(v) for k, v in ohne.items()},
        "uebrige_staaten_binders_machines_tables": {k: _round(rest[k]) for k in ["Binders", "Machines", "Tables"]},
    }


def schritt6_7(df: pd.DataFrame, out: Path) -> dict[str, Any]:
    """North Carolina Jahr für Jahr und Maschinen in Burlington."""
    nc = df[df["State/Province"] == "North Carolina"]
    nc_jahr = nc.pivot_table(index=nc["Order Date"].dt.year, columns="Sub-Category", values="Profit", aggfunc="sum").fillna(0)
    burl = nc[(nc["City"] == "Burlington") & (nc["Sub-Category"] == "Machines")]
    burl_rows = burl[["Order Date", "Product Name", "Sales", "Quantity", "Discount", "Profit"]].copy()
    burl_rows["Order Date"] = burl_rows["Order Date"].dt.strftime("%Y-%m-%d")
    nc_machines = nc[nc["Sub-Category"] == "Machines"].groupby("City")["Profit"].sum().sort_values()
    rabatt = df.groupby(pd.cut(df["Discount"], [-0.01, 0, 0.2, 0.4, 0.6, 0.8]), observed=True)["Profit"].agg(["sum", "count"])
    fig, ax = plt.subplots(1, 2, figsize=(13, 4.5))
    nc_jahr["Machines"].plot(kind="bar", ax=ax[0], color=["#c0392b" if v < 0 else "#2471a3" for v in nc_jahr["Machines"]], title="Story Point: Machines-Profit in North Carolina je Jahr")
    nc_machines.plot(kind="barh", ax=ax[1], color=["#c0392b" if v < 0 else "#2471a3" for v in nc_machines], title="Annotation: Machines-Profit je Stadt in NC")
    for a in ax:
        a.axvline(0, color="black", linewidth=0.8) if a is ax[1] else a.axhline(0, color="black", linewidth=0.8)
    fig.tight_layout()
    fig.savefig(out / "schritt-6-7-north-carolina-burlington.png", dpi=130)
    plt.close(fig)
    return {
        "nc_machines_profit_je_jahr": {str(j): _round(v) for j, v in nc_jahr["Machines"].items()},
        "nc_machines_je_stadt": {k: _round(v) for k, v in nc_machines.items()},
        "burlington_machines_profit": _round(burl["Profit"].sum()),
        "burlington_machines_zeilen": json.loads(burl_rows.to_json(orient="records", force_ascii=False)),
        "gesamtprofit_nach_rabattklasse": {str(k): {"Profit": _round(r["sum"]), "Zeilen": int(r["count"])} for k, r in rabatt.iterrows()},
    }


def main(argv: list[str] | None = None) -> int:
    args = argv if argv is not None else sys.argv[1:]
    if len(args) != 2:
        print(__doc__)
        return 2
    quelle, out = Path(args[0]), Path(args[1])
    out.mkdir(parents=True, exist_ok=True)
    df = pd.read_excel(quelle, sheet_name="Orders")
    ergebnis: dict[str, Any] = {
        "quelle": quelle.name,
        "excel": excel_aufgaben(df),
        "schritt2": schritt2(df, out),
        "schritt3": schritt3(df, out),
        "schritt4": schritt4(df, out),
        "schritt5": schritt5(df, out),
        "schritt6_7": schritt6_7(df, out),
    }
    (out / "ergebnisse.json").write_text(json.dumps(ergebnis, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(ergebnis, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main())
