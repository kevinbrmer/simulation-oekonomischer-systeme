"""Tableau-Arbeitsmappe zum Tutorial „Get Started with Tableau Desktop“ erzeugen.

Baut die Ergebnisse der Tutorial-Schritte 2–7 (Intro-PDF, Q2 S. 25–30) als
Tableau-Arbeitsmappe (Format 18.1) und bündelt den Superstore-Datensatz zu
einer .twbx. Das Format ist nicht offiziell dokumentiert und orientiert sich
an der Beispielmappe „Superstore“ aus Tableau Cloud.

Aufruf:
    python3 -m tools.tableau_tutorial_workbook <superstore.xls> <ziel.twbx> [--story]
"""

from __future__ import annotations

import sys
import uuid
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from xml.sax.saxutils import escape, quoteattr

DS = "federated.0tut0rial0superstore0sos0"
EXCEL_CONN = "excel-direct.0tut0rial0superstore0xls0"
DATA_DIR = "Data/Superstore"
YEAR_FILTER_GROUP = "2"

FOCUS_SUBCATS: list[str] = ["Bookcases", "Machines", "Tables"]
LOSS_STATES: list[str] = ["Florida", "North Carolina", "Tennessee"]

# Spalten des Blatts „Orders“ in der Reihenfolge der Excel-Datei
ORDERS_COLUMNS: list[tuple[str, str]] = [
    ("Row ID", "integer"), ("Order ID", "string"), ("Order Date", "date"),
    ("Ship Date", "date"), ("Ship Mode", "string"), ("Customer ID", "string"),
    ("Customer Name", "string"), ("Segment", "string"), ("Country/Region", "string"),
    ("City", "string"), ("State/Province", "string"), ("Postal Code", "integer"),
    ("Region", "string"), ("Product ID", "string"), ("Category", "string"),
    ("Sub-Category", "string"), ("Product Name", "string"), ("Sales", "real"),
    ("Quantity", "integer"), ("Discount", "real"), ("Profit", "real"),
]

CURRENCY = 'c"$"#,##0;("$"#,##0)'

# Feldname -> Attribute der Spaltendefinition (Rolle, Typ, geografische Rolle)
FIELD_META: dict[str, dict[str, str]] = {
    "Category": {"datatype": "string", "role": "dimension", "type": "nominal"},
    "Sub-Category": {"datatype": "string", "role": "dimension", "type": "nominal"},
    "Region": {"datatype": "string", "role": "dimension", "type": "nominal"},
    "Order Date": {"datatype": "date", "role": "dimension", "type": "ordinal"},
    "State/Province": {"datatype": "string", "role": "dimension", "type": "nominal",
                       "semantic-role": "[State].[Name]"},
    "City": {"datatype": "string", "role": "dimension", "type": "nominal",
             "semantic-role": "[City].[Name]"},
    "Country/Region": {"datatype": "string", "role": "dimension", "type": "nominal",
                       "semantic-role": "[Country].[Name]"},
    "Postal Code": {"datatype": "integer", "role": "dimension", "type": "nominal",
                    "semantic-role": "[ZipCode].[Name]"},
    "Sales": {"datatype": "real", "role": "measure", "type": "quantitative",
              "default-format": CURRENCY},
    "Profit": {"datatype": "real", "role": "measure", "type": "quantitative",
               "default-format": CURRENCY},
}

# Instanzname -> (Feld, Ableitung, Typ)
INSTANCES: dict[str, tuple[str, str, str]] = {
    "none:Category:nk": ("Category", "None", "nominal"),
    "none:Sub-Category:nk": ("Sub-Category", "None", "nominal"),
    "none:Region:nk": ("Region", "None", "nominal"),
    "yr:Order Date:ok": ("Order Date", "Year", "ordinal"),
    "none:State/Province:nk": ("State/Province", "None", "nominal"),
    "none:City:nk": ("City", "None", "nominal"),
    "none:Country/Region:nk": ("Country/Region", "None", "nominal"),
    "none:Postal Code:nk": ("Postal Code", "None", "nominal"),
    "sum:Sales:qk": ("Sales", "Sum", "quantitative"),
    "sum:Profit:qk": ("Profit", "Sum", "quantitative"),
}


def sid(kind: str, name: str) -> str:
    """Stabile simple-id, die Tableau Desktop nach jedem Blatt, Dashboard und Fenster verlangt."""
    u = str(uuid.uuid5(uuid.NAMESPACE_URL, f"tableau-tutorial/{kind}/{name}")).upper()
    return f"<simple-id uuid={a('{' + u + '}')} />"


DEVICELAYOUTS = "<devicelayouts><devicelayout name='Tablet'><size sizing-mode='automatic' /></devicelayout></devicelayouts>"


def a(value: str) -> str:
    """XML-Attributwert mit Anführungszeichen."""
    return quoteattr(value)


def ref(instance: str) -> str:
    return f"[{DS}].[{instance}]"


def q(value: str) -> str:
    """Zeichenkettenliteral für Filtermitglieder."""
    return f'"{value}"'


# ---------------------------------------------------------------- Filter

def filter_all(instance: str, group: str | None = None) -> str:
    fg = f" filter-group={a(group)}" if group else ""
    return (f"<filter class='categorical' column={a(ref(instance))}{fg}>"
            f"<groupfilter function='level-members' level={a('[' + instance + ']')} "
            "user:ui-enumeration='all' user:ui-marker='enumerate' /></filter>")


def filter_members(instance: str, members: list[str], context: bool = False) -> str:
    level = a("[" + instance + "]")
    ctx = " context='true'" if context else ""
    if len(members) == 1:
        inner = (f"<groupfilter function='member' level={level} member={a(q(members[0]))} "
                 "user:ui-domain='database' user:ui-enumeration='inclusive' user:ui-marker='enumerate' />")
    else:
        parts = "".join(f"<groupfilter function='member' level={level} member={a(q(m))} />" for m in members)
        inner = ("<groupfilter function='union' user:ui-domain='database' "
                 f"user:ui-enumeration='inclusive' user:ui-marker='enumerate'>{parts}</groupfilter>")
    return f"<filter class='categorical' column={a(ref(instance))}{ctx}>{inner}</filter>"


def filter_exclude_number(instance: str, member: str) -> str:
    level = a("[" + instance + "]")
    return (f"<filter class='categorical' column={a(ref(instance))}>"
            "<groupfilter function='except' user:ui-domain='database' user:ui-enumeration='exclusive' "
            "user:ui-marker='enumerate'>"
            f"<groupfilter function='level-members' level={level} />"
            f"<groupfilter function='member' level={level} member={a(member)} />"
            "</groupfilter></filter>")


def filter_bottom_n(instance: str, n: int, expression: str) -> str:
    level = a("[" + instance + "]")
    return (f"<filter class='categorical' column={a(ref(instance))}>"
            f"<groupfilter count={a(str(n))} end='bottom' function='end' units='records' "
            "user:ui-marker='end' user:ui-top-by-field='true'>"
            # Tableau speichert „Bottom N“ als end='bottom' mit absteigender Ordnung.
            # direction='ASC' kehrt die Auswahl um und liefert die besten N (v1 belegt).
            f"<groupfilter direction='DESC' expression={a(expression)} function='order' user:ui-marker='order'>"
            f"<groupfilter function='level-members' level={level} user:ui-enumeration='all' "
            "user:ui-marker='enumerate' /></groupfilter></groupfilter></filter>")


# ---------------------------------------------------------------- Blätter

@dataclass
class Sheet:
    name: str
    title: str
    rows: list[str]
    cols: list[str]
    mark: str = "Automatic"
    color: str | None = None
    lod: list[str] = field(default_factory=list)
    filters: list[str] = field(default_factory=list)
    filter_instances: list[str] = field(default_factory=list)
    filter_cards: list[str] = field(default_factory=list)
    is_map: bool = False

    def instances(self) -> list[str]:
        used = self.rows + self.cols + self.lod + self.filter_instances
        if self.color:
            used.append(self.color)
        seen: list[str] = []
        for inst in used:
            if inst not in seen:
                seen.append(inst)
        return seen


def shelf(items: list[str]) -> str:
    if not items:
        return ""
    expr = ref(items[0])
    for item in items[1:]:
        expr = f"({expr} / {ref(item)})"
    return expr


def worksheet_xml(s: Sheet) -> str:
    insts = s.instances()
    fields = sorted({INSTANCES[i][0] for i in insts})
    cols_xml = "".join(
        "<column " + " ".join(f"{k}={a(v)}" for k, v in sorted(FIELD_META[f].items())) + f" name={a('[' + f + ']')} />"
        for f in fields)
    inst_xml = "".join(
        f"<column-instance column={a('[' + INSTANCES[i][0] + ']')} derivation={a(INSTANCES[i][1])} "
        f"name={a('[' + i + ']')} pivot='key' type={a(INSTANCES[i][2])} />" for i in insts)
    slices = "".join(f"<column>{escape(ref(i))}</column>" for i in s.filter_instances)
    mapsrc = "<mapsources><mapsource name='Tableau' /></mapsources>" if s.is_map else ""
    enc = ""
    if s.color:
        enc += f"<color column={a(ref(s.color))} />"
    for l in s.lod:
        enc += f"<lod column={a(ref(l))} />"
    if s.is_map:
        enc += f"<geometry column={a(f'[{DS}].[Geometry (generated)]')} />"
        rows = f"[{DS}].[Latitude (generated)]"
        cols = f"[{DS}].[Longitude (generated)]"
    else:
        rows, cols = shelf(s.rows), shelf(s.cols)
    return (
        f"<worksheet name={a(s.name)}>"
        f"<layout-options><title><formatted-text><run fontsize='13'>{escape(s.title)}</run>"
        "</formatted-text></title></layout-options>"
        "<table><view>"
        f"<datasources><datasource caption='Sample - Superstore' name={a(DS)} /></datasources>"
        f"{mapsrc}"
        f"<datasource-dependencies datasource={a(DS)}>{cols_xml}{inst_xml}</datasource-dependencies>"
        f"{''.join(s.filters)}"
        f"{'<slices>' + slices + '</slices>' if slices else ''}"
        "<aggregation value='true' /></view><style />"
        "<panes><pane selection-relaxation-option='selection-relaxation-allow'>"
        "<view><breakdown value='auto' /></view>"
        f"<mark class={a(s.mark)} /><encodings>{enc}</encodings></pane></panes>"
        f"<rows>{escape(rows)}</rows><cols>{escape(cols)}</cols>"
        f"</table>{sid('worksheet', s.name)}</worksheet>"
    )


def worksheet_window(s: Sheet) -> str:
    cards = "".join(f"<card param={a(ref(i))} type='filter' />" for i in s.filter_cards)
    if s.color:
        cards += f"<card pane-specification-id='0' param={a(ref(s.color))} type='color' />"
    return (
        f"<window class='worksheet' name={a(s.name)}><cards>"
        "<edge name='left'><strip size='160'><card type='pages' /><card type='filters' />"
        "<card type='marks' /></strip></edge>"
        "<edge name='top'><strip size='2147483647'><card type='columns' /></strip>"
        "<strip size='2147483647'><card type='rows' /></strip>"
        "<strip size='31'><card type='title' /></strip></edge>"
        f"<edge name='right'><strip size='160'>{cards}</strip></edge>"
        f"</cards>{sid('window', s.name)}</window>"
    )


def build_sheets() -> list[Sheet]:
    year_all = filter_all("yr:Order Date:ok", YEAR_FILTER_GROUP)
    sub_focus = filter_members("none:Sub-Category:nk", FOCUS_SUBCATS)
    south = filter_members("none:Region:nk", ["South"])
    bar_cols = ["yr:Order Date:ok", "none:Category:nk", "none:Sub-Category:nk"]
    return [
        Sheet(name="Sales by Category",
              title="Schritt 2: Umsatz je Jahr, Kategorie und Unterkategorie",
              rows=["sum:Sales:qk"], cols=list(bar_cols), mark="Bar"),
        Sheet(name="Sales by Product/Region",
              title="Schritt 3: Umsatz und Gewinn der Fokus-Unterkategorien je Region",
              rows=["none:Region:nk", "sum:Sales:qk"], cols=list(bar_cols), mark="Bar",
              color="sum:Profit:qk",
              filters=[year_all, sub_focus],
              filter_instances=["yr:Order Date:ok", "none:Sub-Category:nk"],
              filter_cards=["yr:Order Date:ok", "none:Sub-Category:nk"]),
        Sheet(name="Sales in the South",
              title="Schritt 3: Umsatz und Gewinn im Süden",
              rows=["none:Region:nk", "sum:Sales:qk"], cols=list(bar_cols), mark="Bar",
              color="sum:Profit:qk",
              filters=[year_all, sub_focus, south],
              filter_instances=["yr:Order Date:ok", "none:Sub-Category:nk", "none:Region:nk"],
              filter_cards=["yr:Order Date:ok", "none:Sub-Category:nk"]),
        Sheet(name="Profit Map",
              title="Schritt 4: Gewinn je Bundesstaat im Süden",
              rows=[], cols=[], mark="Multipolygon", color="sum:Profit:qk",
              lod=["none:State/Province:nk", "none:Country/Region:nk"],
              filters=[year_all, south],
              filter_instances=["yr:Order Date:ok", "none:Region:nk"],
              filter_cards=["yr:Order Date:ok"], is_map=True),
        Sheet(name="Bottom 5 Cities",
              title="Schritt 5: Die fünf verlustreichsten Städte nach Unterkategorie",
              rows=["none:State/Province:nk", "none:City:nk", "none:Sub-Category:nk"],
              cols=["sum:Profit:qk"], mark="Bar", color="sum:Profit:qk",
              filters=[year_all,
                       filter_members("none:State/Province:nk", LOSS_STATES, context=True),
                       filter_exclude_number("none:Postal Code:nk", "28540"),
                       filter_bottom_n("none:City:nk", 5, "SUM([Profit])")],
              filter_instances=["yr:Order Date:ok", "none:State/Province:nk",
                                "none:Postal Code:nk", "none:City:nk"],
              filter_cards=["yr:Order Date:ok"]),
    ]


# ---------------------------------------------------------------- Dashboard und Story

DASHBOARD = "Regional Sales and Profits"
STORY = "Profitabilität im Süden"


def dashboard_xml() -> str:
    year = ref("yr:Order Date:ok")
    profit = ref("sum:Profit:qk")
    return (
        f"<dashboard name={a(DASHBOARD)}>"
        "<layout-options><title><formatted-text><run>Schritt 6: Umsatz und Gewinn im Süden</run>"
        "</formatted-text></title></layout-options>"
        "<style /><size maxheight='800' maxwidth='1200' minheight='800' minwidth='1200' />"
        f"<datasources><datasource caption='Sample - Superstore' name={a(DS)} /></datasources>"
        f"<datasource-dependencies datasource={a(DS)}>"
        "<column datatype='date' name='[Order Date]' role='dimension' type='ordinal' />"
        "<column-instance column='[Order Date]' derivation='Year' name='[yr:Order Date:ok]' pivot='key' type='ordinal' />"
        "</datasource-dependencies>"
        "<zones><zone h='100000' id='1' type-v2='layout-basic' w='100000' x='0' y='0'>"
        "<zone h='100000' id='2' param='horz' type-v2='layout-flow' w='100000' x='0' y='0'>"
        "<zone h='100000' id='3' param='vert' type-v2='layout-flow' w='82000' x='0' y='0'>"
        "<zone h='6000' id='4' type-v2='title' w='82000' x='0' y='0' />"
        "<zone h='47000' id='5' name='Profit Map' show-title='false' w='82000' x='0' y='6000' />"
        "<zone h='47000' id='6' name='Sales in the South' show-title='false' w='82000' x='0' y='53000' />"
        "</zone>"
        "<zone h='100000' id='7' param='vert' type-v2='layout-flow' w='18000' x='82000' y='0'>"
        f"<zone h='12000' id='8' mode='slider' name='Profit Map' param={a(year)} type-v2='filter' w='18000' x='82000' y='0' />"
        f"<zone h='20000' id='9' name='Profit Map' pane-specification-id='0' param={a(profit)} type-v2='color' w='18000' x='82000' y='12000' />"
        f"</zone></zone></zone></zones>{DEVICELAYOUTS}{sid('dashboard', DASHBOARD)}</dashboard>"
    )


def story_xml() -> str:
    # Aufbau nach der Tableau-Beispielmappe „World Indicators“ (Story „Global Indicators“).
    machines_delta = (
        "<capturedDeltas><worksheet name='Sales in the South'>"
        + filter_members("none:Sub-Category:nk", ["Machines"])
        + "</worksheet></capturedDeltas>"
    )
    points: list[tuple[str, str, str]] = [
        ("Sales in the South",
         "Tische, Bücherregale und Maschinen sind im Süden die Problemfälle.", ""),
        ("Sales in the South",
         "Maschinen schreiben 2023 und 2026 im Süden deutliche Verluste.", machines_delta),
        (DASHBOARD,
         "Tennessee, North Carolina und Florida sind die Verluststaaten. Klick auf einen Staat filtert die Balken.", ""),
        ("Bottom 5 Cities",
         "Burlington (NC): ein einziger Maschinenauftrag verursacht 3.840 USD Verlust.", ""),
    ]
    pts = ""
    for i, (sheet, caption, delta) in enumerate(points, start=1):
        head = f"<story-point caption={a(caption)} captured-sheet={a(sheet)} id={a(str(i))}"
        pts += f"{head}>{delta}</story-point>" if delta else f"{head} />"
    return (
        f"<dashboard name={a(STORY)} type='storyboard'>"
        "<layout-options><title><formatted-text><run>Schritt 7: Warum verliert der Süden Geld?</run>"
        "</formatted-text></title></layout-options>"
        "<style /><size minheight='800' minwidth='1200' sizing-mode='range' />"
        "<zones><zone h='100000' id='2' type-v2='layout-basic' w='100000' x='0' y='0'>"
        "<zone h='100000' id='1' param='vert' removable='false' type-v2='layout-flow' w='100000' x='0' y='0'>"
        "<zone h='4453' id='3' type-v2='title' w='100000' x='0' y='0' />"
        "<zone fixed-size='125' h='16869' id='4' is-fixed='true' paired-zone-id='5' removable='false' "
        "type-v2='flipboard-nav' w='100000' x='0' y='4453' />"
        "<zone h='78678' id='5' paired-zone-id='4' removable='false' type-v2='flipboard' w='100000' x='0' y='21322'>"
        f"<flipboard active-id='1' nav-type='caption' show-nav-arrows='true'><story-points>{pts}</story-points></flipboard>"
        f"</zone></zone></zone></zones>{sid('dashboard', STORY)}</dashboard>"
    )


def action_xml() -> str:
    return (
        "<actions><action caption='Profit Map als Filter' name='[Action1_TUTORIAL0USEASFILTER]'>"
        "<activation auto-clear='true' type='on-select' />"
        f"<source dashboard={a(DASHBOARD)} type='sheet' worksheet='Profit Map' />"
        "<command command='tsc:tsl-filter'><param name='special-fields' value='all' />"
        f"<param name='target' value={a(DASHBOARD)} /></command></action></actions>"
    )


# ---------------------------------------------------------------- Datenquelle und Mappe

def datasource_xml(data_file: str) -> str:
    rel_cols = "".join(f"<column datatype={a(t)} name={a(n)} ordinal={a(str(i))} />"
                       for i, (n, t) in enumerate(ORDERS_COLUMNS))
    relation = (f"<relation connection={a(EXCEL_CONN)} name='Orders' table='[Orders$]' type='table'>"
                "<columns gridOrigin='A1:U10195:no:A1:U10195:0' header='yes' outcome='2'>"
                f"{rel_cols}</columns></relation>")
    meta_cols = "".join(
        "<column " + " ".join(f"{k}={a(v)}" for k, v in sorted(m.items())) + f" name={a('[' + f + ']')} />"
        for f, m in sorted(FIELD_META.items()))
    return (
        f"<datasource caption='Sample - Superstore' inline='true' name={a(DS)} version='18.1'>"
        "<connection class='federated'><named-connections>"
        f"<named-connection caption='Sample - Superstore' name={a(EXCEL_CONN)}>"
        f"<connection class='excel-direct' cleaning='no' compat='no' dataRefreshTime='' "
        f"filename={a(data_file)} interpretationMode='0' server='' validate='no' />"
        f"</named-connection></named-connections>{relation}</connection>"
        "<aliases enabled='yes' />"
        f"{meta_cols}"
        "<drill-paths><drill-path name='Location'><field>[Country/Region]</field><field>[Region]</field>"
        "<field>[State/Province]</field><field>[City]</field><field>[Postal Code]</field></drill-path></drill-paths>"
        "<layout dim-ordering='alphabetic' measure-ordering='alphabetic' show-structure='true' />"
        "<semantic-values><semantic-value key='[Country].[Name]' value='&quot;United States&quot;' /></semantic-values>"
        "<object-graph><objects><object caption='Orders' id='Orders_0TUTORIAL0SUPERSTORE0000000000'>"
        f"<properties context=''>{relation}</properties></object></objects></object-graph>"
        "</datasource>"
    )


MANIFEST = ("<document-format-change-manifest><AccessibleZoneTabOrder /><AnimationOnByDefault />"
            "<AutoCreateAndUpdateDSDPhoneLayouts /><MapboxVectorStylesAndLayers /><MarkAnimation />"
            "<ObjectModelEncapsulateLegacy /><ObjectModelTableType /><SchemaViewerObjectModel />"
            "<SheetIdentifierTracking /><SortTagCleanup /><WindowsPersistSimpleIdentifiers />"
            "<ZoneFriendlyName /></document-format-change-manifest>")


def workbook_xml(data_file: str, with_story: bool) -> str:
    sheets = build_sheets()
    windows = "".join(worksheet_window(s) for s in sheets)
    windows += (f"<window class='dashboard' maximized='true' name={a(DASHBOARD)}><viewpoints>"
                "<viewpoint name='Profit Map'><zoom type='entire-view' /></viewpoint>"
                "<viewpoint name='Sales in the South'><zoom type='entire-view' /></viewpoint>"
                f"</viewpoints><active id='-1' />{sid('window', DASHBOARD)}</window>")
    dashboards = dashboard_xml()
    if with_story:
        dashboards += story_xml()
        windows += f"<window class='dashboard' name={a(STORY)}><viewpoints /><active id='-1' />{sid('window', STORY)}</window>"
    return (
        "<?xml version='1.0' encoding='utf-8' ?>\n"
        "<workbook source-build='0.0.0 (0000.25.1024.2150)' source-platform='win' version='18.1' "
        "xmlns:user='http://www.tableausoftware.com/xml/user'>"
        f"{MANIFEST}<preferences />"
        f"<datasources>{datasource_xml(data_file)}</datasources>"
        "<mapsources><mapsource name='Tableau' /></mapsources>"
        f"{action_xml()}"
        f"<worksheets>{''.join(worksheet_xml(s) for s in sheets)}</worksheets>"
        f"<dashboards>{dashboards}</dashboards>"
        f"<windows source-height='30'>{windows}</windows>"
        "</workbook>\n"
    )


def build_twbx(xls: Path, target: Path, with_story: bool) -> Path:
    data_name = f"{DATA_DIR}/{xls.name}"
    twb = workbook_xml(data_name, with_story)
    target.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr(target.with_suffix(".twb").name, twb.encode("utf-8"))
        z.write(xls, data_name)
    return target


def main(argv: list[str]) -> int:
    if len(argv) < 3:
        print(__doc__)
        return 2
    out = build_twbx(Path(argv[1]), Path(argv[2]), "--story" in argv)
    print(out)
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
