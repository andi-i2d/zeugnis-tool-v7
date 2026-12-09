"""nf-Begründungen direkt in den Fachblättern (Variante 2, 06.12.2026).
python3 -I v7_nf2.py <V7-Vorlage.xlsx> <out.xlsx> <klasse 5|6> [<Schul-Testexcel.xlsx>]
"""
import re, sys, difflib, copy
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule

src, out, klasse = sys.argv[1], sys.argv[2], sys.argv[3]
test = sys.argv[4] if len(sys.argv) > 4 else None
wb = openpyxl.load_workbook(src)
# Vorlage darf schon nf-Struktur enthalten (V7-Export): auf Grundform zurücksetzen
for nm in ("Kontrolle", "nf-Liste", "Bemerkungen", "Textbausteine nf"):
    if nm in wb.sheetnames: del wb[nm]
from openpyxl.formatting.formatting import ConditionalFormattingList
for _ws in wb.worksheets[1:]:
    _rb = next(r for r in range(6, _ws.max_row + 1) if str(_ws.cell(r, 3).value or "").startswith("Bemerkungen"))
    _n = 0
    while str(_ws.cell(_rb + 1 + _n, 3).value or "").startswith(("nf-Begr", "Bereits vergeben")): _n += 1
    if _n: _ws.delete_rows(_rb + 1, _n)
    _ws.conditional_formatting = ConditionalFormattingList()
    for _c in range(4, 36): _ws.cell(3, _c).value = None
    _ws["D1"] = None
SL = wb["Schülerliste"]
FACH = wb.worksheets[1:]
N = 32; LASTC = "AI"; R0 = 6

RED = PatternFill("solid", fgColor="FFC7CE"); REDF = Font(color="9C0006", bold=True)
ORANGE = PatternFill("solid", fgColor="FCE4D6")
BEGR = PatternFill("solid", fgColor="FFF2CC")
F9 = Font(name="Calibri", size=9); F10B = Font(name="Calibri", size=10, bold=True)
WRAP = Alignment(wrap_text=True, vertical="top")
thin = Side(style="thin", color="A6A6A6"); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)

# Bereichsüberschriften Kl. 5 laut Zeugnis-docx (5_HJZ_2025_26_Vorlage_Ethik)
TITEL5 = {
    ("Soz.- u. Arbeitsverhalten", "Verantwortungsbereitschaft/-bewusstsein"): "Verantwortungsbereitschaft",
    ("Soz.- u. Arbeitsverhalten", "Kommunikations- und Konfliktverhalten"): "Kommunikations- und Konfliktfähigkeit",
    ("Englisch", "Wortschatz und Rechtschreibung"): "Wortschatz",
    ("Mathematik", "Daten"): "Daten und Zufall",
    ("Mathematik", "Rechnen"): "Rechnen mit natürlichen Zahlen",
}

BAUSTEINE = [
    "Aufgrund der Teilnahme am Eingliederungslehrgang in Deutsch als Zweitsprache war eine kompetenzorientierte Beurteilung nicht in allen Bereichen möglich (siehe Beiblatt).",
    "Aufgrund entschuldigter Fehlzeiten und der Berücksichtigung individueller Lernbedürfnisse war eine kompetenzorientierte Beurteilung nicht in allen Bereichen möglich.",
    "Aufgrund entschuldigter Fehlzeiten war eine kompetenzorientierte Beurteilung nicht in allen Bereichen möglich.",
    "Aufgrund des Eintritts in die Klasse während des Schuljahres war eine kompetenzorientierte Beurteilung nicht in allen Bereichen möglich.",
    "Aufgrund einer Lese-Rechtschreib-Schwäche wurde die Beurteilung der Rechtschreibung ausgesetzt.",
    "Aufgrund einer Lese-Rechtschreib-Schwäche wurde die Beurteilung des Lesens ausgesetzt.",
]


def bem_row(ws):
    for r in range(R0, ws.max_row + 1):
        if str(ws.cell(r, 3).value or "").startswith("Bemerkungen"):
            return r
    raise SystemExit(f"keine Bemerkungen-Zeile in {ws.title}")


HINT = ("Bewertung: 0 (noch nicht) bis 8 (eigenständig und sicher) · ng = nicht gefordert · nf = nicht feststellbar · leer = nicht bewertet. "
        "nf = Begründung 1 der Person, nf 2 … nf 10 = Begründung 2 … 10. Die Nummer gilt für die Person in ALLEN Fächern: "
        "ist das gelbe Feld mit dieser Nummer grau, steht die Begründung schon in einem anderen Fach und das nf genügt. Sonst den Text in die gelbe Zeile mit derselben Nummer schreiben. "
        "Keine Sternchen oder Hochzahlen. Spalte „Bereich“ = Überschrift im Zeugnis. Fachname in B1 nicht löschen.")

# ---------------------------------------------------------------- Textbausteine
TB = wb.create_sheet("Textbausteine nf")
TB["A1"] = "Textbausteine für nf-Begründungen"; TB["A1"].font = Font(name="Calibri", size=12, bold=True)
TB["A2"] = ("Diese Sätze stehen in den Fachblättern in den gelben Zeilen „nf-Begründung“ zur Auswahl; eigener Text ist dort ebenfalls erlaubt. "
            "Liste mit der Schulleitung abstimmen, Zeilen dürfen ergänzt werden (bis Zeile 40). Gleicher Satz in mehreren Fächern = eine Nummer im Zeugnis.")
TB["A2"].alignment = WRAP; TB["A2"].font = Font(name="Calibri", size=10); TB.row_dimensions[2].height = 42
TB["A4"] = "Textbaustein"; TB["A4"].font = F10B
for i, t in enumerate(BAUSTEINE):
    c = TB.cell(5 + i, 1, t); c.alignment = WRAP; c.font = Font(name="Calibri", size=10)
TB.column_dimensions["A"].width = 125

# ---------------------------------------------------------------- Fachblätter
from openpyxl.utils import get_column_letter as CL
GREEN = PatternFill("solid", fgColor="D9EAD3"); GREENF = Font(color="38761D", bold=True)
GRAU = PatternFill("solid", fgColor="EDEDED"); GRAU_V = PatternFill("solid", fgColor="BFBFBF")
KMAX = 10
NFV = ["nf"] + [f"nf {k}" for k in range(2, KMAX + 1)]
# Spalten im Hilfsblatt nf-Liste (Zeile 3+i = Person i)
NLC = {"def": 3, "used": 13, "konf": 23, "line": 33, "dline": 43, "miss": 57, "konfk": 67, "unused": 77, "usednum": 88}
NL_ALL, NL_MISS, NL_KONF, NL_UNUSED, NL_GAP = 53, 54, 55, 56, 87
def nlref(kind, k, i, absolut=True):
    c = CL(NLC[kind] + k - 1)
    return f"'nf-Liste'!${c}${3 + i}" if absolut else f"'nf-Liste'!{c}{3 + i}"
def defcol(k):
    c = CL(NLC["def"] + k - 1)
    return f"'nf-Liste'!${c}$4:${c}${3 + N}"
STATUS = {}
for ws in FACH:
    rb = bem_row(ws); R1 = rb - 1
    bz = [rb + k for k in range(1, KMAX + 1)]  # gelbe Zeilen 1..10
    ws["A2"] = HINT
    ws.row_dimensions[2].height = max(ws.row_dimensions[2].height or 0, 54)
    if klasse == "5":
        for r in range(R0, R1 + 1):
            k = (ws.title, ws.cell(r, 2).value)
            if k in TITEL5: ws.cell(r, 2).value = TITEL5[k]
            if ws.title == "Bildende Kunst": ws.cell(r, 2).value = None  # Zeugnis hat für BK keine Überschriften
    for k, rr in enumerate(bz, start=1):
        for c in range(1, 4 + N):
            cell = ws.cell(rr, c)
            cell._style = copy.copy(ws.cell(rb, c)._style)
            cell.fill = BEGR; cell.alignment = WRAP
            if c >= 4: cell.font = F9
        # Anzeige: Text aus einem FRÜHEREN Fachblatt (nur rückwärts, sonst Zirkelbezug). Überschreiben = eigener Text.
        frueher = [(t, STATUS[t][1][k - 1]) for t in STATUS]
        if frueher:
            for c in range(4, 4 + N):
                L = CL(c); expr = '""'
                for t, r_ in reversed(frueher):
                    ref = f"TRIM('{t}'!{L}{r_}&\"\")"
                    expr = f'IF({ref}<>"",{ref},{expr})'
                ws.cell(rr, c).value = "=" + expr
        lab = f"nf-Begründung {k} (für „{NFV[k-1]}“)" + (" – kommt ins Zeugnis" if k == 1 else "")
        ws.cell(rr, 3).value = lab; ws.cell(rr, 3).font = F10B
        ws.row_dimensions[rr].height = 45 if k == 1 else 24
    # --- Auswahllisten
    ws.data_validations.dataValidation = []
    dv = DataValidation(type="list", formula1='"0,1,2,3,4,5,6,7,8,' + ",".join(NFV) + ',ng"', allow_blank=True,
                        showErrorMessage=True, errorStyle="stop", errorTitle="Bewertung",
                        error="Erlaubt sind 0 bis 8, ng, nf, nf 2 … nf 10 – ohne Sternchen und Hochzahlen. Die Begründung gehört in die gelben Zeilen unten.",
                        showInputMessage=True, promptTitle="Bewertung",
                        prompt="0–8 · ng · nf (= Begründung 1) · nf 2 … nf 10\nDie Nummer gilt für diese Person in allen Fächern. Graues Feld unten = Begründung schon in einem anderen Fach vergeben.")
    ws.add_data_validation(dv); dv.add(f"D{R0}:{LASTC}{R1}")
    dvb = DataValidation(type="list", formula1="='Textbausteine nf'!$A$5:$A$40", allow_blank=True,
                         showErrorMessage=True, errorStyle="information", errorTitle="Eigener Text",
                         error="Der Satz steht nicht in den Textbausteinen. Mit „OK“ wird er trotzdem übernommen.",
                         showInputMessage=True, promptTitle="nf-Begründung",
                         prompt="Grau = schon in einem anderen Fach begründet, hier nichts eintragen (Text steht im Feld, wenn er aus einem früheren Blatt kommt). Sonst Textbaustein wählen oder eigenen Satz schreiben.")
    ws.add_data_validation(dvb); dvb.add(f"D{bz[0]}:{LASTC}{bz[-1]}")
    # --- Farben: nf k rot, wenn Begründung k in keinem Fach steht
    rng = f"D{R0}:{LASTC}{R1}"
    for k, v in enumerate(NFV, start=1):
        ws.conditional_formatting.add(rng, FormulaRule(
            formula=[f'AND(D{R0}="{v}",INDEX({defcol(k)},COLUMN(D{R0})-3)="")'], fill=RED, font=REDF, stopIfTrue=True))
    # --- gelbe Zeilen: rot = hier nf k, aber nirgends Begründung k; orange = weicht von Begründung k aus anderem Fach ab
    for k, (v, rr) in enumerate(zip(NFV, bz), start=1):
        ws.conditional_formatting.add(f"D{rr}:{LASTC}{rr}", FormulaRule(
            formula=[f'AND(D{rr}="",COUNTIF(D${R0}:D${R1},"{v}")>0,INDEX({defcol(k)},COLUMN(D{rr})-3)="")'], fill=RED, stopIfTrue=True))
        ws.conditional_formatting.add(f"D{rr}:{LASTC}{rr}", FormulaRule(
            formula=[f'AND(D{rr}<>"",TRIM(D{rr})<>INDEX({defcol(k)},COLUMN(D{rr})-3))'], fill=ORANGE, stopIfTrue=True))
        ws.conditional_formatting.add(f"D{rr}:{LASTC}{rr}", FormulaRule(
            formula=[f'OR(AND(D{rr}="",INDEX({defcol(k)},COLUMN(D{rr})-3)<>""),AND(_xlfn.ISFORMULA(D{rr}),D{rr}<>""))'], fill=GRAU_V, stopIfTrue=True))
    # --- Statuszeile 3 je Person
    for c in range(4, 4 + N):
        L = CL(c); kk = f"{L}${R0}:{L}${R1}"; n = R1 - R0 + 1; i = c - 3
        miss = ",".join(f'AND(COUNTIF({kk},"{v}")>0,{nlref("def", k, i)}="")' for k, v in enumerate(NFV, start=1))
        abw = ",".join(f'AND({L}${rr}<>"",TRIM({L}${rr})<>{nlref("def", k, i)})' for k, rr in enumerate(bz, start=1))
        ws.cell(3, c).value = (f'=IF({L}$4&{L}$5="","",IF(OR({miss}),"⚠ Begründung fehlt",'
                               f'IF(OR({abw}),"Begründung abweichend",'
                               f'IF(COUNTBLANK({kk})={n},"–",IF(COUNTBLANK({kk})>0,COUNTBLANK({kk})&" offen","✓")))))')
        ws.cell(3, c).font = Font(name="Calibri", size=9, bold=True); ws.cell(3, c).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[3].height = 30
    st = f"D3:{LASTC}3"
    ws.conditional_formatting.add(st, FormulaRule(formula=['LEFT(D3,1)="⚠"'], fill=RED, font=REDF, stopIfTrue=True))
    ws.conditional_formatting.add(st, FormulaRule(formula=['LEFT(D3,10)="Begründung"'], fill=ORANGE, stopIfTrue=True))
    ws.conditional_formatting.add(st, FormulaRule(formula=['D3="✓"'], fill=GREEN, font=GREENF, stopIfTrue=True))
    ws["D1"] = (f'=IF(COUNTIF(D3:{LASTC}3,"⚠*")>0,"⚠ "&COUNTIF(D3:{LASTC}3,"⚠*")&"× nf ohne Begründung (siehe rote Felder in Zeile 3 und unten)",'
                f'IF(COUNTIF(D3:{LASTC}3,"*offen")>0,"Noch offen: "&SUMPRODUCT((D{R0}:{LASTC}{R1}="")*(D$4:{LASTC}$4&D$5:{LASTC}$5<>""))&" Felder","Alles eingetragen ✓"))')
    ws["D1"].font = Font(name="Calibri", size=11, bold=True)
    ws.conditional_formatting.add("D1", FormulaRule(formula=['LEFT($D$1,1)="⚠"'], font=REDF))
    for mr in list(ws.merged_cells.ranges):
        if str(mr) == "A3:C3": ws.unmerge_cells("A3:C3")
    ws["A3"] = None
    ws.merge_cells("A3:C3")
    ws["A3"] = "Stand je Person (⚠ = Begründung fehlt, siehe gelbe Zeilen unten) →"
    ws["A3"].font = F10B; ws["A3"].alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
    STATUS[ws.title] = (R1, bz)

# ---------------------------------------------------------------- Kontrollblatt
K = wb.create_sheet("Kontrolle", 1)
K["A1"] = "Kontrolle: Stand je Person und Fach"; K["A1"].font = Font(name="Calibri", size=12, bold=True)
K["A2"] = ("Wird automatisch aus Zeile 3 der Fachblätter gebildet. ⚠ = nf ohne Begründung, „x offen“ = Felder ohne Wert, "
           "– = in diesem Fach nicht bewertet (z. B. Religion/Ethik), ✓ = vollständig. Nichts eintragen.")
K["A2"].font = Font(name="Calibri", size=10); K["A2"].alignment = WRAP; K.row_dimensions[2].height = 30
K.merge_cells(start_row=2, start_column=1, end_row=2, end_column=8)
K["A4"] = "Nachname"; K["B4"] = "Rufname"
for c in ("A4", "B4"): K[c].font = F10B
for j, ws in enumerate(FACH):
    cell = K.cell(4, 3 + j, ws["B1"].value or ws.title); cell.font = F10B
    cell.alignment = Alignment(text_rotation=90, horizontal="center", vertical="bottom", wrap_text=True)
    K.column_dimensions[CL(3 + j)].width = 13
K.row_dimensions[4].height = 120
K.column_dimensions["A"].width = 18; K.column_dimensions["B"].width = 16
for i in range(N):
    r = 5 + i
    K.cell(r, 1).value = f"=IF('Schülerliste'!C{5+i}=\"\",\"\",'Schülerliste'!C{5+i})"
    K.cell(r, 2).value = f"=IF('Schülerliste'!D{5+i}=\"\",\"\",'Schülerliste'!D{5+i})"
    for j, ws in enumerate(FACH):
        L = CL(4 + i)
        cell = K.cell(r, 3 + j, f"=IF($A{r}=\"\",\"\",'{ws.title}'!{L}3)")
        cell.font = Font(name="Calibri", size=9); cell.alignment = Alignment(horizontal="center")
last = CL(2 + len(FACH))
K.conditional_formatting.add(f"C5:{last}{4+N}", FormulaRule(formula=['LEFT(C5,1)="⚠"'], fill=RED, font=REDF, stopIfTrue=True))
K.conditional_formatting.add(f"C5:{last}{4+N}", FormulaRule(formula=['LEFT(C5,10)="Begründung"'], fill=ORANGE, stopIfTrue=True))
K.conditional_formatting.add(f"C5:{last}{4+N}", FormulaRule(formula=['C5="✓"'], fill=GREEN, font=GREENF, stopIfTrue=True))
K.freeze_panes = "C5"

SL["A2"] = ("Eine Zeile pro Schüler:in (füllt die Verwaltung). Name und Vorname erscheinen automatisch in allen Fachblättern. "
            "Bemerkungen und Zeugnisbemerkung stehen im Blatt „Bemerkungen“.")
for _mr in list(SL.merged_cells.ranges):
    if str(_mr).startswith("A2:"): SL.unmerge_cells(str(_mr))
if SL.max_column > 12: SL.delete_cols(13, 3)          # M Zeugnisbemerkungen, N Notizen -> Blatt „Bemerkungen“
SL.merge_cells("A2:L2")

# ---------------------------------------------------------------- Blatt Bemerkungen (vor „Textbausteine nf“)
BM = wb.create_sheet("Bemerkungen", wb.sheetnames.index("Textbausteine nf"))
BM["A1"] = "Bemerkungen"; BM["A1"].font = Font(name="Calibri", size=14, bold=True)
BM["A2"] = ("„Begründungen“ wird automatisch aus den gelben nf-Zeilen der Fachblätter gebildet (mit Verweiszahl, je eine Zeile). "
            "Die Klassenleitung stellt daraus und aus „weitere Bemerkung“ die „Zeugnisbemerkung“ zusammen (kopieren, prüfen, ggf. anpassen; Abschluss „-/-“, ohne Text „-keine-“). "
            "Nur die Spalte „Zeugnisbemerkung“ kommt ins Zeugnis. „Prüfung“ meldet, wenn eine Begründung in der Zeugnisbemerkung fehlt.")
BM["A2"].font = Font(name="Calibri", size=10, italic=True); BM["A2"].alignment = WRAP
BM.merge_cells("A2:J2"); BM.row_dimensions[2].height = 48
HEAD = [("A", "Nr", 5), ("B", "Kl.", 6), ("C", "Nachname", 18), ("D", "Vornamen", 16),
        ("E", "Begründungen (automatisch)", 60), ("F", "Notizen (intern)", 28),
        ("G", "weitere Bemerkung fürs Zeugnis", 36), ("H", "Notenkonferenz", 30),
        ("I", "Zeugnisbemerkung", 70), ("J", "Prüfung", 22)]
for col, h, w in HEAD:
    c = BM[f"{col}4"]; c._style = copy.copy(SL["C4"]._style); c.value = h
    c.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
    BM.column_dimensions[col].width = w
BM["I4"].fill = PatternFill("solid", fgColor="C6E0B4"); BM["E4"].fill = PatternFill("solid", fgColor="EDEDED")
BM["E3"] = "automatisch"; BM["I3"] = "kommt ins Zeugnis"; BM["J3"] = "automatisch"
for c in ("E3", "I3", "J3"): BM[c].font = Font(name="Calibri", size=9, italic=True)
BM.row_dimensions[4].height = 30
BM.freeze_panes = "E5"

# ---------------------------------------------------------------- Hilfsblatt nf-Liste (globale Nummern je Person)
NL = wb.create_sheet("nf-Liste")
NL["A1"] = ("Hilfsblatt: Begründung k einer Person = erster Text in Zeile „nf-Begründung k“ über alle Fachblätter (Blattreihenfolge). "
            "Ins Zeugnis kommen die Nummern, die als nf/nf k vorkommen. Nicht ändern.")
NL["A1"].font = Font(name="Calibri", size=10, italic=True)
heads = {"def": "Text", "used": "benutzt", "konf": "abweichend", "line": "Zeile", "dline": "vergeben", "miss": "fehlt", "konfk": "abw.Nr", "unused": "ohne nf", "usednum": "Nr benutzt"}
NL.cell(3, 1, "Nr"); NL.cell(3, 2, "Name")
for kind, c0 in NLC.items():
    for k in range(1, KMAX + 1): NL.cell(3, c0 + k - 1, f"{heads[kind]} {k}")
for c, h in ((NL_ALL, "alle vergebenen"), (NL_MISS, "fehlt"), (NL_KONF, "abweichend"), (NL_UNUSED, "ohne nf"), (NL_GAP, "Lücke")):
    NL.cell(3, c, h)
for i in range(1, N + 1):
    r = 3 + i
    NL.cell(r, 1, i)
    NL.cell(r, 2, f"=IF('Schülerliste'!C{4+i}=\"\",\"\",'Schülerliste'!C{4+i})")
    for k in range(1, KMAX + 1):
        v = NFV[k - 1]
        ts = []
        for ws in FACH:
            R1, bz = STATUS[ws.title]; rr = bz[k - 1]
            ts.append(f"TRIM(INDEX('{ws.title}'!$D${rr}:${LASTC}${rr},1,$A{r})&\"\")")
        expr = '""'
        for t in reversed(ts): expr = f'IF({t}<>"",{t},{expr})'
        D_ = f"{CL(NLC['def'] + k - 1)}{r}"; U_ = f"{CL(NLC['used'] + k - 1)}{r}"
        NL.cell(r, NLC["def"] + k - 1, "=" + expr)
        used = "+".join(f"COUNTIF(INDEX('{ws.title}'!$D${R0}:${LASTC}${STATUS[ws.title][0]},0,$A{r}),\"{v}\")" for ws in FACH)
        NL.cell(r, NLC["used"] + k - 1, f"=({used})>0")
        konf = "+".join(f"({t}<>\"\")*({t}<>{D_})" for t in ts)
        NL.cell(r, NLC["konf"] + k - 1, f"=({konf})>0")
        NL.cell(r, NLC["line"] + k - 1, f'=IF(AND({U_},{D_}<>""),"{k}) "&{D_},"")')
        NL.cell(r, NLC["dline"] + k - 1, f'=IF({D_}<>"","{k}) "&{D_},"")')
        NL.cell(r, NLC["miss"] + k - 1, f'=IF(AND({U_},{D_}=""),{k},"")')
        NL.cell(r, NLC["konfk"] + k - 1, f'=IF({CL(NLC["konf"] + k - 1)}{r},{k},"")')
        NL.cell(r, NLC["unused"] + k - 1, f'=IF(AND(NOT({U_}),{D_}<>""),{k},"")')
        NL.cell(r, NLC["usednum"] + k - 1, f'=IF({U_},{k},"")')
    rngc = lambda kind: f"{CL(NLC[kind])}{r}:{CL(NLC[kind] + KMAX - 1)}{r}"
    NL.cell(r, NL_ALL, f"=_xlfn.TEXTJOIN(CHAR(10),TRUE,{rngc('dline')})")
    NL.cell(r, NL_MISS, f"=_xlfn.TEXTJOIN(\", \",TRUE,{rngc('miss')})")
    NL.cell(r, NL_KONF, f"=_xlfn.TEXTJOIN(\", \",TRUE,{rngc('konfk')})")
    NL.cell(r, NL_UNUSED, f"=_xlfn.TEXTJOIN(\", \",TRUE,{rngc('unused')})")
    NL.cell(r, NL_GAP, f'=IF(MAX({rngc("usednum")})>COUNT({rngc("usednum")}),"Lücke","")')
NL.sheet_state = "hidden"
for i in range(1, N + 1):
    r = 4 + i; nr = 3 + i
    BM[f"A{r}"] = i
    for col in "BCD":
        BM[f"{col}{r}"] = f"=IF('Schülerliste'!{col}{r}=\"\",\"\",'Schülerliste'!{col}{r})"
    BM[f"E{r}"] = f"=_xlfn.TEXTJOIN(CHAR(10),TRUE,'nf-Liste'!{CL(NLC['line'])}{nr}:{CL(NLC['line'] + KMAX - 1)}{nr})"
    mx = f"MAX('nf-Liste'!{CL(NLC['usednum'])}{nr}:{CL(NLC['usednum'] + KMAX - 1)}{nr})"
    q = lambda c: f"'nf-Liste'!{CL(c)}{nr}"
    BM[f"J{r}"] = (f'=IF(C{r}="","",IF({q(NL_MISS)}<>"","⚠ nf "&{q(NL_MISS)}&" ohne Begründung",'
                   f'IF({q(NL_KONF)}<>"","⚠ Begründung "&{q(NL_KONF)}&" in Fächern unterschiedlich",'
                   f'IF(TRIM(I{r})="",IF(E{r}&G{r}="","Zeugnisbemerkung leer (-keine-?)","⚠ Zeugnisbemerkung fehlt"),'
                   f'IF(AND(E{r}<>"",ISERROR(SEARCH(LEFT(E{r},40),I{r}))),"⚠ Begründungen fehlen in der Zeugnisbemerkung",'
                   f'IF(AND(E{r}<>"",ISERROR(SEARCH({mx}&") ",I{r}))),"⚠ Begründung "&{mx}&") fehlt",'
                   f'IF({q(NL_UNUSED)}<>"","Begründung "&{q(NL_UNUSED)}&" ohne nf",'
                   f'IF({q(NL_GAP)}<>"","Nummern nicht fortlaufend","ok"))))))))')
    for col in "ABCDEFGHIJ":
        c = BM[f"{col}{r}"]; c._style = copy.copy(SL[f"C{r}"]._style); c.alignment = WRAP
    BM[f"E{r}"].fill = GRAU; BM[f"J{r}"].fill = GRAU
BM.conditional_formatting.add(f"J5:J{4+N}", FormulaRule(formula=['LEFT(J5,1)="⚠"'], fill=RED, font=REDF, stopIfTrue=True))
BM.conditional_formatting.add(f"J5:J{4+N}", FormulaRule(formula=['J5="ok"'], fill=GREEN, font=GREENF, stopIfTrue=True))
BM.conditional_formatting.add(f"J5:J{4+N}", FormulaRule(formula=['AND(J5<>"",J5<>"ok")'], fill=ORANGE))
# Kontrolle: Spalte für die Zeugnisbemerkung
kc = 3 + len(FACH)
K.cell(4, kc, "Zeugnisbemerkung").font = F10B
K.cell(4, kc).alignment = Alignment(text_rotation=90, horizontal="center", vertical="bottom", wrap_text=True)
K.column_dimensions[CL(kc)].width = 13
for i in range(N):
    r = 5 + i
    c = K.cell(r, kc, f"=IF($A{r}=\"\",\"\",IF(Bemerkungen!J{r}=\"ok\",\"✓\",Bemerkungen!J{r}))")
    c.font = Font(name="Calibri", size=9); c.alignment = Alignment(horizontal="center", wrap_text=True)
K.conditional_formatting.add(f"{CL(kc)}5:{CL(kc)}{4+N}", FormulaRule(formula=[f'LEFT({CL(kc)}5,1)="⚠"'], fill=RED, font=REDF, stopIfTrue=True))
K.conditional_formatting.add(f"{CL(kc)}5:{CL(kc)}{4+N}", FormulaRule(formula=[f'{CL(kc)}5="✓"'], fill=GREEN, font=GREENF, stopIfTrue=True))

# ---------------------------------------------------------------- Testdaten
log = []
if test:
    T = openpyxl.load_workbook(test)
    TH = T.worksheets[-1]
    clean = lambda v: re.sub(r"\s+", " ", str(v or "")).strip()
    studs = [r for r in range(4, 31) if clean(TH[f"C{r}"].value)]
    nftext = {}; mitnf = set()
    for i, tr in enumerate(studs):
        r = 5 + i
        SL[f"B{r}"] = "5a"; SL[f"C{r}"] = clean(TH[f"C{tr}"].value); SL[f"D{r}"] = clean(TH[f"D{tr}"].value)
        re_ = clean(TH[f"I{tr}"].value); SL[f"E{r}"] = {"Rel": "Religion"}.get(re_, re_)
        for dst, s in zip("GHIJKL", "KLJNOM"):
            v = TH[f"{s}{tr}"].value; SL[f"{dst}{r}"] = v if isinstance(v, (int, float)) else None
        notes = []
        for col in "QP":
            t = re.sub(r"\s*-/-\s*$", "", clean(TH[f"{col}{tr}"].value))
            m = re.match(r"^1\)\s*(.*)$", t)
            if m: nftext[i] = m.group(1)
            elif col == "Q" and t and not re.fullmatch(r"-?keine-?", t, re.I): BM[f"G{r}"] = t
        p_ = clean(TH[f"P{tr}"].value)
        if p_: BM[f"H{r}"] = p_
        n = "; ".join([x for x in (clean(TH[f"G{tr}"].value), clean(TH[f"H{tr}"].value)) if x])
        if n: BM[f"F{r}"] = n
    MAP = {"Soz": "Soz.- u. Arbeitsverhalten", "Religion": "Religion", "Ethik": "Ethik", "Deutsch": "Deutsch",
           "Englisch": "Englisch", "Mathe": "Mathematik", "GL": "Gesellschaftslehre", "Sport": "Sport",
           "Musik": "Musik", "BK": "Bildende Kunst", "NaWi": "Naturwissenschaften"}
    for tws in T.worksheets[:-1]:
        ws = wb[MAP[next(k for k in MAP if k in tws.title)]]
        rb = bem_row(ws)
        rows = {r: clean(ws.cell(r, 3).value) for r in range(R0, rb)}
        hasnf = set()
        for tr in range(6, 30):
            t = clean(tws.cell(tr, 3).value)
            if len(t) < 5 or t.startswith("="): continue
            best = max(rows, key=lambda r: difflib.SequenceMatcher(None, t, rows[r]).ratio())
            if difflib.SequenceMatcher(None, t, rows[best]).ratio() < 0.6:
                log.append(f"{tws.title} Z{tr}: keine passende Zeile – {t[:60]}"); continue
            for i in range(len(studs)):
                v = tws.cell(tr, 4 + i).value
                if v is None: continue
                if isinstance(v, str):
                    s = v.strip(); m = re.fullmatch(r"(?i)(nf|ng|[0-8])\s*\*?\s*(\d)?", s)
                    if not m: log.append(f"{tws.title}!{tws.cell(tr,4+i).coordinate}: unbekannt {s!r}"); continue
                    b, n = m.group(1).lower(), m.group(2)
                    v = ("nf" if not n or n == "1" else f"nf {n}") if b == "nf" else ("ng" if b == "ng" else int(b))
                    if str(v) != s: log.append(f"{tws.title}!{tws.cell(tr,4+i).coordinate}: {s!r} → {v!r}")
                    if v == "nf": hasnf.add(i)
                ws.cell(best, 4 + i).value = v
        for i in hasnf:
            if i in nftext and i not in mitnf: ws.cell(rb + 1, 4 + i).value = nftext[i]; mitnf.add(i)
    # „Mensch im Ablauf“ simulieren: Zeugnisbemerkung für alle außer Testkind zusammenkopiert
    for i in range(len(studs)):
        r = 5 + i
        if SL[f"D{r}"].value == "Testkind": continue
        teile = ([f"1) {nftext[i]}"] if i in mitnf else []) + ([BM[f"G{r}"].value] if BM[f"G{r}"].value else [])
        BM[f"I{r}"] = "\n".join(teile) + " -/-" if teile else "-keine-"
    SL["A1"] = "Schülerliste – TESTDATEN 5a"

wb.save(out)
if log: open(out + ".log.txt", "w").write("\n".join(log) + "\n")
print("ok", out, len(log))
