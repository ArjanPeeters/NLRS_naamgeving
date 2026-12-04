"""Excel -> data.js. Draai opnieuw na een nieuwe versie van de Excel:
    python build_data.py [pad\\naar\\Naamgenerator.xlsx]
Vereist: pip install openpyxl
"""
import glob, json, sys, warnings
import openpyxl

warnings.filterwarnings("ignore")
src = sys.argv[1] if len(sys.argv) > 1 else sorted(glob.glob("Naamgenerator_NLRS*.xlsx"))[-1]
wb = openpyxl.load_workbook(src, data_only=True)  # data_only: gecachte formule-uitkomsten


def s(v):
    """Celwaarde als nette tekst: de Excel zit vol spaties/nbsp achter codes."""
    return "" if v is None else str(v).replace("\xa0", " ").strip()


def table(sheet, rng, name_col=0, code_col=1):
    """[[naam, code], ...] uit een bereik; zelfde bereiken als de VLOOKUPs/keuzelijsten."""
    rows = [[s(c.value) for c in r] for r in wb[sheet][rng]]
    return [[r[name_col], r[code_col]] for r in rows if r[name_col]]


P2, P3, P4 = "<pos2>", "<pos3>", "<pos4>"
tables = {
    "land": table("<pos1>", "B5:C8", 1, 0),
    "sfb1": table(P2, "B6:C67"),
    "sfb3": table(P2, "E6:F157"),
    "kennis": table(P2, "H5:I17"),
    "asset": table(P2, "K5:L7"),
    "paramtype": table(P2, "N5:O10"),
    "cattype": table(P3, "B5:C8"),
    "cat": table(P3, "B11:C276"),
    "catmc": table(P3, "B11:C278"),  # incl. Multi Category (tags, view filters)
    "units": table(P3, "F5:G13"),
    "viewtype": table(P3, "I5:J17"),
    "host": table(P4, "J5:K15"),
    "sym": table(P4, "F5:G13"),
    "lab": table(P4, "F17:G20"),
    "profile": table(P4, "R5:S19"),
    "filter": table(P4, "X5:Y9"),
    "schaal": table("<pos5>", "F5:G15"),
    "lev6": table("<pos6>", "B5:E37", 0, 3),
    "lev7": table("<pos7>", "B5:E37", 0, 3),
    # keuzelijsten die in de Excel als IF() in de formule zitten
    "labsym": [["Annotation Label", "LAB"], ["Symbol", "SYM"]],
    "pat": [["Drafting Pattern", "DP"], ["Model Pattern", "MP"]],
    "transp": [["transparant", "t"], ["opaque", "o"]],
}

# naslagtabellen bij vrije tekstvelden (niet in formules gebruikt)
refs = {
    "attributen": table("<pos5>", "B5:C22", 1, 0),
    "dims": table(P4, "M5:P11", 0, 3),
    "dimtypes": table(P4, "U5:V7"),
    "spelregels": [s(c.value) for (c,) in wb["<pos5>"]["B28:B37"] if c.value],
}

subcats = {}
for r in wb["SubCategory"].iter_rows(min_row=3, values_only=True):
    if r[3] and r[4]:
        subcats.setdefault(s(r[3]), []).append(s(r[4]))

# Generatorblokken: rij met de voorbeeldwaarden; titel/kopjes/uitleg staan er 3/2/1 rij boven,
# de formule (RESULTAAT) er 1 onder.
ws = wb["VOL_Naamgeving Objecten (3.1.1)"]
GEN_ROWS = [5, 11, 17, 23, 29, 35, 41, 47, 53, 59, 65, 71, 77, 83, 89, 107, 113, 119, 125, 131, 161]
COLS = "BCDEFGH"
blocks = {}
for r in GEN_ROWS:
    assert s(ws[f"B{r + 1}"].value) == "RESULTAAT:", f"rij {r}: indeling Excel gewijzigd"
    blocks[r] = {
        "title": s(ws[f"B{r - 3}"].value),
        "label": {c: s(ws[f"{c}{r - 2}"].value) for c in COLS},
        "help": {c: s(ws[f"{c}{r - 1}"].value) for c in COLS},
        "example": {c: s(ws[f"{c}{r}"].value) for c in COLS},
        "expected": s(ws[f"C{r + 1}"].value),
    }

# Tekstblokken zonder formule (Phases, Worksets, Subcategories, ...)
info = []
for t in [92, 98, 101, 134, 137, 147, 155]:
    rows, r = [], t + 1
    while ws[f"B{r}"].value:
        link = ws[f"C{r}"].hyperlink
        rows.append([s(ws[f"B{r}"].value), s(ws[f"C{r}"].value), link.target if link else ""])
        r += 1
    info.append({"title": s(ws[f"B{t}"].value), "rows": rows})

u = wb["Uitleg"]
data = {
    "versie": s(u["B17"].value), "datum": s(u["B18"].value),
    "tables": tables, "refs": refs, "subcats": subcats, "blocks": blocks, "info": info,
}
with open("data.js", "w", encoding="utf-8") as f:
    f.write("// Gegenereerd door build_data.py uit %s - niet handmatig aanpassen\n" % src)
    f.write("var DATA = " + json.dumps(data, ensure_ascii=False, separators=(",", ":")) + ";\n")
    f.write("if (typeof module !== 'undefined') module.exports = DATA;\n")
print("data.js geschreven:", {k: len(v) for k, v in tables.items()})
