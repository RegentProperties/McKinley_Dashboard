"""Excel files in the property's OneDrive Mapping folder.

<Property> GL Crosswalk.xlsx   - INPUT you edit: seller GL -> Regent GL. The refresh reads it.
<Property> Mapping Review.xlsx - OUTPUT rebuilt on every refresh: tags, dollars and tie-outs by GL.
"""
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

NAVY, NAVY_SOFT, AMBER_SOFT, GREEN_SOFT, LINE = "333D2C", "EBEEE6", "FBF1E6", "E9F2ED", "DCE2EC"
HEAD = Font(bold=True, color="FFFFFF")
HEAD_FILL = PatternFill("solid", fgColor=NAVY)
BOLD = Font(bold=True)
MUTED = Font(color="4C5A72", italic=True)
THIN = Border(bottom=Side(style="thin", color=LINE))
MONEY = '#,##0;(#,##0);"-"'
MATCH_TYPES = ["Exact", "Closest", "Combined", "Seller only"]
CROSSWALK_COLS = ["Seller GL", "Seller Account", "Seller Tag", "Regent GL", "Regent Account", "Match", "Notes"]


def _header(ws, row, labels, widths=None):
    for i, lab in enumerate(labels, 1):
        c = ws.cell(row, i, lab)
        c.font, c.fill = HEAD, HEAD_FILL
        c.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 30
    for i, w in enumerate(widths or [], 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def _title(ws, title, subtitle):
    ws["A1"] = title
    ws["A1"].font = Font(bold=True, size=14, color=NAVY)
    ws["A2"] = subtitle
    ws["A2"].font = MUTED


# ----------------------------------------------------------------------------- crosswalk (input)
def create_crosswalk(path, rows, regent_accounts, property_name):
    """One-time creation. rows: dicts with seller_gl, seller_account, uw_category, regent_gl, regent_account, match.
    regent_accounts: [(gl, name, tag)] for the dropdown / reference tab."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Crosswalk"
    _title(ws, f"{property_name} - Seller GL to Regent GL Crosswalk",
           "Edit Regent GL / Match / Notes. The dashboard refresh reads this tab; Regent Account fills in from the "
           "Regent GLs tab. Leave Regent GL blank for a seller-only account. Tags themselves live in the seller "
           "workbook (Mapping tab) and the T12 (Tags column).")
    _header(ws, 4, CROSSWALK_COLS, [10, 34, 22, 12, 34, 12, 70])
    for i, r in enumerate(rows, 5):
        match, _, note = r["match"].partition(" - ")
        if not r["regent_gl"]:
            match, note = "Seller only", r["match"].replace("Seller only - ", "")
        ws.cell(i, 1, r["seller_gl"])
        ws.cell(i, 2, r["seller_account"])
        ws.cell(i, 3, r["uw_category"])
        ws.cell(i, 4, r["regent_gl"] or None)
        ws.cell(i, 5, f'=IFERROR(VLOOKUP(D{i},\'Regent GLs\'!$A:$B,2,FALSE),"")')
        ws.cell(i, 6, match.strip())
        ws.cell(i, 7, note.strip() or None)
        for c in range(1, 8):
            ws.cell(i, c).border = THIN
        if match.strip() == "Seller only":
            for c in range(1, 8):
                ws.cell(i, c).fill = PatternFill("solid", fgColor=AMBER_SOFT)
    last = 4 + len(rows)
    ws.freeze_panes = "B5"
    ws.auto_filter.ref = f"A4:G{last}"

    ref = wb.create_sheet("Regent GLs")
    _title(ref, "Regent (Entrata) GL accounts", "Reference list for the Regent GL dropdown - add accounts here if new ones appear.")
    _header(ref, 4, ["Regent GL", "Regent Account", "Regent Tag"], [12, 38, 24])
    # keep the lookup range simple: rows start at 5; the header row is excluded by VLOOKUP's exact match
    for i, (gl, name, tag) in enumerate(regent_accounts, 5):
        ref.cell(i, 1, gl)
        ref.cell(i, 2, name)
        ref.cell(i, 3, tag)
    ref.freeze_panes = "A5"

    dv_gl = DataValidation(type="list", formula1=f"='Regent GLs'!$A$5:$A${4 + len(regent_accounts) + 50}", allow_blank=True)
    dv_gl.error, dv_gl.errorTitle, dv_gl.showErrorMessage = "Pick a GL from the Regent GLs tab (or leave blank).", "Regent GL", True
    dv_match = DataValidation(type="list", formula1='"' + ",".join(MATCH_TYPES) + '"', allow_blank=True)
    ws.add_data_validation(dv_gl)
    ws.add_data_validation(dv_match)
    dv_gl.add(f"D5:D{last + 200}")
    dv_match.add(f"F5:F{last + 200}")
    wb.save(path)


def read_crosswalk(path, tab="Crosswalk"):
    """{source GL: (regent GL, regent account)} from a crosswalk tab ('Crosswalk' = seller, or a competitor's tab).
    Account names come from the Regent GLs tab. Raises KeyError if the tab doesn't exist."""
    wb = load_workbook(path, data_only=False, read_only=True)
    names = {}
    if "Regent GLs" in wb.sheetnames:
        for r in wb["Regent GLs"].iter_rows(min_row=5, values_only=True):
            if r[0]:
                names[str(r[0]).strip()] = str(r[1] or "").strip()
    ws = wb[tab]
    rows = list(ws.iter_rows(values_only=True))
    hdr_i = next(i for i, r in enumerate(rows) if r and str(r[0] or "").strip().endswith(" GL"))
    out = {}
    for r in rows[hdr_i + 1:]:
        if r[0] is None:
            continue
        s = r[0]
        s = str(int(s)) if isinstance(s, (int, float)) else str(s).strip()
        g = str(r[3]).strip() if r[3] else ""
        out[s] = (g, names.get(g, ""))
    return out


# ----------------------------------------------------------------------------- review (output)
def write_review(path, data):
    """Rebuilt every refresh from the dashboard data: GL detail by Regent GL, seller GL list, category tie-out."""
    pf = data["proforma"]
    cols = pf["columns"]
    labels = [c["label"] for c in cols]
    line_rows = [r for r in pf["rows"] if r["kind"] not in ("sub", "total")]
    meta = data["meta"]

    wb = Workbook()
    ws = wb.active
    ws.title = "By Regent GL"
    _title(ws, f"{meta['name']} - Mapping Review (generated {data['generatedAt']})",
           f"Do not edit - rebuilt on every refresh. Regent = {data['sources']['t12']} ({meta['t12Range']}); "
           f"seller = {data['sources']['seller']}; competitors = {', '.join(data['sources']['competitors']) or 'none'}. "
           f"Seller and competitor dollars sit on the Regent GL they map to in the GL Crosswalk.")
    head = ["Category", "Regent GL", "Account", "Row type", "Mapped from"] + labels
    _header(ws, 4, head, [22, 11, 32, 12, 46] + [13] * len(labels))
    r = 5
    for row in line_rows:
        cat = row["key"]
        det = pf["glDetail"].get(cat, [])
        if not det:
            continue
        c = ws.cell(r, 1, row["label"])
        c.font = BOLD
        for j, col in enumerate(cols):
            cell = ws.cell(r, 6 + j, round(col["values"].get(cat, 0)))
            cell.font, cell.number_format = BOLD, MONEY
        for k in range(1, 6 + len(cols)):
            ws.cell(r, k).fill = PatternFill("solid", fgColor=NAVY_SOFT)
        r += 1
        for d in det:
            ws.cell(r, 1, row["label"]).font = MUTED
            ws.cell(r, 2, d["gl"])
            ws.cell(r, 3, d["name"])
            ws.cell(r, 4, "Regent" if d["kind"] == "regent" else f"{d.get('src', '')} only")
            ws.cell(r, 5, " | ".join(f"{src}: " + "; ".join(gls) for src, gls in (d.get("from") or {}).items()))
            for j, lab in enumerate(labels):
                if lab in d["values"]:
                    ws.cell(r, 6 + j, d["values"][lab]).number_format = MONEY
            if d["kind"] == "only":
                for k in range(1, 6 + len(cols)):
                    ws.cell(r, k).fill = PatternFill("solid", fgColor=AMBER_SOFT)
            r += 1
    ws.freeze_panes = "D5"
    ws.auto_filter.ref = f"A4:{get_column_letter(5 + len(cols))}{r - 1}"

    # category tie-out: GL rows vs category totals
    t = wb.create_sheet("Category Tie-Out")
    _title(t, "Category totals and GL tie-out", "Each category's GL rows should add up to the category total in every column (difference 0).")
    _header(t, 4, ["Category"] + [f"{lab}" for lab in labels] + ["Max difference"], [26] + [14] * len(labels) + [14])
    rr = 5
    for row in pf["rows"]:
        cat = row["key"]
        t.cell(rr, 1, row["label"]).font = BOLD if row["kind"] in ("sub", "total") else Font()
        worst = 0
        for j, col in enumerate(cols):
            v = col["values"].get(cat, 0)
            t.cell(rr, 2 + j, round(v)).number_format = MONEY
            if row["kind"] not in ("sub", "total"):
                gl_sum = sum(d["values"].get(col["label"], 0) for d in pf["glDetail"].get(cat, []))
                worst = max(worst, abs(gl_sum - v))
        if row["kind"] not in ("sub", "total"):
            c = t.cell(rr, 2 + len(cols), round(worst))
            c.number_format = MONEY
            c.fill = PatternFill("solid", fgColor=GREEN_SOFT if worst <= 2 else AMBER_SOFT)
        if row["kind"] in ("sub", "total"):
            for k in range(1, 3 + len(cols)):
                t.cell(rr, k).fill = PatternFill("solid", fgColor=NAVY_SOFT)
                t.cell(rr, k).font = BOLD
        rr += 1
    t.freeze_panes = "B5"

    n = wb.create_sheet("Data Notes")
    _title(n, "Data notes from the last refresh", "Same list as the bottom of the dashboard.")
    _header(n, 4, ["#", "Note"], [5, 140])
    for i, w in enumerate(data.get("warnings") or ["None"], 1):
        n.cell(4 + i, 1, i)
        n.cell(4 + i, 2, w).alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(path)
