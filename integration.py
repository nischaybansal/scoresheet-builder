"""
Integration workbook generator.
Builds the macro-enabled companion to a scoresheet: a dashboard whose buttons collect every
completed scoresheet in a folder into one row per participant.

The macro itself never changes (macro/integration_macro.bas). Everything specific to a
project is written here as data on a very hidden Config sheet, from the layout that
generator.build_with_layout returns.
"""
import io
from pathlib import Path

import openpyxl
import xlsxwriter

VBA_BIN = Path(__file__).parent / "macro" / "vbaProject.bin"
FONT = "Montserrat"
NAVY, SOFT, GREY = "#1F3864", "#D9E1F2", "#F2F2F2"

# (key, label) of the data points a consultant can ask for
DATA_POINTS = [("competency", "Competency ratings"), ("behaviour", "Behaviour ratings"),
               ("tools", "Tool-wise scores")]
FEEDBACK_POINTS = [("tchart", "T Chart"), ("comments", "Assessor comments")]


def read_headings(source):
    """The heading row of a client file: the first row with two or more filled cells (a lone
    title above it is skipped), or the first filled row if there is only one column."""
    wb = openpyxl.load_workbook(source, read_only=True, data_only=True)
    first = None
    for row in wb.worksheets[0].iter_rows(max_row=20, max_col=200, values_only=True):
        cells = [" ".join(str(v).split()) for v in row if v is not None and str(v).strip()]
        if len(cells) >= 2:
            first = cells
            break
        if cells and first is None:
            first = cells
    if not first:
        raise ValueError("No headings were found in that file. Put them in one row on the "
                         "first sheet.")
    seen, twice = set(), []
    for h in first:
        if h.lower() in seen and h not in twice:
            twice.append(h)
        seen.add(h.lower())
    if twice:
        raise ValueError("These headings appear more than once: " + ", ".join(twice)
                         + ". Each heading needs its own name.")
    return first


def _fields(layout, points):
    """Every value the macro reads:
    (included, sheet, address, mode, kind, required, block, label, group heading, heading)"""
    di, out = "Detailed Integration", []
    groups, cr, bc = layout["groups"], layout["comp_rating_col"], layout["beh_col"]
    # competency ratings are always checked, even when they are not a chosen column
    for comp, gs, _ in groups:
        out.append(("competency" in points, di, f"{cr}{gs}", "cell", "rating", True,
                    "Competency rating", comp, "Competency Ratings", comp))
    if "behaviour" in points:
        behs = [b for _, b in layout["framework"]]
        for comp, gs, ge in groups:
            for r in range(gs, ge + 1):
                b = behs[r - layout["start"]]
                out.append((True, di, f"{bc}{r}", "cell", "rating", True, "Behaviour rating",
                            (b[:40] + "...") if len(b) > 43 else b, comp, b))
    if "tools" in points:
        from generator import TOOLS
        for k, t in enumerate(layout["tool_cols"]):
            col = layout["cols"][layout["tool_off"] + k]
            for comp, gs, ge in groups:
                if comp not in layout["tool_comps"][t]:
                    continue
                online = TOOLS[t]["family"] == "online"
                out.append((True, di, f"{col}{gs}" if online else f"{col}{gs}:{col}{ge}",
                            "cell" if online else "avg", "rating", True, t, comp, t, comp))
    if "tchart" in points and layout["tchart"]:
        for area, r, need in (("Strength Area 1", 17, True), ("Strength Area 2", 20, False),
                              ("Development Area 1", 24, True), ("Development Area 2", 27, False)):
            for i, h in enumerate((area, "Observation 1", "Observation 2")):
                out.append((True, "T Chart", f"C{r + i}", "cell", "text", need and i < 2,
                            "T Chart", area if i == 0 else f"{area} {h.lower()}", area,
                            "Competency" if i == 0 else h))
    if "comments" in points:
        for comp, cell in layout["comment_cells"].items():
            out.append((True, "Assessor Comments", cell, "cell", "text", True,
                        "Assessor comment", comp, "Assessor Comments", comp))
    return out


def _anchors(layout, fields):
    """Labels that must still be in place before a scoresheet is trusted."""
    di, start = "Detailed Integration", layout["start"]
    out = []
    for i, (_, beh) in enumerate(layout["framework"]):
        out.append((di, f"{layout['beh_name_col']}{start + i}", beh))
    for comp, gs, _ in layout["groups"]:
        out.append((di, f"{layout['comp_col']}{gs}", comp))
    out += [(di, "A2", "Participant Email" if layout["email_first"] else "Participant Name"),
            (di, f"{layout['beh_col']}{start - 1}", "Behaviour Rating"),
            (di, f"{layout['comp_rating_col']}{start - 1}", "Competency Rating")]
    for k, t in enumerate(layout["tool_cols"]):
        out.append((di, f"{layout['cols'][layout['tool_off'] + k]}{start - 1}", t))
    sheets = {f[1] for f in fields}
    if "T Chart" in sheets:
        out += [("T Chart", "B17", "Strength Area 1"), ("T Chart", "B20", "Strength Area 2"),
                ("T Chart", "B24", "Development Area 1"), ("T Chart", "B27", "Development Area 2")]
    if "Assessor Comments" in sheets:
        for comp, cell in layout["comment_cells"].items():
            col, row = openpyxl.utils.cell.coordinate_from_string(cell)
            comp_col = openpyxl.utils.get_column_letter(
                openpyxl.utils.column_index_from_string(col) - 2)
            out.append(("Assessor Comments", f"{comp_col}{row}", comp))
    return out


def build_integration_workbook(layout, points, project="", client_headings=None,
                               email_heading=None, settings=None):
    """points: keys from DATA_POINTS / FEEDBACK_POINTS. client_headings: the client's own
    columns, in order; email_heading says which of them identifies the participant.
    settings: [(label, value)] shown on the dashboard. Returns the .xlsm as bytes."""
    points = set(points)
    fields = _fields(layout, points)
    if not any(f[0] for f in fields):
        raise ValueError("Choose at least one data point for the integration sheet.")
    client = list(client_headings or [])
    if client and email_heading not in client:
        raise ValueError("Choose which client heading holds the participant's email.")

    # identity columns: the client's own, or name and email from the scoresheet
    if client:
        ids = [("client", h) for h in client]
        if not any("name" in h.lower() for h in client):
            ids.insert(client.index(email_heading), ("name", "Participant Name"))
    else:
        ids = [("name", "Participant Name"), ("email", "Email")]
    project = (project or "").strip()

    buf = io.BytesIO()
    wb = xlsxwriter.Workbook(buf, {"in_memory": True, "strings_to_formulas": False,
                                   "strings_to_urls": False, "strings_to_numbers": False})
    wb.add_vba_project(str(VBA_BIN))
    wb.set_vba_name("ThisWorkbook")

    def fmt(**kw):
        return wb.add_format({"font_name": FONT, "font_size": 9, "valign": "vcenter", **kw})
    edge = {"border": 1, "border_color": "#BFBFBF"}
    head = fmt(bold=True, font_color="#FFFFFF", bg_color=NAVY, align="center", text_wrap=True, **edge)
    sub = fmt(bold=True, bg_color=SOFT, align="center", text_wrap=True, **edge)
    text = fmt(text_wrap=True, **edge)
    bold = fmt(bold=True, **edge)
    plain = fmt()

    dash, people, out, log, cfg = (wb.add_worksheet(n) for n in (
        "Dashboard", "Participant Details", "Integration", "File Check", "Config"))
    for i, ws in enumerate((dash, people, out, log, cfg), 1):
        ws.set_vba_name(f"Sheet{i}")
        ws.hide_gridlines(2)

    # ---- Dashboard (cell positions are constants in the macro) ----
    dash.set_column("A:A", 3, plain)
    dash.set_column("B:G", 23, plain)
    dash.set_row(1, 34)
    dash.merge_range("B2:F2", (project + "  |  " if project else "") + "Integration",
                     fmt(bold=True, font_size=16, font_color="#FFFFFF", bg_color=NAVY, indent=1))
    dash.set_row(4, 24)
    dash.write("B5", "Scoresheets folder", bold)
    dash.merge_range("C5:F5", "", fmt(bg_color="#DDEBF7", **edge))
    dash.set_row(7, 32)
    for col, cap, macro in ((1, "1  Select folder", "SelectFolder"),
                            (2, "2  Check files", "CheckFiles"),
                            (3, "3  Build integration sheet", "BuildIntegration"),
                            (4, "4  Export for client", "ExportForClient")):
        dash.insert_button(7, col, {"macro": macro, "caption": cap, "width": 158, "height": 38,
                                    "x_offset": 2, "y_offset": 2})
    big = fmt(bold=True, font_size=16, align="center", **edge)
    dash.set_row(11, 32)
    for col, lab in zip("BCDEF", ("Scoresheets found", "Ready", "Needs attention", "Not used",
                                  "No scoresheet yet")):
        dash.write(f"{col}11", lab, head)
        dash.write(f"{col}12", "" if (client or col != "F") else "n/a", big)
    dash.set_row(13, 44)
    dash.merge_range("B14:F14", "", fmt(text_wrap=True, bg_color=GREY, **edge))
    dash.merge_range("B16:F16", "Configuration", head)
    names = dict(DATA_POINTS + FEEDBACK_POINTS)
    chosen = [names[k] for k, _ in DATA_POINTS + FEEDBACK_POINTS if k in points]
    rows = [("Data points", ", ".join(chosen)),
            ("Client columns", ", ".join(client) if client else "None"),
            ("Matched by", email_heading if client else "Not needed")] + list(settings or [])
    for i, (k, v) in enumerate(rows):
        dash.write_string(16 + i, 1, k, bold)
        dash.merge_range(16 + i, 2, 16 + i, 5, "", text)
        dash.write_string(16 + i, 2, str(v), text)
        dash.set_row(16 + i, 15 * max(1, -(-len(str(v)) // 85)) + 3)
    dash.protect()

    # ---- Participant Details ----
    for c, h in enumerate(client):
        people.write_string(0, c, h, head)
    if client:
        people.set_column(0, len(client) - 1, 24, fmt(num_format="@"))
        people.freeze_panes(1, 0)
    else:
        people.hide()

    # ---- Integration: two heading rows, data from row 3 ----
    n_id = len(ids)
    cols, spans, at = [], [], n_id
    for f in fields:
        if f[0]:
            at += 1
            cols.append(at)
            if spans and spans[-1][0] == f[8]:
                spans[-1][2] = at
            else:
                spans.append([f[8], at, at])
        else:
            cols.append(0)

    def group(first, last, label):
        if last > first:
            out.merge_range(0, first - 1, 0, last - 1, "", head)
        out.write_string(0, first - 1, label, head)
    group(1, n_id, "Participant Details")
    for c, (_, h) in enumerate(ids):
        out.write_string(1, c, h, sub)
        out.set_column(c, c, 24, plain)
    for label, a, b in spans:
        group(a, b, label)
    for f, c in zip(fields, cols):
        if c:
            out.write_string(1, c - 1, f[9], sub)
            out.set_column(c - 1, c - 1, 18 if f[4] == "rating" else 48, plain)
    out.set_row(0, 30)
    out.set_row(1, 100 if "behaviour" in points else 48)
    out.freeze_panes(2, min(n_id, 2))

    # ---- File Check ----
    for c, (h, w) in enumerate((("File", 44), ("Participant", 26), ("Email", 34),
                                ("Assessor", 24), ("Status", 20), ("What to fix", 80))):
        log.write(0, c, h, head)
        log.set_column(c, c, w, plain)
    log.freeze_panes(1, 0)

    # ---- Config: read by the macro, row 3 onwards ----
    email_cell, name_cell = ("B2", "B3") if layout["email_first"] else ("B3", "B2")
    anchors = _anchors(layout, fields)
    keys = [("build_id", layout["build_id"]), ("name_cell", name_cell),
            ("email_cell", email_cell), ("assessor_cell", "B4"),
            ("email_heading", email_heading or "Email"),
            ("has_client", "yes" if client else "no"), ("n_id", str(n_id)),
            ("n_fields", str(len(fields))), ("n_anchors", str(len(anchors))),
            ("export_name", (project + " Integration").strip())]
    for i, (k, v) in enumerate(keys):
        cfg.write_string(2 + i, 0, k)
        cfg.write_string(2 + i, 1, v)
    for i, (k, h) in enumerate(ids):
        cfg.write_string(2 + i, 3, k)
        cfg.write_string(2 + i, 4, h)
    for i, (f, c) in enumerate(zip(fields, cols)):
        cfg.write_number(2 + i, 6, c)
        for j, v in enumerate((f[1], f[2], f[3], f[4], "yes" if f[5] else "no", f[6], f[7])):
            cfg.write_string(2 + i, 7 + j, v)
    for i, a in enumerate(anchors):
        for j, v in enumerate(a):
            cfg.write_string(2 + i, 15 + j, v)
    cfg.very_hidden()
    dash.activate()
    wb.close()
    return buf.getvalue()
