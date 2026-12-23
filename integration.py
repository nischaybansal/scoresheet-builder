"""
Integration workbook generator.
Builds the macro-enabled companion to a scoresheet: a dashboard whose buttons collect every
completed scoresheet in a folder into one row per participant.

The macro itself never changes (macro/integration_macro.bas). Everything specific to a
project is written here as data on a very hidden Config sheet, from the layout that
generator.build_with_layout returns.
"""
import io
import re
import zipfile
from pathlib import Path

import openpyxl
import xlsxwriter

VBA_BIN = Path(__file__).parent / "macro" / "vbaProject.bin"
FONT = "Montserrat"
NAVY, SOFT, INK, PALE = "#1F3864", "#D9E1F2", "#16233B", "#F3F5F8"


def _blue(angle):
    return {"colors": ["#2F5C9E", "#14264A"], "type": "linear", "angle": angle}


# dashboard buttons in the order they are drawn, and the macro each one runs
BUTTONS = ["SelectFolder", "CheckFiles", "BuildIntegration", "ExportForClient"]

# (key, label) of the data points a consultant can ask for
DATA_POINTS = [("competency", "Competency ratings"), ("behaviour", "Behaviour ratings"),
               ("tools", "Tool-wise scores")]
FEEDBACK_POINTS = [("tchart", "T Chart"), ("comments", "Assessor comments")]


# the three groups on the client's summary page, top to bottom
GROUPS = ["Strong Potential", "Nurture for Today and Tomorrow", "Nurture for Today"]

# how the groups are cut: (key, label). SHL's benchmarks are the averages for the top group
# (at or above) and the bottom group (below).
CUT_MODES = [("sd", "Standard deviation"), ("shl", "SHL benchmarks (3.5 and 2.5)"),
             ("custom", "Custom cut-offs")]
SHL_CUTS = (3.5, 2.5)


def _cuts(mode, custom):
    """(high, low) for a fixed mode, or None for standard deviation."""
    if mode == "sd":
        return None
    high, low = SHL_CUTS if mode == "shl" else custom
    if not 1 <= low < high <= 5:
        raise ValueError("The Strong Potential cut-off must be higher than the Nurture for "
                         "Today one, and both must be between 1 and 5.")
    return high, low


def read_headings(source):
    """The heading row of a client file: the first row with two or more filled cells (a lone
    title above it is skipped), or the first filled row if there is only one column."""
    from generator import check_upload
    check_upload(source)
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


def _fields(layout, points, score_tools=None):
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
            if score_tools is not None and t not in score_tools:
                continue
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
                               email_heading=None, settings=None, client_text=False,
                               score_tools=None, cut_mode="sd", custom_cuts=None):
    """points: keys from DATA_POINTS / FEEDBACK_POINTS. client_headings: the client's own
    columns, in order; email_heading says which of them identifies the participant.
    score_tools: which tools the "tools" data point covers, each as one score per competency;
    None means all of them. client_text: whether T Chart or assessor comment columns stay in the client copy.
    cut_mode: a key from CUT_MODES; custom_cuts: (high, low) for "custom".
    settings: [(label, value)] shown on the dashboard. Returns the .xlsm as bytes."""
    points = set(points)
    fields = _fields(layout, points, score_tools)
    if not any(f[0] for f in fields):
        raise ValueError("Choose at least one data point for the integration sheet.")
    cuts = _cuts(cut_mode, custom_cuts)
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
                                   "strings_to_urls": False, "strings_to_numbers": False,
                                   "default_format_properties": {"font_name": FONT, "font_size": 9}})
    wb.add_vba_project(str(VBA_BIN))
    wb.set_vba_name("ThisWorkbook")

    def fmt(**kw):
        return wb.add_format({"font_name": FONT, "font_size": 9, "valign": "vcenter", **kw})
    edge = {"border": 1, "border_color": "#BFBFBF"}
    head = fmt(bold=True, font_color="#FFFFFF", bg_color=NAVY, align="center", text_wrap=True, **edge)
    sub = fmt(bold=True, bg_color=SOFT, align="center", text_wrap=True, **edge)
    plain = fmt()

    dash, people, summ, out, log, cfg = (wb.add_worksheet(n) for n in (
        "Dashboard", "Participant Details", "Summary", "Integration", "File Check", "Config"))
    for i, ws in enumerate((dash, people, summ, out, log, cfg), 1):
        ws.set_vba_name(f"Sheet{i}")
        ws.hide_gridlines(2)

    # ---- Dashboard (cell positions are constants in the macro) ----
    dash.hide_row_col_headers()
    dash.set_column("A:A", 4, plain)
    dash.set_column("B:F", 24, plain)
    dash.set_column("G:G", 1, plain)
    dash.set_column("H:XFD", None, None, {"hidden": True})
    band = fmt(bg_color=NAVY)
    for r, h in ((0, 16), (1, 34), (2, 24), (3, 16)):
        dash.set_row(r, h)
        for c in range(7):
            dash.write_blank(r, c, None, band)
    dash.write_string("B2", project or "Integration",
                      fmt(bold=True, font_size=20, font_color="#FFFFFF", bg_color=NAVY))
    dash.write_string("B3", "Participant integration" if project else "One row per participant",
                      fmt(font_size=11, font_color="#C3CFE2", bg_color=NAVY))
    dash.set_row(4, 34)
    dash.write("B5", "Scoresheets folder", fmt(bold=True, bottom=1, bottom_color="#C9D2E0"))
    dash.merge_range("C5:F5", "", fmt(font_color="#0E7C86", bottom=1, bottom_color="#C9D2E0"))
    dash.set_row(6, 10)
    dash.set_row(7, 38)
    for col, cap in ((1, "1  Select folder"), (2, "2  Check files"),
                     (3, "3  Build integration"), (4, "4  Export for client")):
        dash.insert_textbox(7, col, cap, {
            "width": 170, "height": 42, "x_offset": 1, "y_offset": 4, "object_position": 3,
            "font": {"name": FONT, "size": 9, "bold": True, "color": "#FFFFFF"},
            "align": {"vertical": "middle", "horizontal": "center"},
            "gradient": _blue(90), "line": {"none": True}})
    # The banner's gradient is a shape across A1:G4 with the same words on top. It is kept
    # a pixel short: H onwards is hidden, so an exact fit would run on to the sheet's last column.
    # Drawn after the buttons, because _wire_buttons works through the shapes in order.
    look = {"object_position": 1, "line": {"none": True}}
    clear = {**look, "fill": {"none": True}, "width": 800, "align": {"vertical": "middle"}}
    dash.insert_textbox(0, 0, "", {**look, "width": 909, "height": 119, "gradient": _blue(0)})
    dash.insert_textbox(1, 1, project or "Integration", {
        **clear, "height": 45,
        "font": {"name": FONT, "size": 20, "bold": True, "color": "#FFFFFF"}})
    dash.insert_textbox(2, 1, "Participant integration" if project else "One row per participant", {
        **clear, "height": 32, "font": {"name": FONT, "size": 11, "color": "#C3CFE2"}})
    dash.set_row(8, 16)
    dash.set_row(10, 22)
    dash.set_row(11, 48)
    for col, lab, tone in zip("BCDEF", ("Scoresheets found", "Ready", "Needs attention", "Not used",
                                        "No scoresheet yet"),
                              ("#1F4E8C", "#3C9A5F", "#D9A02B", "#C94F4F", "#7C93BC")):
        dash.write(f"{col}11", lab, fmt(font_color="#5B6880", indent=1, bg_color=PALE,
                                        top=5, top_color=tone))
        dash.write(f"{col}12", "" if (client or col != "F") else "n/a",
                   fmt(bold=True, font_size=24, font_color="#16233B", align="left", indent=1,
                       bg_color=PALE))
    dash.set_row(13, 46)
    dash.merge_range("B14:F14", "", fmt(text_wrap=True, font_size=10, font_color="#16233B"))
    dash.set_row(15, 24)
    dash.merge_range("B16:F16", "Configuration",
                     fmt(bold=True, font_size=12, bottom=2, bottom_color=NAVY))
    names = dict(DATA_POINTS + FEEDBACK_POINTS)
    chosen = [names[k] for k, _ in DATA_POINTS + FEEDBACK_POINTS if k in points]
    rows = [("Data points", ", ".join(chosen)),
            *([("Tool-wise scores", ", ".join(t for t in layout["tool_cols"]
                                              if score_tools is None or t in score_tools))]
              if "tools" in points else []),
            ("Client columns", ", ".join(client) if client else "None"),
            ("Matched by", email_heading if client else "Not needed")] + list(settings or [])
    rows.append(("Potential groups", "Standard deviation" if not cuts else
                 f"{'SHL benchmarks' if cut_mode == 'shl' else 'Custom cut-offs'}: "
                 f"{cuts[0]:.2f} and {cuts[1]:.2f}"))
    if points & {"tchart", "comments"}:
        rows.append(("Written feedback in client copy", "Yes" if client_text else "No"))
    rule = {"bottom": 1, "bottom_color": "#DDE3EC"}
    for i, (k, v) in enumerate(rows):
        value = fmt(text_wrap=True, **rule)
        dash.write_string(16 + i, 1, k, fmt(font_color="#5B6880", **rule))
        dash.merge_range(16 + i, 2, 16 + i, 5, "", value)
        dash.write_string(16 + i, 2, str(v), value)
        dash.set_row(16 + i, 14 * max(1, -(-len(str(v)) // 85)) + 9)
    dash.set_first_sheet()
    dash.protect()
    for ws, tone in ((dash, NAVY), (people, "#7C93BC"), (summ, "#2F5C9E"), (out, "#2F5C9E"), (log, "#7C93BC")):
        ws.set_tab_color(tone)

    # ---- Participant Details ----
    for c, h in enumerate(client):
        people.write_string(0, c, h, head)
    if client:
        people.set_column(0, len(client) - 1, 24, fmt(num_format="@"))
    else:
        people.hide()

    _summary_page(summ, fmt, project, layout, cut_mode, cuts)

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

    # ---- File Check ----
    for c, (h, w) in enumerate((("File", 44), ("Participant", 26), ("Email", 34),
                                ("Assessor", 24), ("Status", 20), ("What to fix", 80),
                                ("Overall score", 15), ("Summary group", 34))):
        log.write(0, c, h, head)
        log.set_column(c, c, w, plain)

    # ---- Config: read by the macro, row 3 onwards ----
    email_cell, name_cell = ("B2", "B3") if layout["email_first"] else ("B3", "B2")
    anchors = _anchors(layout, fields)
    keys = [("build_id", layout["build_id"]), ("name_cell", name_cell),
            ("email_cell", email_cell), ("assessor_cell", "B4"),
            ("email_heading", email_heading or "Email"),
            ("has_client", "yes" if client else "no"), ("n_id", str(n_id)),
            ("n_fields", str(len(fields))), ("n_anchors", str(len(anchors))),
            ("client_text", "yes" if client_text else "no"),
            ("cut_mode", cut_mode), ("cut_high", f"{cuts[0]:.2f}" if cuts else "-"),
            ("cut_low", f"{cuts[1]:.2f}" if cuts else "-"),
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
    return _wire_buttons(buf.getvalue())


def _summary_page(ws, fmt, project, layout, cut_mode, cuts):
    """The client's first page: counts, the three groups and competency averages. The labels
    are laid out here; the macro fills in the numbers (its SUM_ constants match these rows)."""
    comps = [c for c, _, _ in layout["groups"]]
    plain = fmt()
    ws.hide_row_col_headers()
    for col, w in (("A:A", 3), ("B:B", 36), ("C:C", 24), ("D:D", 14), ("E:E", 12),
                   ("F:F", 50), ("G:G", 3)):
        ws.set_column(col, w, plain)
    for r, h in ((0, 16), (1, 34), (2, 24), (3, 16), (4, 20), (5, 24), (6, 46), (7, 22)):
        ws.set_row(r, h)
    band = fmt(bg_color=NAVY)
    for r in range(4):
        for c in range(7):
            ws.write_blank(r, c, None, band)
    ws.write_string("B2", project or "Development centre",
                    fmt(bold=True, font_size=20, font_color="#FFFFFF", bg_color=NAVY))
    ws.write_string("B3", "Development centre summary" if project else "Summary",
                    fmt(font_size=11, font_color="#C3CFE2", bg_color=NAVY))

    lab = fmt(font_color="#5B6880", bg_color=PALE, indent=1, top=5, top_color=NAVY)
    big = fmt(bold=True, font_size=22, font_color=INK, bg_color=PALE, indent=1, align="left")
    ws.write_string("B6", "Participants", lab)
    ws.write_blank("B7", None, big)
    ws.write_string("C6", "Competencies", lab)
    ws.write_number("C7", len(comps), big)
    ws.merge_range("D6:E6", "Exercises and tools", lab)
    ws.merge_range("D7:E7", len(layout["tool_cols"]), big)
    ws.write_string("F6", "Average score and range", lab)
    ws.write_blank("F7", None, big)

    title = fmt(bold=True, font_size=12, font_color=INK)
    rule = {"bottom": 1, "bottom_color": "#DDE3EC"}
    left = fmt(font_color="#5B6880", bottom=2, bottom_color=NAVY)
    mid = fmt(font_color="#5B6880", bottom=2, bottom_color=NAVY, align="center")
    name, centre = fmt(bold=True, **rule), fmt(align="center", **rule)
    pct, dec1 = fmt(align="center", num_format="0%", **rule), fmt(align="center", num_format="0.0", **rule)
    bar = fmt(font_color="#FFFFFF", **rule)

    def bars(row, colour, top):
        ws.conditional_format(row, 5, row, 5, {
            "type": "data_bar", "bar_solid": True, "bar_only": True, "bar_color": colour,
            "bar_border_color": colour, "min_type": "num", "min_value": 0,
            "max_type": "num", "max_value": top, "data_bar_2010": True})

    ws.write_string("B9", "Overall distribution", title)
    ws.set_row(8, 24)
    for c, (h, f) in enumerate((("Group", left), ("Overall score", mid), ("Participants", mid),
                                ("Share", mid), ("", left)), 1):
        ws.write_string(9, c, h, f)
    ws.set_row(9, 20)
    for i, (g, colour) in enumerate(zip(GROUPS + ["Incomplete"],
                                        ("#1F3864", "#5B83BF", "#B9CBE6", "#D9D9D9"))):
        r = 10 + i
        ws.set_row(r, 26, None, {"hidden": i == 3})
        ws.write_string(r, 1, g, name)
        ws.write_string(r, 2, "Ratings missing" if i == 3 else "", centre)
        ws.write_blank(r, 3, None, centre)
        ws.write_blank(r, 4, None, pct)
        ws.write_blank(r, 5, None, bar)
        bars(r, colour, 1)
    if not cuts:
        note = ("Groups are relative to these participants: one standard deviation above or "
                "below their average score.")
    elif cut_mode == "shl":
        note = f"Groups use SHL benchmark scores of {cuts[0]:.2f} and {cuts[1]:.2f}."
    else:
        note = f"Groups use agreed cut-off scores of {cuts[0]:.2f} and {cuts[1]:.2f}."
    ws.write_string("B15", note, fmt(italic=True, font_color="#5B6880"))
    ws.set_row(14, 22)

    ws.write_string("B16", "Average by competency", title)
    ws.set_row(15, 34)
    for c, (h, f) in enumerate((("Competency", left), ("Average (out of 5)", mid), ("", left),
                                ("", left), ("", left)), 1):
        ws.write_string(16, c, h, f)
    ws.set_row(16, 20)
    for i, comp in enumerate(comps):
        r = 17 + i
        ws.set_row(r, 26)
        ws.write_string(r, 1, comp, fmt(bold=True, text_wrap=True, **rule))
        ws.write_blank(r, 2, None, dec1)
        ws.write_blank(r, 3, None, centre)
        ws.write_blank(r, 4, None, centre)
        ws.write_blank(r, 5, None, bar)
        bars(r, "#1F3864", 5)
    ws.set_landscape()
    ws.fit_to_pages(1, 1)


def _wire_buttons(data):
    """Assign the macros to the dashboard's shapes. XlsxWriter can only attach a macro to the
    plain grey form button, so the shape's own macro attribute is filled in here."""
    src, out = zipfile.ZipFile(io.BytesIO(data)), io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            body = src.read(item)
            if item.filename == "xl/drawings/drawing1.xml":
                if body.count(b'<xdr:sp macro=""') != len(BUTTONS) + 3:      # + the banner
                    raise RuntimeError("The dashboard buttons were not drawn as expected.")
                if any(int(c) > 7 for c in re.findall(rb"<xdr:col>(\d+)<", body)):
                    raise RuntimeError("A dashboard shape runs past the visible columns.")
                for name in BUTTONS:
                    body = body.replace(b'<xdr:sp macro=""',
                                        f'<xdr:sp macro="[0]!{name}"'.encode(), 1)
            dst.writestr(item, body)
    return out.getvalue()
