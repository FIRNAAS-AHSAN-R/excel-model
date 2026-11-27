"""Unit tests: sheet tools engine + router (all offline & deterministic).

Covers the 10 Excel features + colouring, the viewer grid, direct edits
with their safety guards, and the preview->approve->verify machinery.
"""
import sys, os, tempfile
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import Workbook, load_workbook

from app import db as appdb
appdb.init_db()

from app.core_schemas import OperationType
from app.sheet_tools import (apply_format_direct, cell_detail, edit_cell,
                             execute_tool_preview, export_chart_png,
                             list_custom_lists, make_tool_preview,
                             propose_calculate, propose_chart, propose_comment,
                             propose_copy_range, propose_fill_custom_list,
                             propose_fill_series, propose_format,
                             propose_sort, propose_whatif, read_grid,
                             save_custom_list_from_range, series_next,
                             set_comment_direct)


def _book():
    p = tempfile.mktemp(suffix=".xlsx")
    wb = Workbook(); ws = wb.active; ws.title = "Invoices"
    ws.append(["Invoice_ID", "Customer_ID", "Date", "Amount", "Status"])
    ws.append(["INV-001", "C001", "2024-01-01", 11500, "Paid"])
    ws.append(["INV-002", "C002", "2024-01-02", 9200, "Pending"])
    ws.append(["INV-003", "C003", "2024-01-03", 12450, "Paid"])
    ws["G2"] = 2; ws["G3"] = 4
    wb.save(p)
    return p


def _run(path, ops):
    b = make_tool_preview(path, ops, "test")
    return execute_tool_preview(path, b, b.approval_token), b


# ---------------- series prediction (feature 1 core) ----------------
def test_series_next_arithmetic():
    assert series_next([2, 4], 2) == [6, 8]
    assert series_next([10, 20, 30], 3) == [40, 50, 60]


def test_series_next_quadratic():
    assert series_next([1, 4, 9], 2) == [16, 25]


def test_series_next_days():
    assert series_next(["Monday", "Tuesday"], 3) == ["Wednesday", "Thursday", "Friday"]


def test_series_next_cycle():
    # extending the pair continues the alternation from the last seed
    assert series_next(["Paid", "Pending"], 4) == ["Pending", "Paid", "Pending", "Paid"]
    assert series_next(["Paid", "Pending", "Paid"], 2) == ["Pending", "Paid"]


def test_series_next_text_dragcopy():
    # Excel repeats two differing text cells when the handle is dragged
    assert series_next(["alpha@x.com", "beta@x.com"], 2) == ["beta@x.com", "alpha@x.com"]


def test_series_next_refuses_no_pattern_single():
    assert series_next([5], 2) == []          # 1 seed, no info -> nothing invented


# ---------------- fill series op ----------------
def test_fill_series_execute():
    p = _book()
    op = propose_fill_series(p, "Invoices", "G2:G3", "G4:G5")
    assert [v.value for v in op.values] == [6, 8]
    res, _ = _run(p, [op])
    assert res["success"]
    wb = load_workbook(p)
    assert wb["Invoices"]["G4"].value == 6 and wb["Invoices"]["G5"].value == 8
    os.unlink(p)


def test_fill_series_no_invention():
    # single numeric seed carries no pattern -> the engine invents nothing
    p = _book()
    ws = load_workbook(p)["Invoices"]
    from app.sheet_tools import series_next as _sn
    assert _sn([5], 2) == []
    # INV-001 -> INV-002 text: Excel's fill handle repeats the pair
    got = _sn(["INV-001", "INV-002"], 2)
    assert got == ["INV-002", "INV-001"]
    os.unlink(p)


# ---------------- custom lists (feature 2) ----------------
def test_custom_list_save_and_fill():
    p = _book()
    save_custom_list_from_range(p, "Invoices", "E2:E4", "StatusCycle")
    assert [l["name"] for l in list_custom_lists()] == ["StatusCycle"]
    op, _ = propose_fill_custom_list(p, "Invoices", "StatusCycle", "H1:H4")
    res, _ = _run(p, [op])
    assert res["success"]
    wb = load_workbook(p)
    got = [wb["Invoices"][f"H{i}"].value for i in (1, 2, 3, 4)]
    assert got == ["Paid", "Pending", "Paid", "Paid"]
    os.unlink(p)


# ---------------- sort (feature 3) ----------------
def test_sort_desc():
    p = _book()
    op = propose_sort(p, "Invoices", "Amount", desc=True)
    assert op.params["new_order"] == [4, 2, 3]
    res, _ = _run(p, [op])
    assert res["success"]
    w = load_workbook(p)["Invoices"]
    ids = [w.cell(row=i, column=1).value for i in (2, 3, 4)]
    assert ids == ["INV-003", "INV-001", "INV-002"]
    amts = [w.cell(row=i, column=4).value for i in (2, 3, 4)]
    assert amts == [12450, 11500, 9200]
    os.unlink(p)


def test_sort_whole_row_integrity():
    p = _book()
    op = propose_sort(p, "Invoices", "Amount", desc=True)
    _run(p, [op])
    w = load_workbook(p)["Invoices"]
    # each row still holds its own Amount/Status pair (rows moved together)
    pairs = [(w.cell(row=i, column=1).value, w.cell(row=i, column=4).value)
             for i in (2, 3, 4)]
    assert ("INV-003", 12450) in pairs and ("INV-002", 9200) in pairs
    os.unlink(p)


# ---------------- calculate (feature 8) ----------------
def test_calculate_formula():
    p = _book()
    op = propose_calculate(p, "Invoices", "SUM", "D2:D4", "D6")
    res, _ = _run(p, [op])
    assert res["success"]
    wb = load_workbook(p)
    assert wb["Invoices"]["D6"].value == "=SUM(D2:D4)"
    os.unlink(p)


def test_calculate_rejects_unknown_function():
    p = _book()
    try:
        propose_calculate(p, "Invoices", "VLOOKUP", "D2:D4", "D6")
    except ValueError:
        os.unlink(p); return
    raise AssertionError("VLOOKUP must be rejected")


# ---------------- comments (feature 10) ----------------
def test_comment_via_preview():
    p = _book()
    op = propose_comment("Invoices", "D6", "check this")
    res, _ = _run(p, [op])
    assert res["success"]
    wb = load_workbook(p)
    assert "check this" in wb["Invoices"]["D6"].comment.text
    os.unlink(p)


def test_comment_direct():
    p = _book()
    set_comment_direct(p, "Invoices", "A1", "header cell")
    wb = load_workbook(p)
    assert "header cell" in wb["Invoices"]["A1"].comment.text
    os.unlink(p)


# ---------------- colouring / format ----------------
def test_format_cells():
    p = _book()
    op = propose_format("Invoices", ["D2", "D3"], fill="FFD966", bold=True)
    res, _ = _run(p, [op])
    assert res["success"]
    wb = load_workbook(p)
    assert wb["Invoices"]["D2"].fill.start_color.rgb.endswith("FFD966")
    assert wb["Invoices"]["D2"].font.b
    os.unlink(p)


def test_format_rejects_bad_color():
    p = _book()
    try:
        propose_format("Invoices", ["D2"], fill="not-a-color")
    except ValueError:
        os.unlink(p); return
    raise AssertionError("bad color must be rejected")


def test_format_direct_toolbar():
    p = _book()
    apply_format_direct(p, "Invoices", ["D2"], fill="00B050")
    wb = load_workbook(p)
    assert wb["Invoices"]["D2"].fill.start_color.rgb.endswith("00B050")
    os.unlink(p)


# ---------------- copy range (feature 4) ----------------
def test_copy_range():
    p = _book()
    wb = load_workbook(p); wb.create_sheet("Export"); wb.save(p); wb.close()
    op = propose_copy_range(p, "Invoices", "A1:D2", "Export", "A1")
    res, _ = _run(p, [op])
    assert res["success"]
    wb = load_workbook(p)
    assert wb["Export"]["A1"].value == "Invoice_ID"
    assert wb["Export"]["D2"].value == 11500
    os.unlink(p)


# ---------------- chart (features 5 & 6) ----------------
def test_chart_and_png():
    p = _book()
    op = propose_chart(p, "Invoices", "A2:A4", "D2:D4", kind="bar",
                       title="Amounts", anchor="F2")
    res, _ = _run(p, [op])
    assert res["success"]
    wb = load_workbook(p)
    assert len(wb["Invoices"]._charts) == 1
    out = tempfile.mktemp(suffix=".png")
    export_chart_png(p, "Invoices", 0, out)
    assert os.path.getsize(out) > 500
    os.unlink(out); os.unlink(p)


# ---------------- what-if (feature 9) ----------------
def test_whatif_preview_only():
    p = _book()
    r = propose_whatif(p, "Invoices", {"D2": 20000})
    assert r["type"] == "whatif_preview"
    ch = r["changes"][0]
    assert ch["current"] == 11500 and ch["scenario"] == 20000
    # nothing written by a what-if preview
    wb = load_workbook(p)
    assert wb["Invoices"]["D2"].value == 11500
    os.unlink(p)


# ---------------- direct cell edit guards ----------------
def test_edit_cell_verified():
    p = _book()
    r = edit_cell(p, "Invoices", "D2", "9999")
    assert r["verified"] and r["new"] == 9999
    os.unlink(p)


def test_edit_cell_blocks_formula():
    p = _book()
    try:
        edit_cell(p, "Invoices", "D2", "=1+1")
    except ValueError:
        os.unlink(p); return
    raise AssertionError("formula typing must be blocked in the viewer")


def test_edit_cell_clears_with_empty():
    p = _book()
    r = edit_cell(p, "Invoices", "D2", "")
    assert r["new"] is None
    wb = load_workbook(p)
    assert wb["Invoices"]["D2"].value is None
    os.unlink(p)


# ---------------- viewer grid ----------------
def test_read_grid_roundtrip():
    p = _book()
    apply_format_direct(p, "Invoices", ["D2"], fill="FFD966")
    set_comment_direct(p, "Invoices", "D2", "marked")
    g = read_grid(p, "Invoices")
    assert g["sheets"] == ["Invoices"] and g["active"] == "Invoices"
    d2 = [c for c in g["cells"] if c["r"] == 2 and c["c"] == 4][0]
    assert d2["v"] == 11500 and d2["fill"] == "FFD966" and "marked" in d2["cm"]
    os.unlink(p)


def test_cell_detail():
    p = _book()
    d = cell_detail(p, "Invoices", "D2")
    assert d["value"] == 11500 and d["row"] == 2 and d["col"] == 4
    os.unlink(p)


# ---------------- stale preview guard ----------------
def test_preview_goes_stale_if_workbook_changed():
    p = _book()
    op = propose_fill_series(p, "Invoices", "G2:G3", "G4:G5")
    b = make_tool_preview(p, [op], "test")
    edit_cell(p, "Invoices", "A1", "CHANGED")      # workbook changes after preview
    res = execute_tool_preview(p, b, b.approval_token)
    assert not res["success"]
    assert "stale" in res["message"]
    wb = load_workbook(p)
    assert wb["Invoices"]["G4"].value is None       # nothing written
    os.unlink(p)


def test_bad_token_rejected():
    p = _book()
    op = propose_fill_series(p, "Invoices", "G2:G3", "G4:G5")
    b = make_tool_preview(p, [op], "test")
    res = execute_tool_preview(p, b, "wrong-token")
    assert not res["success"] and "token" in res["message"]
    os.unlink(p)


# ---------------- rollback on failure ----------------
def test_rollback_on_bad_op():
    p = _book()
    from app.core_schemas import ProposedOperation, FieldValue
    bad = ProposedOperation(op_id="op_bad", op_type=OperationType.NOOP,
                            worksheet="Invoices")
    b = make_tool_preview(p, [bad], "test")
    res = execute_tool_preview(p, b, b.approval_token)
    assert not res["success"] and res.get("rolled_back")
    os.unlink(p)
