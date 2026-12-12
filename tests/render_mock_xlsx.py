#!/usr/bin/env python3
"""MockExcel が記録した JSON (セル値・書式) を本物の .xlsx に変換する (プレビュー専用)。

usage: render_mock_xlsx.py <mock.json> <out.xlsx> [--font "Noto Sans CJK JP"] [--print-cols 52]
Excel 本体の描画とは細部 (フォントの字幅・行の高さ) が異なる。レイアウトと配色の確認用。
"""
import json
import sys

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.differential import DifferentialStyle  # noqa: F401
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


def bgr(v):
    if v is None or v < 0:
        return None
    r, g, b = v & 0xFF, (v >> 8) & 0xFF, (v >> 16) & 0xFF
    return "FF%02X%02X%02X" % (r, g, b)


HALIGN = {-4131: "left", -4108: "center", -4152: "right", 7: "centerContinuous"}
VALIGN = {-4160: "top", -4108: "center", -4107: "bottom"}
OPS = {1: "between", 2: "notBetween", 3: "equal", 4: "notEqual", 5: "greaterThan", 6: "lessThan", 7: "greaterThanOrEqual", 8: "lessThanOrEqual"}


def side(spec):
    if not spec:
        return Side()
    style, color, weight = spec
    name = {1: "hair", 2: "thin", -4138: "medium", 4: "thick"}.get(weight, "thin")
    if style == -4115:
        name = "dashed"
    return Side(style=name, color=bgr(color) or "FF000000")


def ref(r1, c1, r2, c2):
    return "%s%d:%s%d" % (get_column_letter(c1), r1, get_column_letter(c2), r2)


def main():
    src, dst = sys.argv[1], sys.argv[2]
    font_override = None
    if "--font" in sys.argv:
        font_override = sys.argv[sys.argv.index("--font") + 1]
    print_cols = None
    if "--print-cols" in sys.argv:
        print_cols = int(sys.argv[sys.argv.index("--print-cols") + 1])
    data = json.load(open(src, encoding="utf-8"))
    base_font = font_override or data.get("defaultFont") or "Calibri"
    base_size = data.get("defaultSize") or 11
    wb = Workbook()
    wb.remove(wb.active)
    for sh in data["sheets"]:
        ws = wb.create_sheet(sh["name"])
        ws.sheet_view.showGridLines = sh["gridlines"]
        if sh["tab"] >= 0:
            ws.sheet_properties.tabColor = bgr(sh["tab"])
        for c, w in sh["colWidths"].items():
            ws.column_dimensions[get_column_letter(int(c))].width = w + 0.7
        for r, h in sh["rowHeights"].items():
            ws.row_dimensions[int(r)].height = h
        for cell in sh["cells"]:
            x = ws.cell(row=cell["r"], column=cell["c"])
            v = cell.get("v")
            if v is not None:
                x.value = v
                if isinstance(v, str) and not (v.startswith("=") and cell.get("nf") != "@"):
                    # Match Write-Rows: trace content, including leading "=", is literal text.
                    # Only cells written as formulas (HYPERLINK links in General-format columns) stay formulas.
                    x.data_type = "s"
            nf = cell.get("nf")
            if nf and nf != "General":
                x.number_format = nf
            x.font = Font(name=font_override or cell.get("fn") or base_font, size=cell.get("sz") or base_size,
                          bold=cell.get("b", False), italic=cell.get("i", False), color=bgr(cell.get("fc", -1)) or "FF000000")
            if "fill" in cell:
                x.fill = PatternFill("solid", fgColor=bgr(cell["fill"]))
            if any(k in cell for k in ("ha", "va", "wrap", "ind")):
                x.alignment = Alignment(horizontal=HALIGN.get(cell.get("ha")), vertical=VALIGN.get(cell.get("va")),
                                        wrap_text=cell.get("wrap", False), indent=cell.get("ind", 0))
            if "bd" in cell:
                l, t, r, b = cell["bd"]
                x.border = Border(left=side(l), top=side(t), right=side(r), bottom=side(b))
        for m in sh["merges"]:
            ws.merge_cells(ref(*m))
        for lk in sh["links"]:
            x = ws.cell(row=lk["r"], column=lk["c"])
            if lk["address"]:
                x.hyperlink = lk["address"]
            elif lk["sub"]:
                x.hyperlink = "#" + lk["sub"]
        for cf in sh["cfs"]:
            if cf["type"] != 1:
                continue
            fill = PatternFill("solid", fgColor=bgr(cf["fill"]), bgColor=bgr(cf["fill"])) if cf["fill"] >= 0 else None
            font = None
            if cf["font"] >= 0 or cf["bold"]:
                font = Font(color=bgr(cf["font"]), bold=bool(cf["bold"]))
            formula = cf["formula"][1:] if cf["formula"].startswith("=") else cf["formula"]
            ws.conditional_formatting.add(ref(*cf["ref"]), CellIsRule(operator=OPS[cf["op"]], formula=[formula], fill=fill, font=font))
        for i, af in enumerate(sh["autofilters"]):
            ws.auto_filter.ref = ref(*af)
        for i, t in enumerate(sh["tables"]):
            tb = Table(displayName=t["name"] or ("Table%d" % (i + 1)), ref=ref(*t["ref"]))
            tb.tableStyleInfo = TableStyleInfo(name=t["style"] or "TableStyleMedium2", showRowStripes=t["stripes"])
            ws.add_table(tb)
        if sh["freeze"]:
            ws.freeze_panes = ws.cell(row=sh["splitRow"] + 1, column=sh["splitCol"] + 1)
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = 8  # A3: 使用範囲の全列を 1 ページ幅に収めても読めるサイズ
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_options.gridLines = False
        if print_cols and sh["name"] != "Index":
            ws.print_area = "A1:%s%d" % (get_column_letter(print_cols), max(1, ws.max_row))
    wb.save(dst)
    print("saved", dst, "comCalls=%s" % data.get("comCalls"))


if __name__ == "__main__":
    main()
