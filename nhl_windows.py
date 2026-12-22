import math
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
from nhl_excel import save_styled_nhl_excel

def save_styled_nhl_excel(df, xlsx_path, sheet_name="NHL_Анализ", row_roles=None):
    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)
        ws = writer.sheets[sheet_name]

        thin = Side(border_style="thin", color="D0D7DE")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        fills = {
            "section": PatternFill("solid", fgColor="334155"),
            "team_a": PatternFill("solid", fgColor="FFF9DB"),
            "team_b": PatternFill("solid", fgColor="EBFBEE"),
            "verdict": PatternFill("solid", fgColor="E7F5FF"),
            "sub": PatternFill("solid", fgColor="F8FAFC"),
        }
        fill_hdr = PatternFill("solid", fgColor="1F2937")
        font_hdr = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        font_sec = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        font_bold = Font(name="Calibri", size=10, bold=True, color="111827")
        font_norm = Font(name="Calibri", size=10, bold=False, color="111827")

        ws.freeze_panes = "A2"
        ws.row_dimensions[1].height = 28
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=1, column=c)
            cell.fill = fill_hdr
            cell.font = font_hdr
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border

        for r in range(2, ws.max_row + 1):
            role = row_roles[r - 2] if (row_roles and (r - 2) < len(row_roles)) else "norm"
            rf = fills.get(role)
            rfont = font_sec if role == "section" else (font_bold if role == "verdict" else font_norm)
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(row=r, column=c)
                if rf:
                    cell.fill = rf
                cell.font = rfont
                cell.border = border
                ha = "center" if c in (2, 5, 6, 7) and role != "section" and ws.max_column >= 6 else "left"
                cell.alignment = Alignment(horizontal=ha, vertical="center", wrap_text=True)

        widths = {}
        for c in range(1, ws.max_column + 1):
            col_let = openpyxl.utils.get_column_letter(c)
            mx = len(str(ws.cell(row=1, column=c).value or "")) + 4
            for r in range(2, ws.max_row + 1):
                for line in str(ws.cell(row=r, column=c).value or "").split("\n"):
                    mx = max(mx, min(len(line) + 3, 56))
            widths[c] = max(14, min(mx, 56))
            ws.column_dimensions[col_let].width = widths[c]

        for r in range(2, ws.max_row + 1):
            role = row_roles[r - 2] if (row_roles and (r - 2) < len(row_roles)) else "norm"
            if role == "section":
                ws.row_dimensions[r].height = 24
                continue
            lines = 1
            for c in range(1, ws.max_column + 1):
                w = max(widths.get(c, 20) - 3, 10)
                val = str(ws.cell(row=r, column=c).value or "")
                lines = max(lines, sum(max(1, math.ceil(len(p) / w)) for p in val.split("\n")))
            ws.row_dimensions[r].height = max(22, lines * 15 + 6)
