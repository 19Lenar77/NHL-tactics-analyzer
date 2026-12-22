import html
import math
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd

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

def save_excel2003_xls(df, xls_path, sheet_name="NHL_Анализ", row_roles=None):
    bg_map = {
        "section": "#334155",
        "team_a": "#FFF9DB",
        "team_b": "#EBFBEE",
        "verdict": "#E7F5FF",
        "sub": "#F8FAFC",
    }
    out = [
        '<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns="http://w3.org">',
        '<head><meta http-equiv="Content-Type" content="text/html; charset=utf-8">',
        "<style>",
        "table { border-collapse: collapse; font-family: Calibri, Arial, sans-serif; font-size: 10pt; }",
        "th { background-color: #1F2937; color: #FFFFFF; font-weight: bold; border: 1px solid #9CA3AF; padding: 6px 8px; text-align: center; }",
        "td { border: 1px solid #D0D7DE; padding: 5px 8px; vertical-align: middle; white-space: normal; mso-data-placement: same-cell; }",
        "</style></head><body><table><tr>",
    ]
    for col in df.columns:
        out.append(f"<th>{html.escape(str(col))}</th>")
    out.append("</tr>")

    for idx, (_, row) in enumerate(df.iterrows()):
        role = row_roles[idx] if (row_roles and idx < len(row_roles)) else "norm"
        bg = bg_map.get(role, "#FFFFFF")
        color = "#FFFFFF" if role == "section" else "#111827"
        weight = "bold" if role in ("section", "verdict") else "normal"
        out.append("<tr>")
        for c_i, val in enumerate(row.tolist()):
            txt = html.escape(str(val if val is not None else "")).replace("\n", "<br>")
            align = "center" if (c_i in (1, 4, 5, 6) and role != "section" and len(df.columns) >= 6) else "left"
            out.append(f'<td style="background-color:{bg}; color:{color}; font-weight:{weight}; text-align:{align};">{txt}</td>')
        out.append("</tr>")

    out.append("</table></body></html>")
    with open(xls_path, "w", encoding="utf-8-sig") as f:
        f.write("".join(out))
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import os
import json
import threading
import zipfile
from datetime import datetime

import pandas as pd
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from nhl_engine import (
    analyze_nhl_series_dynamics,
    build_nhl_match_signature,
    compute_nhl_similarity,
    parse_flashscore_hockey_url,
)
from nhl_excel import save_excel2003_xls, save_styled_nhl_excel

BG_DARK   = "#18191c"
BG_MID    = "#202225"
BG_LIGHT  = "#282b30"
BG_INPUT  = "#2c2f36"
FG_TEXT   = "#e6e6e6"
FG_DIM    = "#9ca3af"
ACCENT    = "#3b82f6"
BTN_BG    = "#2d3139"
BTN_HOVER = "#3a3f47"
BORDER    = "#3a3f47"
GREEN     = "#2e7d32"
RED       = "#b91c1c"

SIMILARITY_THRESHOLD = 70.0
REPORT_COLUMNS = [
    "section", "team", "opponent", "date",
    "sog_share", "sog", "hits", "blocks", "pim",
    "fatigue", "stability",
    "sim_total", "sim_hm", "sim_stat", "comment",
]
REPORT_HEADINGS = {
    "section": "Раздел", "team": "Команда", "opponent": "Соперник", "date": "Дата",
    "sog_share": "ДоляБр %", "sog": "Броски", "hits": "Хит", "blocks": "Блок",
    "pim": "Штр", "fatigue": "Усталость", "stability": "Стабильность",
    "sim_total": "Схожесть %", "sim_hm": "Карта %", "sim_stat": "Темп %",
    "comment": "Комментарий",
}
REPORT_WIDTHS = {
    "section": 220, "team": 150, "opponent": 150, "date": 90,
    "sog_share": 80, "sog": 65, "hits": 55, "blocks": 55, "pim": 55,
    "fatigue": 130, "stability": 85, "sim_total": 80, "sim_hm": 75,
    "sim_stat": 75, "comment": 250,
}

MEMO_TEXT = (
    "Памятка-расшифровка сокращений (статистика строго за 60 мин. основного времени, без ОТ и буллитов):\n"
    "• ДоляБр % — контроль территории по броскам в створ | Броски — броски в створ за 60 мин.\n"
    "• Хит — силовые приёмы | Блок — заблокированные броски | Штр — штрафные минуты.\n"
    "• B2B (back-to-back) — второй матч команды за 2 дня подряд."
)

def _style_button(btn, bg=BTN_BG, fg=FG_TEXT):
    btn.configure(bg=bg, fg=fg, activebackground=BTN_HOVER, activeforeground=fg,
                  relief="flat", bd=0, cursor="hand2")

def _format_date(raw):
    raw = (raw or "").strip()
    if not raw:
        return ""
    for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y", "%Y/%m/%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(raw, fmt).strftime("%d.%m.%Y")
        except ValueError:
            continue
    return raw

def _safe_float(v, default=0.0):
    try:
        if v in (None, "", "nan", "NaN"):
            return default
        return float(str(v).replace(",", "."))
    except Exception:
        return default

def _safe_int(v, default=0):
    try:
        if v in (None, "", "nan", "NaN"):
            return default
        return int(float(str(v).replace(",", ".")))
    except Exception:
        return default

class NHLTeamBlockWidget(tk.Frame):
    def __init__(self, parent, slot_id, title, series_len=5, on_change=None):
        super().__init__(parent, bg=BG_LIGHT, bd=1, relief="solid",
                         highlightbackground=BORDER, highlightthickness=1)
        self.slot_id = slot_id
        self.series_len = series_len
        self.on_change = on_change
        self._title = title
        self.matches_data = {}
        self._context_menu = None
        self._build_ui()

    def _build_ui(self):
        header = tk.Frame(self, bg=BG_LIGHT)
        header.pack(fill="x", padx=8, pady=(8, 4))

        self.title_lbl = tk.Label(header, text=self._title, bg=BG_LIGHT, fg="#facc15", font=("Calibri", 12, "bold"))
        self.title_lbl.pack(side="left")

        self.count_lbl = tk.Label(header, text="(0 матчей)", bg=BG_LIGHT, fg=FG_DIM, font=("Calibri", 9))
        self.count_lbl.pack(side="right")

        tk.Label(self, text="Вставьте ссылки на матчи Flashscore (по одной в строке):", bg=BG_LIGHT, fg=FG_DIM, font=("Calibri", 9)).pack(anchor="w", padx=8)

        self.text_urls = tk.Text(self, height=5, bg=BG_INPUT, fg=FG_TEXT, insertbackground=FG_TEXT, relief="flat", font=("Consolas", 10), wrap="none")
        self.text_urls.pack(fill="x", padx=8, pady=(2, 6))
        self.text_urls.bind("<Control-KeyPress>", lambda e: self._paste_clip() if e.keycode == 86 else None)
        self.text_urls.bind("<Button-3>", self._show_context_menu)

        btn_frame = tk.Frame(self, bg=BG_LIGHT)
        btn_frame.pack(fill="x", padx=8, pady=(0, 8))

        self.btn_recog = tk.Button(btn_frame, text="Распознать ссылки", command=self._recognize_links_async)
        _style_button(self.btn_recog, bg=ACCENT, fg="white")
        self.btn_recog.pack(side="left", padx=(0, 6))

        self.btn_clear = tk.Button(btn_frame, text="Очистить", command=self._clear_all)
        _style_button(self.btn_clear)
        self.btn_clear.pack(side="left")

        tree_container = tk.Frame(self, bg=BG_LIGHT)
        tree_container.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        cols = ("team", "opponent", "date", "status")
        self.tree = ttk.Treeview(tree_container, columns=cols, show="headings", height=min(max(self.series_len, 5), 9))
        for c, txt, w, anch in (
            ("team",     "Команда",            115, "w"),
            ("opponent", "Соперник",           115, "w"),
            ("date",     "Дата (двойной клик)", 90, "center"),
            ("status",   "Статус",              80, "center"),
        ):
            self.tree.heading(c, text=txt)
            self.tree.column(c, width=w, anchor=anch)

        ysb = ttk.Scrollbar(tree_container, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=ysb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        ysb.pack(side="right", fill="y")
        self.tree.bind("<Double-1>", self._on_tree_double_click)

    def _paste_clip(self, event=None):
        try:
            data = self.clipboard_get()
        except Exception:
            data = ""
        if data:
            self.text_urls.insert("insert", data)
        return "break"

    def _show_context_menu(self, event):
        if self._context_menu is not None:
            try:
                self._context_menu.destroy()
            except Exception:
                pass
        menu = tk.Menu(self, tearoff=0, bg=BG_LIGHT, fg=FG_TEXT, activebackground=ACCENT, activeforeground="white")
        menu.add_command(label="Вставить", command=self._paste_clip)
        menu.add_command(label="Копировать", command=lambda: self._copy_to_clip(self.text_urls))
        menu.add_separator()
        menu.add_command(label="Выделить всё", command=self._select_all)
        menu.add_command(label="Очистить", command=self._clear_all)
        self._context_menu = menu
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def _copy_to_clip(self, widget):
        try:
            sel = widget.get("sel.first", "sel.last")
        except tk.TclError:
            sel = widget.get("1.0", "end").strip()
        if sel:
            self.clipboard_clear()
            self.clipboard_append(sel)

    def _select_all(self):
        self.text_urls.tag_add("sel", "1.0", "end-1c")

    def _recognize_links_async(self):
        self.btn_recog.configure(state="disabled", text="Распознаю…")
        threading.Thread(target=self._recognize_links_worker, daemon=True).start()

    def _recognize_links_worker(self):
        try:
            raw = self.text_urls.get("1.0", "end").strip()
            urls = [u.strip() for u in raw.splitlines() if u.strip()]
            old_by_url = {m.get("url"): m.get("date", "") for m in self.matches_data.values() if m.get("url")}

            if not urls:
                self.after(0, lambda: self._finish_recognize(None, "Вставьте ссылки"))
                return

            if len(urls) > self.series_len + 2:
                urls = urls[:self.series_len]

            parsed = []
            for u in urls:
                try:
                    t1, t2, d = parse_flashscore_hockey_url(u)
                except Exception:
                    t1, t2, d = None, None, ""
                parsed.append((u, t1, t2, d))

            counter = {}
            for _, t1, t2, _ in parsed:
                if t1:
                    counter[t1] = counter.get(t1, 0) + 1
                if t2:
                    counter[t2] = counter.get(t2, 0) + 1
            common = max(counter, key=counter.get) if counter else None

            new_data = {}
            for idx, (u, t1, t2, d) in enumerate(parsed, start=1):
                if t1 == common:
                    team, opp = t1, t2
                elif t2 == common:
                    team, opp = t2, t1
                else:
                    team, opp = (t1 or ""), (t2 or "")
                date_val = _format_date(old_by_url.get(u) or d or "")
                new_data[idx] = {
                    "slot_id": self.slot_id, "match_idx": idx,
                    "team": team or "", "opponent": opp or "",
                    "date": date_val, "url": u,
                    "signature": None, "stats": None, "status": "Ожидает",
                }

            self.matches_data = new_data
            self.after(0, self._refresh_tree)
            self.after(0, lambda: self._finish_recognize(None, None))
        except Exception as e:
            self.after(0, lambda: self._finish_recognize(e, None))

    def _finish_recognize(self, err, warn):
        self.btn_recog.configure(state="normal", text="Распознать ссылки")
        if err is not None:
            messagebox.showerror("Ошибка", f"Не удалось распознать ссылки:\n{err}")
        elif warn:
            messagebox.showwarning("Внимание", warn)
        if callable(self.on_change):
            self.on_change()

    def _clear_all(self):
        self.text_urls.delete("1.0", "end")
        self.matches_data = {}
        self._refresh_tree()

    def _refresh_tree(self):
        for iid in self.tree.get_children():
            self.tree.delete(iid)
        for idx in sorted(self.matches_data):
            m = self.matches_data[idx]
            status = m.get("status") or ("Готов" if m.get("signature") else "Ожидает")
            self.tree.insert(
                "", "end", iid=str(idx),
                values=(m.get("team", ""), m.get("opponent", ""), m.get("date", ""), status),
            )
        self.count_lbl.configure(text=f"({len(self.matches_data)} матчей)")

    def _on_tree_double_click(self, event):
        if self.tree.identify_region(event.x, event.y) != "cell" or self.tree.identify_column(event.x) != "#3":
            return
        row_id = self.tree.identify_row(event.y)
        if not row_id:
            return
        bbox = self.tree.bbox(row_id, "#3")
        if not bbox:
            return
        x, y, w, h = bbox
        values = self.tree.item(row_id, "values")
        current = values[2] if len(values) > 2 else ""

        entry = tk.Entry(
            self.tree, bg=BG_INPUT, fg=FG_TEXT,
            insertbackground=FG_TEXT, relief="flat",
            font=("Calibri", 10), justify="center",
        )
        entry.place(x=x, y=y, width=w, height=h)
        entry.insert(0, current)
        entry.select_range(0, "end")
        entry.focus_set()

        committed = {"done": False}

    def commit(_event=None):
            if committed["done"]:
                return
            committed["done"] = True
            new_val = _format_date(entry.get().strip())
            try:
                idx = int(row_id)
                if idx in self.matches_data:
                    self.matches_data[idx]["date"] = new_val
            except (ValueError, KeyError):
                pass
            try:
                entry.destroy()
            except Exception:
                pass
            self._refresh_tree()
            entry.bind("<Return>", commit)
            entry.bind("<FocusOut>", commit)
            entry.bind("<Escape>", lambda _e: entry.destroy())


    def get_matches(self):
        return [self.matches_data[k] for k in sorted(self.matches_data)]

    def set_series_len(self, n):
        self.series_len = int(n)
        self.tree.configure(height=min(max(self.series_len, 5), 9))

