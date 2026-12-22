#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
NHL TACTICS ANALYZER — GUI (Windows 10, Python 3.12+, tkinter, pandas, openpyxl)

Зависимости из соседних модулей проекта:
    nhl_engine: analyze_nhl_series_dynamics, build_nhl_match_signature,
                compute_nhl_similarity, parse_flashscore_hockey_url
    nhl_excel:  save_styled_nhl_excel
"""

import os
import json
import math
import threading
import zipfile
from io import BytesIO
from datetime import datetime

import pandas as pd
import openpyxl
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from nhl_engine import (
    analyze_nhl_series_dynamics,
    build_nhl_match_signature,
    compute_nhl_similarity,
    parse_flashscore_hockey_url,
)
from nhl_excel import save_styled_nhl_excel


# ---------------------------------------------------------------------------
#                            ТЕМА / КОНСТАНТЫ
# ---------------------------------------------------------------------------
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
    "section": 230, "team": 160, "opponent": 160, "date": 95,
    "sog_share": 85, "sog": 70, "hits": 55, "blocks": 55, "pim": 55,
    "fatigue": 100, "stability": 90, "sim_total": 85, "sim_hm": 75,
    "sim_stat": 75, "comment": 250,
}

MEMO_TEXT = (
    "Памятка-расшифровка сокращений:\n"
    "• ДоляБр % — доля бросков в створ от общего количества бросков (Corsi/Shot-share).\n"
    "• Броски — броски в створ за 60 минут основного времени.\n"
    "• Хит — силовые приёмы (hits).\n"
    "• Блок — заблокированные броски (blocks).\n"
    "• Штр — штрафные минуты (PIM).\n"
    "• 60 мин. без ОТ/буллитов — статистика строго по основному времени, без овертаймов и буллитов.\n"
    "• B2B (back-to-back) — второй матч команды за 2 дня подряд."
)


# ---------------------------------------------------------------------------
#                          ВСПОМОГАТЕЛЬНОЕ
# ---------------------------------------------------------------------------
def _style_button(btn, bg=BTN_BG, fg=FG_TEXT):
    btn.configure(bg=bg, fg=fg, activebackground=BTN_HOVER, activeforeground=fg,
                  relief="flat", bd=0, cursor="hand2")


def _format_date(raw):
    """Приводим дату к формату ДД.ММ.ГГГГ если получится."""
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


# ---------------------------------------------------------------------------
#                       КАРТОЧКА КОМАНДЫ (ВИДЖЕТ)
# ---------------------------------------------------------------------------
class NHLTeamBlockWidget(tk.Frame):
    """Карточка одной команды: вставка ссылок + таблица матчей."""

    def __init__(self, parent, slot_id, title, series_len=5, on_change=None):
        super().__init__(parent, bg=BG_LIGHT, bd=1, relief="solid",
                         highlightbackground=BORDER, highlightthickness=1)
        self.slot_id = slot_id
        self.series_len = series_len
        self.on_change = on_change
        self._title = title
        self.matches_data = {}  # match_idx -> dict
        self._context_menu = None
        self._build_ui()

    # ---------------- UI ----------------
    def _build_ui(self):
        header = tk.Frame(self, bg=BG_LIGHT)
        header.pack(fill="x", padx=8, pady=(8, 4))

        self.title_lbl = tk.Label(header, text=self._title,
                                  bg=BG_LIGHT, fg="#facc15",
                                  font=("Calibri", 12, "bold"))
        self.title_lbl.pack(side="left")

        self.count_lbl = tk.Label(header, text="(0 матчей)",
                                  bg=BG_LIGHT, fg=FG_DIM,
                                  font=("Calibri", 9))
        self.count_lbl.pack(side="right")

        tk.Label(self, text="Вставьте ссылки на матчи Flashscore (по одной в строке):",
                 bg=BG_LIGHT, fg=FG_DIM, font=("Calibri", 9)).pack(anchor="w", padx=8)

        self.text_urls = tk.Text(self, height=5, bg=BG_INPUT, fg=FG_TEXT,
                                 insertbackground=FG_TEXT, relief="flat",
                                 font=("Consolas", 10), wrap="none")
        self.text_urls.pack(fill="x", padx=8, pady=(2, 6))

        # Ctrl+V на русской и английской раскладке
        for seq in ("<Control-v>", "<Control-V>", "<Control-м>", "<Control-М>"):
            self.text_urls.bind(seq, self._paste_clip)
        self.text_urls.bind("<Button-3>", self._show_context_menu)

        btn_frame = tk.Frame(self, bg=BG_LIGHT)
        btn_frame.pack(fill="x", padx=8, pady=(0, 8))

        self.btn_recog = tk.Button(btn_frame, text="Распознать ссылки",
                                   command=self._recognize_links_async)
        _style_button(self.btn_recog, bg=ACCENT, fg="white")
        self.btn_recog.pack(side="left", padx=(0, 6))

        self.btn_clear = tk.Button(btn_frame, text="Очистить",
                                   command=self._clear_all)
        _style_button(self.btn_clear)
        self.btn_clear.pack(side="left")

        # Таблица матчей
        tree_container = tk.Frame(self, bg=BG_LIGHT)
        tree_container.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        cols = ("team", "opponent", "date", "status")
        self.tree = ttk.Treeview(tree_container, columns=cols, show="headings",
                                 height=min(max(self.series_len, 5), 9))
        for c, txt, w, anch in (
            ("team",     "Команда",            150, "w"),
            ("opponent", "Соперник",           150, "w"),
            ("date",     "Дата (двойной клик)", 110, "center"),
            ("status",   "Статус",              90, "center"),
        ):
            self.tree.heading(c, text=txt)
            self.tree.column(c, width=w, anchor=anch)

        ysb = ttk.Scrollbar(tree_container, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=ysb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        ysb.pack(side="right", fill="y")

        self.tree.bind("<Double-1>", self._on_tree_double_click)

    # ---------------- Буфер / меню ----------------
    def _paste_clip(self, event=None):
        try:
            data = self.clipboard_get()
        except Exception:
            data = ""
        if data:
            # Уберём возможные дубли строк
            self.text_urls.insert("insert", data)
        return "break"

    def _show_context_menu(self, event):
        if self._context_menu is not None:
            try:
                self._context_menu.destroy()
            except Exception:
                pass
        menu = tk.Menu(self, tearoff=0, bg=BG_LIGHT, fg=FG_TEXT,
                       activebackground=ACCENT, activeforeground="white")
        menu.add_command(label="Вставить", command=self._paste_clip)
        menu.add_command(label="Копировать",
                         command=lambda: self._copy_to_clip(self.text_urls))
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

    # ---------------- Парсинг ссылок ----------------
    def _recognize_links_async(self):
        self.btn_recog.configure(state="disabled", text="Распознаю…")
        threading.Thread(target=self._recognize_links_worker, daemon=True).start()

    def _recognize_links_worker(self):
        try:
            raw = self.text_urls.get("1.0", "end").strip()
            urls = [u.strip() for u in raw.splitlines() if u.strip()]

            # Сохраняем ранее введённые даты по URL (если пользователь их правил)
            old_by_url = {}
            for m in self.matches_data.values():
                u = m.get("url")
                if u:
                    old_by_url[u] = m.get("date", "")

            if not urls:
                self.after(0, lambda: self._finish_recognize(None, "Вставьте ссылки"))
                return

            # Ограничение по длине серии (мягкое)
            if len(urls) > self.series_len + 2:
                urls = urls[:self.series_len]

            parsed = []
            for u in urls:
                try:
                    team1, team2, date_str = parse_flashscore_hockey_url(u)
                except Exception:
                    team1, team2, date_str = None, None, ""
                parsed.append((u, team1, team2, date_str))

            # Определяем повторяющуюся команду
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
                # Сохранение ранее отредактированной даты по тому же URL
                date_val = _format_date(old_by_url.get(u) or d or "")
                new_data[idx] = {
                    "slot_id": self.slot_id,
                    "match_idx": idx,
                    "team": team or "",
                    "opponent": opp or "",
                    "date": date_val,
                    "url": u,
                    "signature": None,
                    "stats": None,
                    "status": "Ожидает",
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
        self._notify_change()

    # ---------------- Очистка ----------------
    def _clear_all(self):
        self.text_urls.delete("1.0", "end")
        self.matches_data = {}
        self._refresh_tree()
        self._notify_change()

    # ---------------- Обновление таблицы ----------------
    def _refresh_tree(self):
        for iid in self.tree.get_children():
            self.tree.delete(iid)
        for idx in sorted(self.matches_data):
            m = self.matches_data[idx]
            status = m.get("status") or ("Готов" if m.get("signature") else "Ожидает")
            self.tree.insert(
                "", "end", iid=str(idx),
                values=(m.get("team", ""), m.get("opponent", ""),
                        m.get("date", ""), status),
            )
        self.count_lbl.configure(text=f"({len(self.matches_data)} матчей)")

    # ---------------- Редактирование даты ----------------
    def _on_tree_double_click(self, event):
        region = self.tree.identify_region(event.x, event.y)
        if region != "cell":
            return
        column = self.tree.identify_column(event.x)
        if column != "#3":  # только дата
            return
        row_id = self.tree.identify_row(event.y)
        if not row_id:
            return
        bbox = self.tree.bbox(row_id, column)
        if not bbox:
            return
        x, y, w, h = bbox
        values = self.tree.item(row_id, "values")
        current = values[2] if len(values) > 2 else ""

        entry = tk.Entry(self.tree, bg=BG_INPUT, fg=FG_TEXT,
                         insertbackground=FG_TEXT, relief="flat",
                         font=("Calibri", 10), justify="center")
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
            self._notify_change()

        def cancel(_event=None):
            committed["done"] = True
            try:
                entry.destroy()
            except Exception:
                pass

        entry.bind("<Return>", commit)
        entry.bind("<FocusOut>", commit)
        entry.bind("<Escape>", cancel)

    # ---------------- Служебное ----------------
    def _notify_change(self):
        if callable(self.on_change):
            try:
                self.on_change()
            except Exception:
                pass

    def get_matches(self):
        """Вернуть список словарей матчей (упорядоченных по match_idx)."""
        return [self.matches_data[k] for k in sorted(self.matches_data)]

    def set_matches(self, matches):
        """Восстановить данные матчей (например, из task.json)."""
        self.matches_data = {}
        for m in matches or []:
            idx = _safe_int(m.get("match_idx"), 0)
            if idx <= 0:
                continue
            self.matches_data[idx] = {
                "slot_id": self.slot_id,
                "match_idx": idx,
                "team": m.get("team", ""),
                "opponent": m.get("opponent", ""),
                "date": _format_date(m.get("date", "")),
                "url": m.get("url", ""),
                "signature": m.get("signature"),
                "stats": m.get("stats"),
                "status": "Готов" if m.get("signature") else "Ожидает",
            }
        self._refresh_tree()
        self._notify_change()

    def set_series_len(self, n):
        self.series_len = int(n)
        self.tree.configure(height=min(max(self.series_len, 5), 9))

    def attach_signature(self, match_idx, signature):
        """Привязать сигнатуру (после импорта ZIP)."""
        if match_idx not in self.matches_data:
            self.matches_data[match_idx] = {
                "slot_id": self.slot_id,
                "match_idx": match_idx,
                "team": "", "opponent": "", "date": "", "url": "",
                "signature": None, "stats": None, "status": "Готов",
            }
        self.matches_data[match_idx]["signature"] = signature
        self.matches_data[match_idx]["stats"] = signature.get("raw_info", {}) if signature else {}
        self.matches_data[match_idx]["status"] = "Готов"
        self._refresh_tree()


# ---------------------------------------------------------------------------
#                          ОСНОВНОЕ ОКНО
# ---------------------------------------------------------------------------
class NHLTacticsAnalyzer(tk.Tk):

    def __init__(self):
        super().__init__()
        self.title("NHL TACTICS ANALYZER")
        self.geometry("1440x920")
        self.minsize(1200, 760)
        self.configure(bg=BG_DARK)

        self.series_len = tk.IntVar(value=5)
        self.main_block = None
        self.candidate_blocks = []
        self.report_rows = []  # список dict-строк с полем role
        self._last_report_df = None
        self._last_report_roles = None

        self._configure_styles()
        self._build_top_panel()
        self._build_notebook()

        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ---------------- Стили ----------------
    def _configure_styles(self):
        style = ttk.Style()
        try:
            style.theme_use("default")
        except Exception:
            pass
        style.configure("Treeview",
                        background=BG_INPUT, fieldbackground=BG_INPUT,
                        foreground=FG_TEXT, rowheight=24, borderwidth=0)
        style.configure("Treeview.Heading",
                        background=BG_MID, foreground=FG_TEXT,
                        relief="flat")
        style.map("Treeview", background=[("selected", ACCENT)])
        style.configure("TNotebook", background=BG_DARK, borderwidth=0)
        style.configure("TNotebook.Tab",
                        background=BG_MID, foreground=FG_TEXT, padding=(16, 8))
        style.map("TNotebook.Tab", background=[("selected", BG_LIGHT)])
        style.configure("Vertical.TScrollbar", background=BG_MID, troughcolor=BG_DARK,
                        borderwidth=0, arrowcolor=FG_TEXT)
        style.configure("Horizontal.TScrollbar", background=BG_MID, troughcolor=BG_DARK,
                        borderwidth=0, arrowcolor=FG_TEXT)

    # ---------------- Верхняя панель ----------------
    def _build_top_panel(self):
        top = tk.Frame(self, bg=BG_MID, height=64)
        top.pack(fill="x", side="top")
        top.pack_propagate(False)

        # Радиокнопки длины серии
        radio_frame = tk.Frame(top, bg=BG_MID)
        radio_frame.pack(side="left", padx=12, pady=12)

        tk.Label(radio_frame, text="Окно серии:",
                 bg=BG_MID, fg=FG_TEXT,
                 font=("Calibri", 11, "bold")).pack(side="left", padx=(0, 8))

        for val, txt in ((5, "5 игр (Регулярка)"), (7, "7 игр (Плей-офф)")):
            rb = tk.Radiobutton(
                radio_frame, text=txt, variable=self.series_len, value=val,
                bg=BG_MID, fg=FG_TEXT, selectcolor=BG_LIGHT,
                activebackground=BG_MID, activeforeground=FG_TEXT,
                font=("Calibri", 10),
                command=self._on_series_change,
            )
            rb.pack(side="left", padx=4)

        # Кнопки действий
        btn_frame = tk.Frame(top, bg=BG_MID)
        btn_frame.pack(side="left", padx=20)

        for label, cb, bg in (
            ("1. Экспорт nhl_task.json", self._on_export_task, BTN_BG),
            ("2. Загрузить nhl_results.zip", self._on_import_results, BTN_BG),
            ("Сбросить всё", self._on_reset_all, RED),
        ):
            b = tk.Button(btn_frame, text=label, command=cb)
            _style_button(b, bg=bg, fg="white" if bg == RED else FG_TEXT)
            b.pack(side="left", padx=4, ipadx=6, ipady=4)

    # ---------------- Вкладки ----------------
    def _build_notebook(self):
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True)

        # --- Вкладка 1 ---
        tab1 = tk.Frame(self.notebook, bg=BG_DARK)
        self.notebook.add(tab1, text="1. Основная команда")
        self._build_tab1(tab1)

        # --- Вкладка 2 ---
        tab2 = tk.Frame(self.notebook, bg=BG_DARK)
        self.notebook.add(tab2, text="2. Пять команд сравнения")
        self._build_tab2(tab2)

        # --- Вкладка 3 ---
        tab3 = tk.Frame(self.notebook, bg=BG_DARK)
        self.notebook.add(tab3, text="3. Отчёт и сравнение")
        self._build_tab3(tab3)

    def _build_tab1(self, parent):
        self.main_block = NHLTeamBlockWidget(
            parent, slot_id=0,
            title="ОСНОВНАЯ КОМАНДА",
            series_len=self.series_len.get(),
            on_change=self._on_block_change,
        )
        self.main_block.pack(fill="both", expand=True, padx=12, pady=12)

    def _build_tab2(self, parent):
        outer = tk.Frame(parent, bg=BG_DARK)
        outer.pack(fill="both", expand=True)

        canvas = tk.Canvas(outer, bg=BG_DARK, highlightthickness=0)
        scrollbar = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        inner = tk.Frame(canvas, bg=BG_DARK)

        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        win_id = canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # Растягиваем inner по ширине canvas
        def _on_canvas_resize(event):
            canvas.itemconfigure(win_id, width=event.width)
        canvas.bind("<Configure>", _on_canvas_resize)

        # Колесо мыши
        def _on_wheel(event):
            delta = -1 if event.delta > 0 else 1
            canvas.yview_scroll(delta * 3, "units")

        def _bind_wheel(_event):
            canvas.bind_all("<MouseWheel>", _on_wheel)

        def _unbind_wheel(_event):
            canvas.unbind_all("<MouseWheel>")

        canvas.bind("<Enter>", _bind_wheel)
        canvas.bind("<Leave>", _unbind_wheel)

        # 5 блоков в 2 колонки
        inner.columnconfigure(0, weight=1, uniform="col")
        inner.columnconfigure(1, weight=1, uniform="col")
        self.candidate_blocks = []
        for i in range(5):
            slot_id = i + 1
            block = NHLTeamBlockWidget(
                inner, slot_id=slot_id,
                title=f"КОМАНДА СРАВНЕНИЯ #{slot_id}",
                series_len=self.series_len.get(),
                on_change=self._on_block_change,
            )
            row, col = i // 2, i % 2
            block.grid(row=row, column=col, padx=8, pady=8, sticky="nsew")
            self.candidate_blocks.append(block)

    def _build_tab3(self, parent):
        # Кнопки управления
        btn_frame = tk.Frame(parent, bg=BG_DARK)
        btn_frame.pack(fill="x", padx=12, pady=10)

        b_run = tk.Button(btn_frame, text="▶ ЗАПУСТИТЬ СРАВНЕНИЕ NHL",
                          command=self._on_run_comparison)
        _style_button(b_run, bg=GREEN, fg="white")
        b_run.configure(font=("Calibri", 11, "bold"))
        b_run.pack(side="left", padx=4, ipadx=10, ipady=6)

        b_save = tk.Button(btn_frame, text="💾 Сохранить Excel и CSV",
                           command=self._on_save_excel)
        _style_button(b_save)
        b_save.pack(side="left", padx=4, ipadx=6, ipady=4)

        b_cmp = tk.Button(btn_frame, text="⚖ Сравнить 2 отчёта NHL (Команда А vs Команда Б)",
                          command=self._on_compare_reports)
        _style_button(b_cmp)
        b_cmp.pack(side="left", padx=4, ipadx=6, ipady=4)

        self.threshold_lbl = tk.Label(
            btn_frame,
            text=f"Порог схожести: ≥ {SIMILARITY_THRESHOLD:.1f}%",
            bg=BG_DARK, fg=FG_DIM, font=("Calibri", 10),
        )
        self.threshold_lbl.pack(side="right", padx=8)

        # Таблица отчёта
        tree_frame = tk.Frame(parent, bg=BG_DARK)
        tree_frame.pack(fill="both", expand=True, padx=12, pady=(0, 6))

        self.report_tree = ttk.Treeview(tree_frame, columns=REPORT_COLUMNS,
                                        show="headings")
        for c in REPORT_COLUMNS:
            self.report_tree.heading(c, text=REPORT_HEADINGS[c])
            anchor = "w" if c in ("section", "team", "opponent", "comment") else "center"
            self.report_tree.column(c, width=REPORT_WIDTHS[c], anchor=anchor)

        ysb = ttk.Scrollbar(tree_frame, orient="vertical",
                            command=self.report_tree.yview)
        xsb = ttk.Scrollbar(tree_frame, orient="horizontal",
                            command=self.report_tree.xview)
        self.report_tree.configure(yscrollcommand=ysb.set,
                                   xscrollcommand=xsb.set)

        self.report_tree.grid(row=0, column=0, sticky="nsew")
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")
        tree_frame.rowconfigure(0, weight=1)
        tree_frame.columnconfigure(0, weight=1)

        # Памятка
        memo = tk.Label(
            parent, text=MEMO_TEXT,
            bg=BG_MID, fg=FG_DIM, justify="left", anchor="w",
            font=("Calibri", 9), padx=12, pady=8,
        )
        memo.pack(fill="x", padx=12, pady=(0, 12))

    # ---------------- Служебные вызовы ----------------
    def _on_series_change(self):
        n = self.series_len.get()
        if self.main_block:
            self.main_block.set_series_len(n)
        for b in self.candidate_blocks:
            b.set_series_len(n)

    def _on_block_change(self):
        # Пока никаких действий не требуется — оставляем хук для будущего
        pass

    def _on_close(self):
        try:
            self.destroy()
        except Exception:
            pass

    def _all_blocks(self):
        blocks = []
        if self.main_block:
            blocks.append(self.main_block)
        blocks.extend(self.candidate_blocks)
        return blocks

    def _get_block_by_slot(self, slot_id):
        if slot_id == 0:
            return self.main_block
        idx = slot_id - 1
        if 0 <= idx < len(self.candidate_blocks):
            return self.candidate_blocks[idx]
        return None

    # ---------------- Экспорт JSON ----------------
    def _on_export_task(self):
        all_matches = []
        for block in self._all_blocks():
            for m in block.get_matches():
                all_matches.append({
                    "slot_id": m["slot_id"],
                    "match_idx": m["match_idx"],
                    "team": m.get("team", ""),
                    "opponent": m.get("opponent", ""),
                    "date": m.get("date", ""),
                    "url": m.get("url", ""),
                })
        if not all_matches:
            messagebox.showwarning("Внимание", "Нет матчей для экспорта.")
            return

        path = filedialog.asksaveasfilename(
            title="Сохранить nhl_task.json",
            defaultextension=".json",
            initialfile="nhl_task.json",
            filetypes=[("JSON", "*.json")],
        )
        if not path:
            return
        try:
            with open(path, "w", encoding="utf-8") as f:
                json.dump({"matches": all_matches}, f, ensure_ascii=False, indent=2)
            messagebox.showinfo("Готово", f"Сохранено:\n{path}\n(матчей: {len(all_matches)})")
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось сохранить JSON:\n{e}")

    # ---------------- Импорт ZIP ----------------
    def _on_import_results(self):
        path = filedialog.askopenfilename(
            title="Выберите nhl_results.zip",
            filetypes=[("ZIP", "*.zip")],
        )
        if not path:
            return

        try:
            with zipfile.ZipFile(path, "r") as zf:
                names = zf.namelist()

                manifest_map = {}
                if "manifest.json" in names:
                    try:
                        with zf.open("manifest.json") as f:
                            manifest = json.load(f)
                        manifest_map = self._extract_manifest_map(manifest)
                    except Exception:
                        manifest_map = {}

                loaded = 0
                failed = []
                for name in names:
                    if not name.lower().endswith(".csv"):
                        continue
                    base = os.path.basename(name)
                    slot_id, match_idx = self._parse_csv_filename(base)
                    if slot_id is None or match_idx is None:
                        continue

                    block = self._get_block_by_slot(slot_id)
                    if block is None:
                        continue

                    try:
                        with zf.open(name) as f:
                            df = pd.read_csv(f, sep=";")
                    except Exception as e:
                        failed.append(f"{base}: чтение CSV — {e}")
                        continue

                    try:
                        sig = build_nhl_match_signature(df)
                    except Exception as e:
                        failed.append(f"{base}: сигнатура — {e}")
                        continue

                    # Метаданные из manifest (приоритет — только для пустых полей)
                    meta = manifest_map.get((slot_id, match_idx), {})

                    if match_idx not in block.matches_data:
                        block.matches_data[match_idx] = {
                            "slot_id": slot_id,
                            "match_idx": match_idx,
                            "team": meta.get("team", ""),
                            "opponent": meta.get("opponent", ""),
                            "date": _format_date(meta.get("date", "")),
                            "url": meta.get("url", ""),
                            "signature": None,
                            "stats": None,
                            "status": "Готов",
                        }
                    entry = block.matches_data[match_idx]

                    if not entry.get("team"):
                        entry["team"] = meta.get("team", "")
                    if not entry.get("opponent"):
                        entry["opponent"] = meta.get("opponent", "")
                    if not entry.get("date"):
                        entry["date"] = _format_date(meta.get("date", ""))
                    if not entry.get("url"):
                        entry["url"] = meta.get("url", "")

                    entry["signature"] = sig
                    entry["stats"] = sig.get("raw_info", {}) if isinstance(sig, dict) else {}
                    entry["status"] = "Готов"
                    block._refresh_tree()
                    loaded += 1

            msg = f"Импортировано матчей: {loaded}"
            if failed:
                msg += "\n\nПроблемные файлы:\n" + "\n".join(failed[:10])
                if len(failed) > 10:
                    msg += f"\n… и ещё {len(failed) - 10}"
            messagebox.showinfo("Импорт завершён", msg)
        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка импорта ZIP:\n{e}")

    @staticmethod
    def _extract_manifest_map(manifest):
        """Приводим manifest к виду {(slot_id, match_idx): {...}}."""
        result = {}
        if isinstance(manifest, list):
            for m in manifest:
                if not isinstance(m, dict):
                    continue
                sid = _safe_int(m.get("slot_id"), -1)
                mid = _safe_int(m.get("match_idx"), -1)
                if sid >= 0 and mid > 0:
                    result[(sid, mid)] = m
            return result
        if isinstance(manifest, dict):
            if "matches" in manifest and isinstance(manifest["matches"], list):
                for m in manifest["matches"]:
                    if not isinstance(m, dict):
                        continue
                    sid = _safe_int(m.get("slot_id"), -1)
                    mid = _safe_int(m.get("match_idx"), -1)
                    if sid >= 0 and mid > 0:
                        result[(sid, mid)] = m
                return result
            # Произвольный формат с вложенными dict-ами
            for k, v in manifest.items():
                if isinstance(v, dict) and "slot_id" in v and "match_idx" in v:
                    sid = _safe_int(v.get("slot_id"), -1)
                    mid = _safe_int(v.get("match_idx"), -1)
                    if sid >= 0 and mid > 0:
                        result[(sid, mid)] = v
        return result

    @staticmethod
    def _parse_csv_filename(fname):
        low = fname.lower()
        if low.startswith("main_") and low.endswith(".csv"):
            try:
                return 0, int(fname[5:-4])
            except ValueError:
                return None, None
        if low.startswith("cand_") and low.endswith(".csv"):
            try:
                parts = fname[5:-4].split("_")
                return int(parts[0]), int(parts[1])
            except (ValueError, IndexError):
                return None, None
        return None, None

    # ---------------- Сброс ----------------
    def _on_reset_all(self):
        if not messagebox.askyesno("Сброс", "Сбросить все данные и результаты?"):
            return
        if self.main_block:
            self.main_block._clear_all()
        for b in self.candidate_blocks:
            b._clear_all()
        self._clear_report_tree()
        self.report_rows = []
        self._last_report_df = None
        self._last_report_roles = None

    # ---------------- Отчёт: очистка ----------------
    def _clear_report_tree(self):
        for iid in self.report_tree.get_children():
            self.report_tree.delete(iid)

    # ---------------- Отчёт: добавление строки ----------------
    def _add_report