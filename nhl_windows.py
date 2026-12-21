from collections import Counter
import json
import os
import re
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from zipfile import ZipFile

from nhl_engine import (
    analyze_nhl_series_dynamics,
    build_nhl_match_signature,
    compute_nhl_similarity,
    parse_flashscore_hockey_url,
)
import pandas as pd

NHL_SIMILARITY_THRESHOLD = 70.0


class NHLTeamBlockWidget(tk.LabelFrame):

    def __init__(self, parent, title, color, status_cb, slot_id, get_n):
        super().__init__(
            parent,
            text=f" {title} ",
            bg="#282b30",
            fg=color,
            font=("Arial", 9, "bold"),
            padx=6,
            pady=4,
        )
        self.status_cb = status_cb
        self.slot_id = slot_id
        self.get_n = get_n
        self.team_name = ""
        self.matches_data = []
        self.stability_score = 100.0

        tk.Label(
            self,
            text="Вставьте 5 или 7 ссылок NHL с Flashscore:",
            bg="#282b30",
            fg="#dcddde",
            font=("Arial", 8),
        ).pack(anchor="w")
        self.urls_text = tk.Text(
            self,
            height=4,
            width=50,
            bg="#1e2124",
            fg="white",
            insertbackground="white",
            font=("Consolas", 8),
        )
        self.urls_text.pack(fill=tk.X, pady=3)
        self.urls_text.bind("<Control-Cyrillic_em>", self._paste)
        self.urls_text.bind("<Button-3>", self._menu)

        row = tk.Frame(self, bg="#282b30")
        row.pack(fill=tk.X, pady=2)
        self.btn_load = tk.Button(
            row,
            text="Распознать ссылки",
            bg="#3ba55c",
            fg="white",
            font=("Arial", 8, "bold"),
            command=self.start_load,
        )
        self.btn_load.pack(side=tk.LEFT)
        tk.Button(
            row,
            text="Очистить",
            bg="#4f545c",
            fg="white",
            font=("Arial", 8),
            command=self.clear_all,
        ).pack(side=tk.LEFT, padx=5)
        self.lbl_det = tk.Label(
            row,
            text="Команда: не определена",
            bg="#282b30",
            fg="#faa61a",
            font=("Arial", 8, "bold"),
        )
        self.lbl_det.pack(side=tk.RIGHT)

        self.tree = ttk.Treeview(
            self, columns=("team", "opp", "date", "data"), show="headings", height=5
        )
        for col, txt, w, anc in [
            ("team", "Команда", 130, "w"),
            ("opp", "Соперник", 130, "w"),
            ("date", "Дата (двойной клик)", 120, "center"),
            ("data", "Статус", 105, "center"),
        ]:
            self.tree.heading(col, text=txt)
            self.tree.column(col, width=w, anchor=anc)
        self.tree.pack(fill=tk.X, pady=(4, 2))
        self.tree.bind("<Double-1>", self._edit_date)

    def _paste(self, _e=None):
        try:
            self.urls_text.insert(tk.INSERT, self.clipboard_get())
        except tk.TclError:
            pass
        return "break"

    def _menu(self, e):
        m = tk.Menu(self, tearoff=0)
        m.add_command(label="Вставить", command=self._paste)
        m.add_command(label="Очистить", command=self.clear_all)
        m.tk_popup(e.x_root, e.y_root)

    def _edit_date(self, e):
        if (
            self.tree.identify("region", e.x, e.y) != "cell"
            or self.tree.identify_column(e.x) != "#3"
        ):
            return
        item = self.tree.identify_row(e.y)
        bbox = self.tree.bbox(item, "#3") if item else None
        if not bbox:
            return
        x, y, w, h = bbox
        cur = str(self.tree.item(item, "values")[2])
        ed = tk.Entry(
            self.tree,
            justify="center",
            bg="#1e2124",
            fg="white",
            insertbackground="white",
        )
        ed.insert(0, cur)
        ed.select_range(0, tk.END)
        ed.place(x=x, y=y, width=w, height=h)
        ed.focus_set()
        done = [False]

        def save(_ev=None):
            if done[0]:
                return
            done[0] = True
            nd = ed.get().strip()
            ed.destroy()
            if nd:
                vals = list(self.tree.item(item, "values"))
                vals[2] = nd
                self.tree.item(item, values=vals)
                idx = self.tree.index(item)
                if 0 <= idx < len(self.matches_data):
                    self.matches_data[idx]["date"] = nd
                    self.matches_data[idx]["manual_date"] = True

        ed.bind("<Return>", save)
        ed.bind("<FocusOut>", save)
        ed.bind("<Escape>", lambda _ev: ed.destroy())

    def update_stability(self):
        if sum(1 for m in self.matches_data if m.get("sig") is not None) >= 2:
            self.stability_score = analyze_nhl_series_dynamics(self.matches_data)
            if self.team_name:
                self.lbl_det.config(
                    text=f"{self.team_name} | Стабильность: {self.stability_score}%",
                    fg="#3ba55c",
                )

    def _render(self):
        for it in self.tree.get_children():
            self.tree.delete(it)
        for m in self.matches_data:
            st = ("Готово (ZIP)" if m.get("sig") is not None else "Ожидает Colab") + (
                " [B2B]" if m.get("is_b2b") else ""
            )
            self.tree.insert(
                "",
                tk.END,
                values=(m.get("team", ""), m.get("opponent", ""), m.get("date", ""), st),
            )
        self.update_stability()

    def clear_all(self):
        self.urls_text.delete("1.0", tk.END)
        self.team_name = ""
        self.matches_data = []
        self.stability_score = 100.0
        self.lbl_det.config(text="Команда: не определена", fg="#faa61a")
        self._render()

    def start_load(self):
        n = self.get_n()
        links = re.findall(r"https?://[^\s]+", self.urls_text.get("1.0", tk.END))
        if len(links) != n:
            messagebox.showwarning(
                f"Нужно {n} ссылок", f"Вставьте ровно {n} ссылок (сейчас: {len(links)})."
            )
            return
        self.btn_load.config(state=tk.DISABLED)
        threading.Thread(target=self._work, args=(links,), daemon=True).start()

    def _work(self, links):
        try:
            parsed = [parse_flashscore_hockey_url(u) for u in links]
            team, freq = Counter(t for h, a, _ in parsed for t in (h, a)).most_common(1)[0]
            if freq < 2:
                raise ValueError("Не найдена общая команда в ссылках.")
            ms = [
                {
                    "team": team,
                    "opponent": (a if h == team else h),
                    "date": d,
                    "url": u,
                    "df": None,
                    "sig": None,
                    "manual_date": False,
                }
                for u, (h, a, d) in zip(links, parsed)
            ]
            self.after(0, lambda: self._ok(team, ms))
        except Exception as err:
            self.after(0, lambda e=str(err): self._fail(e))

    def _ok(self, team, ms):
        self.team_name = team
        self.matches_data = ms
        self.lbl_det.config(text=f"Команда: {team}", fg="#3ba55c")
        self._render()
        self.btn_load.config(state=tk.NORMAL)
        self.status_cb(f"Распознаны {len(ms)} игр «{team}». Проверьте даты в таблице.")

    def _fail(self, err):
        self.btn_load.config(state=tk.NORMAL)
        messagebox.showerror("Ошибка", err)


class NHLTacticsApp:

    def __init__(self, root):
        self.root = root
        self.root.title("NHL TACTICS ANALYZER")
        self.root.geometry("1260x800")
        self.root.configure(bg="#18191c")
        self.win_n = tk.IntVar(value=5)
        self.status_var = tk.StringVar(
            value="Готов к работе. Вставьте ссылки и проверьте даты."
        )
        self.export_rows = []
        self._ui()

    def _ui(self):
        top = tk.Frame(self.root, bg="#202225", pady=6, padx=12)
        top.pack(fill=tk.X)
        tk.Label(
            top,
            text="🏒 NHL TACTICS ANALYZER",
            bg="#202225",
            fg="#4dabf7",
            font=("Arial", 14, "bold"),
        ).pack(side=tk.LEFT)
        tk.Label(
            top,
            textvariable=self.status_var,
            bg="#202225",
            fg="#faa61a",
            font=("Arial", 9),
        ).pack(side=tk.RIGHT)

        bar = tk.Frame(self.root, bg="#202225", padx=12, pady=5)
        bar.pack(fill=tk.X)
        tk.Radiobutton(
            bar,
            text="5 игр (Регулярка)",
            variable=self.win_n,
            value=5,
            bg="#202225",
            fg="#3ba55c",
            selectcolor="#18191c",
            font=("Arial", 9, "bold"),
            command=self._mode,
        ).pack(side=tk.LEFT)
        tk.Radiobutton(
            bar,
            text="7 игр (Плей-офф)",
            variable=self.win_n,
            value=7,
            bg="#202225",
            fg="#ff6b6b",
            selectcolor="#18191c",
            font=("Arial", 9, "bold"),
            command=self._mode,
        ).pack(side=tk.LEFT, padx=8)
        tk.Button(bar, text="1. Экспорт nhl_task.json", command=self.export_json).pack(
            side=tk.LEFT, padx=4
        )
        tk.Button(bar, text="2. Загрузить nhl_results.zip", command=self.import_zip).pack(
            side=tk.LEFT, padx=4
        )
        tk.Button(
            bar, text="Сбросить всё", bg="#4f545c", fg="white", command=self.reset
        ).pack(side=tk.RIGHT)

        ttk.Style().theme_use("clam")
        self.nb = ttk.Notebook(self.root)
        self.nb.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)

        t1 = tk.Frame(self.nb, bg="#1e2124", padx=15, pady=15)
        self.nb.add(t1, text=" 1. Основная команда ")
        self.main_blk = NHLTeamBlockWidget(
            t1,
            "ОСНОВНАЯ КОМАНДА (5 игр)",
