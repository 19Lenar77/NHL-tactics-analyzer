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
        super().__init__(parent, text=f" {title} ", bg="#282b30", fg=color, font=("Arial", 9, "bold"), padx=6, pady=4)
        self.status_cb = status_cb
        self.slot_id = slot_id
        self.get_n = get_n
        self.team_name = ""
        self.matches_data = []
        self.stability_score = 100.0

        tk.Label(self, text="Вставьте 5 или 7 ссылок NHL с Flashscore:", bg="#282b30", fg="#dcddde", font=("Arial", 8)).pack(anchor="w")
        self.urls_text = tk.Text(self, height=4, width=50, bg="#1e2124", fg="white", insertbackground="white", font=("Consolas", 8))
        self.urls_text.pack(fill=tk.X, pady=3)
        self.urls_text.bind("<Control-Cyrillic_em>", self._paste)
        self.urls_text.bind("<Button-3>", self._menu)

        row = tk.Frame(self, bg="#282b30")
        row.pack(fill=tk.X, pady=2)
        self.btn_load = tk.Button(row, text="Распознать ссылки", bg="#3ba55c", fg="white", font=("Arial", 8, "bold"), command=self.start_load)
        self.btn_load.pack(side=tk.LEFT)
        tk.Button(row, text="Очистить", bg="#4f545c", fg="white", font=("Arial", 8), command=self.clear_all).pack(side=tk.LEFT, padx=5)
        self.lbl_det = tk.Label(row, text="Команда: не определена", bg="#282b30", fg="#faa61a", font=("Arial", 8, "bold"))
        self.lbl_det.pack(side=tk.RIGHT)

        self.tree = ttk.Treeview(self, columns=("team", "opp", "date", "data"), show="headings", height=5)
        for col, txt, w, anc in [("team", "Команда", 130, "w"), ("opp", "Соперник", 130, "w"), ("date", "Дата (двойной клик)", 120, "center"), ("data", "Статус", 105, "center")]:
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
        if self.tree.identify("region", e.x, e.y) != "cell" or self.tree.identify_column(e.x) != "#3":
            return
        item = self.tree.identify_row(e.y)
        bbox = self.tree.bbox(item, "#3") if item else None
        if not bbox:
            return
        x, y, w, h = bbox
        cur = str(self.tree.item(item, "values")[2])
        ed = tk.Entry(self.tree, justify="center", bg="#1e2124", fg="white", insertbackground="white")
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
                self.lbl_det.config(text=f"{self.team_name} | Стабильность: {self.stability_score}%", fg="#3ba55c")

    def _render(self):
        for it in self.tree.get_children():
            self.tree.delete(it)
        for m in self.matches_data:
            st = ("Готово (ZIP)" if m.get("sig") is not None else "Ожидает Colab") + (" [B2B]" if m.get("is_b2b") else "")
            self.tree.insert("", tk.END, values=(m.get("team", ""), m.get("opponent", ""), m.get("date", ""), st))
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
            messagebox.showwarning(f"Нужно {n} ссылок", f"Вставьте ровно {n} ссылок (сейчас: {len(links)}).")
            return
        self.btn_load.config(state=tk.DISABLED)
        threading.Thread(target=self._work, args=(links,), daemon=True).start()

    def _work(self, links):
        try:
            parsed = [parse_flashscore_hockey_url(u) for u in links]
            team, freq = Counter(t for h, a, _ in parsed for t in (h, a)).most_common(1)[0]
            if freq < 2:
                raise ValueError("Не найдена общая команда в ссылках.")
            ms = [{"team": team, "opponent": (a if h == team else h), "date": d, "url": u, "df": None, "sig": None, "manual_date": False} for u, (h, a, d) in zip(links, parsed)]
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
        self.status_var = tk.StringVar(value="Готов к работе. Вставьте ссылки и проверьте даты.")
        self.export_rows = []
        self._ui()

    def _ui(self):
        top = tk.Frame(self.root, bg="#202225", pady=6, padx=12)
        top.pack(fill=tk.X)
        tk.Label(top, text="🏒 NHL TACTICS ANALYZER", bg="#202225", fg="#4dabf7", font=("Arial", 14, "bold")).pack(side=tk.LEFT)
        tk.Label(top, textvariable=self.status_var, bg="#202225", fg="#faa61a", font=("Arial", 9)).pack(side=tk.RIGHT)

        bar = tk.Frame(self.root, bg="#202225", padx=12, pady=5)
        bar.pack(fill=tk.X)
        tk.Radiobutton(bar, text="5 игр (Регулярка)", variable=self.win_n, value=5, bg="#202225", fg="#3ba55c", selectcolor="#18191c", font=("Arial", 9, "bold"), command=self._mode).pack(side=tk.LEFT)
        tk.Radiobutton(bar, text="7 игр (Плей-офф)", variable=self.win_n, value=7, bg="#202225", fg="#ff6b6b", selectcolor="#18191c", font=("Arial", 9, "bold"), command=self._mode).pack(side=tk.LEFT, padx=8)
        tk.Button(bar, text="1. Экспорт nhl_task.json", command=self.export_json).pack(side=tk.LEFT, padx=4)
        tk.Button(bar, text="2. Загрузить nhl_results.zip", command=self.import_zip).pack(side=tk.LEFT, padx=4)
        tk.Button(bar, text="Сбросить всё", bg="#4f545c", fg="white", command=self.reset).pack(side=tk.RIGHT)

        ttk.Style().theme_use("clam")
        self.nb = ttk.Notebook(self.root)
        self.nb.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)

        t1 = tk.Frame(self.nb, bg="#1e2124", padx=15, pady=15)
        self.nb.add(t1, text=" 1. Основная команда ")
        self.main_blk = NHLTeamBlockWidget(t1, "ОСНОВНАЯ КОМАНДА (5 игр)", "#ff6b6b", self.status_var.set, "main", self.win_n.get)
        self.main_blk.pack(fill=tk.X)

        t2 = tk.Frame(self.nb, bg="#1e2124")
        self.nb.add(t2, text=" 2. Пять команд сравнения ")
        cv = tk.Canvas(t2, bg="#1e2124", highlightthickness=0)
        sb = ttk.Scrollbar(t2, orient="vertical", command=cv.yview)
        gf = tk.Frame(cv, bg="#1e2124", padx=10, pady=10)
        gf.bind("<Configure>", lambda _e: cv.configure(scrollregion=cv.bbox("all")))
        cw = cv.create_window((0, 0), window=gf, anchor="nw")
        cv.bind("<Configure>", lambda e: cv.itemconfigure(cw, width=e.width))
        cv.configure(yscrollcommand=sb.set)
        cv.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.root.bind_all("<MouseWheel>", lambda e: cv.yview_scroll(int(-1 * (e.delta / 120)), "units") if self.nb.index(self.nb.select()) == 1 else None)

        self.cands = []
        for i in range(5):
            r, c = divmod(i, 2)
            b = NHLTeamBlockWidget(gf, f"Команда сравнения {i + 1}", "#4dabf7", self.status_var.set, f"cand_{i + 1}", self.win_n.get)
            b.grid(row=r, column=c, padx=6, pady=4, sticky="nsew")
            self.cands.append(b)
        gf.columnconfigure(0, weight=1)
        gf.columnconfigure(1, weight=1)

        t3 = tk.Frame(self.nb, bg="#1e2124", padx=10, pady=10)
        self.nb.add(t3, text=" 3. Отчёт и сравнение ")
        cb = tk.Frame(t3, bg="#1e2124")
        cb.pack(fill=tk.X, pady=(0, 8))
        tk.Button(cb, text="▶ ЗАПУСТИТЬ СРАВНЕНИЕ NHL", bg="#5865f2", fg="white", font=("Arial", 10, "bold"), padx=14, pady=5, command=self.run_cmp).pack(side=tk.LEFT)
        self.btn_exp = tk.Button(cb, text="💾 Сохранить Excel и CSV", bg="#3ba55c", fg="white", font=("Arial", 9, "bold"), padx=12, pady=5, state=tk.DISABLED, command=self.export_xls)
        self.btn_exp.pack(side=tk.LEFT, padx=10)
        tk.Button(
            cb,
            text="⚖ Сравнить 2 отчёта NHL (Команда А vs Команда Б)",
            bg="#faa61a",
            fg="#18191c",
            font=("Arial", 9, "bold"),
            padx=12,
            pady=5,
            command=self.compare_two_reports,
        ).pack(side=tk.LEFT, padx=4)

        cols = ("m", "d", "c", "cd", "hm", "st", "sb")
        self.tree = ttk.Treeview(t3, columns=cols, show="headings", height=18)
        for col, txt, w in [("m", "Команда / Аналог", 280), ("d", "Дата", 105), ("c", "Статистика / Совпадения", 320), ("cd", "Отдых / Детали", 170), ("hm", "Карта (%)", 100), ("st", "Темп (%)", 100), ("sb", "Стабильность", 120)]:
            self.tree.heading(col, text=txt)
            self.tree.column(col, width=w)
        self.tree.pack(fill=tk.BOTH, expand=True)
        memo = (
            "СПРАВКА NHL (порог вывода: >= 70%):\n"
            "• ДоляБр (SOG%) — контроль территории по броскам в створ (аналог владения шайбой); Броски (SOG) — броски в створ ворот (без пустых ворот).\n"
            "• Хит (Hits) и Блок (Blocks) — силовое давление (форчек) и плотность блокировки бросков в обороне.\n"
            "• [B2B] (Back-to-Back, отдых 0д) — спаренный матч на следующий день (учтена поправка на усталость); М1..М5/М7 — матчи серии от свежего к раннему."
        )
        tk.Label(t3, text=memo, justify=tk.LEFT, bg="#1e2124", fg="#dcddde", font=("Arial", 8)).pack(side=tk.BOTTOM, fill=tk.X, pady=(6, 2))


    def _mode(self):
        n = self.win_n.get()
        self.main_blk.config(text=f" ОСНОВНАЯ КОМАНДА ({n} игр) ")

    def export_json(self):
        n = self.win_n.get()
        if len(self.main_blk.matches_data) != n:
            messagebox.showwarning("Ошибка", f"Распознайте {n} ссылок основной команды.")
            return
        ms = [{"slot_id": b.slot_id, "match_idx": i, "team": m["team"], "opponent": m["opponent"], "date": m["date"], "url": m["url"]} for b in [self.main_blk, *self.cands] if b.matches_data for i, m in enumerate(b.matches_data, 1)]
        p = filedialog.asksaveasfilename(defaultextension=".json", initialfile="nhl_task.json", filetypes=[("JSON", "*.json")])
        if p:
            with open(p, "w", encoding="utf-8") as f:
                json.dump({"matches": ms}, f, ensure_ascii=False, indent=2)
            self.status_var.set(f"Сохранено: {p}")

    def import_zip(self):
        zp = filedialog.askopenfilename(filetypes=[("ZIP", "*.zip")])
        if not zp:
            return
        with ZipFile(zp) as arc:
            man = json.loads(arc.read("manifest.json").decode("utf-8")) if "manifest.json" in arc.namelist() else {}
            meta = {(str(x["slot_id"]), int(x["match_idx"])): x for x in man.get("matches", [])}
            slots = {"main": self.main_blk, **{b.slot_id: b for b in self.cands}}
            for fn in arc.namelist():
                m = re.fullmatch(r"(?:.*/)?(main|cand_[1-5])_([1-7])\.csv", fn, flags=re.I)
                if not m:
                    continue
                sid, midx = m.group(1).lower(), int(m.group(2))
                blk = slots[sid]
                mt = meta.get((sid, midx), {})
                ex = blk.matches_data[midx - 1] if len(blk.matches_data) >= midx else {}
                df = pd.read_csv(arc.open(fn), sep=";")
                dt = ex.get("date") if ex.get("manual_date") else mt.get("date", ex.get("date", ""))
                obj = {"team": mt.get("team", ex.get("team", blk.team_name)), "opponent": mt.get("opponent", ex.get("opponent", "")), "date": dt, "url": mt.get("url", ""), "df": df, "sig": build_nhl_match_signature(df), "manual_date": bool(ex.get("manual_date", False))}
                while len(blk.matches_data) < midx:
                    blk.matches_data.append({})
                blk.matches_data[midx - 1] = obj
                if obj["team"]:
                    blk.team_name = obj["team"]
            for b in slots.values():
                b._render()
        self.status_var.set("Архив NHL загружен.")

    def _fmt(self, r):
        return f"ДоляБр:{r.get('sog_share', 50):.0f}% | Броски:{r.get('sog_for', 30)} | Хит:{r.get('hits', 20)} | Блок:{r.get('blocks', 14)}"

    def run_cmp(self):
        n = self.win_n.get()
        if len(self.main_blk.matches_data) < n or any(m.get("sig") is None for m in self.main_blk.matches_data[:n]):
            messagebox.showwarning("Нет данных", f"Загрузите {n} игр основной команды.")
            return
        self.main_blk.update_stability()
        for b in self.cands:
            b.update_stability()
        cs = [m for b in self.cands for m in b.matches_data if m.get("sig") is not None]
        for it in self.tree.get_children():
            self.tree.delete(it)
        self.export_rows = []
        smap = {}

        for i, mm in enumerate(self.main_blk.matches_data[:n], 1):
            st = self._fmt((mm.get("sig") or {}).get("raw_info", {}))
            rst = "B2B (0д)" if mm.get("is_b2b") else (f"отдых {mm['rest_days']}д" if mm.get("rest_days") is not None else "")
            pid = self.tree.insert("", tk.END, open=True, values=(f"{mm['team']} vs {mm['opponent']} (М{i})", mm["date"], st, rst, "", "", f"{mm.get('match_stability', 100)}%"))
            self.export_rows.append({"Команда": mm["team"], "Дата": mm["date"], "Детали": st, "Отдых": rst, "Совпадение": "", "Карта": "", "Темп": ""})
            sc = sorted(((*compute_nhl_similarity(mm["sig"], c["sig"], mm.get("match_stability", 100), c.get("match_stability", 100), mm.get("trend_delta", 0), c.get("trend_delta", 0)), c) for c in cs), key=lambda x: x[0], reverse=True)
            for rk, (tot, hm, stp, c) in enumerate([x for x in sc if x[0] >= NHL_SIMILARITY_THRESHOLD], 1):
                self.tree.insert(pid, tk.END, values=(f"↳ #{rk}: {tot}%", mm["date"], f"{c['team']} (vs {c['opponent']})", c["date"], f"{hm}%", f"{stp}%", f"{c.get('match_stability', 100)}%"))
                self.export_rows.append({"Команда": c["team"], "Дата": c["date"], "Детали": f"к М{i}", "Отдых": "", "Совпадение": tot, "Карта": hm, "Темп": stp})
                smap.setdefault(id(c), {"c": c, "h": []})["h"].append((i, tot, hm, stp))

        psum = self.tree.insert("", tk.END, open=True, values=("🏆 ИТОГОВЫЙ РЕЙТИНГ NHL", f"Серия {n} игр", "Совпадения >= 70%", "", "", "", f"{self.main_blk.stability_score}%"))
        for ent in sorted(smap.values(), key=lambda e: max(x[1] for x in e["h"]), reverse=True):
            c = ent["c"]
            hs = " | ".join(f"М{x[0]}:{x[1]}%" for x in sorted(ent["h"], key=lambda z: z[0]))
            best = max(ent["h"], key=lambda z: z[1])
            self.tree.insert(psum, tk.END, values=(f"  ↳ {c['team']} (vs {c['opponent']})", c["date"], hs, self._fmt((c.get("sig") or {}).get("raw_info", {})), f"{best[2]}%", f"{best[3]}%", f"{c.get('match_stability', 100)}%"))
            self.export_rows.append({"Команда": f"ИТОГ: {c['team']}", "Дата": c["date"], "Детали": hs, "Отдых": f"{len(ent['h'])}/{n}", "Совпадение": best[1], "Карта": best[2], "Темп": best[3]})
        self.btn_exp.config(state=tk.NORMAL)
    def export_xls(self):
        if not self.export_rows:
            return
        fm = self.main_blk.matches_data[0]
        safe_team = re.sub(r'[<>:"/\\|?*]+', "_", fm["team"]).strip(" .")
        safe_date = re.sub(r'[<>:"/\\|?*]+', "_", fm["date"]).strip(" .")
        default_name = f"NHL_{safe_team}_{safe_date}.xlsx"

        p = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[("Excel", "*.xlsx")],
        )
        if p:
            df = pd.DataFrame(self.export_rows)
            df.to_excel(p, index=False)
            df.to_csv(
                os.path.splitext(p)[0] + ".csv",
                index=False,
                sep=";",
                encoding="cp1251",
                errors="replace",
            )
            messagebox.showinfo(
                "Готово",
                f"Сохранены файлы:\n{p}\n{os.path.splitext(p)[0] + '.csv'}",
            )

    def reset(self):
        self.main_blk.clear_all()
        for b in self.cands:
            b.clear_all()
        for it in self.tree.get_children():
            self.tree.delete(it)
        self.export_rows = []
        self.btn_exp.config(state=tk.DISABLED)

    def _parse_nhl_csv(self, path):
        df = None
        for enc in ("cp1251", "utf-8-sig", "utf-8"):
            try:
                df = pd.read_csv(path, sep=";", encoding=enc, dtype=str, keep_default_na=False)
                break
            except Exception:
                continue
        if df is None or df.empty:
            raise ValueError(f"Не удалось прочитать файл {os.path.basename(path)}")

        rep = {
            "team": "",
            "matches": [],
            "analogs": [],
            "share": 50.0,
            "sog": 30.0,
            "hits": 20.0,
            "blocks": 14.0,
            "stab": "",
        }
        in_summary = False
        cur_match = None

        for _, r in df.iterrows():
            v = [str(x).strip() for x in r.tolist()]
            if len(v) < 7 or not any(v):
                continue
            c0, c1, c2, c3, c4, c5, c6 = v[0], v[1], v[2], v[3], v[4], v[5], v[6]

            if "ИТОГОВЫЙ РЕЙТИНГ NHL" in c0:
                in_summary = True
                if c6:
                    rep["stab"] = c6
                continue

            if in_summary and c0.startswith("ИТОГ:"):
                an_name = c0.replace("ИТОГ:", "").strip()
                rep["analogs"].append({
                    "team": an_name,
                    "date": c1,
                    "hits_str": c2,
                    "count_str": c3,
                    "total_pct": float(c4.replace(",", ".")) if c4 else 0.0,
                    "hm_pct": float(c5.replace(",", ".")) if c5 else 0.0,
                    "stat_pct": float(c6.replace(",", ".")) if c6 else 0.0,
                })
                continue

            if not in_summary and "ДоляБр:" in c2:
                if not rep["team"]:
                    rep["team"] = c0
                sh_m = re.search(r"ДоляБр:(\d+)", c2)
                sg_m = re.search(r"Броски:(\d+)", c2)
                ht_m = re.search(r"Хит:(\d+)", c2)
                bl_m = re.search(r"Блок:(\d+)", c2)
                cur_match = {
                    "idx": len(rep["matches"]) + 1,
                    "team": c0,
                    "date": c1,
                    "stats": c2,
                    "rest": c3,
                    "share": float(sh_m.group(1)) if sh_m else 50.0,
                    "sog": float(sg_m.group(1)) if sg_m else 30.0,
                    "hits": float(ht_m.group(1)) if ht_m else 20.0,
                    "blocks": float(bl_m.group(1)) if bl_m else 14.0,
                    "top_analogs": [],
                }
                rep["matches"].append(cur_match)
                continue

            if not in_summary and cur_match is not None and c2.startswith("к М"):
                cur_match["top_analogs"].append(f"{c0} ({c4}%)")

        if rep["matches"]:
            n = len(rep["matches"])
            rep["share"] = round(sum(m["share"] for m in rep["matches"]) / n, 1)
            rep["sog"] = round(sum(m["sog"] for m in rep["matches"]) / n, 1)
            rep["hits"] = round(sum(m["hits"] for m in rep["matches"]) / n, 1)
            rep["blocks"] = round(sum(m["blocks"] for m in rep["matches"]) / n, 1)

        if not rep["team"]:
            raise ValueError("В CSV не найдена основная команда NHL.")
        return rep

    def _describe_nhl_match(self, m):
        if m["share"] >= 54.0 and m["sog"] >= 32:
            style = "агрессивный атакующий контроль и давление по броскам"
        elif m["share"] <= 44.0:
            style = "игра вторым номером от обороны и контратак"
        else:
            style = "сбалансированный темп на встречных курсах"

        phys = "высокая силовая жёсткость и плотность блоков" if (m["hits"] + m["blocks"]) >= 36 else "умеренная контактная борьба"
        b2b = " [ВНИМАНИЕ: спаренный матч B2B без отдыха!]" if "B2B" in m["rest"] else ""
        return f"{m['stats']} ({m['rest'] or 'плановый отдых'}) — {style}, {phys}.{b2b}"

    def _describe_nhl_analog(self, an):
        diff = an["stat_pct"] - an["hm_pct"]
        if diff > 5.0:
            nature = "схожесть за счёт темпа, бросковой активности и силовой борьбы"
        elif diff < -5.0:
            nature = "схожесть за счёт зон бросков на льду"
        else:
            nature = "равное совпадение и по картам бросков, и по темпу"
        return f"Совпадения {an['count_str']} ({an['hits_str']}) | Карта {an['hm_pct']:.1f}%, Темп {an['stat_pct']:.1f}% — {nature}"

    def compare_two_reports(self):
        pa = filedialog.askopenfilename(title="Выберите CSV-отчёт NHL Команды А", filetypes=[("CSV files", "*.csv")])
        if not pa:
            return
        pb = filedialog.askopenfilename(title="Выберите CSV-отчёт NHL Команды Б", filetypes=[("CSV files", "*.csv")])
        if not pb:
            return
        try:
            ra, rb = self._parse_nhl_csv(pa), self._parse_nhl_csv(pb)
        except Exception as err:
            messagebox.showerror("Ошибка чтения отчётов NHL", str(err))
            return

        win = tk.Toplevel(self.root)
        win.title(f"Итоговое сравнение NHL: {ra['team']} vs {rb['team']}")
        win.geometry("1260x760")
        win.configure(bg="#18191c")

        top = tk.Frame(win, bg="#202225", padx=12, pady=8)
        top.pack(fill=tk.X)
        tk.Label(
            top,
            text=f"🏒 ИТОГОВОЕ ТАКТИЧЕСКОЕ СРАВНЕНИЕ NHL: {ra['team'].upper()}  vs  {rb['team'].upper()}",
            bg="#202225",
            fg="#faa61a",
            font=("Arial", 11, "bold"),
        ).pack(side=tk.LEFT)

        rows_out = []
        def save_cmp():
            sa = re.sub(r'[<>:"/\\|?*]+', "_", ra["team"]).strip(" .")
            sb = re.sub(r'[<>:"/\\|?*]+', "_", rb["team"]).strip(" .")
            xp = filedialog.asksaveasfilename(
                parent=win,
                defaultextension=".xlsx",
                initialfile=f"NHL_Compare_{sa}_vs_{sb}.xlsx",
                filetypes=[("Excel", "*.xlsx")],
            )
            if xp:
                dfc = pd.DataFrame(rows_out)
                dfc.to_excel(xp, index=False)
                dfc.to_csv(os.path.splitext(xp)[0] + ".csv", index=False, sep=";", encoding="cp1251", errors="replace")
                messagebox.showinfo("Сохранено", f"Итоговое сравнение сохранено:\n{xp}", parent=win)

        tk.Button(top, text="💾 Сохранить сравнение в Excel и CSV", bg="#3ba55c", fg="white", font=("Arial", 9, "bold"), command=save_cmp).pack(side=tk.RIGHT)

        frm = tk.Frame(win, bg="#282b30")
        frm.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        tr = ttk.Treeview(frm, columns=("sec", "ca", "cb", "nt"), show="headings", height=24)
        vsb = ttk.Scrollbar(frm, orient="vertical", command=tr.yview)
        tr.configure(yscrollcommand=vsb.set)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        tr.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        tr.heading("sec", text="Блок / Показатель / Матч")
        tr.heading("ca", text=f"Команда А: {ra['team']}")
        tr.heading("cb", text=f"Команда Б: {rb['team']}")
        tr.heading("nt", text="Разница / Аналитическое пояснение")
        tr.column("sec", width=230, anchor="w")
        tr.column("ca", width=360, anchor="w")
        tr.column("cb", width=360, anchor="w")
        tr.column("nt", width=270, anchor="w")

        def add(sec, va, vb, nt=""):
            tr.insert("", tk.END, values=(sec, va, vb, nt))
            rows_out.append({"Блок / Показатель": sec, f"Команда А ({ra['team']})": va, f"Команда Б ({rb['team']})": vb, "Разница / Пояснение": nt})

        add(f"=== 1. МАТЧИ СЕРИИ: {ra['team'].upper()} ===", "", "", "Поматчевый разбор каждого тура")
        for m in ra["matches"]:
            an_txt = ", ".join(m["top_analogs"][:2]) if m["top_analogs"] else "нет аналогов >=70%"
            add(f"{ra['team']} — М{m['idx']} ({m['date']})", self._describe_nhl_match(m), "—", f"Близкие аналоги: {an_txt}")

        add(f"=== 2. МАТЧИ СЕРИИ: {rb['team'].upper()} ===", "", "", "Поматчевый разбор каждого тура")
        for m in rb["matches"]:
            an_txt = ", ".join(m["top_analogs"][:2]) if m["top_analogs"] else "нет аналогов >=70%"
            add(f"{rb['team']} — М{m['idx']} ({m['date']})", "—", self._describe_nhl_match(m), f"Близкие аналоги: {an_txt}")

        add("=== 3. ИТОГОВЫЕ КОМАНДЫ-АНАЛОГИ (ПОМАТЧЕВО) ===", "", "", "Природа схожести эталонов")
        for an in ra["analogs"]:
            add(f"Аналог {ra['team']}: {an['team']} ({an['date']})", self._describe_nhl_analog(an), "—", f"Итоговое совпадение: {an['total_pct']:.1f}%")
        for an in rb["analogs"]:
            add(f"Аналог {rb['team']}: {an['team']} ({an['date']})", "—", self._describe_nhl_analog(an), f"Итоговое совпадение: {an['total_pct']:.1f}%")

        add("=== 4. ИТОГОВЫЕ СРЕДНИЕ И ТЕКСТОВЫЙ ВЫВОД ===", "", "", "Сводка по всей серии")
        add("Средняя доля бросков (SOG%)", f"{ra['share']:.1f}%", f"{rb['share']:.1f}%", f"Перевес по контролю шайбы у {ra['team'] if ra['share'] >= rb['share'] else rb['team']} (+{abs(ra['share'] - rb['share']):.1f}%)")
        add("Средние броски в створ за игру", f"{ra['sog']:.1f}", f"{rb['sog']:.1f}", f"Выше бросковая активность у {ra['team'] if ra['sog'] >= rb['sog'] else rb['team']} (+{abs(ra['sog'] - rb['sog']):.1f} бр.)")
        add("Силовые приёмы (Hits) за игру", f"{ra['hits']:.1f}", f"{rb['hits']:.1f}", f"Жёстче играет в тело {ra['team'] if ra['hits'] >= rb['hits'] else rb['team']}")
        add("Блокированные броски за игру", f"{ra['blocks']:.1f}", f"{rb['blocks']:.1f}", f"Плотнее блокирует броски {ra['team'] if ra['blocks'] >= rb['blocks'] else rb['team']}")
        add("Общая стабильность серии", ra["stab"], rb["stab"], f"Найдено аналогов >=70%: {len(ra['analogs'])} у {ra['team']} против {len(rb['analogs'])} у {rb['team']}")

        b2b_a = sum(1 for m in ra["matches"] if "B2B" in m["rest"])
        b2b_b = sum(1 for m in rb["matches"] if "B2B" in m["rest"])
        common = sorted({a["team"] for a in ra["analogs"]}.intersection({b["team"] for b in rb["analogs"]}))
        add(
            "ТЕКСТОВЫЙ ВЫВОД ПО СТОЛКНОВЕНИЮ",
            f"Усталость B2B в серии: {b2b_a} игр(ы)",
            f"Усталость B2B в серии: {b2b_b} игр(ы)",
            f"Общие тактические аналоги: {', '.join(common) if common else 'нет (разные игровые модели)'}",
        )

if __name__ == "__main__":
    root = tk.Tk()
    app = NHLTacticsApp(root)
    root.mainloop()
