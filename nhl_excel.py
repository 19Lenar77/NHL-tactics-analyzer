import html
import math
import os
import re
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd

def save_nhl_reports(df, base_path, sheet_name="Сравнение_NHL", row_roles=None):
    clean_base = re.sub(r"\.(cls|xls|xlsx|csv)$", "", str(base_path), flags=re.I)
    xls_path = clean_base + ".xls"
    xlsx_path = clean_base + ".xlsx"
    csv_path = clean_base + ".csv"

    bg_map = {
        "section": "#334155",
        "team_a": "#FFF9DB",
        "team_b": "#EBFBEE",
        "verdict": "#E7F5FF",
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

    col_w = [260, 330, 330, 440]
    for idx, (_, row) in enumerate(df.iterrows()):
        role = row_roles[idx] if (row_roles and idx < len(row_roles)) else "norm"
        bg = bg_map.get(role, "#FFFFFF")
        color = "#FFFFFF" if role == "section" else "#111827"
        weight = "bold" if role in ("section", "verdict") else "normal"
        out.append("<tr>")
        for c_i, val in enumerate(row.tolist()):
            txt = html.escape(str(val if val is not None else "")).replace("\n", "&#10;")
            w_attr = f' width="{col_w[c_i]}"' if c_i < len(col_w) else ""
            out.append(f'<td{w_attr} style="background-color:{bg}; color:{color}; font-weight:{weight};">{txt}</td>')
        out.append("</tr>")
    out.append("</table></body></html>")
    with open(xls_path, "w", encoding="utf-8-sig") as f:
        f.write("".join(out))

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
        }
        ws.freeze_panes = "A2"
        ws.row_dimensions[1].height = 28
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=1, column=c)
            cell.fill = PatternFill("solid", fgColor="1F2937")
            cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border

        for r in range(2, ws.max_row + 1):
            role = row_roles[r - 2] if (row_roles and (r - 2) < len(row_roles)) else "norm"
            rf = fills.get(role)
            fnt = Font(name="Calibri", size=10, bold=(role in ("section", "verdict")), color=("FFFFFF" if role == "section" else "111827"))
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(row=r, column=c)
                if rf:
                    cell.fill = rf
                cell.font = fnt
                cell.border = border
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

        widths = {}
        for c in range(1, ws.max_column + 1):
            col_let = openpyxl.utils.get_column_letter(c)
            mx = len(str(ws.cell(row=1, column=c).value or "")) + 4
            for r in range(2, ws.max_row + 1):
                for line in str(ws.cell(row=r, column=c).value or "").split("\n"):
                    mx = max(mx, min(len(line) + 3, 58))
            widths[c] = max(18, min(mx, 58))
            ws.column_dimensions[col_let].width = widths[c]

        for r in range(2, ws.max_row + 1):
            role = row_roles[r - 2] if (row_roles and (r - 2) < len(row_roles)) else "norm"
            if role == "section":
                ws.row_dimensions[r].height = 24
                continue
            lines = 1
            for c in range(1, ws.max_column + 1):
                w = max(widths.get(c, 22) - 3, 12)
                val = str(ws.cell(row=r, column=c).value or "")
                lines = max(lines, sum(max(1, math.ceil(len(p) / w)) for p in val.split("\n")))
            ws.row_dimensions[r].height = max(22, lines * 15 + 6)

    df.to_csv(csv_path, index=False, sep=";", encoding="cp1251", errors="replace")
    return xls_path, xlsx_path, csv_path
def _parse_any_nhl_csv(path):
    df = None
    for enc in ("cp1251", "utf-8-sig", "utf-8"):
        try:
            df = pd.read_csv(path, sep=";", encoding=enc, dtype=str, keep_default_na=False)
            break
        except Exception:
            continue
    if df is None or df.empty:
        raise ValueError(f"Не удалось прочитать файл {os.path.basename(path)}")

    rep = {"team": "", "matches": [], "pairs": [], "share": 50.0, "sog": 30.0, "hits": 20.0, "blocks": 14.0, "stab": "—"}
    cur_match = None

    for _, r in df.iterrows():
        v = [str(x).strip() for x in r.tolist()]
        if len(v) < 7 or not any(v):
            continue
        c0, c1, c2, c3, c4, c5, c6 = v[0], v[1], v[2], v[3], v[4], v[5], v[6]

        if "ИТОГОВЫЙ РЕЙТИНГ NHL" in c0:
            if c6:
                rep["stab"] = c6
            break

        if "ДоляБр:" in c2:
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
                "hits_list": [],
            }
            rep["matches"].append(cur_match)
            continue

        if cur_match is not None and c2.startswith("к М"):
            tot_v = float(c4.replace("%", "").replace(",", ".")) if c4 else 0.0
            hm_v = float(c5.replace("%", "").replace(",", ".")) if c5 else 0.0
            st_v = float(c6.replace("%", "").replace(",", ".")) if c6 else 0.0
            diff = st_v - hm_v
            nat = "схожесть за счёт темпа и силовой борьбы" if diff > 5.0 else ("схожесть за счёт зон бросков на льду" if diff < -5.0 else "равное совпадение и по картам бросков, и по темпу")
            hit_obj = {
                "m_idx": cur_match["idx"],
                "m_date": cur_match["date"],
                "an_team": c0,
                "an_date": c1,
                "tot": tot_v,
                "hm": hm_v,
                "st": st_v,
                "nature": nat,
            }
            cur_match["hits_list"].append(hit_obj)
            rep["pairs"].append(hit_obj)

    if rep["matches"]:
        n = len(rep["matches"])
        rep["share"] = round(sum(m["share"] for m in rep["matches"]) / n, 1)
        rep["sog"] = round(sum(m["sog"] for m in rep["matches"]) / n, 1)
        rep["hits"] = round(sum(m["hits"] for m in rep["matches"]) / n, 1)
        rep["blocks"] = round(sum(m["blocks"] for m in rep["matches"]) / n, 1)
    if not rep["team"]:
        raise ValueError("В CSV не найдена основная команда NHL.")
    return rep
def open_nhl_compare_dialog(app):
    pa = filedialog.askopenfilename(title="Выберите CSV-отчёт NHL Команды А", filetypes=[("CSV files", "*.csv")])
    if not pa:
        return
    pb = filedialog.askopenfilename(title="Выберите CSV-отчёт NHL Команды Б", filetypes=[("CSV files", "*.csv")])
    if not pb:
        return

    try:
        ra = _parse_any_nhl_csv(pa)
        rb = _parse_any_nhl_csv(pb)
    except Exception as err:
        messagebox.showerror("Ошибка чтения отчётов NHL", str(err))
        return

    win = tk.Toplevel(app.root)
    win.title(f"Итоговое сравнение NHL: {ra['team']} vs {rb['team']}")
    sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
    win.geometry(f"{min(1260, int(sw * 0.94))}x{min(780, int(sh * 0.88))}")
    win.configure(bg="#18191c")

    top = tk.Frame(win, bg="#202225", padx=12, pady=8)
    top.pack(fill=tk.X)
    tk.Label(top, text=f"🏒 ТАКТИЧЕСКОЕ СРАВНЕНИЕ NHL: {ra['team'].upper()}  vs  {rb['team'].upper()}", bg="#202225", fg="#faa61a", font=("Arial", 11, "bold")).pack(side=tk.LEFT)

    rows_out, roles_out = [], []

    def save_cmp():
        sa = re.sub(r'[<>:"/\\|?*]+', "_", ra["team"]).strip(" .")
        sb = re.sub(r'[<>:"/\\|?*]+', "_", rb["team"]).strip(" .")
        xp = filedialog.asksaveasfilename(parent=win, title="Сохранить сравнение NHL (Excel 2003 .xls + .xlsx + .csv)", defaultextension=".xls", initialfile=f"NHL_Compare_{sa}_vs_{sb}.xls", filetypes=[("Excel 2003 (*.xls)", "*.xls"), ("Excel (*.xlsx)", "*.xlsx")])
        if not xp:
            return
        try:
            xls_f, xlsx_f, _ = save_nhl_reports(pd.DataFrame(rows_out), xp, row_roles=roles_out)
            messagebox.showinfo("Сохранено", f"Файлы сохранены:\n{xls_f} (Excel 2003)\n{xlsx_f}", parent=win)
        except Exception as e:
            messagebox.showerror("Ошибка сохранения", str(e), parent=win)

    tk.Button(top, text="💾 Сохранить в Excel 2003 (.xls) и .xlsx", bg="#3ba55c", fg="white", font=("Arial", 9, "bold"), padx=12, pady=4, command=save_cmp).pack(side=tk.RIGHT)

    frm = tk.Frame(win, bg="#282b30")
    frm.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
    tr = ttk.Treeview(frm, columns=("sec", "ca", "cb", "nt"), show="headings", height=24)
    vsb = ttk.Scrollbar(frm, orient="vertical", command=tr.yview)
    hsb = ttk.Scrollbar(frm, orient="horizontal", command=tr.xview)
    tr.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
    tr.grid(row=0, column=0, sticky="nsew")
    vsb.grid(row=0, column=1, sticky="ns")
    hsb.grid(row=1, column=0, sticky="ew")
    frm.rowconfigure(0, weight=1)
    frm.columnconfigure(0, weight=1)

    tr.heading("sec", text="Блок / Показатель (с датами матчей)")
    tr.heading("ca", text=f"Команда А: {ra['team']}")
    tr.heading("cb", text=f"Команда Б: {rb['team']}")
    tr.heading("nt", text="Фактическая статистика эталонов (с датами) / Пояснение")
    tr.column("sec", width=270, anchor="w")
    tr.column("ca", width=330, anchor="w")
    tr.column("cb", width=330, anchor="w")
    tr.column("nt", width=380, anchor="w")

    def add(sec, va, vb, nt="", role="norm"):
        tr.insert("", tk.END, values=(sec.replace("\n", " "), va.replace("\n", " | "), vb.replace("\n", " | "), nt.replace("\n", " | ")))
        rows_out.append({"Блок / Показатель": sec, f"Команда А ({ra['team']})": va, f"Команда Б ({rb['team']})": vb, "Фактическая статистика эталонов / Пояснение": nt})
        roles_out.append(role)

    def _fmt_hits(m):
        if not m["hits_list"]:
            return f"На дату {m['date']}: аналогов >= 70% нет"
        lines = []
        for h in m["hits_list"][:2]:
            lines.append(f"{h['an_team']} ({h['an_date']} — {h['tot']:.1f}%): Карта {h['hm']:.1f}%, Темп {h['st']:.1f}% — {h['nature']}.")
        return "\n".join(lines)

    dates_a = " — ".join(m["date"] for m in ra["matches"] if m.get("date"))
    dates_b = " — ".join(m["date"] for m in rb["matches"] if m.get("date"))

    add(f"=== 1. МАТЧИ СЕРИИ: {ra['team'].upper()} ({dates_a}) ===", "", "", "Поматчевый разбор и фактический стиль близких эталонов", "section")
    for m in ra["matches"]:
        add(f"{ra['team']} — М{m['idx']} ({m['date']})", app._describe_nhl_match(m), "—", _fmt_hits(m), "team_a")

    add(f"=== 2. МАТЧИ СЕРИИ: {rb['team'].upper()} ({dates_b}) ===", "", "", "Поматчевый разбор и фактический стиль близких эталонов", "section")
    for m in rb["matches"]:
        add(f"{rb['team']} — М{m['idx']} ({m['date']})", "—", app._describe_nhl_match(m), _fmt_hits(m), "team_b")

    add("=== 3. ПОМАТЧЕВЫЕ ПАРЫ С ЭТАЛОНАМИ (1 МАТЧ ОСНОВНОЙ КОМАНДЫ ↔ 1 МАТЧ ЭТАЛОНА) ===", "", "", "Точное совпадение и природа схожести эталона", "section")
    for p in ra["pairs"]:
        fn = f"Совпадение М{p['m_idx']} ({p['m_date']}) с {p['an_team']} ({p['an_date']}): {p['tot']:.1f}% | Карта {p['hm']:.1f}%, Темп {p['st']:.1f}% — {p['nature']}"
        add(f"Аналог {ra['team']} ({p['m_date']}): {p['an_team']} ({p['an_date']})", f"Матч М{p['m_idx']} ({p['m_date']}) ~ {p['tot']:.1f}% | {p['nature']}", "—", fn, "team_a")
    for p in rb["pairs"]:
        fn = f"Совпадение М{p['m_idx']} ({p['m_date']}) с {p['an_team']} ({p['an_date']}): {p['tot']:.1f}% | Карта {p['hm']:.1f}%, Темп {p['st']:.1f}% — {p['nature']}"
        add(f"Аналог {rb['team']} ({p['m_date']}): {p['an_team']} ({p['an_date']})", "—", f"Матч М{p['m_idx']} ({p['m_date']}) ~ {p['tot']:.1f}% | {p['nature']}", fn, "team_b")

    add("=== 4. ИТОГОВЫЕ СРЕДНИЕ И СЦЕНАРНЫЙ ВЫВОД ===", "", "", f"Серия {ra['team']} ({dates_a}) vs {rb['team']} ({dates_b})", "section")
    add("Средняя доля бросков (SOG%)", f"{ra['share']:.1f}%", f"{rb['share']:.1f}%", f"Перевес по контролю шайбы у {ra['team'] if ra['share'] >= rb['share'] else rb['team']} (+{abs(ra['share'] - rb['share']):.1f}%)", "verdict")
    add("Средние броски в створ за игру", f"{ra['sog']:.1f} бр.", f"{rb['sog']:.1f} бр.", f"Выше бросковая активность у {ra['team'] if ra['sog'] >= rb['sog'] else rb['team']} (+{abs(ra['sog'] - rb['sog']):.1f} бр.)", "verdict")
    add("Силовые приёмы (Hits) за игру", f"{ra['hits']:.1f} хит.", f"{rb['hits']:.1f} хит.", f"Жёстче играет в тело {ra['team'] if ra['hits'] >= rb['hits'] else rb['team']}", "verdict")
    add("Блокированные броски за игру", f"{ra['blocks']:.1f} блок.", f"{rb['blocks']:.1f} блок.", f"Плотнее блокирует броски {ra['team'] if ra['blocks'] >= rb['blocks'] else rb['team']}", "verdict")
    add("Общая стабильность серии", ra["stab"], rb["stab"], f"Поматчевых совпадений >=70%: {len(ra['pairs'])} у {ra['team']} ({dates_a}) против {len(rb['pairs'])} у {rb['team']} ({dates_b})", "verdict")

    b2b_a = sum(1 for m in ra["matches"] if "B2B" in m["rest"])
    b2b_b = sum(1 for m in rb["matches"] if "B2B" in m["rest"])
    tot_sog = round(ra["sog"] + rb["sog"], 1)
    tot_blk = round(ra["blocks"] + rb["blocks"], 1)
    pace = "Открытый атакующий хоккей (повышенный темп и потенциал тотала)" if (tot_sog >= 61 and tot_blk <= 28) else ("Вязкая закрытая игра (склонность к низовому матчу)" if (tot_sog <= 54 or tot_blk >= 33) else "Сбалансированный темп (исход решат спецбригады и реализация)")
    common = sorted({p["an_team"] for p in ra["pairs"]}.intersection({p["an_team"] for p in rb["pairs"]}))
    add("ВЫВОД 1: Ожидаемый темп игры", f"Броски: {ra['sog']:.1f} бр. | Блоки: {ra['blocks']:.1f} блок.", f"Броски: {rb['sog']:.1f} бр. | Блоки: {rb['blocks']:.1f} блок.", f"Сумма бросков {tot_sog:.1f} бр., блоков {tot_blk:.1f} блок. — {pace}", "verdict")
    add("ВЫВОД 2: Усталость B2B и общие эталоны", f"Игр B2B ({dates_a}): {b2b_a}", f"Игр B2B ({dates_b}): {b2b_b}", f"Общие тактические аналоги: {', '.join(common) if common else 'нет (разные игровые модели)'}", "verdict")
