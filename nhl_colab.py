# @title Безлимитный сбор матчей NHL (строго 60 мин. основного времени, без ОТ и буллитов)
from datetime import datetime, timedelta
import json
import os
import re
import time
import zipfile
from google.colab import drive
import pandas as pd
import requests

drive.mount("/content/drive")
CACHE_DIR = "/content/drive/MyDrive/nhl_match_cache_reg60"
os.makedirs(CACHE_DIR, exist_ok=True)

NHL_MAP = {
    "anaheim": "ANA", "utah": "UTA", "arizona": "UTA", "boston": "BOS", "buffalo": "BUF",
    "calgary": "CGY", "carolina": "CAR", "chicago": "CHI", "colorado": "COL", "columbus": "CBJ",
    "dallas": "DAL", "detroit": "DET", "edmonton": "EDM", "florida": "FLA", "los angeles": "LAK",
    "minnesota": "MIN", "montreal": "MTL", "nashville": "NSH", "new jersey": "NJD",
    "islanders": "NYI", "rangers": "NYR", "ottawa": "OTT", "philadelphia": "PHI",
    "pittsburgh": "PIT", "san jose": "SJS", "seattle": "SEA", "st louis": "STL",
    "tampa bay": "TBL", "toronto": "TOR", "vancouver": "VAN", "vegas": "VGK",
    "washington": "WSH", "winnipeg": "WPG",
}

def get_tricode(name):
    s = re.sub(r"[^a-z0-9\s]", "", str(name).lower()).strip()
    for k, v in NHL_MAP.items():
        if k in s:
            return v
    return s[:3].upper()

def fetch_nhl_game_by_date(team_name, opp_name, exact_date_str):
    t_code = get_tricode(team_name)
    o_code = get_tricode(opp_name)
    target_dt = datetime.strptime(exact_date_str.strip(), "%d.%m.%Y").date()
    nhl_api = "https://api-web.nhle." + "com/v1"
    hdrs = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}

    game_id = None
    is_home = True
    for delta in (0, -1, 1):
        check_d = (target_dt + timedelta(days=delta)).strftime("%Y-%m-%d")
        try:
            r = requests.get(f"{nhl_api}/schedule/{check_d}", headers=hdrs, timeout=12)
            if r.status_code != 200 or not r.text.strip().startswith("{"):
                continue
            data = r.json()
        except Exception:
            continue
        for day_blk in data.get("gameWeek", []):
            if day_blk.get("date") != check_d:
                continue
            for g in day_blk.get("games", []):
                h_ab = g.get("homeTeam", {}).get("abbrev", "")
                a_ab = g.get("awayTeam", {}).get("abbrev", "")
                if {h_ab, a_ab} == {t_code, o_code} and g.get("gameState") in ("OFF", "FINAL"):
                    game_id = g.get("id")
                    is_home = (h_ab == t_code)
                    break
        if game_id:
            break

    if not game_id:
        return None, f"Матч {t_code} vs {o_code} на {exact_date_str} не найден в NHL API"

    try:
        r_pbp = requests.get(f"{nhl_api}/gamecenter/{game_id}/play-by-play", headers=hdrs, timeout=15)
        if r_pbp.status_code != 200 or not r_pbp.text.strip().startswith("{"):
            return None, f"Ошибка загрузки протокола game_id={game_id}"
        pbp = r_pbp.json()
    except Exception as e:
        return None, f"Ошибка JSON протокола game_id={game_id}: {e}"

    team_id = pbp.get("homeTeam", {}).get("id") if is_home else pbp.get("awayTeam", {}).get("id")
    venue = "Дома" if is_home else "В гостях"

    sog_for, sog_against = 0, 0
    hits, blocks, pim, pp_goals, pp_opps = 0, 0, 0, 0, 0
    shot_coords = []

    for play in pbp.get("plays", []):
        # Строго основное время: периоды 1, 2, 3 (исключаем овертайм >=4 и буллиты)
        per_num = int(play.get("periodDescriptor", {}).get("number", 1))
        if per_num > 3:
            continue

        ev_type = play.get("typeDescKey", "")
        det = play.get("details", {})
        owner_id = det.get("eventOwnerTeamId")
        sit = str(play.get("situationCode", "1551"))

        # Исключаем пустые ворота
        if sit.startswith("0") or sit.endswith("0"):
            continue

        if ev_type in ("shot-on-goal", "goal"):
            if owner_id == team_id:
                sog_for += 1
            elif owner_id is not None:
                sog_against += 1

        if ev_type in ("shot-on-goal", "goal", "missed-shot") and owner_id == team_id:
            raw_x = float(det.get("xCoord", 50.0))
            raw_y = float(det.get("yCoord", 0.0))
            norm_x = min(max(abs(raw_x) * 0.6, 1.0), 59.5)
            norm_y = min(max((raw_y + 42.5) * (30.0 / 85.0), 1.0), 29.0)
            shot_coords.append((round(norm_x, 2), round(norm_y, 2)))
            if ev_type == "goal" and sit in ("1541", "1451", "1531", "1351"):
                pp_goals += 1
        elif ev_type == "hit" and owner_id == team_id:
            hits += 1
        elif ev_type == "blocked-shot" and owner_id != team_id:
            blocks += 1
        elif ev_type == "penalty":
            mins = int(det.get("duration", 2))
            if owner_id == team_id:
                pim += mins
            else:
                pp_opps += 1

    if not shot_coords:
        shot_coords = [(48.0, 15.0)]

    rows = []
    for sx, sy in shot_coords:
        rows.append([
            team_name, exact_date_str, game_id, "shot", sx, sy,
            max(sog_for, 1), max(sog_against, 1), hits, blocks, pim,
            pp_goals, max(pp_opps, 1), venue
        ])

    cols = [
        "team", "date", "game_id", "event", "field_x", "field_y",
        "sog_for", "sog_against", "hits", "blocks", "pim",
        "pp_goals", "pp_opps", "venue"
    ]
    return pd.DataFrame(rows, columns=cols), f"NHL API 60мин ({venue}, game_id={game_id})"

with open("/content/nhl_task.json", "r", encoding="utf-8") as f:
    task = json.load(f)

manifest_out = []
with zipfile.ZipFile("/content/nhl_results.zip", "w") as zf:
    for m in task["matches"]:
        key = f"{m['slot_id']}_{m['match_idx']}"
        f_date = str(m["date"]).strip()
        c_file = os.path.join(CACHE_DIR, f"{m['team']}_{m['opponent']}_{f_date.replace('.', '-')}.csv".replace(" ", "_"))
        print(f">>> {key}: {m['team']} vs {m['opponent']} ({f_date})...")

        if os.path.exists(c_file):
            df_m = pd.read_csv(c_file, sep=";")
            msg = "КЭШ 60мин (0 запросов)"
        else:
            df_m, msg = fetch_nhl_game_by_date(m["team"], m["opponent"], f_date)
            if df_m is not None:
                df_m.to_csv(c_file, index=False, sep=";")
            time.sleep(0.15)

        if df_m is not None and not df_m.empty:
            manifest_out.append(m)
            zf.writestr(f"{key}.csv", df_m.to_csv(index=False, sep=";"))
            print(f"   ✓ Готово [{msg}]")
        else:
            print(f"   ✗ Пропущено: {msg}")

    zf.writestr("manifest.json", json.dumps({"matches": manifest_out}, ensure_ascii=False, indent=2))

print("\n=== ГОТОВО! Скачайте /content/nhl_results.zip ===")
