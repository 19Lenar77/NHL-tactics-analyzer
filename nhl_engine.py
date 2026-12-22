from datetime import datetime
import re
import numpy as np
import pandas as pd

NHL_TEAM_ALIASES = {
    "anaheim ducks": "ANA", "anaheim": "ANA",
    "utah hockey club": "UTA", "utah": "UTA", "arizona coyotes": "UTA",
    "boston bruins": "BOS", "boston": "BOS",
    "buffalo sabres": "BUF", "buffalo": "BUF",
    "calgary flames": "CGY", "calgary": "CGY",
    "carolina hurricanes": "CAR", "carolina": "CAR",
    "chicago blackhawks": "CHI", "chicago": "CHI",
    "colorado avalanche": "COL", "colorado": "COL",
    "columbus blue jackets": "CBJ", "columbus": "CBJ",
    "dallas stars": "DAL", "dallas": "DAL",
    "detroit red wings": "DET", "detroit": "DET",
    "edmonton oilers": "EDM", "edmonton": "EDM",
    "florida panthers": "FLA", "florida": "FLA",
    "los angeles kings": "LAK", "los angeles": "LAK",
    "minnesota wild": "MIN", "minnesota": "MIN",
    "montreal canadiens": "MTL", "montreal": "MTL",
    "nashville predators": "NSH", "nashville": "NSH",
    "new jersey devils": "NJD", "new jersey": "NJD",
    "new york islanders": "NYI", "ny islanders": "NYI",
    "new york rangers": "NYR", "ny rangers": "NYR",
    "ottawa senators": "OTT", "ottawa": "OTT",
    "philadelphia flyers": "PHI", "philadelphia": "PHI",
    "pittsburgh penguins": "PIT", "pittsburgh": "PIT",
    "san jose sharks": "SJS", "san jose": "SJS",
    "seattle kraken": "SEA", "seattle": "SEA",
    "st louis blues": "STL", "st. louis blues": "STL", "st louis": "STL",
    "tampa bay lightning": "TBL", "tampa bay": "TBL",
    "toronto maple leafs": "TOR", "toronto": "TOR",
    "vancouver canucks": "VAN", "vancouver": "VAN",
    "vegas golden knights": "VGK", "vegas": "VGK",
    "washington capitals": "WSH", "washington": "WSH",
    "winnipeg jets": "WPG", "winnipeg": "WPG",
}

def resolve_nhl_tricode(team_name):
    clean = re.sub(r"[^a-z0-9\s]", "", str(team_name).lower()).strip()
    if clean in NHL_TEAM_ALIASES:
        return NHL_TEAM_ALIASES[clean]
    for key, code in NHL_TEAM_ALIASES.items():
        if key in clean or clean in key:
            return code
    return clean[:3].upper()

def parse_flashscore_hockey_url(url):
    clean_url = url.strip().split("?")[0].rstrip("/")
    parts = [p for p in clean_url.split("/") if p]
    today_str = datetime.now().strftime("%d.%m.%Y")
    if "hockey" in parts:
        idx = parts.index("hockey")
        if len(parts) > idx + 2:
            t1 = re.sub(r"-[A-Za-z0-9]{8}$", "", parts[idx + 1]).replace("-", " ").title()
            t2 = re.sub(r"-[A-Za-z0-9]{8}$", "", parts[idx + 2]).replace("-", " ").title()
            return t1, t2, today_str
    raise ValueError(f"Не удалось распознать команды из ссылки: {url}")

def build_nhl_match_signature(df):
    if df is None or df.empty:
        return None

    shots_df = df[df["event"] == "shot"] if "event" in df.columns else df
    xs = pd.to_numeric(shots_df["field_x"], errors="coerce").dropna().values
    ys = pd.to_numeric(shots_df["field_y"], errors="coerce").dropna().values
    if len(xs) == 0:
        xs = np.array([45.0])
        ys = np.array([15.0])

    hist, _, _ = np.histogram2d(xs, ys, bins=[3, 3], range=[[0, 60], [0, 30]])
    total_pts = hist.sum()
    grid_vec = (hist / total_pts).flatten() if total_pts > 0 else np.ones(9) / 9.0

    def _col_val(col, default):
        if col in df.columns:
            s = pd.to_numeric(df[col], errors="coerce").dropna()
            if not s.empty:
                return float(s.iloc[0])
        return default

    venue = str(df["venue"].iloc[0]) if ("venue" in df.columns and not df["venue"].empty) else ""
    sog_for = _col_val("sog_for", float(len(shots_df)))
    sog_against = _col_val("sog_against", 28.0)
    sog_share = round((sog_for / max(sog_for + sog_against, 1.0)) * 100.0, 1)
    hits = _col_val("hits", 20.0)
    blocks = _col_val("blocks", 14.0)
    pim = _col_val("pim", 6.0)
    pp_goals = _col_val("pp_goals", 0.0)
    pp_opps = _col_val("pp_opps", 3.0)
    avg_dist = round(float(np.mean(60.0 - xs)), 1)

    stat_vec = np.array([
        sog_share / 100.0,
        min(sog_for / 45.0, 1.2),
        min(hits / 40.0, 1.2),
        min(blocks / 25.0, 1.2),
        min(pim / 20.0, 1.2),
        min(avg_dist / 20.0, 1.2),
    ], dtype=float)

    return {
        "grid_vec": grid_vec,
        "stat_vec": stat_vec,
        "raw_info": {
            "sog_for": int(round(sog_for)),
            "sog_against": int(round(sog_against)),
            "sog_share": sog_share,
            "hits": int(round(hits)),
            "blocks": int(round(blocks)),
            "pim": int(round(pim)),
            "pp_goals": int(round(pp_goals)),
            "pp_opps": int(round(pp_opps)),
            "avg_dist": avg_dist,
            "venue": venue,
        },
    }

def analyze_nhl_series_dynamics(matches_data):
    valid = [m for m in matches_data if m.get("sig") is not None]
    if len(valid) < 2:
        return 100.0

    def _parse_dt(d_str):
        try:
            return datetime.strptime(str(d_str).strip(), "%d.%m.%Y").date()
        except Exception:
            return None

    dated = [(m, _parse_dt(m.get("date", ""))) for m in valid]
    if all(dt is not None for _, dt in dated):
        dated.sort(key=lambda pair: pair[1])

    all_grids = np.mean([m["sig"]["grid_vec"] for m, _ in dated], axis=0)
    all_stats = np.mean([m["sig"]["stat_vec"] for m, _ in dated], axis=0)

    stabilities = []
    prev_stab = None
    prev_dt = None

    for idx_pos, (m, cur_dt) in enumerate(dated):
        gv = m["sig"]["grid_vec"]
        sv = m["sig"]["stat_vec"]
        d_grid = np.linalg.norm(gv - all_grids)
        d_stat = np.linalg.norm(sv - all_stats)
        raw_stab = max(45.0, min(98.0, 100.0 - (d_grid * 45.0 + d_stat * 35.0)))

        rest_days = None
        games_7d = 1
        if cur_dt is not None:
            games_7d = sum(
                1 for _, other_dt in dated[: idx_pos + 1]
                if other_dt is not None and 0 <= (cur_dt - other_dt).days <= 6
            )
        if prev_dt is not None and cur_dt is not None:
            rest_days = max(0, (cur_dt - prev_dt).days - 1)
            if rest_days == 0:
                raw_stab = round(raw_stab * 0.96, 1)

        venue = (m.get("sig") or {}).get("raw_info", {}).get("venue", "")
        if rest_days == 0:
            fatigue_label = f"B2B: 2-й день подряд ({games_7d}-я игра за 7д)"
        elif rest_days == 1:
            fatigue_label = f"Норма: отдых 1д ({games_7d}-я игра за 7д)"
        elif rest_days is not None and rest_days >= 2:
            fatigue_label = f"Свежие: отдых {rest_days}д ({games_7d}-я игра за 7д)"
        else:
            fatigue_label = "Старт окна серии"

        if venue:
            fatigue_label = f"{venue} | {fatigue_label}"

        stab = round(raw_stab, 1)
        trend = round(stab - prev_stab, 1) if prev_stab is not None else 0.0

        m["match_stability"] = stab
        m["trend_delta"] = trend
        m["rest_days"] = rest_days
        m["games_7d"] = games_7d
        m["is_b2b"] = (rest_days == 0)
        m["fatigue_label"] = fatigue_label

        stabilities.append(stab)
        prev_stab = stab
        prev_dt = cur_dt

    return round(float(np.mean(stabilities)), 1)

def compute_nhl_similarity(sig_a, sig_b, stab_a=100.0, stab_b=100.0, trend_a=0.0, trend_b=0.0):
    g_a, g_b = sig_a["grid_vec"], sig_b["grid_vec"]
    s_a, s_b = sig_a["stat_vec"], sig_b["stat_vec"]

    d_grid = np.linalg.norm(g_a - g_b)
    hm_pct = max(0.0, min(100.0, (1.0 - d_grid / 1.1) * 100.0))

    d_stat = np.linalg.norm(s_a - s_b)
    stat_pct = max(0.0, min(100.0, (1.0 - d_stat / 1.4) * 100.0))

    stab_penalty = abs(stab_a - stab_b) * 0.15
    trend_bonus = 1.5 if (trend_a * trend_b > 0) else 0.0

    total = hm_pct * 0.45 + stat_pct * 0.55 - stab_penalty + trend_bonus
    total = round(max(0.0, min(100.0, total)), 1)
    return total, round(hm_pct, 1), round(stat_pct, 1)
