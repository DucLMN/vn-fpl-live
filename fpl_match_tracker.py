import json
import math
import os
import re
import sys
import webbrowser
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timezone, timedelta
from itertools import combinations, permutations
from pathlib import Path
import openpyxl
import requests

# ================= CẤU HÌNH =================
MATCHUPS_DIR = Path("matchups")
CACHE_DIR = Path("cache")
OUTPUT_HTML = Path("index.html")
TARGET_GW = None                             # None = tự lấy vòng hiện tại (is_current)
MAX_VN_SUBS = 2                              # Số quyền thay dự bị tối đa của Vietnam Team
MAX_OPP_SUBS = 2                             # Số quyền thay dự bị tối đa của Đối thủ
SOLIO_URL = "https://fpl.solioanalytics.com/api/data/latest.json"
FPL_BASE = "https://fantasy.premierleague.com/api"
HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
# ============================================


def find_excel_file(gw=None, explicit_path=None):
    """Tự động tìm file Excel khớp GW hiện tại trong thư mục matchups/ (hoặc thư mục hiện tại)."""
    if explicit_path:
        p = Path(explicit_path)
        if not p.exists():
            raise FileNotFoundError(f"Không tìm thấy file Excel: {p}")
        return p

    search_dirs = [d for d in (MATCHUPS_DIR, Path(".")) if d.exists()]
    candidates = []
    for d in search_dirs:
        candidates.extend(sorted(d.glob("*.xlsx")))

    candidates = [c for c in candidates if not c.name.startswith("~$")]
    if not candidates:
        raise FileNotFoundError("Không tìm thấy file .xlsx nào trong thư mục matchups/ hoặc thư mục gốc.")

    if gw is not None:
        gw_pattern = re.compile(rf"gw\s*0*{gw}\b", re.IGNORECASE)
        matched = [c for c in candidates if gw_pattern.search(c.stem)]
        if matched:
            return matched[-1]

    def sort_key(path):
        m = re.search(r"gw\s*(\d+)", path.stem, re.IGNORECASE)
        return (int(m.group(1)) if m else -1, path.stat().st_mtime)

    return max(candidates, key=sort_key)


def read_excel(filepath):
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb.active
    matches, vn_subs, opp_subs = [], [], []

    # 11 cặp đấu chính thức: Hàng 3 -> Hàng 13 (Cột D = 4, Cột H = 8)
    for r in range(3, 14):
        vn_id, opp_id = ws.cell(r, 4).value, ws.cell(r, 8).value
        if vn_id and opp_id:
            matches.append({
                "no": ws.cell(r, 1).value,
                "vn": {"mgr": str(ws.cell(r, 2).value or ""), "team": str(ws.cell(r, 3).value or ""), "id": int(vn_id)},
                "opp": {"mgr": str(ws.cell(r, 6).value or ""), "team": str(ws.cell(r, 7).value or ""), "id": int(opp_id)},
            })

    # Dự bị: Từ Hàng 15 trở đi
    for r in range(15, ws.max_row + 1):
        if ws.cell(r, 4).value:
            vn_subs.append({"mgr": str(ws.cell(r, 2).value or ""), "team": str(ws.cell(r, 3).value or ""), "id": int(ws.cell(r, 4).value)})
        if ws.cell(r, 8).value:
            opp_subs.append({"mgr": str(ws.cell(r, 6).value or ""), "team": str(ws.cell(r, 7).value or ""), "id": int(ws.cell(r, 8).value)})

    return matches, vn_subs, opp_subs


def extract_solio_xpts(raw_json, target_gw, players_by_id):
    """Trích xuất xPts cho đúng target_gw từ JSON của Solio Analytics (siết chặt kiểm tra đúng số GW)."""
    xpts = {}
    gw_str = str(target_gw)
    gw_keys = [
        f"gw{gw_str}", f"GW{gw_str}", f"Gw{gw_str}",
        f"xpts_{gw_str}", f"xp_{gw_str}", f"pts_{gw_str}",
        f"points_{gw_str}", f"event_{gw_str}", gw_str,
    ]

    records = None
    if isinstance(raw_json, list):
        records = raw_json
    elif isinstance(raw_json, dict):
        for k in ("players", "data", "elements", "predictions", "items", "projections"):
            if isinstance(raw_json.get(k), list):
                records = raw_json[k]
                break
            if isinstance(raw_json.get(k), dict):
                records = [{"_key_id": pid, **(val if isinstance(val, dict) else {"value": val})}
                           for pid, val in raw_json[k].items()]
                break
        if records is None and all(str(k).isdigit() for k in list(raw_json.keys())[:5]):
            records = [{"_key_id": pid, **(val if isinstance(val, dict) else {"value": val})}
                       for pid, val in raw_json.items()]

    if not records:
        return {}

    meta_gw = None
    if isinstance(raw_json, dict):
        for mk in ("gw", "gameweek", "current_gw", "next_gw", "event", "start_gw"):
            if isinstance(raw_json.get(mk), int):
                meta_gw = raw_json[mk]
                break

    name_to_id = {p["name"].lower(): pid for pid, p in players_by_id.items()}

    def parse_float(v):
        if isinstance(v, (int, float)):
            return float(v)
        if isinstance(v, str):
            try:
                return float(v)
            except ValueError:
                return None
        return None

    for rec in records:
        if not isinstance(rec, dict):
            continue

        pid = None
        for id_k in ("fpl_id", "element", "element_id", "id", "player_id", "_key_id"):
            val = rec.get(id_k)
            if val is not None and str(val).isdigit() and int(val) in players_by_id:
                pid = int(val)
                break
        if pid is None:
            for nk in ("web_name", "name", "player_name"):
                nv = rec.get(nk)
                if isinstance(nv, str) and nv.lower() in name_to_id:
                    pid = name_to_id[nv.lower()]
                    break
        if pid is None:
            continue

        xp_val = None

        # 1. Tìm trực tiếp theo key chứa đúng số GW
        for k in gw_keys:
            if k in rec:
                v = rec[k]
                if isinstance(v, dict):
                    for sub_k in ("xpts", "xp", "pts", "points", "expected_points", "ep", "mean"):
                        xp_val = parse_float(v.get(sub_k))
                        if xp_val is not None:
                            break
                else:
                    xp_val = parse_float(v)
                if xp_val is not None:
                    break

        # 2. Tìm trong cấu trúc lồng nhau
        if xp_val is None:
            for nest_k in ("predictions", "projections", "gws", "gameweeks", "xpts", "points", "data"):
                nested = rec.get(nest_k)
                if isinstance(nested, dict):
                    for k in gw_keys:
                        if k in nested:
                            v = nested[k]
                            if isinstance(v, dict):
                                for sub_k in ("xpts", "xp", "pts", "points", "expected_points", "mean"):
                                    xp_val = parse_float(v.get(sub_k))
                                    if xp_val is not None:
                                        break
                            else:
                                xp_val = parse_float(v)
                            if xp_val is not None:
                                break
                elif isinstance(nested, list):
                    for item in nested:
                        if isinstance(item, dict):
                            igw = item.get("gw") or item.get("gameweek") or item.get("event")
                            if igw is not None and str(igw) == gw_str:
                                for sub_k in ("xpts", "xp", "pts", "points", "expected_points", "mean"):
                                    xp_val = parse_float(item.get(sub_k))
                                    if xp_val is not None:
                                        break
                                if xp_val is not None:
                                    break
                    if xp_val is None and meta_gw is not None:
                        offset = target_gw - meta_gw
                        if 0 <= offset < len(nested):
                            xp_val = parse_float(nested[offset])
                if xp_val is not None:
                    break

        # 3. Chỉ nhận cột phẳng khi xác nhận chắc chắn meta_gw == target_gw (tránh lấy nhầm vòng sau)
        if xp_val is None and meta_gw == target_gw:
            for flat_k in ("xpts", "xp", "expected_points", "pts", "ep", "predicted_points"):
                xp_val = parse_float(rec.get(flat_k))
                if xp_val is not None:
                    break

        if xp_val is not None and 0.0 <= xp_val <= 30.0:
            xpts[pid] = round(xp_val, 2)

    return xpts


def build_fallback_xpts(bs_data, fixtures):
    """Mô hình xPts dự phòng từ FPL API (xG90, xA90, xGC90, strength sân nhà/khách + ep_this)."""
    teams = {t["id"]: t for t in bs_data["teams"]}
    team_fx = defaultdict(list)
    for fx in fixtures:
        team_fx[fx["team_h"]].append((fx["team_a"], True))
        team_fx[fx["team_a"]].append((fx["team_h"], False))

    goal_pts = {1: 6, 2: 6, 3: 5, 4: 4}
    cs_pts = {1: 4, 2: 4, 3: 1, 4: 0}
    xpts_map = {}

    for p in bs_data["elements"]:
        pid, pos, tid = p["id"], p["element_type"], p["team"]
        fxs = team_fx.get(tid, [])
        if not fxs:
            xpts_map[pid] = 0.0
            continue

        chance = p.get("chance_of_playing_this_round")
        p_play = 0.0 if p["status"] in ("i", "s", "u", "n") else ((chance / 100.0) if chance is not None else 1.0)
        starts = max(p.get("starts", 0), 1)
        avg_min = min(90.0, p.get("minutes", 0) / starts) if p.get("minutes", 0) > 0 else 0.0
        min_factor = avg_min / 90.0

        xg90 = float(p.get("expected_goals_per_90") or 0.0)
        xa90 = float(p.get("expected_assists_per_90") or 0.0)
        xgc90 = float(p.get("expected_goals_conceded_per_90") or 1.4)

        total_xp = 0.0
        for opp_id, is_home in fxs:
            ts, to = teams[tid], teams[opp_id]
            att_r = (ts["strength_attack_home"] / max(to["strength_defence_away"], 1)) if is_home else (ts["strength_attack_away"] / max(to["strength_defence_home"], 1))
            def_r = (to["strength_attack_away"] / max(ts["strength_defence_home"], 1)) if is_home else (to["strength_attack_home"] / max(ts["strength_defence_away"], 1))

            exp_g = xg90 * min_factor * (att_r ** 0.8)
            exp_a = xa90 * min_factor * (att_r ** 0.8)
            exp_gc = max(0.3, xgc90 * (def_r ** 0.8))
            p_cs = math.exp(-exp_gc) if avg_min >= 55 else 0.0

            app_pts = 2.0 if avg_min >= 58 else (1.0 if avg_min > 0 else 0.0)
            bonus_est = exp_g * 1.1 + exp_a * 0.6 + p_cs * (0.4 if pos <= 2 else 0.0)
            match_xp = app_pts + exp_g * goal_pts[pos] + exp_a * 3.0 + p_cs * cs_pts[pos] + bonus_est
            if pos <= 2:
                match_xp -= max(0.0, (exp_gc - 1.5) * 0.45)
            total_xp += max(0.0, match_xp) * p_play

        ep_this = float(p.get("ep_this") or 0.0)
        xpts_map[pid] = round(0.7 * total_xp + 0.3 * ep_this, 2) if ep_this > 0 else round(total_xp, 2)

    return xpts_map


def load_xpts(bs_data, fixtures, gw, players_by_id, force_refresh_solio=False):
    """Ưu tiên đọc cache/solio_gw{gw}.json đã đóng băng trước deadline; thiếu mới thử API hoặc Fallback."""
    fallback = build_fallback_xpts(bs_data, fixtures)
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    cache_candidates = [CACHE_DIR / f"solio_gw{gw}.json", Path(f"solio_gw{gw}.json")]
    source_label = "FPL Nội bộ (Fallback)"
    solio_xpts = {}

    if not force_refresh_solio:
        for cf in cache_candidates:
            if cf.exists():
                try:
                    raw = json.loads(cf.read_text(encoding="utf-8"))
                    solio_xpts = extract_solio_xpts(raw, gw, players_by_id)
                    if len(solio_xpts) >= 100:
                        source_label = f"Solio Analytics (Snapshot {cf.as_posix()} - {len(solio_xpts)} cầu thủ)"
                        break
                except Exception as e:
                    print(f"[Cảnh báo] Lỗi đọc cache {cf}: {e}")

    if len(solio_xpts) < 100:
        try:
            resp = requests.get(SOLIO_URL, headers=HEADERS, timeout=20)
            if resp.status_code == 200:
                raw = resp.json()
                parsed = extract_solio_xpts(raw, gw, players_by_id)
                if len(parsed) >= 100:
                    solio_xpts = parsed
                    out_cf = CACHE_DIR / f"solio_gw{gw}.json"
                    out_cf.write_text(json.dumps(raw, ensure_ascii=False), encoding="utf-8")
                    source_label = f"Solio Analytics (Live API -> đã lưu {out_cf.as_posix()}, {len(solio_xpts)} cầu thủ)"
                else:
                    print(f"[Lưu ý] Solio API hiện không có cột cho GW{gw}. Dùng mô hình FPL dự phòng.")
        except Exception as e:
            print(f"[Cảnh báo] Không kết nối được Solio Analytics ({e}). Dùng mô hình FPL dự phòng.")

    merged = dict(fallback)
    merged.update(solio_xpts)
    return merged, source_label


def get_fpl_context(gw_override=None, force_refresh_solio=False):
    bs = requests.get(f"{FPL_BASE}/bootstrap-static/", headers=HEADERS, timeout=20).json()
    gw = gw_override or next((e["id"] for e in bs["events"] if e["is_current"]), None)
    if not gw:
        raise RuntimeError("Không xác định được Gameweek hiện tại.")

    players = {p["id"]: {"name": p["web_name"], "pos": p["element_type"], "team": p["team"]} for p in bs["elements"]}
    fixtures = requests.get(f"{FPL_BASE}/fixtures/?event={gw}", headers=HEADERS, timeout=20).json()
    live_raw = requests.get(f"{FPL_BASE}/event/{gw}/live/", headers=HEADERS, timeout=20).json()["elements"]
    live = {e["id"]: e["stats"] for e in live_raw}

    xpts_map, xpts_source = load_xpts(bs, fixtures, gw, players, force_refresh_solio=force_refresh_solio)

    team_fixtures = defaultdict(list)
    prov_bonus = defaultdict(int)

    for fx in fixtures:
        team_fixtures[fx["team_h"]].append(fx)
        team_fixtures[fx["team_a"]].append(fx)

        has_official_bonus = any(s["identifier"] == "bonus" and (s["a"] or s["h"]) for s in fx.get("stats", []))
        if fx["started"] and not has_official_bonus:
            bps_list = []
            for s in fx.get("stats", []):
                if s["identifier"] == "bps":
                    for item in s["h"] + s["a"]:
                        bps_list.append((item["value"], item["element"]))
            bps_list.sort(reverse=True)
            ranks, idx = [], 0
            while idx < len(bps_list) and len(ranks) < 3:
                score = bps_list[idx][0]
                tied = [el for val, el in bps_list if val == score]
                ranks.append(tied)
                idx += len(tied)
            pts_award = 3
            for group in ranks:
                if pts_award <= 0:
                    break
                for el in group:
                    prov_bonus[el] += pts_award
                pts_award -= len(group)

    def team_status(team_id):
        fxs = team_fixtures.get(team_id, [])
        if not fxs:
            return "finished"
        if all(f["finished_provisional"] for f in fxs):
            return "finished"
        if any(f["started"] and not f["finished_provisional"] for f in fxs):
            return "in_play"
        return "to_play"

    return gw, players, live, prov_bonus, team_status, xpts_map, xpts_source


def analyze_team(team_info, gw, players, live, prov_bonus, team_status, xpts_map):
    tid = team_info["id"]
    try:
        resp = requests.get(f"{FPL_BASE}/entry/{tid}/event/{gw}/picks/", headers=HEADERS, timeout=15)
        data = resp.json()
        if "picks" not in data:
            raise ValueError(data.get("detail", "Không có dữ liệu picks"))
    except Exception as e:
        return {**team_info, "error": str(e), "net": 0, "gross": 0, "hits": 0, "chip": "", "cap": "", "remaining": [], "rem_xpts_total": 0.0, "proj_net": 0.0}

    picks = data["picks"]
    chip = data.get("active_chip") or ""
    hits = data["entry_history"].get("event_transfers_cost", 0)

    def p_pts(pid):
        return live.get(pid, {}).get("total_points", 0) + prov_bonus.get(pid, 0)

    def p_min(pid):
        return live.get(pid, {}).get("minutes", 0)

    def p_done_zero(pid):
        return p_min(pid) == 0 and team_status(players[pid]["team"]) == "finished"

    if chip == "bboost":
        active = list(picks)
    else:
        starters = [p for p in picks if p["position"] <= 11]
        bench = [p for p in picks if p["position"] > 11]
        active = list(starters)

        if p_done_zero(active[0]["element"]) and p_min(bench[0]["element"]) > 0:
            active[0] = bench[0]

        outfield_bench = [b for b in bench[1:] if p_min(b["element"]) > 0]
        for i in range(1, 11):
            if p_done_zero(active[i]["element"]):
                for b in list(outfield_bench):
                    test_lineup = active[:i] + [b] + active[i + 1:]
                    defs = sum(1 for x in test_lineup if players[x["element"]]["pos"] == 2)
                    fwds = sum(1 for x in test_lineup if players[x["element"]]["pos"] == 4)
                    if defs >= 3 and fwds >= 1:
                        active[i] = b
                        outfield_bench.remove(b)
                        break

    cap_pick = next((p for p in picks if p["is_captain"]), None)
    vc_pick = next((p for p in picks if p["is_vice_captain"]), None)
    cap_mult = 3 if chip == "3xc" else 2
    effective_cap_id = cap_pick["element"] if cap_pick else None
    if cap_pick and p_done_zero(cap_pick["element"]) and vc_pick and p_min(vc_pick["element"]) > 0:
        effective_cap_id = vc_pick["element"]

    total_pts = 0
    remaining = []
    rem_xpts_total = 0.0

    for p in active:
        pid = p["element"]
        mult = cap_mult if pid == effective_cap_id else 1
        total_pts += p_pts(pid) * mult
        st = team_status(players[pid]["team"])
        if st != "finished":
            base_xp = xpts_map.get(pid, 2.5)
            mins = p_min(pid)
            if st == "to_play":
                rem_xp = base_xp
            else:
                if mins == 0:
                    rem_xp = round(base_xp * 0.25, 2)
                else:
                    rem_frac = max(0.0, (90.0 - mins) / 90.0)
                    extra_60 = 1.0 if mins < 60 else 0.0
                    rem_xp = round(extra_60 + max(0.0, base_xp - 2.0) * rem_frac, 2)

            rem_xpts_total += rem_xp * mult
            remaining.append({
                "id": pid,
                "name": players[pid]["name"],
                "mult": mult,
                "status": st,
                "xp": rem_xp,
            })

    net = total_pts - hits
    return {
        **team_info,
        "net": net,
        "gross": total_pts,
        "hits": hits,
        "chip": chip,
        "cap": players[effective_cap_id]["name"] if effective_cap_id else "",
        "remaining": remaining,
        "rem_xpts_total": round(rem_xpts_total, 2),
        "proj_net": round(net + rem_xpts_total, 2),
    }


def match_win_probs(team_a, team_b):
    map_a, map_b, xp_by_id = {}, {}, {}
    for p in team_a["remaining"]:
        map_a[p["id"]] = map_a.get(p["id"], 0) + p["mult"]
        xp_by_id[p["id"]] = p["xp"]
    for p in team_b["remaining"]:
        map_b[p["id"]] = map_b.get(p["id"], 0) + p["mult"]
        xp_by_id[p["id"]] = p["xp"]

    exp_diff, var_rem = 0.0, 0.0
    for pid in set(map_a) | set(map_b):
        net_mult = map_a.get(pid, 0) - map_b.get(pid, 0)
        if net_mult == 0:
            continue
        xp = xp_by_id.get(pid, 2.5)
        exp_diff += net_mult * xp
        sd_p = max(1.8, 1.7 * math.sqrt(max(xp, 0.3)))
        var_rem += (net_mult * sd_p) ** 2

    proj_margin = (team_a["net"] - team_b["net"]) + exp_diff
    if var_rem == 0:
        pw = 1.0 if proj_margin > 0 else 0.0
        pd = 1.0 if proj_margin == 0 else 0.0
        pl = 1.0 if proj_margin < 0 else 0.0
        return round(proj_margin, 2), pw, pd, pl

    sd = math.sqrt(var_rem)
    cdf = lambda x: 0.5 * (1.0 + math.erf((x - proj_margin) / (sd * math.sqrt(2))))
    pw, pd, pl = 1.0 - cdf(0.5), cdf(0.5) - cdf(-0.5), cdf(-0.5)
    return round(proj_margin, 2), pw, pd, pl


def best_opp_counter(vn_lineup, opp_lineup, opp_subs, max_opp_subs=2):
    n_m, n_o = len(vn_lineup), len(opp_subs)
    if n_o == 0 or max_opp_subs <= 0:
        return 0.0, []

    drop_mat = [[0.0] * n_o for _ in range(n_m)]
    for i in range(n_m):
        _, pw, pd, _ = match_win_probs(vn_lineup[i], opp_lineup[i])
        ev0 = pw + 0.5 * pd
        for j, osub in enumerate(opp_subs):
            _, pw2, pd2, _ = match_win_probs(vn_lineup[i], osub)
            drop_mat[i][j] = max(0.0, ev0 - (pw2 + 0.5 * pd2))

    best_drop = 0.0
    best_moves = []
    for k in range(1, min(max_opp_subs, n_m, n_o) + 1):
        for m_idxs in combinations(range(n_m), k):
            for o_idxs in permutations(range(n_o), k):
                d = sum(drop_mat[mi][oi] for mi, oi in zip(m_idxs, o_idxs))
                if d > best_drop:
                    best_drop = d
                    best_moves = list(zip(m_idxs, o_idxs))

    return round(best_drop, 3), best_moves


def recommend_top_subs(matches_data, vn_subs_data, opp_subs_data, max_vn_subs=2, max_opp_subs=2, top_k=5):
    n_m, n_s = len(matches_data), len(vn_subs_data)
    base_ev = []
    sub_ev = [[0.0] * n_s for _ in range(n_m)]

    for i, m in enumerate(matches_data):
        _, pw, pd, _ = match_win_probs(m["vn"], m["opp"])
        base_ev.append(pw + 0.5 * pd)
        for s_idx, sub in enumerate(vn_subs_data):
            _, pw_s, pd_s, _ = match_win_probs(sub, m["opp"])
            sub_ev[i][s_idx] = pw_s + 0.5 * pd_s

    base_total = sum(base_ev)
    raw_plans = []

    for k in range(1, min(max_vn_subs, n_m, n_s) + 1):
        for m_idxs in combinations(range(n_m), k):
            for s_idxs in permutations(range(n_s), k):
                gain = sum(sub_ev[mi][si] - base_ev[mi] for mi, si in zip(m_idxs, s_idxs))
                if gain > 0:
                    raw_plans.append((gain, base_total + gain, list(zip(m_idxs, s_idxs))))

    raw_plans.sort(key=lambda x: x[0], reverse=True)

    opp_lineup = [m["opp"] for m in matches_data]
    top_plans = []
    for gain, new_tot, pairs in raw_plans[:top_k]:
        vn_lineup = [m["vn"] for m in matches_data]
        moves = []
        for mi, si in pairs:
            vn_lineup[mi] = vn_subs_data[si]
            moves.append({
                "matchIdx": mi,
                "matchNo": matches_data[mi]["no"],
                "outMgr": matches_data[mi]["vn"]["mgr"],
                "inSubId": vn_subs_data[si]["id"],
                "inMgr": vn_subs_data[si]["mgr"],
                "evBefore": round(base_ev[mi], 2),
                "evAfter": round(sub_ev[mi][si], 2),
            })
        opp_drop, _ = best_opp_counter(vn_lineup, opp_lineup, opp_subs_data, max_opp_subs)
        top_plans.append({
            "gain": round(gain, 2),
            "newTotalEv": round(new_tot, 2),
            "afterOppCounterEv": round(new_tot - opp_drop, 2),
            "oppMaxDrop": round(opp_drop, 2),
            "moves": moves,
        })

    return round(base_total, 2), top_plans


def build_html(gw, excel_name, xpts_source, matches_data, vn_subs_data, opp_subs_data, base_ev, top_plans):
    vn_tz = timezone(timedelta(hours=7))
    updated_str = datetime.now(vn_tz).strftime("%H:%M %d/%m/%Y (GMT+7)")
    payload = json.dumps({
        "gw": gw,
        "updated": updated_str,
        "excel_name": excel_name,
        "xpts_source": xpts_source,
        "max_vn_subs": MAX_VN_SUBS,
        "max_opp_subs": MAX_OPP_SUBS,
        "matches": matches_data,
        "vn_subs": vn_subs_data,
        "opp_subs": opp_subs_data,
        "base_ev": base_ev,
        "top_plans": top_plans,
    }, ensure_ascii=False)

    html = f"""<!DOCTYPE html>
<html lang="vi">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>FPL GW{gw} - Vietnam Team Live & Sub Optimizer</title>
<style>
  * {{ box-sizing: border-box; }}
  body {{ font-family: Segoe UI, Arial, sans-serif; background: #0f172a; color: #e2e8f0; margin: 16px; }}
  h1 {{ margin: 0 0 6px 0; font-size: 21px; }}
  h2 {{ margin: 18px 0 10px 0; font-size: 16px; color: #f8fafc; }}
  .subtitle {{ font-size: 12.5px; color: #94a3b8; margin-bottom: 14px; line-height: 1.5; }}
  .summary {{ display: flex; gap: 12px; margin-bottom: 16px; flex-wrap: wrap; }}
  .card {{ background: #1e293b; padding: 12px 16px; border-radius: 10px; border: 1px solid #334155; min-width: 185px; flex: 1; }}
  .card-title {{ font-size: 12px; color: #94a3b8; margin-bottom: 4px; }}
  .score-big {{ font-size: 22px; font-weight: 700; color: #38bdf8; }}
  .score-sub {{ font-size: 12px; color: #cbd5e1; margin-top: 2px; }}
  .alert-box {{ background: #3b1219; border: 1px solid #ef4444; border-radius: 10px; padding: 12px 16px; margin-bottom: 16px; }}
  .alert-title {{ font-weight: 700; color: #fca5a5; margin-bottom: 6px; font-size: 14px; }}
  .plan-box {{ background: #172554; border: 1px solid #3b82f6; border-radius: 10px; padding: 12px 16px; margin-bottom: 18px; }}
  .table-wrap {{ width: 100%; overflow-x: auto; }}
  table {{ width: 100%; border-collapse: collapse; background: #1e293b; border-radius: 10px; overflow: hidden; margin-bottom: 18px; font-size: 13px; }}
  th, td {{ padding: 8px 9px; border-bottom: 1px solid #334155; text-align: left; vertical-align: top; }}
  th {{ background: #334155; color: #f8fafc; font-weight: 600; white-space: nowrap; }}
  .win {{ color: #4ade80; font-weight: 700; }}
  .lose {{ color: #f87171; font-weight: 700; }}
  .draw {{ color: #facc15; font-weight: 700; }}
  .chip {{ display: inline-block; background: #7c3aed; color: #fff; font-size: 10.5px; padding: 1px 5px; border-radius: 4px; margin-left: 4px; }}
  .badge-warn {{ display: inline-block; background: #991b1b; color: #fecaca; font-size: 11px; padding: 2px 6px; border-radius: 4px; margin-top: 4px; border: 1px solid #ef4444; }}
  .badge-mid {{ display: inline-block; background: #78350f; color: #fde68a; font-size: 11px; padding: 2px 6px; border-radius: 4px; margin-top: 4px; border: 1px solid #f59e0b; }}
  .badge-safe {{ display: inline-block; background: #14532d; color: #bbf7d0; font-size: 11px; padding: 2px 6px; border-radius: 4px; margin-top: 4px; }}
  .hits {{ color: #fb923c; font-size: 11.5px; }}
  .rem {{ font-size: 11.5px; color: #cbd5e1; }}
  .diff-vn {{ color: #86efac; font-size: 11.5px; }}
  .diff-opp {{ color: #fca5a5; font-size: 11.5px; }}
  .bar-wrap {{ width: 92px; height: 8px; background: #7f1d1d; border-radius: 4px; overflow: hidden; margin-top: 4px; }}
  .bar-fill {{ height: 100%; background: #22c55e; }}
  select {{ background: #0f172a; color: #f8fafc; border: 1px solid #475569; padding: 4px 6px; border-radius: 6px; font-size: 12px; max-width: 195px; }}
  .btn {{ background: #2563eb; color: #fff; border: none; padding: 6px 11px; border-radius: 6px; cursor: pointer; font-size: 12px; font-weight: 600; }}
  .btn:hover {{ background: #1d4ed8; }}
  .btn-active {{ background: #16a34a; }}
  .btn-copy {{ background: #0d9488; }}
  .btn-copy:hover {{ background: #0f766e; }}
  .btn-reset {{ background: #475569; }}
  .btn-reset:hover {{ background: #334155; }}
  .sub-active {{ background: #172554 !important; }}
  .opp-target {{ box-shadow: inset 4px 0 0 #ef4444; }}
  .grid2 {{ display: grid; grid-template-columns: 1fr 1fr; gap: 18px; }}
  @media (max-width: 1100px) {{ .grid2 {{ grid-template-columns: 1fr; }} }}
</style>
</head>
<body>
  <h1>FPL GW{gw} — Đối chiếu xPts, Xác suất Thắng & Tối ưu Thay Dự bị</h1>
  <div class="subtitle">
    Cập nhật lúc: <b>{updated_str}</b> | File: <b>{excel_name}</b> | Nguồn xPts: <b>{xpts_source}</b><br>
    Điểm Net đã trừ Hits, gồm Bonus tạm tính (BPS) & Auto-sub cơ bản. Dấu <b>*</b> = đang thi đấu (In Play).
  </div>

  <div class="summary" id="summary"></div>
  <div id="oppAlertBox"></div>

  <div class="plan-box">
    <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:8px; flex-wrap:wrap; gap:8px;">
      <div style="font-weight:700; color:#93c5fd; font-size:14.5px;">Top 5 Phương án Thay Dự bị Tối ưu (VN thay tối đa {MAX_VN_SUBS} đội)</div>
      <div style="display:flex; gap:8px; flex-wrap:wrap;">
        <button class="btn btn-copy" id="copyBtn" onclick="copyReport()">📋 Copy báo cáo gửi nhóm</button>
        <button class="btn btn-reset" onclick="resetSubs()">Khôi phục đội hình gốc</button>
      </div>
    </div>
    <div class="table-wrap">
      <table style="margin-bottom:0;">
        <thead>
          <tr>
            <th>#</th>
            <th>Phương án đề xuất (Cặp → Dự bị vào)</th>
            <th>EV mới (Tăng thêm)</th>
            <th>Nếu ĐThủ phản công (Worst-case)</th>
            <th>Thao tác</th>
          </tr>
        </thead>
        <tbody id="topPlansBody"></tbody>
      </table>
    </div>
  </div>

  <h2>Bảng Đối chiếu 11 Cặp Đấu Chính Thức</h2>
  <div class="table-wrap">
    <table>
      <thead>
        <tr>
          <th>#</th>
          <th>Vietnam Team</th>
          <th>Net → Dự kiến</th>
          <th>Chênh (Dự kiến)</th>
          <th>Xác suất VN Thắng</th>
          <th>Đối thủ (Net → Dự kiến)</th>
          <th>Khác biệt còn lại (+xPts)</th>
          <th>Cảnh báo Dự bị Đối thủ</th>
          <th>Thay Dự bị VN</th>
        </tr>
      </thead>
      <tbody id="matchBody"></tbody>
    </table>
  </div>

  <div class="grid2">
    <div class="table-wrap">
      <h2>Dự bị Vietnam Team (Xếp theo Điểm Dự kiến)</h2>
      <table>
        <thead><tr><th>HLV / Đội</th><th>Net</th><th>+xPts còn lại</th><th>Dự kiến</th><th>Danh sách còn lại</th></tr></thead>
        <tbody id="vnSubBody"></tbody>
      </table>
    </div>
    <div class="table-wrap">
      <h2>Dự bị Đối thủ (Nguồn nguy cơ đánh úp)</h2>
      <table>
        <thead><tr><th>HLV / Đội</th><th>Net</th><th>+xPts còn lại</th><th>Dự kiến</th><th>Danh sách còn lại</th></tr></thead>
        <tbody id="oppSubBody"></tbody>
      </table>
    </div>
  </div>

<script>
const DATA = {payload};
let subChoices = {{}};
let activePlanIdx = null;
let lastRenderState = {{}};

function erf(x) {{
  const sign = x >= 0 ? 1 : -1;
  x = Math.abs(x);
  const a1 = 0.254829592, a2 = -0.284496736, a3 = 1.421413741, a4 = -1.453152027, a5 = 1.061405429, p = 0.3275911;
  const t = 1.0 / (1.0 + p * x);
  const y = 1.0 - (((((a5 * t + a4) * t) + a3) * t + a2) * t + a1) * t * Math.exp(-x * x);
  return sign * y;
}}

function calcMatchProbs(teamA, teamB) {{
  const mapA = {{}}, mapB = {{}}, xpById = {{}}, names = {{}}, statusById = {{}};
  teamA.remaining.forEach(p => {{ mapA[p.id] = (mapA[p.id] || 0) + p.mult; xpById[p.id] = p.xp; names[p.id] = p.name; statusById[p.id] = p.status; }});
  teamB.remaining.forEach(p => {{ mapB[p.id] = (mapB[p.id] || 0) + p.mult; xpById[p.id] = p.xp; names[p.id] = p.name; statusById[p.id] = p.status; }});

  const allIds = new Set([...Object.keys(mapA), ...Object.keys(mapB)]);
  let expDiff = 0, varRem = 0;
  const diffA = [], diffB = [];

  allIds.forEach(id => {{
    const netMult = (mapA[id] || 0) - (mapB[id] || 0);
    if (netMult === 0) return;
    const xp = xpById[id] ?? 2.5;
    const star = statusById[id] === 'in_play' ? '*' : '';
    expDiff += netMult * xp;
    const sdP = Math.max(1.8, 1.7 * Math.sqrt(Math.max(xp, 0.3)));
    varRem += Math.pow(netMult * sdP, 2);
    if (netMult > 0) diffA.push(`${{names[id]}}${{netMult > 1 ? '(x'+netMult+')' : ''}}${{star}} [${{(netMult*xp).toFixed(1)}}]`);
    if (netMult < 0) diffB.push(`${{names[id]}}${{netMult < -1 ? '(x'+(-netMult)+')' : ''}}${{star}} [${{(-netMult*xp).toFixed(1)}}]`);
  }});

  const projMargin = (teamA.net - teamB.net) + expDiff;
  let pw, pd, pl;
  if (varRem === 0) {{
    pw = projMargin > 0 ? 1 : 0;
    pd = projMargin === 0 ? 1 : 0;
    pl = projMargin < 0 ? 1 : 0;
  }} else {{
    const sd = Math.sqrt(varRem);
    const cdf = x => 0.5 * (1 + erf((x - projMargin) / (sd * Math.SQRT2)));
    pw = 1 - cdf(0.5);
    pd = cdf(0.5) - cdf(-0.5);
    pl = cdf(-0.5);
  }}
  return {{ projMargin, pw, pd, pl, ev: pw + 0.5 * pd, diffA, diffB }};
}}

function analyzeOppAmbush(activeVnLineup) {{
  const nM = DATA.matches.length;
  const nO = DATA.opp_subs.length;
  const perMatchThreat = [];
  const dropMat = Array.from({{ length: nM }}, () => Array(nO).fill(0));

  for (let i = 0; i < nM; i++) {{
    const vn = activeVnLineup[i];
    const opp = DATA.matches[i].opp;
    const base = calcMatchProbs(vn, opp);
    let worst = {{ drop: 0, sub: null, newPw: base.pw, newEv: base.ev }};
    for (let j = 0; j < nO; j++) {{
      const osub = DATA.opp_subs[j];
      const after = calcMatchProbs(vn, osub);
      const drop = Math.max(0, base.ev - after.ev);
      dropMat[i][j] = drop;
      if (drop > worst.drop) {{
        worst = {{ drop, sub: osub, newPw: after.pw, newEv: after.ev, newMargin: after.projMargin }};
      }}
    }}
    perMatchThreat.push(worst);
  }}

  let bestDrop = 0, bestMoves = [];
  if (nO > 0) {{
    for (let i = 0; i < nM; i++) {{
      for (let j = 0; j < nO; j++) {{
        if (dropMat[i][j] > bestDrop) {{ bestDrop = dropMat[i][j]; bestMoves = [[i, j]]; }}
      }}
    }}
    if (DATA.max_opp_subs >= 2 && nO >= 2) {{
      for (let i1 = 0; i1 < nM; i1++) {{
        for (let i2 = i1 + 1; i2 < nM; i2++) {{
          for (let j1 = 0; j1 < nO; j1++) {{
            for (let j2 = 0; j2 < nO; j2++) {{
              if (j1 === j2) continue;
              const d = dropMat[i1][j1] + dropMat[i2][j2];
              if (d > bestDrop) {{ bestDrop = d; bestMoves = [[i1, j1], [i2, j2]]; }}
            }}
          }}
        }}
      }}
    }}
  }}
  return {{ perMatchThreat, bestDrop, bestMoves }};
}}

function fmtRem(rem) {{
  return rem.map(p => `${{p.name}}${{p.mult > 1 ? '(C'+(p.mult===3?'3':'')+')' : ''}}${{p.status==='in_play' ? '*' : ''}} [${{(p.xp*p.mult).toFixed(1)}}]`).join(', ') || 'Hết';
}}

function applyPlan(planIdx) {{
  const plan = DATA.top_plans[planIdx];
  subChoices = {{}};
  plan.moves.forEach(mv => {{ subChoices[mv.matchIdx] = String(mv.inSubId); }});
  activePlanIdx = planIdx;
  renderTopPlans();
  render();
}}

function resetSubs() {{
  subChoices = {{}};
  activePlanIdx = null;
  renderTopPlans();
  render();
}}

function onSub(idx, val) {{
  if (val) subChoices[idx] = val; else delete subChoices[idx];
  activePlanIdx = null;
  renderTopPlans();
  render();
}}

function copyReport() {{
  const st = lastRenderState;
  const lines = [
    `📊 CẬP NHẬT FPL GW${{DATA.gw}} (${{DATA.updated}})`,
    `• Tỷ số hiện tại: VN ${{st.liveW}} – ${{st.liveL}} Đối thủ (Hòa ${{st.liveD}})`,
    `• Tỷ số kỳ vọng (xPts): VN ${{st.totalEv.toFixed(2)}} – ${{(11 - st.totalEv).toFixed(2)}} Đối thủ (Gốc: ${{DATA.base_ev.toFixed(2)}})`,
  ];
  const activeSubs = Object.entries(subChoices);
  if (activeSubs.length) {{
    lines.push(`🔄 Phương án thay dự bị đang chọn:`);
    activeSubs.forEach(([idx, sid]) => {{
      const m = DATA.matches[Number(idx)];
      const s = DATA.vn_subs.find(x => x.id === Number(sid));
      lines.push(`  - Cặp #${{m.no}} (${{m.vn.mgr}}) -> thay ${{s.mgr}} (${{s.net}}->${{s.proj_net.toFixed(1)}}đ)`);
    }});
  }} else if (DATA.top_plans.length) {{
    const p1 = DATA.top_plans[0];
    lines.push(`💡 Gợi ý thay tối ưu #1 (EV -> ${{p1.newTotalEv.toFixed(2)}}, +${{p1.gain.toFixed(2)}}):`);
    p1.moves.forEach(mv => lines.push(`  - Cặp #${{mv.matchNo}} (${{mv.outMgr}}) -> ${{mv.inMgr}}`));
  }}
  if (st.ambush && st.ambush.bestMoves.length && st.ambush.bestDrop >= 0.15) {{
    lines.push(`🚨 Cảnh báo đối thủ đánh úp (tối đa -${{st.ambush.bestDrop.toFixed(2)}} EV):`);
    st.ambush.bestMoves.forEach(([mi, oi]) => {{
      const m = DATA.matches[mi], osub = DATA.opp_subs[oi];
      lines.push(`  - Cặp #${{m.no}}: coi chừng ${{osub.mgr}} (${{osub.net}}->${{osub.proj_net.toFixed(1)}}đ)`);
    }});
  }}
  lines.push(`🔗 Xem bảng chi tiết & bấm thử: ` + window.location.href);
  navigator.clipboard.writeText(lines.join('\\n')).then(() => {{
    const btn = document.getElementById('copyBtn');
    btn.textContent = '✓ Đã copy! Dán vào Zalo/Messenger';
    setTimeout(() => btn.textContent = '📋 Copy báo cáo gửi nhóm', 2500);
  }});
}}

function renderTopPlans() {{
  const tbody = document.getElementById('topPlansBody');
  if (!DATA.top_plans.length) {{
    tbody.innerHTML = '<tr><td colspan="5">Đội hình chính hiện tại đã tối ưu nhất.</td></tr>';
    return;
  }}
  tbody.innerHTML = DATA.top_plans.map((p, idx) => {{
    const desc = p.moves.map(mv =>
      `<div>• Cặp <b>#${{mv.matchNo}}</b> (${{mv.outMgr}}) → <b>${{mv.inMgr}}</b> <span class="rem">(EV: ${{mv.evBefore.toFixed(2)}} → ${{mv.evAfter.toFixed(2)}})</span></div>`
    ).join('');
    const isApplied = activePlanIdx === idx;
    return `
      <tr class="${{isApplied ? 'sub-active' : ''}}">
        <td><b>#${{idx + 1}}</b></td>
        <td>${{desc}}</td>
        <td><b class="win">${{p.newTotalEv.toFixed(2)}}</b> <span class="win">(+${{p.gain.toFixed(2)}})</span></td>
        <td><b>${{p.afterOppCounterEv.toFixed(2)}}</b> <span class="rem">(ĐThủ tối đa kéo -${{p.oppMaxDrop.toFixed(2)}})</span></td>
        <td><button class="btn ${{isApplied ? 'btn-active' : ''}}" onclick="applyPlan(${{idx}})">${{isApplied ? '✓ Đang áp dụng' : 'Áp dụng (1-click)'}}</button></td>
      </tr>`;
  }}).join('');
}}

function render() {{
  const usedSubs = Object.values(subChoices).filter(Boolean);
  const activeVnLineup = DATA.matches.map((m, idx) => {{
    const sid = subChoices[idx];
    return sid ? DATA.vn_subs.find(s => s.id === Number(sid)) : m.vn;
  }});

  const ambush = analyzeOppAmbush(activeVnLineup);
  const oppTargetSet = new Set(ambush.bestMoves.map(x => x[0]));

  let liveW = 0, liveD = 0, liveL = 0, totalEv = 0;
  const tbody = document.getElementById('matchBody');
  tbody.innerHTML = '';

  DATA.matches.forEach((m, idx) => {{
    const chosenSubId = subChoices[idx];
    const vn = activeVnLineup[idx];
    const opp = m.opp;
    const liveDelta = vn.net - opp.net;
    if (liveDelta > 0) liveW++; else if (liveDelta < 0) liveL++; else liveD++;

    const pr = calcMatchProbs(vn, opp);
    totalEv += pr.ev;

    const deltaCls = pr.projMargin > 0.5 ? 'win' : (pr.projMargin < -0.5 ? 'lose' : 'draw');
    const pwPct = Math.round(pr.pw * 100);
    const threat = ambush.perMatchThreat[idx];
    const isTopOppTarget = oppTargetSet.has(idx);

    let threatHtml = '<span class="badge-safe">An toàn trước dự bị</span>';
    if (threat.sub && threat.drop >= 0.25) {{
      threatHtml = `<span class="badge-warn">${{isTopOppTarget ? '🎯 MỤC TIÊU #1: ' : '⚠️ Nguy cơ cao: '}}${{threat.sub.mgr}}</span>
        <div class="rem">Kéo VN: <b>${{pwPct}}% → ${{Math.round(threat.newPw*100)}}%</b> (-${{threat.drop.toFixed(2)}} EV)</div>`;
    }} else if (threat.sub && threat.drop >= 0.10) {{
      threatHtml = `<span class="badge-mid">⚡ Cảnh giác: ${{threat.sub.mgr}}</span>
        <div class="rem">Kéo VN: ${{pwPct}}% → ${{Math.round(threat.newPw*100)}}% (-${{threat.drop.toFixed(2)}} EV)</div>`;
    }}

    const opts = ['<option value="">-- Giữ đá chính --</option>'].concat(
      [...DATA.vn_subs].sort((a, b) => b.proj_net - a.proj_net).map(s => {{
        const takenElsewhere = usedSubs.includes(String(s.id)) && String(chosenSubId) !== String(s.id);
        const disabled = (takenElsewhere || (!chosenSubId && usedSubs.length >= DATA.max_vn_subs)) ? 'disabled' : '';
        const selected = String(chosenSubId) === String(s.id) ? 'selected' : '';
        return `<option value="${{s.id}}" ${{selected}} ${{disabled}}>${{s.mgr}} (${{s.net}}→${{s.proj_net.toFixed(1)}}đ)</option>`;
      }})
    ).join('');

    tbody.innerHTML += `
      <tr class="${{chosenSubId ? 'sub-active' : ''}} ${{isTopOppTarget && threat.drop >= 0.15 ? 'opp-target' : ''}}">
        <td><b>${{m.no}}</b></td>
        <td>
          <b>${{vn.mgr}}</b> <span class="rem">(${{vn.team}})</span>${{vn.chip ? `<span class="chip">${{vn.chip}}</span>` : ''}}<br>
          <span class="rem">C: ${{vn.cap}} | Còn: <b>${{vn.remaining.length}}</b> (+${{vn.rem_xpts_total.toFixed(1)}} xPts)</span>
        </td>
        <td>
          <b>${{vn.net}}</b>${{vn.hits ? `<span class="hits">(-${{vn.hits}})</span>` : ''}} → <b style="color:#38bdf8">${{vn.proj_net.toFixed(1)}}</b>
        </td>
        <td class="${{deltaCls}}">
          <div>Hiện tại: ${{liveDelta > 0 ? '+'+liveDelta : liveDelta}}</div>
          <div>Dự kiến: ${{pr.projMargin > 0 ? '+' : ''}}${{pr.projMargin.toFixed(1)}}</div>
        </td>
        <td>
          <b class="${{pwPct >= 60 ? 'win' : (pwPct <= 40 ? 'lose' : 'draw')}}">${{pwPct}}%</b>
          <span class="rem">(EV: ${{pr.ev.toFixed(2)}})</span>
          <div class="bar-wrap"><div class="bar-fill" style="width:${{pwPct}}%"></div></div>
        </td>
        <td>
          <b>${{opp.mgr}}</b>${{opp.chip ? `<span class="chip">${{opp.chip}}</span>` : ''}}<br>
          <b>${{opp.net}}</b>${{opp.hits ? `<span class="hits">(-${{opp.hits}})</span>` : ''}} → <b>${{opp.proj_net.toFixed(1)}}</b>
          <span class="rem">(Còn ${{opp.remaining.length}})</span>
        </td>
        <td>
          <div class="diff-vn">VN: ${{pr.diffA.join(', ') || '—'}}</div>
          <div class="diff-opp">ĐThủ: ${{pr.diffB.join(', ') || '—'}}</div>
        </td>
        <td>${{threatHtml}}</td>
        <td><select onchange="onSub(${{idx}}, this.value)">${{opts}}</select></td>
      </tr>`;
  }});

  lastRenderState = {{ liveW, liveD, liveL, totalEv, ambush }};

  document.getElementById('summary').innerHTML = `
    <div class="card">
      <div class="card-title">Tỷ số thực tế hiện tại</div>
      <div class="score-big">VN ${{liveW}} – ${{liveL}} ĐThủ</div>
      <div class="score-sub">Hòa: ${{liveD}} cặp</div>
    </div>
    <div class="card">
      <div class="card-title">Tỷ số Kỳ vọng (xPts)</div>
      <div class="score-big" style="color:#4ade80">${{totalEv.toFixed(2)}} – ${{(11 - totalEv).toFixed(2)}}</div>
      <div class="score-sub">Gốc chưa thay: ${{DATA.base_ev.toFixed(2)}} (Chênh ${{totalEv - DATA.base_ev >= 0 ? '+' : ''}}${{(totalEv - DATA.base_ev).toFixed(2)}})</div>
    </div>
    <div class="card">
      <div class="card-title">Nếu ĐThủ tung 2 Dự bị tối ưu</div>
      <div class="score-big" style="color:#f87171">${{(totalEv - ambush.bestDrop).toFixed(2)}} – ${{(11 - totalEv + ambush.bestDrop).toFixed(2)}}</div>
      <div class="score-sub">Mức đe dọa tối đa: -${{ambush.bestDrop.toFixed(2)}} EV</div>
    </div>
    <div class="card">
      <div class="card-title">Quyền thay người VN</div>
      <div class="score-big">${{usedSubs.length}} / ${{DATA.max_vn_subs}}</div>
      <div class="score-sub">Chọn tay hoặc bấm Top 5 bên dưới</div>
    </div>
  `;

  const alertDiv = document.getElementById('oppAlertBox');
  if (ambush.bestMoves.length && ambush.bestDrop >= 0.15) {{
    const lines = ambush.bestMoves.map(([mi, oi]) => {{
      const m = DATA.matches[mi];
      const osub = DATA.opp_subs[oi];
      const vn = activeVnLineup[mi];
      const b = calcMatchProbs(vn, m.opp);
      const a = calcMatchProbs(vn, osub);
      return `<li><b>Cặp #${{m.no}}</b> (${{vn.mgr}} vs ${{m.opp.mgr}}): Đối thủ có thể tung <b>${{osub.mgr}}</b> (${{osub.net}}→${{osub.proj_net.toFixed(1)}}đ) vào đánh úp, làm cửa thắng VN tụt từ <b>${{Math.round(b.pw*100)}}% → ${{Math.round(a.pw*100)}}%</b> (mất <b>-${{(b.ev - a.ev).toFixed(2)}} EV</b>).</li>`;
    }}).join('');
    alertDiv.innerHTML = `
      <div class="alert-box">
        <div class="alert-title">🚨 Cảnh báo Đối thủ Phản công (Kịch bản nguy hiểm nhất với đội hình VN đang chọn)</div>
        <ul style="margin:0; padding-left:18px; font-size:13px;">${{lines}}</ul>
      </div>`;
  }} else {{
    alertDiv.innerHTML = '';
  }}
}}

function renderSubs(list, elemId) {{
  const sorted = [...list].sort((a, b) => b.proj_net - a.proj_net);
  document.getElementById(elemId).innerHTML = sorted.map(s => `
    <tr>
      <td><b>${{s.mgr}}</b> <span class="rem">(${{s.team || s.id}})</span>${{s.chip ? `<span class="chip">${{s.chip}}</span>` : ''}}</td>
      <td><b>${{s.net}}</b>${{s.hits ? `<span class="hits">(-${{s.hits}})</span>` : ''}}</td>
      <td>+${{s.rem_xpts_total.toFixed(1)}} <span class="rem">(${{s.remaining.length}})</span></td>
      <td><b style="color:#38bdf8">${{s.proj_net.toFixed(1)}}</b></td>
      <td class="rem">${{fmtRem(s.remaining)}}</td>
    </tr>
  `).join('');
}}

renderTopPlans();
render();
renderSubs(DATA.vn_subs, 'vnSubBody');
renderSubs(DATA.opp_subs, 'oppSubBody');
</script>
</body>
</html>"""
    out = OUTPUT_HTML.resolve()
    out.write_text(html, encoding="utf-8")
    return out


def main():
    args = sys.argv[1:]
    no_browser = "--no-browser" in args or os.environ.get("GITHUB_ACTIONS") == "true"
    force_solio = "--refresh-xpts" in args
    gw_override = TARGET_GW
    file_args = []
    for a in args:
        if a.startswith("--gw=") and a.split("=", 1)[1].isdigit():
            gw_override = int(a.split("=", 1)[1])
        elif not a.startswith("--"):
            file_args.append(a)

    gw, players, live, prov_bonus, team_status, xpts_map, xpts_source = get_fpl_context(gw_override, force_refresh_solio=force_solio)
    excel_path = find_excel_file(gw=gw, explicit_path=file_args[0] if file_args else None)
    matches, vn_subs, opp_subs = read_excel(excel_path)

    all_teams = [m["vn"] for m in matches] + [m["opp"] for m in matches] + vn_subs + opp_subs
    print(f"File: {excel_path.name} | GW{gw} | {len(all_teams)} đội | Nguồn xPts: {xpts_source}")

    with ThreadPoolExecutor(max_workers=12) as ex:
        results = list(ex.map(lambda t: analyze_team(t, gw, players, live, prov_bonus, team_status, xpts_map), all_teams))

    by_id = {r["id"]: r for r in results}
    matches_data = [{"no": m["no"], "vn": by_id[m["vn"]["id"]], "opp": by_id[m["opp"]["id"]]} for m in matches]
    vn_subs_data = [by_id[s["id"]] for s in vn_subs]
    opp_subs_data = [by_id[s["id"]] for s in opp_subs]

    base_ev, top_plans = recommend_top_subs(matches_data, vn_subs_data, opp_subs_data, MAX_VN_SUBS, MAX_OPP_SUBS, top_k=5)
    out_path = build_html(gw, excel_path.name, xpts_source, matches_data, vn_subs_data, opp_subs_data, base_ev, top_plans)
    print(f"Xong! Tỷ số kỳ vọng gốc: {base_ev:.2f} | Đã xuất: {out_path}")
    if not no_browser:
        webbrowser.open(out_path.as_uri())


if __name__ == "__main__":
    main()
