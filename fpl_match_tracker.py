import json
import math
import os
import re
import sys
import webbrowser
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timezone, timedelta
from pathlib import Path
import openpyxl
import requests

# ================= CẤU HÌNH =================
MATCHUPS_DIR = Path("matchups")
CACHE_DIR = Path("cache")
OUTPUT_HTML = Path("index.html")
GITHUB_REPO = os.environ.get("GITHUB_REPOSITORY", "DucLMN/vn-fpl-live")
GITHUB_BRANCH = "main"
TARGET_GW = None                             # None = tự lấy vòng hiện tại (is_current)
MAX_VN_SUBS = 2                              # Số quyền thay dự bị tối đa của Vietnam Team
MAX_OPP_SUBS = 2                             # Số quyền thay dự bị tối đa của Đối thủ
SOLIO_URL = "https://fpl.solioanalytics.com/api/data/latest.json"
FPL_BASE = "https://fantasy.premierleague.com/api"
HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
POS_MAP = {1: "GKP", 2: "DEF", 3: "MID", 4: "FWD"}
# ============================================


def extract_gw_from_name(path_obj):
    m = re.search(r"gw\s*0*(\d+)\b", path_obj.stem, re.IGNORECASE)
    return int(m.group(1)) if m else None


def resolve_gw_and_excel(fpl_current_gw, gw_override=None, explicit_path=None):
    """
    Xác định file Excel và Gameweek thực tế cần hiển thị:
    - Nếu có file khớp GW hiện tại -> chạy GW hiện tại.
    - Nếu đã qua deadline vòng mới (VD: GW13) nhưng CHƯA upload file Excel GW13 ->
      tự giữ nguyên vòng gần nhất đã có file (VD: GW12) ở chế độ Chung cuộc & báo chờ Excel GW13,
      tránh kéo nhầm điểm GW13 đắp lên danh sách cặp đấu GW12.
    """
    if explicit_path:
        p = Path(explicit_path)
        if not p.exists():
            raise FileNotFoundError(f"Không tìm thấy file Excel: {p}")
        gw = gw_override or extract_gw_from_name(p) or fpl_current_gw
        return gw, p, False

    search_dirs = [d for d in (MATCHUPS_DIR, Path(".")) if d.exists()]
    candidates = []
    for d in search_dirs:
        candidates.extend(sorted(d.glob("*.xlsx")))
    candidates = [c for c in candidates if not c.name.startswith("~$")]
    if not candidates:
        raise FileNotFoundError("Không tìm thấy file .xlsx nào trong thư mục matchups/ hoặc thư mục gốc.")

    target_gw = gw_override or fpl_current_gw
    matched = [c for c in candidates if extract_gw_from_name(c) == target_gw]
    if matched:
        return target_gw, matched[-1], False

    if gw_override is not None:
        return gw_override, max(candidates, key=lambda p: p.stat().st_mtime), False

    dated_files = [(extract_gw_from_name(c), c) for c in candidates]
    past_files = [(g, c) for g, c in dated_files if g is not None and g <= fpl_current_gw]
    if past_files:
        best_gw, best_file = max(past_files, key=lambda x: (x[0], x[1].stat().st_mtime))
        return best_gw, best_file, (best_gw < fpl_current_gw)

    return fpl_current_gw, max(candidates, key=lambda p: p.stat().st_mtime), False


def load_confirmed_subs(gw):
    """Đọc file chốt thay dự bị hai chiều matchups/subs_gw{gw}.json (nếu có)."""
    for p in (MATCHUPS_DIR / f"subs_gw{gw}.json", Path(f"subs_gw{gw}.json")):
        if p.exists():
            try:
                raw = json.loads(p.read_text(encoding="utf-8"))
                if not isinstance(raw, dict):
                    continue
                if "vn_subs" in raw or "opp_subs" in raw:
                    vn_raw = raw.get("vn_subs") or {}
                    opp_raw = raw.get("opp_subs") or {}
                else:
                    vn_raw, opp_raw = raw, {}
                vn_clean = {str(k): int(v) for k, v in vn_raw.items() if str(v).isdigit()}
                opp_clean = {str(k): int(v) for k, v in opp_raw.items() if str(v).isdigit()}
                return vn_clean, opp_clean, True, p.as_posix()
            except Exception as e:
                print(f"[Cảnh báo] Lỗi đọc file chốt thay người {p}: {e}")
    return {}, {}, False, ""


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


def get_fpl_context(gw_override=None, explicit_excel=None, force_refresh_solio=False):
    bs = requests.get(f"{FPL_BASE}/bootstrap-static/", headers=HEADERS, timeout=20).json()
    fpl_current_ev = next((e for e in bs["events"] if e["is_current"]), None)
    if not fpl_current_ev:
        raise RuntimeError("Không xác định được Gameweek hiện tại.")

    fpl_current_gw = fpl_current_ev["id"]
    fpl_next_ev = next((e for e in bs["events"] if e["is_next"]), None)

    gw, excel_path, waiting_for_current_gw = resolve_gw_and_excel(
        fpl_current_gw, gw_override=gw_override, explicit_path=explicit_excel
    )
    ev_info = next((e for e in bs["events"] if e["id"] == gw), fpl_current_ev)

    clubs = {t["id"]: {"short": t["short_name"], "code": t["code"]} for t in bs["teams"]}
    players = {}
    for p in bs["elements"]:
        club = clubs.get(p["team"], {"short": "???", "code": 0})
        photo_code = str(p.get("code") or str(p.get("photo", "")).replace(".jpg", ""))
        players[p["id"]] = {
            "name": p["web_name"],
            "pos": p["element_type"],
            "pos_name": POS_MAP.get(p["element_type"], "MID"),
            "team": p["team"],
            "club": club["short"],
            "club_code": club["code"],
            "cost": round((p.get("now_cost") or 0) / 10.0, 1),
            "photo_code": photo_code,
        }

    fixtures = requests.get(f"{FPL_BASE}/fixtures/?event={gw}", headers=HEADERS, timeout=20).json()
    live_raw = requests.get(f"{FPL_BASE}/event/{gw}/live/", headers=HEADERS, timeout=20).json()["elements"]
    live = {e["id"]: e["stats"] for e in live_raw}

    # Xác định trạng thái kết thúc vòng đấu
    all_fx_finished = bool(fixtures) and all(f.get("finished_provisional") or f.get("finished") for f in fixtures)
    gw_finished = bool(ev_info.get("finished")) or all_fx_finished
    gw_official = bool(ev_info.get("finished")) and bool(ev_info.get("data_checked"))

    if gw_finished:
        xpts_map, xpts_source = {}, "Vòng đấu đã kết thúc (Điểm chung cuộc)"
    else:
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

    next_expected_gw = fpl_current_gw if waiting_for_current_gw else (fpl_next_ev["id"] if fpl_next_ev else gw + 1)
    next_deadline_vn = ""
    if not waiting_for_current_gw and fpl_next_ev and fpl_next_ev.get("deadline_time"):
        try:
            dt_utc = datetime.fromisoformat(fpl_next_ev["deadline_time"].replace("Z", "+00:00"))
            dt_vn = dt_utc.astimezone(timezone(timedelta(hours=7)))
            next_deadline_vn = dt_vn.strftime("%H:%M %d/%m/%Y (GMT+7)")
        except Exception:
            next_deadline_vn = ""

    # Tạo danh sách khung giờ đang thi đấu [bắt đầu, +3 tiếng] cho các trận chưa kết thúc chính thức
    raw_windows = []
    for fx in fixtures:
        if fx.get("finished"):
            continue
        ko = fx.get("kickoff_time")
        if not ko:
            continue
        try:
            dt_ko = datetime.fromisoformat(ko.replace("Z", "+00:00"))
            raw_windows.append([int(dt_ko.timestamp() * 1000), int((dt_ko + timedelta(hours=3)).timestamp() * 1000)])
        except Exception:
            pass
    raw_windows.sort()
    live_windows = []
    for s_ms, e_ms in raw_windows:
        if live_windows and s_ms <= live_windows[-1][1]:
            live_windows[-1][1] = max(live_windows[-1][1], e_ms)
        else:
            live_windows.append([s_ms, e_ms])

    gw_meta = {
        "gw": gw,
        "fpl_current_gw": fpl_current_gw,
        "gw_finished": gw_finished,
        "gw_official": gw_official,
        "waiting_for_current_gw": waiting_for_current_gw,
        "next_expected_gw": next_expected_gw,
        "next_deadline_vn": next_deadline_vn,
        "live_windows": live_windows,
    }
    return gw_meta, excel_path, players, live, prov_bonus, team_status, xpts_map, xpts_source


def analyze_team(team_info, gw, players, live, prov_bonus, team_status, xpts_map):
    tid = team_info["id"]
    team_name = team_info.get("team", "").strip()

    if not team_name:
        try:
            entry_meta = requests.get(f"{FPL_BASE}/entry/{tid}/", headers=HEADERS, timeout=10).json()
            team_name = entry_meta.get("name") or ""
        except Exception:
            team_name = ""

    try:
        resp = requests.get(f"{FPL_BASE}/entry/{tid}/event/{gw}/picks/", headers=HEADERS, timeout=15)
        data = resp.json()
        if "picks" not in data:
            raise ValueError(data.get("detail", "Không có dữ liệu picks"))
    except Exception as e:
        return {
            **team_info, "team": team_name, "error": str(e),
            "net": 0, "gross": 0, "hits": 0, "overall": 0, "chip": "", "cap": "",
            "cap_info": None, "lineup": [], "remaining": [], "rem_xpts_total": 0.0, "proj_net": 0.0,
        }

    picks = data["picks"]
    chip = data.get("active_chip") or ""
    eh = data.get("entry_history", {})
    hits = eh.get("event_transfers_cost", 0)
    overall_pts = eh.get("total_points", 0)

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
    lineup_details = []
    cap_info = None
    rem_xpts_total = 0.0

    for p in active:
        pid = p["element"]
        pmeta = players[pid]
        mult = cap_mult if pid == effective_cap_id else 1
        raw_pts = p_pts(pid)
        scored_pts = raw_pts * mult
        total_pts += scored_pts
        st = team_status(pmeta["team"])

        rem_xp = 0.0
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
                "name": pmeta["name"],
                "mult": mult,
                "status": st,
                "xp": rem_xp,
            })

        item = {
            "id": pid,
            "name": pmeta["name"],
            "pos": pmeta["pos"],
            "pos_name": pmeta["pos_name"],
            "club": pmeta["club"],
            "club_code": pmeta["club_code"],
            "cost": pmeta["cost"],
            "photo": pmeta["photo_code"],
            "mult": mult,
            "pts": scored_pts,
            "raw_pts": raw_pts,
            "status": st,
            "xp": rem_xp,
        }
        lineup_details.append(item)
        if pid == effective_cap_id:
            cap_info = item

    lineup_details.sort(key=lambda x: (x["pos"], -x["pts"], x["name"]))
    net = total_pts - hits
    return {
        **team_info,
        "team": team_name,
        "net": net,
        "gross": total_pts,
        "hits": hits,
        "overall": overall_pts,
        "chip": chip,
        "cap": players[effective_cap_id]["name"] if effective_cap_id else "",
        "cap_info": cap_info,
        "lineup": lineup_details,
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


def calc_base_ev(matches_data, vn_subs_data, opp_subs_data, server_vn_subs=None, server_opp_subs=None):
    server_vn_subs = server_vn_subs or {}
    server_opp_subs = server_opp_subs or {}
    vn_by_id = {s["id"]: s for s in vn_subs_data}
    opp_by_id = {s["id"]: s for s in opp_subs_data}

    total_ev = 0.0
    for m in matches_data:
        m_no = str(m["no"])
        vn = vn_by_id.get(server_vn_subs.get(m_no), m["vn"])
        opp = opp_by_id.get(server_opp_subs.get(m_no), m["opp"])
        _, pw, pd, _ = match_win_probs(vn, opp)
        total_ev += pw + 0.5 * pd
    return round(total_ev, 2)


def build_html(gw_meta, excel_name, xpts_source, matches_data, vn_subs_data, opp_subs_data, base_ev, server_vn_subs, server_opp_subs, has_server_subs_file):
    gw = gw_meta["gw"]
    vn_tz = timezone(timedelta(hours=7))
    updated_str = datetime.now(vn_tz).strftime("%H:%M %d/%m/%Y (GMT+7)")
    build_id = str(int(datetime.now(timezone.utc).timestamp()))
    payload = json.dumps({
        "gw": gw,
        "build_id": build_id,
        "live_windows": gw_meta.get("live_windows", []),
        "fpl_current_gw": gw_meta["fpl_current_gw"],
        "gw_finished": gw_meta["gw_finished"],
        "gw_official": gw_meta["gw_official"],
        "waiting_for_current_gw": gw_meta["waiting_for_current_gw"],
        "next_expected_gw": gw_meta["next_expected_gw"],
        "next_deadline_vn": gw_meta["next_deadline_vn"],
        "updated": updated_str,
        "excel_name": excel_name,
        "xpts_source": xpts_source,
        "github_repo": GITHUB_REPO,
        "github_branch": GITHUB_BRANCH,
        "max_vn_subs": MAX_VN_SUBS,
        "max_opp_subs": MAX_OPP_SUBS,
        "server_vn_subs": server_vn_subs,
        "server_opp_subs": server_opp_subs,
        "has_server_subs_file": has_server_subs_file,
        "matches": matches_data,
        "vn_subs": vn_subs_data,
        "opp_subs": opp_subs_data,
        "base_ev": base_ev,
    }, ensure_ascii=False)

    page_title = (
        f"FPL GW{gw} — Kết Quả Chung Cuộc"
        if gw_meta["gw_finished"]
        else f"FPL GW{gw} — Theo dõi Live & Thay Dự bị Hai Chiều"
    )
    h1_badge = (
        '<span class="status-pill pill-final">🏆 KẾT QUẢ CHUNG CUỘC</span>'
        if gw_meta["gw_official"]
        else (
            '<span class="status-pill pill-final-prov">🏁 CHUNG CUỘC (TẠM TÍNH)</span>'
            if gw_meta["gw_finished"]
            else '<span class="status-pill pill-live">● ĐANG DIỄN RA (LIVE)</span>'
        )
    )

    html = f"""<!DOCTYPE html>
<html lang="vi">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<meta name="fpl-build" content="{build_id}">
<title>{page_title}</title>
<style>
  * {{ box-sizing: border-box; }}
  body {{ font-family: Inter, Segoe UI, Arial, sans-serif; background: #0f172a; color: #e2e8f0; margin: 16px; }}
  h1 {{ margin: 0 0 6px 0; font-size: 21px; display: flex; align-items: center; gap: 10px; flex-wrap: wrap; }}
  h2 {{ margin: 18px 0 10px 0; font-size: 16px; color: #f8fafc; }}
  .status-pill {{ font-size: 11.5px; font-weight: 800; padding: 3px 10px; border-radius: 999px; letter-spacing: 0.4px; }}
  .pill-live {{ background: #14532d; color: #4ade80; border: 1px solid #22c55e; }}
  .pill-final {{ background: #713f12; color: #fde047; border: 1px solid #eab308; }}
  .pill-final-prov {{ background: #1e3a8a; color: #93c5fd; border: 1px solid #3b82f6; }}
  .subtitle {{ font-size: 12.5px; color: #94a3b8; margin-bottom: 14px; line-height: 1.5; }}
  .summary {{ display: flex; gap: 12px; margin-bottom: 16px; flex-wrap: wrap; }}
  .card {{ background: #1e293b; padding: 12px 16px; border-radius: 10px; border: 1px solid #334155; min-width: 185px; flex: 1; }}
  .card-title {{ font-size: 12px; color: #94a3b8; margin-bottom: 4px; }}
  .score-big {{ font-size: 22px; font-weight: 700; color: #38bdf8; }}
  .score-sub {{ font-size: 12px; color: #cbd5e1; margin-top: 2px; }}
  .waiting-banner {{
    background: linear-gradient(90deg, #1e1b4b, #312e81); border: 1px solid #6366f1;
    border-radius: 10px; padding: 12px 16px; margin-bottom: 14px;
    display: flex; justify-content: space-between; align-items: center; gap: 12px; flex-wrap: wrap;
  }}
  .waiting-banner.urgent {{
    background: linear-gradient(90deg, #431407, #7c2d12); border-color: #f97316;
  }}
  .waiting-text {{ font-size: 13px; color: #e0e7ff; line-height: 1.5; }}
  .waiting-banner.urgent .waiting-text {{ color: #ffedd5; }}
  .alert-box {{ background: #3b1219; border: 1px solid #ef4444; border-radius: 10px; padding: 12px 16px; margin-bottom: 14px; }}
  .alert-title {{ font-weight: 700; color: #fca5a5; margin-bottom: 6px; font-size: 14px; }}
  .confirm-banner {{
    background: #064e3b; border: 1px solid #10b981; border-radius: 10px;
    padding: 11px 16px; margin-bottom: 14px; display: none;
    justify-content: space-between; align-items: center; gap: 10px; flex-wrap: wrap;
  }}
  .confirm-banner.show {{ display: flex; }}
  .confirm-banner-text {{ font-size: 13px; color: #d1fae5; line-height: 1.5; }}
  .plan-box {{ background: #172554; border: 1px solid #3b82f6; border-radius: 10px; padding: 12px 16px; margin-bottom: 18px; }}
  .section-bar {{ display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px; margin: 14px 0 10px 0; }}
  .section-bar h2 {{ margin: 0; }}
  .toolbar-actions {{ display: flex; align-items: center; gap: 8px; flex-wrap: wrap; }}
  .toggle-label {{ font-size: 12px; color: #cbd5e1; display: inline-flex; align-items: center; gap: 6px; cursor: pointer; background: #1e293b; padding: 5px 10px; border-radius: 8px; border: 1px solid #334155; }}
  .table-wrap {{ width: 100%; overflow-x: auto; }}
  table {{ width: 100%; border-collapse: collapse; background: #1e293b; border-radius: 10px; overflow: hidden; margin-bottom: 18px; font-size: 13px; }}
  th, td {{ padding: 8px 9px; border-bottom: 1px solid #334155; text-align: left; vertical-align: top; }}
  th {{ background: #334155; color: #f8fafc; font-weight: 600; white-space: nowrap; }}
  tr.match-row {{ transition: background 0.15s; }}
  tr.match-row:hover {{ background: #26354d; }}
  .win {{ color: #4ade80; font-weight: 700; }}
  .lose {{ color: #f87171; font-weight: 700; }}
  .draw {{ color: #facc15; font-weight: 700; }}
  .res-pill {{ display: inline-block; font-size: 11.5px; font-weight: 800; padding: 3px 9px; border-radius: 6px; white-space: nowrap; }}
  .res-win {{ background: #14532d; color: #4ade80; border: 1px solid #22c55e; }}
  .res-lose {{ background: #7f1d1d; color: #fca5a5; border: 1px solid #ef4444; }}
  .res-draw {{ background: #713f12; color: #fde047; border: 1px solid #eab308; }}
  .chip {{ display: inline-block; background: #7c3aed; color: #fff; font-size: 10.5px; padding: 1px 5px; border-radius: 4px; margin-left: 4px; }}
  .badge-sub-in {{ display: inline-block; background: #059669; color: #fff; font-size: 10px; font-weight: 700; padding: 1px 5px; border-radius: 4px; margin-left: 4px; }}
  .badge-sub-draft {{ display: inline-block; background: #2563eb; color: #fff; font-size: 10px; font-weight: 700; padding: 1px 5px; border-radius: 4px; margin-left: 4px; }}
  .badge-opp-in {{ display: inline-block; background: #9333ea; color: #fff; font-size: 10px; font-weight: 700; padding: 1px 5px; border-radius: 4px; margin-left: 4px; }}
  .badge-opp-draft {{ display: inline-block; background: #c026d3; color: #fff; font-size: 10px; font-weight: 700; padding: 1px 5px; border-radius: 4px; margin-left: 4px; }}
  .badge-warn {{ display: inline-block; background: #991b1b; color: #fecaca; font-size: 11px; padding: 2px 6px; border-radius: 4px; margin-top: 4px; border: 1px solid #ef4444; }}
  .badge-mid {{ display: inline-block; background: #78350f; color: #fde68a; font-size: 11px; padding: 2px 6px; border-radius: 4px; margin-top: 4px; border: 1px solid #f59e0b; }}
  .badge-safe {{ display: inline-block; background: #14532d; color: #bbf7d0; font-size: 11px; padding: 2px 6px; border-radius: 4px; margin-top: 4px; }}
  .hits {{ color: #fb923c; font-size: 11.5px; }}
  .rem {{ font-size: 11.5px; color: #cbd5e1; }}
  .sub-note {{ font-size: 11px; color: #6ee7b7; margin-top: 2px; }}
  .opp-note {{ font-size: 11px; color: #e9d5ff; margin-top: 2px; }}
  .diff-vn {{ color: #86efac; font-size: 11.5px; }}
  .diff-opp {{ color: #fca5a5; font-size: 11.5px; }}
  .bar-wrap {{ width: 92px; height: 8px; background: #7f1d1d; border-radius: 4px; overflow: hidden; margin-top: 4px; }}
  .bar-fill {{ height: 100%; background: #22c55e; }}
  .sub-pick-group {{ display: flex; flex-direction: column; gap: 5px; min-width: 175px; }}
  .sub-pick-row {{ display: flex; align-items: center; gap: 5px; }}
  .sub-lbl {{ font-size: 10.5px; font-weight: 700; padding: 2px 5px; border-radius: 4px; width: 28px; text-align: center; flex-shrink: 0; }}
  .sub-lbl-vn {{ background: #1d4ed8; color: #dbeafe; }}
  .sub-lbl-opp {{ background: #7e22ce; color: #f3e8ff; }}
  select {{ background: #0f172a; color: #f8fafc; border: 1px solid #475569; padding: 3px 5px; border-radius: 6px; font-size: 11.5px; width: 150px; }}
  select.sel-opp {{ border-color: #7e22ce; }}
  .btn {{ background: #2563eb; color: #fff; border: none; padding: 6px 11px; border-radius: 6px; cursor: pointer; font-size: 12px; font-weight: 600; text-decoration: none; display: inline-block; }}
  .btn:hover {{ background: #1d4ed8; }}
  .btn:disabled {{ opacity: 0.45; cursor: not-allowed; }}
  .btn-confirm {{ background: #16a34a; }}
  .btn-confirm:hover {{ background: #15803d; }}
  .btn-github {{ background: #7c3aed; }}
  .btn-github:hover {{ background: #6d28d9; }}
  .btn-upload {{ background: #ea580c; }}
  .btn-upload:hover {{ background: #c2410c; }}
  .btn-active {{ background: #16a34a; }}
  .btn-copy {{ background: #0d9488; }}
  .btn-copy:hover {{ background: #0f766e; }}
  .btn-reset {{ background: #475569; }}
  .btn-reset:hover {{ background: #334155; }}
  .btn-view {{ background: #4f46e5; padding: 3px 8px; font-size: 11px; margin-top: 5px; display: inline-block; }}
  .btn-view:hover {{ background: #4338ca; }}
  .sub-active {{ background: #172554 !important; }}
  .sub-confirmed {{ background: #0b3b2c !important; }}
  .opp-sub-row {{ box-shadow: inset -4px 0 0 #a855f7; }}
  .opp-target {{ box-shadow: inset 4px 0 0 #ef4444; }}
  .hidden {{ display: none !important; }}
  .grid2 {{ display: grid; grid-template-columns: 1fr 1fr; gap: 18px; }}
  @media (max-width: 1100px) {{ .grid2 {{ grid-template-columns: 1fr; }} }}

  /* ===== RIVALS HOVER / PINNED POPOVER ===== */
  .rv-backdrop {{ display: none; position: fixed; inset: 0; background: rgba(15, 23, 42, 0.58); backdrop-filter: blur(2px); z-index: 9998; }}
  .rv-backdrop.pinned {{ display: block; }}
  .rv-popover {{
    display: none; position: fixed; z-index: 9999;
    width: min(860px, calc(100vw - 24px)); max-height: calc(100vh - 28px);
    overflow-y: auto; background: #ffffff; color: #0f172a;
    border-radius: 16px; box-shadow: 0 24px 60px rgba(0, 0, 0, 0.45), 0 0 0 1px rgba(148, 163, 184, 0.35);
    padding: 18px 20px; left: 50%; top: 50%; transform: translate(-50%, -50%);
    pointer-events: auto;
  }}
  .rv-popover.open {{ display: block; }}
  .rv-popover.hover-mode {{ box-shadow: 0 20px 50px rgba(0, 0, 0, 0.4), 0 0 0 2px #6366f1; }}
  .rv-topbar {{ display: flex; justify-content: space-between; align-items: center; margin-bottom: 12px; padding-bottom: 8px; border-bottom: 1px solid #e2e8f0; gap: 8px; flex-wrap: wrap; }}
  .rv-topbar-hint {{ font-size: 12px; color: #64748b; }}
  .rv-close-btn {{ background: #f1f5f9; color: #334155; border: 1px solid #cbd5e1; border-radius: 8px; padding: 4px 10px; font-size: 12px; font-weight: 600; cursor: pointer; }}
  .rv-close-btn:hover {{ background: #e2e8f0; }}
  .rv-head-grid {{ display: grid; grid-template-columns: 1fr 1fr; gap: 14px; margin-bottom: 14px; }}
  @media (max-width: 680px) {{ .rv-head-grid {{ grid-template-columns: 1fr; }} }}
  .rv-team-card {{ border-radius: 14px; padding: 14px 16px; background: #fafbff; border: 1.5px solid #c7d2fe; }}
  .rv-team-card.rival {{ background: #fdfaff; border-color: #e9d5ff; text-align: right; }}
  .rv-label {{ font-size: 10.5px; font-weight: 700; letter-spacing: 0.6px; text-transform: uppercase; color: #4f46e5; }}
  .rv-team-card.rival .rv-label {{ color: #9333ea; }}
  .rv-team-title {{ font-size: 18px; font-weight: 800; color: #0f172a; margin: 3px 0 2px; display: flex; align-items: center; gap: 6px; }}
  .rv-team-card.rival .rv-team-title {{ justify-content: flex-end; }}
  .rv-team-link {{ color: #64748b; text-decoration: none; font-size: 13px; }}
  .rv-team-link:hover {{ color: #4f46e5; }}
  .rv-mgr-sub {{ font-size: 12.5px; color: #64748b; padding-bottom: 10px; margin-bottom: 10px; border-bottom: 1px solid #e2e8f0; }}
  .rv-score-row {{ display: flex; align-items: flex-end; justify-content: space-between; gap: 8px; }}
  .rv-team-card.rival .rv-score-row {{ flex-direction: row-reverse; }}
  .rv-pts-label {{ font-size: 10.5px; font-weight: 700; color: #64748b; letter-spacing: 0.4px; }}
  .rv-pts-num {{ font-size: 32px; font-weight: 800; line-height: 1.05; color: #4f46e5; }}
  .rv-team-card.rival .rv-pts-num {{ color: #9333ea; }}
  .rv-delta-pill {{ display: inline-block; font-size: 12px; font-weight: 700; padding: 3px 9px; border-radius: 999px; margin-left: 6px; vertical-align: middle; }}
  .rv-delta-pos {{ background: #dcfce7; color: #15803d; border: 1px solid #86efac; }}
  .rv-delta-neg {{ background: #fee2e2; color: #b91c1c; border: 1px solid #fca5a5; }}
  .rv-delta-zero {{ background: #fef9c3; color: #a16207; border: 1px solid #fde047; }}
  .rv-ovr-pill {{ background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 999px; padding: 4px 10px; font-size: 12px; color: #475569; white-space: nowrap; }}
  .rv-ovr-pill b {{ color: #0f172a; }}
  .rv-share-wrap {{ margin-bottom: 16px; }}
  .rv-share-meta {{ display: flex; justify-content: space-between; align-items: center; font-size: 12px; margin-bottom: 6px; font-weight: 600; }}
  .rv-share-left {{ color: #4f46e5; }}
  .rv-share-right {{ color: #9333ea; }}
  .rv-shared-pill {{ background: #f8fafc; border: 1px solid #e2e8f0; color: #475569; padding: 2px 10px; border-radius: 999px; font-size: 11.5px; font-weight: 600; }}
  .rv-share-bar {{ height: 7px; border-radius: 999px; background: #e9d5ff; overflow: hidden; display: flex; }}
  .rv-share-fill-l {{ background: linear-gradient(90deg, #4f46e5, #6366f1); height: 100%; }}
  .rv-share-fill-r {{ background: linear-gradient(90deg, #a855f7, #9333ea); height: 100%; flex: 1; }}
  .rv-sec-head {{ display: flex; justify-content: space-between; align-items: center; margin: 14px 0 8px; padding-top: 10px; border-top: 1px solid #f1f5f9; }}
  .rv-sec-title {{ font-size: 13.5px; font-weight: 800; color: #0f172a; display: flex; align-items: center; gap: 6px; }}
  .rv-sec-sub {{ font-size: 11.5px; color: #64748b; }}
  .rv-cap-grid {{ display: grid; grid-template-columns: 1fr 1fr; gap: 12px; margin-bottom: 14px; }}
  @media (max-width: 680px) {{ .rv-cap-grid {{ grid-template-columns: 1fr; }} }}
  .rv-cap-card {{ display: flex; align-items: center; justify-content: space-between; padding: 10px 14px; border-radius: 12px; background: #fafbff; border: 1px solid #c7d2fe; }}
  .rv-cap-card.rival {{ background: #fdfaff; border-color: #e9d5ff; }}
  .rv-diff-grid {{ display: grid; grid-template-columns: 1fr 1fr; gap: 14px; }}
  @media (max-width: 680px) {{ .rv-diff-grid {{ grid-template-columns: 1fr; }} }}
  .rv-diff-col {{ border: 1px solid #e2e8f0; border-radius: 12px; padding: 10px 12px; background: #ffffff; }}
  .rv-diff-header {{ display: flex; justify-content: space-between; align-items: center; padding-bottom: 8px; margin-bottom: 6px; border-bottom: 1px solid #f1f5f9; font-size: 12.5px; font-weight: 700; }}
  .rv-diff-header.vn {{ color: #4f46e5; }}
  .rv-diff-header.opp {{ color: #9333ea; }}
  .rv-player-row {{ display: flex; align-items: center; justify-content: space-between; padding: 6px 2px; border-bottom: 1px solid #f8fafc; gap: 8px; }}
  .rv-player-row:last-child {{ border-bottom: none; }}
  .rv-p-left {{ display: flex; align-items: center; gap: 9px; min-width: 0; }}
  .rv-avatar-wrap {{ position: relative; width: 38px; height: 42px; flex-shrink: 0; }}
  .rv-avatar {{ width: 38px; height: 42px; object-fit: contain; object-position: bottom; border-radius: 8px; background: #f1f5f9; }}
  .rv-club-badge {{ position: absolute; right: -3px; bottom: -2px; width: 16px; height: 16px; background: #fff; border-radius: 50%; padding: 1px; box-shadow: 0 1px 3px rgba(0,0,0,0.2); }}
  .rv-p-name {{ font-size: 13px; font-weight: 700; color: #0f172a; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }}
  .rv-p-meta {{ display: flex; align-items: center; gap: 5px; margin-top: 2px; font-size: 11px; color: #64748b; flex-wrap: wrap; }}
  .rv-pos {{ font-size: 10px; font-weight: 800; padding: 1px 5px; border-radius: 4px; }}
  .rv-pos-GKP {{ background: #fef3c7; color: #b45309; }}
  .rv-pos-DEF {{ background: #dbeafe; color: #1d4ed8; }}
  .rv-pos-MID {{ background: #dcfce7; color: #15803d; }}
  .rv-pos-FWD {{ background: #fee2e2; color: #b91c1c; }}
  .rv-cap-tag {{ background: #ffedd5; color: #c2410c; font-size: 10px; font-weight: 800; padding: 1px 5px; border-radius: 4px; }}
  .rv-st-rem {{ background: #e0f2fe; color: #0369a1; font-size: 10px; font-weight: 700; padding: 1px 5px; border-radius: 4px; }}
  .rv-st-live {{ background: #dcfce7; color: #15803d; font-size: 10px; font-weight: 700; padding: 1px 5px; border-radius: 4px; }}
  .rv-p-pts {{ font-size: 14px; font-weight: 800; color: #4f46e5; white-space: nowrap; text-align: right; }}
  .rv-p-pts.rival {{ color: #9333ea; }}
  .rv-p-xp {{ font-size: 10.5px; color: #64748b; font-weight: 600; }}
  .live-toast {{
    display: none; position: fixed; right: 18px; bottom: 18px; z-index: 9990;
    background: #0f766e; color: #f0fdfa; border: 1px solid #2dd4bf;
    padding: 10px 14px; border-radius: 10px; box-shadow: 0 12px 30px rgba(0,0,0,0.4);
    font-size: 13px; font-weight: 600; cursor: pointer;
  }}
  .live-toast.show {{ display: block; }}
</style>
</head>
<body>
  <h1><span>FPL GW{gw} — Vietnam Team Matchup</span> {h1_badge}</h1>
  <div class="subtitle">
    Cập nhật lúc: <b>{updated_str}</b> | File: <b>{excel_name}</b> | Nguồn xPts: <b>{xpts_source}</b><span id="autoRefreshStatus"></span>
  </div>

  <div class="summary" id="summary"></div>
  <div id="waitingBanner"></div>
  <div id="confirmBanner" class="confirm-banner"></div>
  <div id="oppAlertBox"></div>

  <!-- 1. BẢNG ĐỐI CHIẾU 11 CẶP ĐẤU CHÍNH THỨC -->
  <div class="section-bar">
    <h2 id="mainTableTitle">Bảng Đối chiếu 11 Cặp Đấu Chính Thức</h2>
    <div class="toolbar-actions">
      <label class="toggle-label">
        <input type="checkbox" id="hoverToggle">
        Xem nhanh khi rê chuột vào nút 🔍 Soi
      </label>
      <button class="btn btn-confirm" id="confirmBtn" onclick="confirmSubstitutions()">✅ Xác nhận thay dự bị</button>
      <button class="btn btn-copy" id="copyBtn" onclick="copyReport()">📋 Copy báo cáo gửi nhóm</button>
      <button class="btn btn-reset" id="resetBtn" onclick="resetSubs()">Khôi phục đội hình gốc</button>
    </div>
  </div>
  <div class="table-wrap">
    <table>
      <thead id="matchHead"></thead>
      <tbody id="matchBody"></tbody>
    </table>
  </div>

  <!-- 2. TOP 5 PHƯƠNG ÁN THAY DỰ BỊ VN TỐI ƯU (TỰ ẨN KHI VÒNG ĐẤU ĐÃ KẾT THÚC) -->
  <div class="plan-box" id="topPlansSection">
    <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:8px; flex-wrap:wrap; gap:8px;">
      <div style="font-weight:700; color:#93c5fd; font-size:14.5px;" id="topPlansTitle">Top 5 Phương án Thay Dự bị VN Tối ưu</div>
      <span class="rem">Tự động cập nhật lại nếu bạn nhập dự bị của Đối thủ ở cột cuối bảng trên</span>
    </div>
    <div class="table-wrap">
      <table style="margin-bottom:0;">
        <thead>
          <tr>
            <th>#</th>
            <th>Phương án đề xuất (Cặp → Dự bị VN vào)</th>
            <th>EV mới (Tăng thêm)</th>
            <th>Nếu ĐThủ dùng quyền thay còn lại</th>
            <th>Thao tác</th>
          </tr>
        </thead>
        <tbody id="topPlansBody"></tbody>
      </table>
    </div>
  </div>

  <div class="grid2">
    <div class="table-wrap">
      <h2 id="vnSubTitle">Dự bị Vietnam Team</h2>
      <table>
        <thead id="vnSubHead"></thead>
        <tbody id="vnSubBody"></tbody>
      </table>
    </div>
    <div class="table-wrap">
      <h2 id="oppSubTitle">Dự bị Đối thủ</h2>
      <table>
        <thead id="oppSubHead"></thead>
        <tbody id="oppSubBody"></tbody>
      </table>
    </div>
  </div>

  <div id="rvBackdrop" class="rv-backdrop" onclick="closeRivalsModal()"></div>
  <div id="rvPopover" class="rv-popover" onmouseenter="cancelHideRivals()" onmouseleave="scheduleHideRivals()"></div>
  <div id="liveToast" class="live-toast" onclick="window.location.reload()">🔄 Đã có điểm live mới — Bấm để tải lại</div>

<script>
const DATA = {payload};
const STORAGE_KEY = `fpl_confirmed_subs_v2_gw${{DATA.gw}}`;

let vnSubChoices = {{}};    // matchIdx -> String(vnSubId)
let oppSubChoices = {{}};   // matchIdx -> String(oppSubId)
let isConfirmed = false;
let confirmedSource = '';   // 'github' | 'url' | 'local'
let editFinalSubs = false;  // Cho phép mở chỉnh sửa bổ sung khi vòng đã xong nếu quên lưu trước đó
let activePlanIdx = null;
let currentTopPlans = [];
let lastRenderState = {{}};
let rvHoverTimer = null;
let rvHideTimer = null;
let rvPinned = false;
let rvCurrentIdx = null;

function matchNoToIdx(matchNoStr) {{
  return DATA.matches.findIndex(m => String(m.no) === String(matchNoStr));
}}

function parsePairParam(str, validList) {{
  const res = {{}};
  if (!str) return res;
  str.split(',').forEach(pair => {{
    const [mNo, sId] = pair.split(':');
    const idx = matchNoToIdx(mNo);
    if (idx >= 0 && validList.some(s => String(s.id) === String(sId))) {{
      res[idx] = String(sId);
    }}
  }});
  return res;
}}

function mapToChoiceObj(rawMap, validList) {{
  const res = {{}};
  if (!rawMap) return res;
  Object.entries(rawMap).forEach(([mNo, sId]) => {{
    const idx = matchNoToIdx(mNo);
    if (idx >= 0 && validList.some(s => String(s.id) === String(sId))) {{
      res[idx] = String(sId);
    }}
  }});
  return res;
}}

function initSubstitutions() {{
  const params = new URLSearchParams(window.location.search);
  const urlVn = params.get('vn') || params.get('subs');
  const urlOpp = params.get('opp');
  if (urlVn || urlOpp) {{
    vnSubChoices = parsePairParam(urlVn, DATA.vn_subs);
    oppSubChoices = parsePairParam(urlOpp, DATA.opp_subs);
    if (Object.keys(vnSubChoices).length || Object.keys(oppSubChoices).length) {{
      isConfirmed = true;
      confirmedSource = 'url';
      return;
    }}
  }}

  const srvVn = mapToChoiceObj(DATA.server_vn_subs, DATA.vn_subs);
  const srvOpp = mapToChoiceObj(DATA.server_opp_subs, DATA.opp_subs);
  if (Object.keys(srvVn).length || Object.keys(srvOpp).length) {{
    vnSubChoices = srvVn;
    oppSubChoices = srvOpp;
    isConfirmed = true;
    confirmedSource = 'github';
    return;
  }}

  try {{
    const saved = JSON.parse(localStorage.getItem(STORAGE_KEY) || 'null');
    if (saved) {{
      vnSubChoices = mapToChoiceObj(saved.vn_subs, DATA.vn_subs);
      oppSubChoices = mapToChoiceObj(saved.opp_subs, DATA.opp_subs);
      if (Object.keys(vnSubChoices).length || Object.keys(oppSubChoices).length) {{
        isConfirmed = true;
        confirmedSource = 'local';
      }}
    }}
  }} catch (e) {{}}
}}

function choicesToMatchNoMap(choicesObj) {{
  const map = {{}};
  Object.entries(choicesObj).forEach(([idx, sId]) => {{
    if (sId) map[String(DATA.matches[Number(idx)].no)] = Number(sId);
  }});
  return map;
}}

function syncUrlWithSubs(includeSubs) {{
  try {{
    const url = new URL(window.location.href);
    url.searchParams.delete('subs');
    const vnPairs = Object.entries(choicesToMatchNoMap(vnSubChoices)).map(([no, id]) => `${{no}}:${{id}}`);
    const oppPairs = Object.entries(choicesToMatchNoMap(oppSubChoices)).map(([no, id]) => `${{no}}:${{id}}`);
    if (includeSubs && vnPairs.length) url.searchParams.set('vn', vnPairs.join(','));
    else url.searchParams.delete('vn');
    if (includeSubs && oppPairs.length) url.searchParams.set('opp', oppPairs.join(','));
    else url.searchParams.delete('opp');
    window.history.replaceState({{}}, '', url.toString());
  }} catch (e) {{}}
}}

function confirmSubstitutions() {{
  const vnMap = choicesToMatchNoMap(vnSubChoices);
  const oppMap = choicesToMatchNoMap(oppSubChoices);
  if (!Object.keys(vnMap).length && !Object.keys(oppMap).length) {{
    alert('Bạn chưa chọn đội dự bị nào (của VN hoặc Đối thủ).');
    return;
  }}
  isConfirmed = true;
  editFinalSubs = false;
  confirmedSource = 'local';
  try {{
    localStorage.setItem(STORAGE_KEY, JSON.stringify({{ gw: DATA.gw, vn_subs: vnMap, opp_subs: oppMap, savedAt: new Date().toISOString() }}));
  }} catch (e) {{}}
  syncUrlWithSubs(true);
  renderAll();
}}

function unlockSubstitutions() {{
  isConfirmed = false;
  confirmedSource = '';
  if (DATA.gw_finished) editFinalSubs = true;
  try {{ localStorage.removeItem(STORAGE_KEY); }} catch (e) {{}}
  syncUrlWithSubs(false);
  renderAll();
}}

function toggleEditFinalSubs() {{
  editFinalSubs = !editFinalSubs;
  if (editFinalSubs) isConfirmed = false;
  renderAll();
}}

function saveSubsToGitHub() {{
  const vnMap = choicesToMatchNoMap(vnSubChoices);
  const oppMap = choicesToMatchNoMap(oppSubChoices);
  const jsonText = JSON.stringify({{ vn_subs: vnMap, opp_subs: oppMap }}, null, 2);
  const fileName = `subs_gw${{DATA.gw}}.json`;
  const repo = DATA.github_repo || 'DucLMN/vn-fpl-live';
  const branch = DATA.github_branch || 'main';

  if (navigator.clipboard) {{
    navigator.clipboard.writeText(jsonText).catch(() => {{}});
  }}

  if (DATA.has_server_subs_file) {{
    alert(`File matchups/${{fileName}} đã tồn tại trên GitHub.\nNội dung JSON 2 chiều mới đã được copy sẵn vào bộ nhớ tạm:\n\n${{jsonText}}\n\nTrình duyệt sẽ mở trang chỉnh sửa trên GitHub — bạn chỉ cần dán đè (Ctrl+A, Ctrl+V) rồi bấm "Commit changes".`);
    window.open(`https://github.com/${{repo}}/edit/${{branch}}/matchups/${{fileName}}`, '_blank');
  }} else {{
    const url = `https://github.com/${{repo}}/new/${{branch}}/matchups?filename=${{encodeURIComponent(fileName)}}&value=${{encodeURIComponent(jsonText)}}`;
    window.open(url, '_blank');
  }}
}}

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

function analyzeOppAmbush(activeVnLineup, activeOppLineup, usedOppChoices) {{
  const nM = DATA.matches.length;
  const usedOppSubIds = new Set(Object.values(usedOppChoices).filter(Boolean).map(String));
  const usedOppMatchIdxs = new Set(Object.keys(usedOppChoices).filter(k => usedOppChoices[k]).map(Number));
  const remOppQuota = Math.max(0, DATA.max_opp_subs - usedOppMatchIdxs.size);

  const availOppSubs = DATA.opp_subs
    .map((s, origIdx) => ({{ sub: s, origIdx }}))
    .filter(x => !usedOppSubIds.has(String(x.sub.id)));

  const perMatchThreat = [];
  const dropMat = Array.from({{ length: nM }}, () => Array(availOppSubs.length).fill(0));

  for (let i = 0; i < nM; i++) {{
    const vn = activeVnLineup[i];
    const opp = activeOppLineup[i];
    const base = calcMatchProbs(vn, opp);
    let worst = {{ drop: 0, sub: null, newPw: base.pw, newEv: base.ev, alreadySubbed: usedOppMatchIdxs.has(i) }};

    if (remOppQuota > 0 && !usedOppMatchIdxs.has(i)) {{
      for (let j = 0; j < availOppSubs.length; j++) {{
        const osub = availOppSubs[j].sub;
        const after = calcMatchProbs(vn, osub);
        const drop = Math.max(0, base.ev - after.ev);
        dropMat[i][j] = drop;
        if (drop > worst.drop) {{
          worst = {{ drop, sub: osub, newPw: after.pw, newEv: after.ev, newMargin: after.projMargin, alreadySubbed: false }};
        }}
      }}
    }}
    perMatchThreat.push(worst);
  }}

  let bestDrop = 0, bestMoves = [];
  const eligM = [];
  for (let i = 0; i < nM; i++) if (!usedOppMatchIdxs.has(i)) eligM.push(i);

  if (remOppQuota >= 1 && availOppSubs.length >= 1) {{
    for (const i of eligM) {{
      for (let j = 0; j < availOppSubs.length; j++) {{
        if (dropMat[i][j] > bestDrop) {{
          bestDrop = dropMat[i][j];
          bestMoves = [[i, availOppSubs[j].origIdx]];
        }}
      }}
    }}
  }}
  if (remOppQuota >= 2 && availOppSubs.length >= 2) {{
    for (let a = 0; a < eligM.length; a++) {{
      for (let b = a + 1; b < eligM.length; b++) {{
        const i1 = eligM[a], i2 = eligM[b];
        for (let j1 = 0; j1 < availOppSubs.length; j1++) {{
          for (let j2 = 0; j2 < availOppSubs.length; j2++) {{
            if (j1 === j2) continue;
            const d = dropMat[i1][j1] + dropMat[i2][j2];
            if (d > bestDrop) {{
              bestDrop = d;
              bestMoves = [[i1, availOppSubs[j1].origIdx], [i2, availOppSubs[j2].origIdx]];
            }}
          }}
        }}
      }}
    }}
  }}

  return {{ perMatchThreat, bestDrop, bestMoves, remOppQuota }};
}}

function computeDynamicTopPlans(activeOppLineup) {{
  const nM = DATA.matches.length;
  const nS = DATA.vn_subs.length;
  const baseVnLineup = DATA.matches.map(m => m.vn);

  const baseEv = [];
  const subEv = Array.from({{ length: nM }}, () => Array(nS).fill(0));
  for (let i = 0; i < nM; i++) {{
    baseEv.push(calcMatchProbs(baseVnLineup[i], activeOppLineup[i]).ev);
    for (let s = 0; s < nS; s++) {{
      subEv[i][s] = calcMatchProbs(DATA.vn_subs[s], activeOppLineup[i]).ev;
    }}
  }}
  const baseTotal = baseEv.reduce((a, b) => a + b, 0);

  const candidates = [];
  if (DATA.max_vn_subs >= 1) {{
    for (let i = 0; i < nM; i++) {{
      for (let s = 0; s < nS; s++) {{
        const gain = subEv[i][s] - baseEv[i];
        if (gain > 0.005) candidates.push({{ gain, newTot: baseTotal + gain, pairs: [[i, s]] }});
      }}
    }}
  }}
  if (DATA.max_vn_subs >= 2 && nS >= 2) {{
    for (let i1 = 0; i1 < nM; i1++) {{
      for (let i2 = i1 + 1; i2 < nM; i2++) {{
        for (let s1 = 0; s1 < nS; s1++) {{
          for (let s2 = 0; s2 < nS; s2++) {{
            if (s1 === s2) continue;
            const gain = (subEv[i1][s1] - baseEv[i1]) + (subEv[i2][s2] - baseEv[i2]);
            if (gain > 0.005) candidates.push({{ gain, newTot: baseTotal + gain, pairs: [[i1, s1], [i2, s2]] }});
          }}
        }}
      }}
    }}
  }}

  candidates.sort((a, b) => b.gain - a.gain);

  return candidates.slice(0, 5).map(c => {{
    const testVn = [...baseVnLineup];
    const moves = c.pairs.map(([mi, si]) => {{
      testVn[mi] = DATA.vn_subs[si];
      return {{
        matchIdx: mi,
        matchNo: DATA.matches[mi].no,
        outMgr: baseVnLineup[mi].mgr,
        inSubId: DATA.vn_subs[si].id,
        inMgr: DATA.vn_subs[si].mgr,
        evBefore: baseEv[mi],
        evAfter: subEv[mi][si],
      }};
    }});
    const oppCounter = analyzeOppAmbush(testVn, activeOppLineup, oppSubChoices);
    return {{
      gain: c.gain,
      newTotalEv: c.newTot,
      afterOppCounterEv: c.newTot - oppCounter.bestDrop,
      oppMaxDrop: oppCounter.bestDrop,
      remOppQuota: oppCounter.remOppQuota,
      moves,
    }};
  }});
}}

/* ===== RIVALS CARD RENDERER ===== */
function playerImgUrl(code) {{
  return `https://resources.premierleague.com/premierleague/photos/players/110x140/p${{code}}.png`;
}}
function badgeImgUrl(code) {{
  return `https://resources.premierleague.com/premierleague/badges/70/t${{code}}.png`;
}}
const FALLBACK_AVATAR = "https://resources.premierleague.com/premierleague/photos/players/110x140/Photo-Missing.png";

function renderPlayerItem(p, isRival) {{
  const capBadge = p.mult > 1 ? `<span class="rv-cap-tag">${{p.mult}}x (C)</span>` : '';
  let stBadge = '';
  if (!DATA.gw_finished) {{
    if (p.status === 'to_play') stBadge = `<span class="rv-st-rem">Chưa đá • +${{(p.xp * p.mult).toFixed(1)}} xPts</span>`;
    else if (p.status === 'in_play') stBadge = `<span class="rv-st-live">Đang đá* • +${{(p.xp * p.mult).toFixed(1)}}</span>`;
  }}

  return `
    <div class="rv-player-row">
      <div class="rv-p-left">
        <div class="rv-avatar-wrap">
          <img class="rv-avatar" src="${{playerImgUrl(p.photo)}}" onerror="this.onerror=null;this.src='${{FALLBACK_AVATAR}}';" alt="">
          ${{p.club_code ? `<img class="rv-club-badge" src="${{badgeImgUrl(p.club_code)}}" onerror="this.style.display='none';" alt="">` : ''}}
        </div>
        <div style="min-width:0;">
          <div class="rv-p-name">${{p.name}} ${{capBadge}}</div>
          <div class="rv-p-meta">
            <span class="rv-pos rv-pos-${{p.pos_name}}">${{p.pos_name}}</span>
            <span>${{p.club}} • £${{p.cost.toFixed(1)}}m</span>
            ${{stBadge}}
          </div>
        </div>
      </div>
      <div class="rv-p-pts ${{isRival ? 'rival' : ''}}">
        <div>${{p.pts}} pts</div>
        ${{(!DATA.gw_finished && p.status !== 'finished') ? `<div class="rv-p-xp">xPts: ${{(p.xp * p.mult).toFixed(1)}}</div>` : ''}}
      </div>
    </div>`;
}}

function renderCapBox(cap, label, isRival) {{
  if (!cap) {{
    return `<div class="rv-cap-card ${{isRival ? 'rival' : ''}}"><span class="rv-sec-sub">Chưa có dữ liệu Captain</span></div>`;
  }}
  return `
    <div class="rv-cap-card ${{isRival ? 'rival' : ''}}">
      <div class="rv-p-left">
        <div class="rv-avatar-wrap">
          <img class="rv-avatar" src="${{playerImgUrl(cap.photo)}}" onerror="this.onerror=null;this.src='${{FALLBACK_AVATAR}}';" alt="">
          ${{cap.club_code ? `<img class="rv-club-badge" src="${{badgeImgUrl(cap.club_code)}}" onerror="this.style.display='none';" alt="">` : ''}}
        </div>
        <div>
          <div style="font-size:10.5px; font-weight:800; color:${{isRival ? '#9333ea' : '#4f46e5'}}; letter-spacing:0.4px;">
            ${{label}} <span class="rv-cap-tag">${{cap.mult}}x</span>
          </div>
          <div class="rv-p-name" style="font-size:15px;">${{cap.name}}</div>
          <div class="rv-p-meta">${{cap.club}} • £${{cap.cost.toFixed(1)}}m ${{(!DATA.gw_finished && cap.status !== 'finished') ? `• +${{(cap.xp * cap.mult).toFixed(1)}} xPts` : ''}}</div>
        </div>
      </div>
      <div class="rv-p-pts ${{isRival ? 'rival' : ''}}" style="font-size:18px;">${{cap.pts}} pts</div>
    </div>`;
}}

function buildRivalsCardHtml(matchIdx, isPinned) {{
  const m = DATA.matches[matchIdx];
  const chosenVnId = vnSubChoices[matchIdx];
  const chosenOppId = oppSubChoices[matchIdx];
  const vn = chosenVnId ? DATA.vn_subs.find(s => s.id === Number(chosenVnId)) : m.vn;
  const opp = chosenOppId ? DATA.opp_subs.find(s => s.id === Number(chosenOppId)) : m.opp;
  const pr = calcMatchProbs(vn, opp);

  const delta = vn.net - opp.net;
  const deltaCls = delta > 0 ? 'rv-delta-pos' : (delta < 0 ? 'rv-delta-neg' : 'rv-delta-zero');
  const deltaTxt = delta > 0 ? `+${{delta}}pts` : `${{delta}}pts`;

  const vnPos = Math.max(0, vn.net), oppPos = Math.max(0, opp.net);
  const sumPts = vnPos + oppPos;
  const shareL = sumPts > 0 ? Math.round((vnPos / sumPts) * 100) : 50;
  const shareR = 100 - shareL;

  const vnIds = new Set((vn.lineup || []).map(p => p.id));
  const oppIds = new Set((opp.lineup || []).map(p => p.id));
  const sharedCount = (vn.lineup || []).filter(p => oppIds.has(p.id)).length;
  const totalStarters = Math.max((vn.lineup || []).length, 11);

  const vnDiffs = (vn.lineup || []).filter(p => !oppIds.has(p.id));
  const oppDiffs = (opp.lineup || []).filter(p => !vnIds.has(p.id));

  const vnUrl = `https://fantasy.premierleague.com/entry/${{vn.id}}/event/${{DATA.gw}}`;
  const oppUrl = `https://fantasy.premierleague.com/entry/${{opp.id}}/event/${{DATA.gw}}`;

  const tags = [];
  if (chosenVnId) tags.push(`<span style="color:#059669;font-weight:700;">VN thay: ${{vn.mgr}} (ra ${{m.vn.mgr}})</span>`);
  if (chosenOppId) tags.push(`<span style="color:#9333ea;font-weight:700;">ĐT thay: ${{opp.mgr}} (ra ${{m.opp.mgr}})</span>`);

  const topMeta = DATA.gw_finished
    ? `• Kết quả chung cuộc: <b>${{vn.net}} – ${{opp.net}}</b> (${{delta > 0 ? 'VN Thắng' : (delta < 0 ? 'Đối thủ Thắng' : 'Hòa')}})`
    : `• Dự kiến: <b>${{vn.proj_net.toFixed(1)}} – ${{opp.proj_net.toFixed(1)}}</b> (Cửa thắng VN: <b>${{Math.round(pr.pw*100)}}%</b>)`;

  return `
    <div class="rv-topbar">
      <div class="rv-topbar-hint">
        <b>Cặp #${{m.no}}</b> ${{tags.length ? '• ' + tags.join(' • ') : ''}} ${{topMeta}}
      </div>
      <button class="rv-close-btn" onclick="closeRivalsModal()">✕ Đóng</button>
    </div>

    <div class="rv-head-grid">
      <div class="rv-team-card">
        <div class="rv-label">VIETNAM TEAM ${{chosenVnId ? '• SUB IN' : ''}} ${{vn.chip ? `• ${{vn.chip.toUpperCase()}}` : ''}}</div>
        <div class="rv-team-title">
          <span>${{vn.team || vn.mgr}}</span>
          <a class="rv-team-link" href="${{vnUrl}}" target="_blank" title="Mở trên FPL chính thức">↗</a>
        </div>
        <div class="rv-mgr-sub">${{vn.mgr}} (ID: ${{vn.id}})${{vn.hits ? ` • Hits: -${{vn.hits}}` : ''}}</div>
        <div class="rv-score-row">
          <div>
            <div class="rv-pts-label">GW ${{DATA.gw}} POINTS (NET)</div>
            <div>
              <span class="rv-pts-num">${{vn.net}}</span>
              <span class="rv-delta-pill ${{deltaCls}}">${{deltaTxt}}</span>
            </div>
          </div>
          <div class="rv-ovr-pill">Overall: <b>${{vn.overall || '—'}}</b></div>
        </div>
      </div>

      <div class="rv-team-card rival">
        <div class="rv-label">RIVAL TEAM ${{chosenOppId ? '• SUB IN' : ''}} ${{opp.chip ? `• ${{opp.chip.toUpperCase()}}` : ''}}</div>
        <div class="rv-team-title">
          <a class="rv-team-link" href="${{oppUrl}}" target="_blank" title="Mở trên FPL chính thức">↗</a>
          <span>${{opp.team || opp.mgr}}</span>
        </div>
        <div class="rv-mgr-sub">${{opp.mgr}} (ID: ${{opp.id}})${{opp.hits ? ` • Hits: -${{opp.hits}}` : ''}}</div>
        <div class="rv-score-row">
          <div>
            <div class="rv-pts-label">GW ${{DATA.gw}} POINTS (NET)</div>
            <div class="rv-pts-num">${{opp.net}}</div>
          </div>
          <div class="rv-ovr-pill">Overall: <b>${{opp.overall || '—'}}</b></div>
        </div>
      </div>
    </div>

    <div class="rv-share-wrap">
      <div class="rv-share-meta">
        <span class="rv-share-left">● ${{shareL}}% share</span>
        <span class="rv-shared-pill">${{sharedCount}} / ${{totalStarters}} starters shared</span>
        <span class="rv-share-right">${{shareR}}% share ●</span>
      </div>
      <div class="rv-share-bar">
        <div class="rv-share-fill-l" style="width:${{shareL}}%"></div>
        <div class="rv-share-fill-r"></div>
      </div>
    </div>

    <div class="rv-sec-head">
      <div class="rv-sec-title">👑 Captaincy Face-off</div>
      <div class="rv-sec-sub">Double / Triple Points Multiplier</div>
    </div>
    <div class="rv-cap-grid">
      ${{renderCapBox(vn.cap_info, 'VN CAPTAIN', false)}}
      ${{renderCapBox(opp.cap_info, 'RIVAL CAPTAIN', true)}}
    </div>

    <div class="rv-diff-grid">
      <div class="rv-diff-col">
        <div class="rv-diff-header vn">
          <span>🛡️ VN Starting Differentials (${{vnDiffs.length}})</span>
          <span class="rv-sec-sub">Active Lineup</span>
        </div>
        ${{vnDiffs.length ? vnDiffs.map(p => renderPlayerItem(p, false)).join('') : '<div class="rv-sec-sub" style="padding:10px 0;">Không có cầu thủ khác biệt (trùng 100%).</div>'}}
      </div>
      <div class="rv-diff-col">
        <div class="rv-diff-header opp">
          <span>🔥 Rival Starting Differentials (${{oppDiffs.length}})</span>
          <span class="rv-sec-sub">Active Lineup</span>
        </div>
        ${{oppDiffs.length ? oppDiffs.map(p => renderPlayerItem(p, true)).join('') : '<div class="rv-sec-sub" style="padding:10px 0;">Không có cầu thủ khác biệt (trùng 100%).</div>'}}
      </div>
    </div>
  `;
}}

function scheduleShowRivals(idx) {{
  if (rvPinned) return;
  const toggle = document.getElementById('hoverToggle');
  if (!toggle || !toggle.checked) return;
  clearTimeout(rvHideTimer);
  clearTimeout(rvHoverTimer);
  rvHoverTimer = setTimeout(() => {{
    rvCurrentIdx = idx;
    const pop = document.getElementById('rvPopover');
    pop.innerHTML = buildRivalsCardHtml(idx, false);
    pop.classList.add('open', 'hover-mode');
  }}, 240);
}}

function cancelHideRivals() {{ clearTimeout(rvHideTimer); }}

function scheduleHideRivals() {{
  clearTimeout(rvHoverTimer);
  if (rvPinned) return;
  clearTimeout(rvHideTimer);
  rvHideTimer = setTimeout(() => {{
    if (!rvPinned) document.getElementById('rvPopover').classList.remove('open', 'hover-mode');
  }}, 220);
}}

function openRivalsModal(idx, ev) {{
  if (ev) ev.stopPropagation();
  clearTimeout(rvHoverTimer);
  clearTimeout(rvHideTimer);
  rvPinned = true;
  rvCurrentIdx = idx;
  const pop = document.getElementById('rvPopover');
  pop.innerHTML = buildRivalsCardHtml(idx, true);
  pop.classList.remove('hover-mode');
  pop.classList.add('open');
  document.getElementById('rvBackdrop').classList.add('pinned');
}}

function closeRivalsModal() {{
  rvPinned = false;
  clearTimeout(rvHoverTimer);
  clearTimeout(rvHideTimer);
  document.getElementById('rvPopover').classList.remove('open', 'hover-mode');
  document.getElementById('rvBackdrop').classList.remove('pinned');
}}

document.addEventListener('keydown', e => {{
  if (e.key === 'Escape') closeRivalsModal();
}});

/* ===== MAIN DASHBOARD LOGIC ===== */
function fmtRem(rem) {{
  return rem.map(p => `${{p.name}}${{p.mult > 1 ? '(C'+(p.mult===3?'3':'')+')' : ''}}${{p.status==='in_play' ? '*' : ''}} [${{(p.xp*p.mult).toFixed(1)}}]`).join(', ') || 'Hết';
}}

function applyPlan(planIdx) {{
  const plan = currentTopPlans[planIdx];
  if (!plan) return;
  isConfirmed = false;
  confirmedSource = '';
  vnSubChoices = {{}};
  plan.moves.forEach(mv => {{ vnSubChoices[mv.matchIdx] = String(mv.inSubId); }});
  activePlanIdx = planIdx;
  renderAll();
  window.scrollTo({{ top: 0, behavior: 'smooth' }});
}}

function resetSubs() {{
  vnSubChoices = {{}};
  oppSubChoices = {{}};
  isConfirmed = false;
  confirmedSource = '';
  activePlanIdx = null;
  try {{ localStorage.removeItem(STORAGE_KEY); }} catch (e) {{}}
  syncUrlWithSubs(false);
  renderAll();
}}

function onVnSub(idx, val) {{
  if (val) vnSubChoices[idx] = val; else delete vnSubChoices[idx];
  activePlanIdx = null;
  renderAll();
}}

function onOppSub(idx, val) {{
  if (val) oppSubChoices[idx] = val; else delete oppSubChoices[idx];
  activePlanIdx = null;
  renderAll();
}}

function copyReport() {{
  const st = lastRenderState;
  const activeVnSubs = Object.entries(vnSubChoices);
  const activeOppSubs = Object.entries(oppSubChoices);

  let lines = [];
  if (DATA.gw_finished) {{
    const outcome = st.liveW > st.liveL ? '🇻🇳 VIETNAM TEAM GIÀNH CHIẾN THẮNG!' : (st.liveW < st.liveL ? '❌ VIETNAM TEAM THUA CUỘC' : '🤝 HAI ĐỘI HÒA NHAU');
    lines = [
      `🏆 KẾT QUẢ CHUNG CUỘC FPL GW${{DATA.gw}}`,
      `${{outcome}}`,
      `• Tỷ số chung cuộc: VN ${{st.liveW}} – ${{st.liveL}} Đối thủ (Hòa ${{st.liveD}})`,
      `• Tổng điểm 11 cặp: VN ${{st.vnTotalPts}} – ${{st.oppTotalPts}} Đối thủ (${{st.vnTotalPts - st.oppTotalPts >= 0 ? '+' : ''}}${{st.vnTotalPts - st.oppTotalPts}})`,
    ];
    if (activeVnSubs.length) {{
      lines.push(`🔄 Thay dự bị VN đã dùng:`);
      activeVnSubs.forEach(([idx, sid]) => {{
        const m = DATA.matches[Number(idx)], s = DATA.vn_subs.find(x => x.id === Number(sid));
        lines.push(`  - Cặp #${{m.no}}: ${{s.mgr}} (${{s.net}}đ) thay ${{m.vn.mgr}} (${{m.vn.net}}đ)`);
      }});
    }}
    if (activeOppSubs.length) {{
      lines.push(`🟣 Thay dự bị Đối thủ đã dùng:`);
      activeOppSubs.forEach(([idx, sid]) => {{
        const m = DATA.matches[Number(idx)], s = DATA.opp_subs.find(x => x.id === Number(sid));
        lines.push(`  - Cặp #${{m.no}}: ${{s.mgr}} (${{s.net}}đ) thay ${{m.opp.mgr}} (${{m.opp.net}}đ)`);
      }});
    }}
    lines.push(`🔗 Xem chi tiết 11 cặp đấu: ` + window.location.href);
  }} else {{
    lines = [
      `📊 CẬP NHẬT FPL GW${{DATA.gw}} (${{DATA.updated}})`,
      `• Tỷ số hiện tại: VN ${{st.liveW}} – ${{st.liveL}} Đối thủ (Hòa ${{st.liveD}})`,
      `• Tỷ số kỳ vọng (xPts): VN ${{st.totalEv.toFixed(2)}} – ${{(11 - st.totalEv).toFixed(2)}} Đối thủ`,
    ];
    if (activeVnSubs.length) {{
      lines.push(isConfirmed ? `✅ THAY DỰ BỊ VN (ĐÃ CHỐT):` : `🔄 Dự bị VN đang thử:`);
      activeVnSubs.forEach(([idx, sid]) => {{
        const m = DATA.matches[Number(idx)], s = DATA.vn_subs.find(x => x.id === Number(sid));
        lines.push(`  - Cặp #${{m.no}} (${{m.vn.mgr}}) -> ${{s.mgr}} (${{s.net}}->${{s.proj_net.toFixed(1)}}đ)`);
      }});
    }} else if (currentTopPlans.length) {{
      const p1 = currentTopPlans[0];
      lines.push(`💡 Gợi ý thay VN tối ưu #1 (EV -> ${{p1.newTotalEv.toFixed(2)}}, +${{p1.gain.toFixed(2)}}):`);
      p1.moves.forEach(mv => lines.push(`  - Cặp #${{mv.matchNo}} (${{mv.outMgr}}) -> ${{mv.inMgr}}`));
    }}
    if (activeOppSubs.length) {{
      lines.push(`🟣 ĐỐI THỦ THAY DỰ BỊ (${{activeOppSubs.length}}/${{DATA.max_opp_subs}}):`);
      activeOppSubs.forEach(([idx, sid]) => {{
        const m = DATA.matches[Number(idx)], s = DATA.opp_subs.find(x => x.id === Number(sid));
        lines.push(`  - Cặp #${{m.no}} (${{m.opp.mgr}}) -> ${{s.mgr}} (${{s.net}}->${{s.proj_net.toFixed(1)}}đ)`);
      }});
    }}
    if (st.ambush && st.ambush.bestMoves.length && st.ambush.bestDrop >= 0.15) {{
      lines.push(`🚨 Cảnh báo đối thủ dùng ${{st.ambush.remOppQuota}} quyền thay còn lại (tối đa -${{st.ambush.bestDrop.toFixed(2)}} EV):`);
      st.ambush.bestMoves.forEach(([mi, oi]) => {{
        const m = DATA.matches[mi], osub = DATA.opp_subs[oi];
        lines.push(`  - Cặp #${{m.no}}: coi chừng ${{osub.mgr}} (${{osub.net}}->${{osub.proj_net.toFixed(1)}}đ)`);
      }});
    }}
    lines.push(`🔗 Xem bảng chi tiết: ` + window.location.href);
  }}

  navigator.clipboard.writeText(lines.join('\\n')).then(() => {{
    const btn = document.getElementById('copyBtn');
    const orig = btn.textContent;
    btn.textContent = '✓ Đã copy! Dán vào Zalo/Messenger';
    setTimeout(() => btn.textContent = orig, 2500);
  }});
}}

function renderTopPlans(activeOppLineup) {{
  const sec = document.getElementById('topPlansSection');
  if (DATA.gw_finished) {{
    sec.classList.add('hidden');
    currentTopPlans = [];
    return;
  }}
  sec.classList.remove('hidden');
  currentTopPlans = computeDynamicTopPlans(activeOppLineup);
  const oppUsedCnt = Object.values(oppSubChoices).filter(Boolean).length;
  document.getElementById('topPlansTitle').textContent = oppUsedCnt > 0
    ? `Top 5 Phương án Thay Dự bị VN Tối ưu (Đã tính theo ${{oppUsedCnt}} lượt thay của Đối thủ)`
    : `Top 5 Phương án Thay Dự bị VN Tối ưu (VN thay tối đa ${{DATA.max_vn_subs}} đội)`;

  const tbody = document.getElementById('topPlansBody');
  if (!currentTopPlans.length) {{
    tbody.innerHTML = '<tr><td colspan="5">Đội hình chính hiện tại của VN đã tối ưu nhất trước đối thủ.</td></tr>';
    return;
  }}
  tbody.innerHTML = currentTopPlans.map((p, idx) => {{
    const desc = p.moves.map(mv =>
      `<div>• Cặp <b>#${{mv.matchNo}}</b> (${{mv.outMgr}}) → <b>${{mv.inMgr}}</b> <span class="rem">(EV: ${{mv.evBefore.toFixed(2)}} → ${{mv.evAfter.toFixed(2)}})</span></div>`
    ).join('');
    const isApplied = activePlanIdx === idx;
    const oppNote = p.remOppQuota > 0
      ? `<b>${{p.afterOppCounterEv.toFixed(2)}}</b> <span class="rem">(Còn ${{p.remOppQuota}} quyền, kéo tối đa -${{p.oppMaxDrop.toFixed(2)}})</span>`
      : `<b class="win">${{p.newTotalEv.toFixed(2)}}</b> <span class="rem">(ĐThủ đã hết quyền thay)</span>`;
    return `
      <tr class="${{isApplied ? 'sub-active' : ''}}">
        <td><b>#${{idx + 1}}</b></td>
        <td>${{desc}}</td>
        <td><b class="win">${{p.newTotalEv.toFixed(2)}}</b> <span class="win">(+${{p.gain.toFixed(2)}})</span></td>
        <td>${{oppNote}}</td>
        <td><button class="btn ${{isApplied ? 'btn-active' : ''}}" onclick="applyPlan(${{idx}})">${{isApplied ? '✓ Đang thử' : 'Áp dụng (1-click)'}}</button></td>
      </tr>`;
  }}).join('');
}}

function renderWaitingBanner() {{
  const box = document.getElementById('waitingBanner');
  const uploadUrl = `https://github.com/${{DATA.github_repo}}/upload/${{DATA.github_branch}}/matchups`;
  if (DATA.waiting_for_current_gw) {{
    box.innerHTML = `
      <div class="waiting-banner urgent">
        <div class="waiting-text">
          ⏳ <b>VÒNG ${{DATA.fpl_current_gw}} ĐÃ QUA DEADLINE!</b> Hệ thống đang giữ nguyên <b>Kết quả chung cuộc Vòng ${{DATA.gw}}</b> để không bị lệch đội hình.<br>
          Hãy tải file Excel cặp đấu Vòng ${{DATA.fpl_current_gw}} (tên file có chữ <b>GW${{DATA.fpl_current_gw}}</b>) vào thư mục <code>matchups/</code> để tự động kích hoạt chế độ theo dõi Live &amp; Thay dự bị cho Vòng ${{DATA.fpl_current_gw}}.
        </div>
        <a class="btn btn-upload" href="${{uploadUrl}}" target="_blank">📤 Tải file Excel GW${{DATA.fpl_current_gw}} lên GitHub</a>
      </div>`;
  }} else if (DATA.gw_finished) {{
    const dlText = DATA.next_deadline_vn ? ` (Deadline: <b>${{DATA.next_deadline_vn}}</b>)` : '';
    box.innerHTML = `
      <div class="waiting-banner">
        <div class="waiting-text">
          🏁 <b>Vòng ${{DATA.gw}} đã kết thúc — Không cần thay người nữa.</b> Hệ thống đang chờ danh sách cặp đấu <b>Vòng ${{DATA.next_expected_gw}}</b>${{dlText}}.<br>
          Sau khi chốt file Excel Vòng ${{DATA.next_expected_gw}}, tải lên thư mục <code>matchups/</code> là trang web sẽ tự động mở lại chế độ Live &amp; Thay dự bị.
        </div>
        <div style="display:flex; gap:8px; flex-wrap:wrap;">
          <a class="btn btn-github" href="${{uploadUrl}}" target="_blank">📁 Mở thư mục matchups/</a>
          <button class="btn btn-reset" onclick="toggleEditFinalSubs()">${{editFinalSubs ? '✕ Xong chỉnh sửa' : '🔧 Chỉnh bổ sung thay người GW'+DATA.gw}}</button>
        </div>
      </div>`;
  }} else {{
    box.innerHTML = '';
  }}
}}

function renderAll() {{
  const usedVnSubs = Object.values(vnSubChoices).filter(Boolean);
  const usedOppSubs = Object.values(oppSubChoices).filter(Boolean);
  const totalUsedBoth = usedVnSubs.length + usedOppSubs.length;
  const isFinalView = DATA.gw_finished && !editFinalSubs;

  const activeVnLineup = DATA.matches.map((m, idx) => {{
    const sid = vnSubChoices[idx];
    return sid ? DATA.vn_subs.find(s => s.id === Number(sid)) : m.vn;
  }});
  const activeOppLineup = DATA.matches.map((m, idx) => {{
    const sid = oppSubChoices[idx];
    return sid ? DATA.opp_subs.find(s => s.id === Number(sid)) : m.opp;
  }});

  renderWaitingBanner();
  renderTopPlans(activeOppLineup);

  const ambush = isFinalView
    ? {{ perMatchThreat: [], bestDrop: 0, bestMoves: [], remOppQuota: 0 }}
    : analyzeOppAmbush(activeVnLineup, activeOppLineup, oppSubChoices);
  const oppTargetSet = new Set(ambush.bestMoves.map(x => x[0]));

  document.getElementById('mainTableTitle').textContent = isFinalView
    ? `Kết Quả Chung Cuộc 11 Cặp Đấu Chính Thức — GW${{DATA.gw}}`
    : `Bảng Đối chiếu 11 Cặp Đấu Chính Thức — GW${{DATA.gw}}`;
  document.getElementById('copyBtn').textContent = isFinalView
    ? '📋 Copy kết quả chung cuộc'
    : '📋 Copy báo cáo gửi nhóm';

  const confirmBtn = document.getElementById('confirmBtn');
  const resetBtn = document.getElementById('resetBtn');
  const banner = document.getElementById('confirmBanner');

  if (isFinalView) {{
    confirmBtn.style.display = 'none';
    resetBtn.style.display = 'none';
    if (totalUsedBoth > 0) {{
      const vnSum = Object.entries(vnSubChoices).map(([idx, sid]) => {{
        const m = DATA.matches[Number(idx)], s = DATA.vn_subs.find(x => x.id === Number(sid));
        return `<b>#${{m.no}}</b> (${{m.vn.mgr}} → <b>${{s.mgr}}</b>)`;
      }}).join(' • ');
      const oppSum = Object.entries(oppSubChoices).map(([idx, sid]) => {{
        const m = DATA.matches[Number(idx)], s = DATA.opp_subs.find(x => x.id === Number(sid));
        return `<b>#${{m.no}}</b> (${{m.opp.mgr}} → <b>${{s.mgr}}</b>)`;
      }}).join(' • ');
      banner.className = 'confirm-banner show';
      banner.innerHTML = `
        <div class="confirm-banner-text">
          <div>📋 <b>Thay người đã áp dụng trong GW${{DATA.gw}}:</b>
            ${{vnSum ? ` VN: ${{vnSum}}` : ''}}
            ${{oppSum ? ` | Đối thủ: ${{oppSum}}` : ''}}
          </div>
        </div>
        ${{confirmedSource !== 'github' ? `<button class="btn btn-github" onclick="saveSubsToGitHub()">☁️ Lưu lịch sử lên GitHub</button>` : ''}}
      `;
    }} else {{
      banner.className = 'confirm-banner';
      banner.innerHTML = '';
    }}
  }} else {{
    resetBtn.style.display = 'inline-block';
    if (isConfirmed && totalUsedBoth > 0) {{
      confirmBtn.style.display = 'none';
      const vnSum = Object.entries(vnSubChoices).map(([idx, sid]) => {{
        const m = DATA.matches[Number(idx)], s = DATA.vn_subs.find(x => x.id === Number(sid));
        return `<b>#${{m.no}}</b> (${{m.vn.mgr}} → <b>${{s.mgr}}</b>)`;
      }}).join(' • ');
      const oppSum = Object.entries(oppSubChoices).map(([idx, sid]) => {{
        const m = DATA.matches[Number(idx)], s = DATA.opp_subs.find(x => x.id === Number(sid));
        return `<b>#${{m.no}}</b> (${{m.opp.mgr}} → <b>${{s.mgr}}</b>)`;
      }}).join(' • ');
      const srcNote = confirmedSource === 'github'
        ? 'Đã đồng bộ chính thức trên GitHub — cả team mở link gốc đều thấy đội hình hai chiều này.'
        : 'Đã khóa trên máy bạn & gắn vào link URL. Bấm <b>Lưu chốt lên GitHub</b> để cố định cho cả team ở link gốc.';
      banner.className = 'confirm-banner show';
      banner.innerHTML = `
        <div class="confirm-banner-text">
          <div>✅ <b>ĐANG THEO DÕI KẾT QUẢ THỰC TẾ HAI CHIỀU:</b></div>
          ${{vnSum ? `<div>• <b>VN thay (${{usedVnSubs.length}}/${{DATA.max_vn_subs}}):</b> ${{vnSum}}</div>` : ''}}
          ${{oppSum ? `<div>• <b>Đối thủ thay (${{usedOppSubs.length}}/${{DATA.max_opp_subs}}):</b> ${{oppSum}}</div>` : ''}}
          <div style="font-size:11.5px; color:#a7f3d0; margin-top:2px;">${{srcNote}}</div>
        </div>
        <div style="display:flex; gap:8px; flex-wrap:wrap;">
          ${{confirmedSource !== 'github' ? `<button class="btn btn-github" onclick="saveSubsToGitHub()">☁️ Lưu chốt lên GitHub</button>` : ''}}
          <button class="btn btn-reset" onclick="unlockSubstitutions()">✏️ Sửa / thêm thay người</button>
        </div>
      `;
    }} else {{
      confirmBtn.style.display = 'inline-block';
      confirmBtn.disabled = totalUsedBoth === 0;
      confirmBtn.textContent = totalUsedBoth > 0
        ? `✅ Xác nhận (VN:${{usedVnSubs.length}}, ĐT:${{usedOppSubs.length}})`
        : '✅ Xác nhận thay dự bị';
      banner.className = 'confirm-banner';
      banner.innerHTML = '';
    }}
  }}

  const thead = document.getElementById('matchHead');
  if (isFinalView) {{
    thead.innerHTML = `
      <tr>
        <th>#</th>
        <th>Vietnam Team</th>
        <th>Điểm VN</th>
        <th>Chênh</th>
        <th>Kết quả</th>
        <th>Điểm Đối thủ</th>
        <th>Đối thủ</th>
        <th>Thay người đã dùng</th>
      </tr>`;
  }} else {{
    thead.innerHTML = `
      <tr>
        <th>#</th>
        <th>Vietnam Team</th>
        <th>Net → Dự kiến</th>
        <th>Chênh (Dự kiến)</th>
        <th>Xác suất VN Thắng</th>
        <th>Đối thủ (Net → Dự kiến)</th>
        <th>Khác biệt còn lại (+xPts)</th>
        <th>Cảnh báo Dự bị Đối thủ</th>
        <th>Thay Dự bị (VN / Đối thủ)</th>
      </tr>`;
  }}

  let liveW = 0, liveD = 0, liveL = 0, totalEv = 0, vnTotalPts = 0, oppTotalPts = 0;
  const tbody = document.getElementById('matchBody');
  tbody.innerHTML = '';

  DATA.matches.forEach((m, idx) => {{
    const chosenVnId = vnSubChoices[idx];
    const chosenOppId = oppSubChoices[idx];
    const vn = activeVnLineup[idx];
    const opp = activeOppLineup[idx];
    const liveDelta = vn.net - opp.net;
    vnTotalPts += vn.net;
    oppTotalPts += opp.net;
    if (liveDelta > 0) liveW++; else if (liveDelta < 0) liveL++; else liveD++;

    const hoverBtnEvents = `onmouseenter="scheduleShowRivals(${{idx}})" onmouseleave="scheduleHideRivals()"`;
    const oppRowMark = chosenOppId ? 'opp-sub-row' : '';

    if (isFinalView) {{
      const deltaCls = liveDelta > 0 ? 'win' : (liveDelta < 0 ? 'lose' : 'draw');
      const resHtml = liveDelta > 0
        ? '<span class="res-pill res-win">🏆 THẮNG</span>'
        : (liveDelta < 0 ? '<span class="res-pill res-lose">❌ THUA</span>' : '<span class="res-pill res-draw">🤝 HÒA</span>');
      const subParts = [];
      if (chosenVnId) subParts.push(`<div><span class="badge-sub-in" style="margin-left:0;">VN thay</span> <span class="rem">ra ${{m.vn.mgr}} (${{m.vn.net}}đ)</span></div>`);
      if (chosenOppId) subParts.push(`<div><span class="badge-opp-in" style="margin-left:0;">ĐT thay</span> <span class="rem">ra ${{m.opp.mgr}} (${{m.opp.net}}đ)</span></div>`);

      tbody.innerHTML += `
        <tr class="match-row ${{chosenVnId ? 'sub-confirmed' : ''}} ${{oppRowMark}}">
          <td>
            <b>${{m.no}}</b><br>
            <button class="btn btn-view" ${{hoverBtnEvents}} onclick="openRivalsModal(${{idx}}, event)">🔍 Soi</button>
          </td>
          <td>
            <b>${{vn.mgr}}</b> <span class="rem">(${{vn.team}})</span>${{vn.chip ? `<span class="chip">${{vn.chip}}</span>` : ''}}${{chosenVnId ? '<span class="badge-sub-in">SUB IN</span>' : ''}}<br>
            <span class="rem">C: ${{vn.cap}} | Overall: ${{vn.overall || '—'}}</span>
          </td>
          <td><b style="font-size:15px; color:#38bdf8;">${{vn.net}}</b>${{vn.hits ? `<span class="hits"> (-${{vn.hits}})</span>` : ''}}</td>
          <td class="${{deltaCls}}" style="font-size:14.5px;">${{liveDelta > 0 ? '+'+liveDelta : liveDelta}}</td>
          <td>${{resHtml}}</td>
          <td><b style="font-size:15px;">${{opp.net}}</b>${{opp.hits ? `<span class="hits"> (-${{opp.hits}})</span>` : ''}}</td>
          <td>
            <b>${{opp.mgr}}</b> ${{opp.team ? `<span class="rem">(${{opp.team}})</span>` : ''}}${{opp.chip ? `<span class="chip">${{opp.chip}}</span>` : ''}}${{chosenOppId ? '<span class="badge-opp-in">SUB IN</span>' : ''}}<br>
            <span class="rem">C: ${{opp.cap}} | Overall: ${{opp.overall || '—'}}</span>
          </td>
          <td>${{subParts.length ? subParts.join('') : '<span class="rem">—</span>'}}</td>
        </tr>`;
      return;
    }}

    const pr = calcMatchProbs(vn, opp);
    totalEv += pr.ev;
    const deltaCls = pr.projMargin > 0.5 ? 'win' : (pr.projMargin < -0.5 ? 'lose' : 'draw');
    const pwPct = Math.round(pr.pw * 100);
    const threat = ambush.perMatchThreat[idx];
    const isTopOppTarget = oppTargetSet.has(idx);

    let threatHtml = '';
    if (threat.alreadySubbed) {{
      threatHtml = '<span class="badge-opp-in" style="margin-left:0;">✓ ĐThủ đã thay cặp này</span>';
    }} else if (ambush.remOppQuota <= 0) {{
      threatHtml = '<span class="badge-safe">ĐThủ đã hết quyền thay</span>';
    }} else if (threat.sub && threat.drop >= 0.25) {{
      threatHtml = `<span class="badge-warn">${{isTopOppTarget ? '🎯 MỤC TIÊU #1: ' : '⚠️ Nguy cơ cao: '}}${{threat.sub.mgr}}</span>
        <div class="rem">Kéo VN: <b>${{pwPct}}% → ${{Math.round(threat.newPw*100)}}%</b> (-${{threat.drop.toFixed(2)}} EV)</div>`;
    }} else if (threat.sub && threat.drop >= 0.10) {{
      threatHtml = `<span class="badge-mid">⚡ Cảnh giác: ${{threat.sub.mgr}}</span>
        <div class="rem">Kéo VN: ${{pwPct}}% → ${{Math.round(threat.newPw*100)}}% (-${{threat.drop.toFixed(2)}} EV)</div>`;
    }} else {{
      threatHtml = '<span class="badge-safe">An toàn trước dự bị còn lại</span>';
    }}

    let subCellHtml = '';
    if (isConfirmed) {{
      const parts = [];
      if (chosenVnId) parts.push(`<div><span class="badge-sub-in" style="margin-left:0;">✓ VN thay</span> <span class="rem">ra ${{m.vn.mgr}}</span></div>`);
      if (chosenOppId) parts.push(`<div><span class="badge-opp-in" style="margin-left:0;">✓ ĐT thay</span> <span class="rem">ra ${{m.opp.mgr}}</span></div>`);
      subCellHtml = parts.length ? parts.join('') : '<span class="rem">Giữ đội hình gốc</span>';
    }} else {{
      const vnOpts = ['<option value="">-- Giữ chính --</option>'].concat(
        [...DATA.vn_subs].sort((a, b) => b.proj_net - a.proj_net).map(s => {{
          const taken = usedVnSubs.includes(String(s.id)) && String(chosenVnId) !== String(s.id);
          const disabled = (taken || (!chosenVnId && usedVnSubs.length >= DATA.max_vn_subs)) ? 'disabled' : '';
          const selected = String(chosenVnId) === String(s.id) ? 'selected' : '';
          return `<option value="${{s.id}}" ${{selected}} ${{disabled}}>${{s.mgr}} (${{s.net}}→${{s.proj_net.toFixed(1)}})</option>`;
        }})
      ).join('');
      const oppOpts = ['<option value="">-- Giữ chính --</option>'].concat(
        [...DATA.opp_subs].sort((a, b) => b.proj_net - a.proj_net).map(s => {{
          const taken = usedOppSubs.includes(String(s.id)) && String(chosenOppId) !== String(s.id);
          const disabled = (taken || (!chosenOppId && usedOppSubs.length >= DATA.max_opp_subs)) ? 'disabled' : '';
          const selected = String(chosenOppId) === String(s.id) ? 'selected' : '';
          return `<option value="${{s.id}}" ${{selected}} ${{disabled}}>${{s.mgr}} (${{s.net}}→${{s.proj_net.toFixed(1)}})</option>`;
        }})
      ).join('');
      subCellHtml = `
        <div class="sub-pick-group">
          <div class="sub-pick-row"><span class="sub-lbl sub-lbl-vn">VN</span><select onchange="onVnSub(${{idx}}, this.value)">${{vnOpts}}</select></div>
          <div class="sub-pick-row"><span class="sub-lbl sub-lbl-opp">ĐT</span><select class="sel-opp" onchange="onOppSub(${{idx}}, this.value)">${{oppOpts}}</select></div>
        </div>`;
    }}

    const rowHighlight = chosenVnId ? (isConfirmed ? 'sub-confirmed' : 'sub-active') : '';
    const vnBadge = chosenVnId
      ? (isConfirmed ? `<span class="badge-sub-in">✓ ĐÃ THAY</span>` : `<span class="badge-sub-draft">THỬ</span>`)
      : '';
    const oppBadge = chosenOppId
      ? (isConfirmed ? `<span class="badge-opp-in">✓ ĐT THAY</span>` : `<span class="badge-opp-draft">ĐT THỬ</span>`)
      : '';

    tbody.innerHTML += `
      <tr class="match-row ${{rowHighlight}} ${{oppRowMark}} ${{isTopOppTarget && threat.drop >= 0.15 ? 'opp-target' : ''}}">
        <td>
          <b>${{m.no}}</b><br>
          <button class="btn btn-view" ${{hoverBtnEvents}} onclick="openRivalsModal(${{idx}}, event)">🔍 Soi</button>
        </td>
        <td>
          <b>${{vn.mgr}}</b> <span class="rem">(${{vn.team}})</span>${{vn.chip ? `<span class="chip">${{vn.chip}}</span>` : ''}}${{vnBadge}}<br>
          <span class="rem">C: ${{vn.cap}} | Còn: <b>${{vn.remaining.length}}</b> (+${{vn.rem_xpts_total.toFixed(1)}} xPts)</span>
          ${{chosenVnId ? `<div class="sub-note">Thay cho: ${{m.vn.mgr}} (${{m.vn.net}}đ)</div>` : ''}}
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
          <b>${{opp.mgr}}</b> ${{opp.team ? `<span class="rem">(${{opp.team}})</span>` : ''}}${{opp.chip ? `<span class="chip">${{opp.chip}}</span>` : ''}}${{oppBadge}}<br>
          <b>${{opp.net}}</b>${{opp.hits ? `<span class="hits">(-${{opp.hits}})</span>` : ''}} → <b>${{opp.proj_net.toFixed(1)}}</b>
          <span class="rem">(Còn ${{opp.remaining.length}})</span>
          ${{chosenOppId ? `<div class="opp-note">Thay cho: ${{m.opp.mgr}} (${{m.opp.net}}đ)</div>` : ''}}
        </td>
        <td>
          <div class="diff-vn">VN: ${{pr.diffA.join(', ') || '—'}}</div>
          <div class="diff-opp">ĐThủ: ${{pr.diffB.join(', ') || '—'}}</div>
        </td>
        <td>${{threatHtml}}</td>
        <td>${{subCellHtml}}</td>
      </tr>`;
  }});

  lastRenderState = {{ liveW, liveD, liveL, totalEv, vnTotalPts, oppTotalPts, ambush }};

  if (rvPinned && rvCurrentIdx !== null) {{
    document.getElementById('rvPopover').innerHTML = buildRivalsCardHtml(rvCurrentIdx, true);
  }}

  if (isFinalView) {{
    const outcomeText = liveW > liveL ? '🇻🇳 VIETNAM THẮNG!' : (liveW < liveL ? '❌ VIETNAM THUA' : '🤝 HÒA NHAU');
    const outcomeColor = liveW > liveL ? '#4ade80' : (liveW < liveL ? '#f87171' : '#facc15');
    const ptsDiff = vnTotalPts - oppTotalPts;
    document.getElementById('summary').innerHTML = `
      <div class="card">
        <div class="card-title">Tỷ số Chung cuộc GW${{DATA.gw}}</div>
        <div class="score-big" style="color:${{outcomeColor}}">VN ${{liveW}} – ${{liveL}} ĐThủ</div>
        <div class="score-sub"><b>${{outcomeText}}</b> (Hòa ${{liveD}})</div>
      </div>
      <div class="card">
        <div class="card-title">Tổng điểm 11 cặp (Tie-breaker)</div>
        <div class="score-big">${{vnTotalPts}} – ${{oppTotalPts}}</div>
        <div class="score-sub">Chênh lệch tổng điểm: <b class="${{ptsDiff >= 0 ? 'win' : 'lose'}}">${{ptsDiff >= 0 ? '+' : ''}}${{ptsDiff}}</b></div>
      </div>
      <div class="card">
        <div class="card-title">Thay dự bị đã dùng</div>
        <div class="score-big">VN ${{usedVnSubs.length}}/${{DATA.max_vn_subs}} • ĐT ${{usedOppSubs.length}}/${{DATA.max_opp_subs}}</div>
        <div class="score-sub">Đã đóng quyền thay người GW${{DATA.gw}}</div>
      </div>
      <div class="card">
        <div class="card-title">Trạng thái vòng tiếp theo</div>
        <div class="score-big" style="color:#a5b4fc; font-size:19px;">Chờ Excel GW${{DATA.next_expected_gw}}</div>
        <div class="score-sub">${{DATA.waiting_for_current_gw ? 'GW'+DATA.fpl_current_gw+' đã mở màn!' : (DATA.next_deadline_vn || 'Sẵn sàng sau deadline')}}</div>
      </div>
    `;
    document.getElementById('oppAlertBox').innerHTML = '';
  }} else {{
    const oppWorstCardSub = ambush.remOppQuota > 0
      ? `ĐThủ còn ${{ambush.remOppQuota}} quyền thay (kéo tối đa -${{ambush.bestDrop.toFixed(2)}} EV)`
      : `Đối thủ đã dùng hết ${{DATA.max_opp_subs}}/${{DATA.max_opp_subs}} quyền thay`;

    document.getElementById('summary').innerHTML = `
      <div class="card">
        <div class="card-title">Tỷ số thực tế hiện tại ${{isConfirmed ? '(Đã chốt thay)' : ''}}</div>
        <div class="score-big">VN ${{liveW}} – ${{liveL}} ĐThủ</div>
        <div class="score-sub">Hòa: ${{liveD}} cặp</div>
      </div>
      <div class="card">
        <div class="card-title">Tỷ số Kỳ vọng (xPts)</div>
        <div class="score-big" style="color:#4ade80">${{totalEv.toFixed(2)}} – ${{(11 - totalEv).toFixed(2)}}</div>
        <div class="score-sub">Gốc tải trang: ${{DATA.base_ev.toFixed(2)}} (Chênh ${{totalEv - DATA.base_ev >= 0 ? '+' : ''}}${{(totalEv - DATA.base_ev).toFixed(2)}})</div>
      </div>
      <div class="card">
        <div class="card-title">Nếu ĐThủ dùng quyền thay còn lại</div>
        <div class="score-big" style="color:${{ambush.remOppQuota > 0 ? '#f87171' : '#4ade80'}}">${{(totalEv - ambush.bestDrop).toFixed(2)}} – ${{(11 - totalEv + ambush.bestDrop).toFixed(2)}}</div>
        <div class="score-sub">${{oppWorstCardSub}}</div>
      </div>
      <div class="card">
        <div class="card-title">Quyền thay người đã dùng</div>
        <div class="score-big">VN ${{usedVnSubs.length}}/${{DATA.max_vn_subs}} • ĐT ${{usedOppSubs.length}}/${{DATA.max_opp_subs}}</div>
        <div class="score-sub">${{isConfirmed ? 'Đang khóa theo dõi thực tế' : 'Chọn ở cột cuối → bấm Xác nhận'}}</div>
      </div>
    `;

    const alertDiv = document.getElementById('oppAlertBox');
    if (ambush.remOppQuota > 0 && ambush.bestMoves.length && ambush.bestDrop >= 0.15) {{
      const lines = ambush.bestMoves.map(([mi, oi]) => {{
        const m = DATA.matches[mi];
        const osub = DATA.opp_subs[oi];
        const vn = activeVnLineup[mi];
        const oppNow = activeOppLineup[mi];
        const b = calcMatchProbs(vn, oppNow);
        const a = calcMatchProbs(vn, osub);
        return `<li><b>Cặp #${{m.no}}</b> (${{vn.mgr}} vs ${{oppNow.mgr}}): Đối thủ có thể tung <b>${{osub.mgr}}</b> (${{osub.net}}→${{osub.proj_net.toFixed(1)}}đ) vào đánh úp, làm cửa thắng VN tụt từ <b>${{Math.round(b.pw*100)}}% → ${{Math.round(a.pw*100)}}%</b> (mất <b>-${{(b.ev - a.ev).toFixed(2)}} EV</b>).</li>`;
      }}).join('');
      alertDiv.innerHTML = `
        <div class="alert-box">
          <div class="alert-title">🚨 Cảnh báo Đối thủ Phản công (Còn ${{ambush.remOppQuota}} quyền thay — Kịch bản nguy hiểm nhất)</div>
          <ul style="margin:0; padding-left:18px; font-size:13px;">${{lines}}</ul>
        </div>`;
    }} else {{
      alertDiv.innerHTML = '';
    }}
  }}

  renderSubs(DATA.vn_subs, 'vnSubHead', 'vnSubBody', vnSubChoices, false, isFinalView);
  renderSubs(DATA.opp_subs, 'oppSubHead', 'oppSubBody', oppSubChoices, true, isFinalView);
}}

function renderSubs(list, headId, bodyId, choicesMap, isOpp, isFinalView) {{
  const usedMap = {{}};
  Object.entries(choicesMap).forEach(([idx, sid]) => {{
    usedMap[String(sid)] = DATA.matches[Number(idx)].no;
  }});

  const headEl = document.getElementById(headId);
  const bodyEl = document.getElementById(bodyId);
  if (isFinalView) {{
    headEl.innerHTML = '<tr><th>HLV / Đội</th><th>Điểm chung cuộc</th><th>Captain</th><th>Trạng thái</th></tr>';
    const sorted = [...list].sort((a, b) => b.net - a.net);
    bodyEl.innerHTML = sorted.map(s => {{
      const mNo = usedMap[String(s.id)];
      const tag = mNo
        ? (isOpp ? `<span class="badge-opp-in" style="margin-left:0;">✓ Đã vào Cặp #${{mNo}}</span>` : `<span class="badge-sub-in" style="margin-left:0;">✓ Đã vào Cặp #${{mNo}}</span>`)
        : '<span class="rem">Dự bị không dùng</span>';
      return `
      <tr>
        <td><b>${{s.mgr}}</b> <span class="rem">(${{s.team || s.id}})</span>${{s.chip ? `<span class="chip">${{s.chip}}</span>` : ''}}</td>
        <td><b style="color:#38bdf8">${{s.net}}</b>${{s.hits ? `<span class="hits"> (-${{s.hits}})</span>` : ''}}</td>
        <td class="rem">${{s.cap || '—'}}</td>
        <td>${{tag}}</td>
      </tr>`;
    }}).join('');
  }} else {{
    headEl.innerHTML = '<tr><th>HLV / Đội</th><th>Net</th><th>+xPts còn lại</th><th>Dự kiến</th><th>Danh sách còn lại</th></tr>';
    const sorted = [...list].sort((a, b) => b.proj_net - a.proj_net);
    bodyEl.innerHTML = sorted.map(s => {{
      const mNo = usedMap[String(s.id)];
      let tag = '';
      if (mNo) {{
        if (isOpp) tag = isConfirmed ? `<span class="badge-opp-in">✓ Đã vào Cặp #${{mNo}}</span>` : `<span class="badge-opp-draft">Thử Cặp #${{mNo}}</span>`;
        else tag = isConfirmed ? `<span class="badge-sub-in">✓ Đã vào Cặp #${{mNo}}</span>` : `<span class="badge-sub-draft">Thử Cặp #${{mNo}}</span>`;
      }}
      return `
      <tr>
        <td><b>${{s.mgr}}</b> <span class="rem">(${{s.team || s.id}})</span>${{s.chip ? `<span class="chip">${{s.chip}}</span>` : ''}}${{tag}}</td>
        <td><b>${{s.net}}</b>${{s.hits ? `<span class="hits">(-${{s.hits}})</span>` : ''}}</td>
        <td>+${{s.rem_xpts_total.toFixed(1)}} <span class="rem">(${{s.remaining.length}})</span></td>
        <td><b style="color:#38bdf8">${{s.proj_net.toFixed(1)}}</b></td>
        <td class="rem">${{fmtRem(s.remaining)}}</td>
      </tr>`;
    }}).join('');
  }}
}}

function isWithinMatchWindow() {{
  if (DATA.gw_finished) return false;
  const now = Date.now();
  const windows = DATA.live_windows || [];
  return windows.some(([startMs, endMs]) => now >= startMs && now <= endMs);
}}

function updateAutoRefreshBadge() {{
  const el = document.getElementById('autoRefreshStatus');
  if (!el) return;
  if (DATA.gw_finished || window.location.protocol === 'file:') {{
    el.innerHTML = '';
    return;
  }}
  if (isWithinMatchWindow()) {{
    el.innerHTML = ' | <span style="color:#4ade80;">● Tự cập nhật: Đang bật (trong giờ thi đấu)</span>';
  }} else {{
    el.innerHTML = ' | <span style="color:#94a3b8;">○ Tự cập nhật: Tạm nghỉ (ngoài giờ bóng lăn)</span>';
  }}
}}

async function checkForNewBuild() {{
  updateAutoRefreshBadge();
  if (DATA.gw_finished || window.location.protocol === 'file:') return;
  if (document.visibilityState !== 'visible') return;
  if (!isWithinMatchWindow()) return;

  try {{
    const res = await fetch(`${{window.location.pathname}}?_chk=${{Date.now()}}`, {{ cache: 'no-store' }});
    if (!res.ok) return;
    const htmlText = await res.text();
    const m = htmlText.match(/<meta\\s+name="fpl-build"\\s+content="([^"]+)"/i);
    if (!m || !m[1] || m[1] === DATA.build_id) return;

    const draftCount = Object.values(vnSubChoices).filter(Boolean).length + Object.values(oppSubChoices).filter(Boolean).length;
    const isEditingDraft = !isConfirmed && draftCount > 0;
    if (!isEditingDraft && !rvPinned) {{
      window.location.reload();
    }} else {{
      document.getElementById('liveToast').classList.add('show');
    }}
  }} catch (e) {{}}
}}

function startSmartAutoRefresh() {{
  updateAutoRefreshBadge();
  if (DATA.gw_finished || window.location.protocol === 'file:') return;
  setInterval(checkForNewBuild, 3 * 60 * 1000);
  document.addEventListener('visibilitychange', () => {{
    if (document.visibilityState === 'visible') checkForNewBuild();
  }});
}}

initSubstitutions();
renderAll();
startSmartAutoRefresh();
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

    gw_meta, excel_path, players, live, prov_bonus, team_status, xpts_map, xpts_source = get_fpl_context(
        gw_override=gw_override,
        explicit_excel=file_args[0] if file_args else None,
        force_refresh_solio=force_solio,
    )
    gw = gw_meta["gw"]
    matches, vn_subs, opp_subs = read_excel(excel_path)
    server_vn_subs, server_opp_subs, has_server_subs_file, subs_path = load_confirmed_subs(gw)

    all_teams = [m["vn"] for m in matches] + [m["opp"] for m in matches] + vn_subs + opp_subs
    mode_str = "CHUNG CUỘC" if gw_meta["gw_finished"] else "LIVE"
    wait_str = f" | Đang chờ Excel GW{gw_meta['fpl_current_gw']}" if gw_meta["waiting_for_current_gw"] else ""
    print(f"File: {excel_path.name} | GW{gw} ({mode_str}{wait_str}) | {len(all_teams)} đội | Nguồn xPts: {xpts_source} | Chốt thay: {subs_path or 'Chưa'}")

    with ThreadPoolExecutor(max_workers=12) as ex:
        results = list(ex.map(lambda t: analyze_team(t, gw, players, live, prov_bonus, team_status, xpts_map), all_teams))

    by_id = {r["id"]: r for r in results}
    matches_data = [{"no": m["no"], "vn": by_id[m["vn"]["id"]], "opp": by_id[m["opp"]["id"]]} for m in matches]
    vn_subs_data = [by_id[s["id"]] for s in vn_subs]
    opp_subs_data = [by_id[s["id"]] for s in opp_subs]

    base_ev = calc_base_ev(matches_data, vn_subs_data, opp_subs_data, server_vn_subs, server_opp_subs)
    out_path = build_html(gw_meta, excel_path.name, xpts_source, matches_data, vn_subs_data, opp_subs_data, base_ev, server_vn_subs, server_opp_subs, has_server_subs_file)
    print(f"Xong! Tỷ số kỳ vọng/thực tế: {base_ev:.2f} | Đã xuất: {out_path}")
    if not no_browser:
        webbrowser.open(out_path.as_uri())


if __name__ == "__main__":
    main()
