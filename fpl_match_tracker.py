import json
import math
import os
import re
import sys
import unicodedata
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

# Link Cloudflare Worker proxy để trình duyệt tự cập nhật Live mỗi 45 giây
WORKER_URL = os.environ.get(
    "FPL_WORKER_URL",
    "https://fpl-live-proxy.minhduc-ttvt.workers.dev",
).strip().rstrip("/")
LIVE_POLL_SECONDS = 45

TARGET_GW = None                             # None = tự lấy vòng hiện tại (is_current)
MAX_VN_SUBS = 2                              # Số quyền thay dự bị tối đa của Vietnam Team
MAX_OPP_SUBS = 2                             # Số quyền thay dự bị tối đa của Đối thủ
SOLIO_URL = "https://fpl.solioanalytics.com/api/data/latest.json"
FPL_BASE = "https://fantasy.premierleague.com/api"
HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
POS_MAP = {1: "GKP", 2: "DEF", 3: "MID", 4: "FWD"}
HIT_RULE_START_GW = 1                        # Tích lũy lượt Hit từ GW1 (theo BTC)
HIT_RULE_APPLY_GW = 15                       # Bắt đầu áp dụng án phạt thẻ/chấn thương từ GW15
# ============================================


def eval_discipline(history_current, target_gw, is_starter, start_gw=HIT_RULE_START_GW, apply_gw=HIT_RULE_APPLY_GW, current_gw_cost=None):
    """Đánh giá Luật Thẻ phạt & Chấn thương BTC (tích lũy từ GW1, áp dụng từ GW15, trừ 5 hits sau mỗi vòng thụ án)."""
    hits_by_gw = {}
    for h in (history_current or []):
        ev = int(h.get("event", 0) or 0)
        cost = int(h.get("event_transfers_cost", 0) or 0)
        if ev > 0:
            hits_by_gw[ev] = cost // 4
    if current_gw_cost is not None:
        hits_by_gw[target_gw] = int(current_gw_cost or 0) // 4

    accum, total_before, out_min, out_max = 0, 0, 0, 0
    log = []

    # Giai đoạn 1 (start_gw .. apply_gw - 1): Chỉ cộng dồn lượt Hit
    for gw in range(start_gw, min(target_gw, apply_gw)):
        h = hits_by_gw.get(gw, 0)
        if h > 0:
            accum += h
            total_before += h
            log.append(f"GW{gw}: {h}h (-{h*4})")

    # Giai đoạn 2 (từ apply_gw đến target_gw - 1): Áp dụng đầy đủ luật & trừ 5 hits sau mỗi vòng thụ án
    for gw in range(apply_gw, target_gw):
        h = hits_by_gw.get(gw, 0)
        total_before += h
        already_out_min = (gw <= out_min)
        already_out_max = (gw <= out_max)

        if not already_out_min and accum >= 5:
            already_out_min = True
            already_out_max = True
            accum -= 5
            out_min = max(out_min, gw)
            out_max = max(out_max, gw)
            log.append(f"GW{gw}: 🏥 Thụ án tích lũy (-5 → còn {accum}/5)")

        if h > 0:
            if already_out_min:
                out_min += h
                out_max += h
                log.append(f"GW{gw}: +{h}h khi đang nghỉ → +{h} vòng (đến GW{out_min})")
            else:
                if already_out_max:
                    out_max += h
                if h >= 5:
                    out_min = max(out_min, gw + 2)
                    out_max = max(out_max, gw + 3)
                    accum = (accum + h) % 5 if (accum + h) >= 5 else (accum + h)
                    log.append(f"GW{gw}: {h}h → 🟥/🏥 Nghỉ đến GW{gw+2} (Dự bị: GW{gw+3})")
                elif h == 4:
                    out_min = max(out_min, gw + 1)
                    out_max = max(out_max, gw + 2)
                    accum = (accum + h - 5) if (accum + h) >= 5 else (accum + h)
                    log.append(f"GW{gw}: 4h → 🟥/🏥 Nghỉ đến GW{gw+1} (Dự bị: GW{gw+2})")
                elif h == 3:
                    out_min = max(out_min, gw)
                    out_max = max(out_max, gw + 1)
                    accum += h
                    if accum >= 5:
                        accum -= 5
                        out_max = max(out_max, gw + 1)
                    log.append(f"GW{gw}: 3h → 🟥 (Nếu Dự bị: nghỉ GW{gw+1}, còn {accum}/5)")
                else:
                    accum += h
                    if accum >= 5:
                        accum -= 5
                        log.append(f"GW{gw}: {h}h (chạm 5) → 🏥 H1 (sau vòng còn {accum}/5)")
                    else:
                        log.append(f"GW{gw}: {h}h ({'🟨 ' if h == 2 else ''}{accum}/5)")

    backlog_gws = (accum // 5) if target_gw >= apply_gw else 0
    eff_out_min = (max(out_min, target_gw - 1) + backlog_gws) if backlog_gws > 0 else out_min
    eff_out_max = (max(out_max, target_gw - 1) + backlog_gws) if backlog_gws > 0 else out_max
    pre_banned = (target_gw >= apply_gw) and (target_gw <= eff_out_min)
    pre_check_role = (target_gw >= apply_gw) and (not pre_banned) and (target_gw <= eff_out_max)
    accum_after_backlog = (accum % 5) if backlog_gws > 0 else accum

    gw_hits = hits_by_gw.get(target_gw, 0)
    total_hits = total_before + gw_hits

    status = "OK"
    badge = f"{accum + gw_hits}/5 Hits" if target_gw < apply_gw else f"{accum}/5 Hits"
    action = ""
    force_zero = False
    can_sub_out = True
    can_sub_in = True
    violation = False

    if pre_banned:
        extra = f" • ⚠️ Đã hit {gw_hits} lần khi đang nghỉ (+{gw_hits} vòng phạt Luật 7!)" if gw_hits > 0 else ""
        if is_starter:
            status, violation, force_zero, can_sub_out, can_sub_in = "BANNED", True, True, False, False
            badge = "⛔ PHẠM LUẬT (ĐANG NGHỈ)"
            if backlog_gws > 0 and target_gw > out_min:
                action = f"Đưa vào ĐÁ CHÍNH khi đang chấn thương tích lũy ({accum} hits → nghỉ đến GW{eff_out_min}, GW{eff_out_min+1} còn {accum_after_backlog}/5)!{extra}"
            else:
                action = f"Đưa vào ĐÁ CHÍNH khi đang thụ án đến hết GW{eff_out_min}!{extra}"
        else:
            status, violation, force_zero, can_sub_in = "BANNED_BENCH", False, True, False
            badge = f"🏥 ĐANG NGHỈ (→GW{eff_out_min})"
            if backlog_gws > 0 and target_gw > out_min:
                action = f"Đang thụ án chấn thương tích lũy ({accum} hits → nghỉ đến GW{eff_out_min}, GW{eff_out_min+1} còn {accum_after_backlog}/5) — GIỮ NGUYÊN dự bị!{extra}"
            else:
                action = f"Đang thụ án đến hết GW{eff_out_min} — GIỮ NGUYÊN dự bị (KHÔNG được thay vào)!{extra}"
    elif target_gw >= apply_gw:
        if gw_hits >= 5:
            status = "RED" if is_starter else "INJURY"
            force_zero, can_sub_out, can_sub_in = True, False, False
            badge = f"🟥 THẺ ĐỎ ({gw_hits} hits)" if is_starter else f"🏥 CHẤN THƯƠNG ({gw_hits} hits)"
            action = "0đ • KHÔNG được thay ra • Treo giò +2 vòng sau" if is_starter else "GIỮ NGUYÊN (KHÔNG được thay vào) • Nghỉ +3 vòng sau"
        elif gw_hits == 4:
            status = "RED" if is_starter else "INJURY"
            force_zero, can_sub_out, can_sub_in = True, False, False
            badge = "🟥 THẺ ĐỎ (4 hits)" if is_starter else "🏥 CHẤN THƯƠNG (4 hits)"
            action = "0đ • KHÔNG được thay ra • Treo giò +1 vòng sau" if is_starter else "GIỮ NGUYÊN (KHÔNG được thay vào) • Nghỉ +2 vòng sau"
        elif gw_hits == 3:
            status, force_zero, can_sub_out, can_sub_in = "RED", True, False, False
            badge = "🟥 2 TV=ĐỎ (3 hits)" if is_starter else "🟥 THẺ ĐỎ (3 hits)"
            action = "0đ • KHÔNG được thay ra" if is_starter else "GIỮ NGUYÊN (KHÔNG được thay vào) • Treo giò +1 vòng sau"
        elif gw_hits > 0 and (accum + gw_hits) >= 5:
            status, force_zero, can_sub_out, can_sub_in = "INJURY_ACCUM", True, True, False
            rem = (accum + gw_hits) - 5
            badge = f"🏥 CHẤN THƯƠNG H1 ({accum + gw_hits}/5)"
            action = (
                f"Chấn thương H1 → THAY RA NGAY (nếu giữ = 0đ; GW{target_gw+1} còn {rem}/5)"
                if is_starter else
                f"Chấn thương đủ 5 hits → GIỮ NGUYÊN trên ghế dự bị (GW{target_gw+1} còn {rem}/5)"
            )
        elif gw_hits == 2:
            status = "YELLOW"
            badge = f"🟨 Thẻ vàng (-8 • {accum + 2}/5)"
            action = f"Đã hit 2 lần (-8) vòng này • Tích lũy {accum + 2}/5"
        elif gw_hits == 1:
            status = "HIT1"
            badge = f"Hit -4 ({accum + 1}/5)"
            action = f"Đã hit 1 lần (-4) vòng này • Tích lũy {accum + 1}/5"
        elif pre_check_role:
            status = "CHECK_ROLE"
            badge = "⚠️ CHECK VAI TRÒ"
            action = "Nghi vấn treo giò/chấn thương nếu vòng trước ngồi dự bị (đối chiếu bảng BTC)"
        elif accum == 4:
            status = "RISK_4"
            badge = "⚠️ 4/5 Hits"
            action = "Đang tích lũy 4/5 hits (thêm 1 hit nữa là chấn thương H1)"
    else:
        if gw_hits >= 2:
            status = "YELLOW"
            badge = f"Hit -{gw_hits*4} (Tổng {total_hits}h)"
            action = f"Đã hit {gw_hits} lần vòng này (chưa áp dụng phạt trước GW{apply_gw}, tích lũy GW1→GW{target_gw}: {total_hits} hits)"
        elif gw_hits == 1:
            status = "HIT1"
            badge = f"Hit -4 (Tổng {total_hits}h)"
            action = f"Đã hit 1 lần vòng này (tích lũy GW1→GW{target_gw}: {total_hits} hits)"

    if pre_check_role and status not in ("BANNED", "BANNED_BENCH", "CHECK_ROLE"):
        action = "⚠️ Soi thêm vai trò vòng trước | " + action

    return {
        "status": status, "badge": badge, "action": action,
        "gw_hits": gw_hits, "accum_before": accum, "total_hits": total_hits,
        "pre_banned": pre_banned, "pre_check_role": pre_check_role,
        "violation": violation, "force_zero": force_zero,
        "can_sub_out": can_sub_out, "can_sub_in": can_sub_in,
        "log": log[-4:],
    }


def extract_gw_from_name(path_obj):
    m = re.search(r"gw\s*0*(\d+)\b", path_obj.stem, re.IGNORECASE)
    return int(m.group(1)) if m else None


def resolve_gw_and_excel(fpl_current_gw, gw_override=None, explicit_path=None):
    """Giữ nguyên vòng gần nhất đã có file Excel nếu vòng mới qua deadline nhưng chưa có file."""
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
    """Tự động nhận diện cả mẫu cũ (cột D/H, hàng 3–13) và mẫu BTC Template Score.xlsx (cột D/L, hàng 3–5 Manager, 9–19 & 21–28)."""
    filepath = Path(filepath)
    if filepath.suffix.lower() == ".xls":
        import xlrd
        wb_xls = xlrd.open_workbook(str(filepath))
        ws_xls = wb_xls.sheet_by_index(0)
        max_row = ws_xls.nrows
        def cell_val(r, c):
            if r - 1 < ws_xls.nrows and c - 1 < ws_xls.ncols:
                v = ws_xls.cell_value(r - 1, c - 1)
                return None if v == "" else v
            return None
    else:
        wb = openpyxl.load_workbook(filepath, data_only=True)
        ws = wb.active
        max_row = ws.max_row
        def cell_val(r, c):
            return ws.cell(r, c).value

    matches, vn_subs, opp_subs = [], [], []
    match_meta = {
        "home_team_name": "VIETNAM GOLDEN WARRIORS",
        "away_team_name": "OPPONENT TEAM",
        "vn_mgr": None,
        "opp_mgr": None,
    }

    def parse_id(val):
        if val is None:
            return None
        s = str(val).strip()
        if s.endswith(".0"):
            s = s[:-2]
        return int(s) if s.isdigit() and int(s) > 0 else None

    d8 = str(cell_val(8, 4) or "").strip().lower()
    l8 = str(cell_val(8, 12) or "").strip().lower()
    is_btc_template = ("id" in d8 and "id" in l8) or any(parse_id(cell_val(r, 12)) for r in range(9, 20))

    if is_btc_template:
        home_nm = str(cell_val(3, 5) or "").strip()
        away_nm = str(cell_val(3, 11) or "").strip()
        if home_nm:
            match_meta["home_team_name"] = home_nm
        if away_nm:
            match_meta["away_team_name"] = away_nm

        vn_mgr_id = parse_id(cell_val(5, 4))
        opp_mgr_id = parse_id(cell_val(5, 12))
        if vn_mgr_id:
            match_meta["vn_mgr"] = {
                "mgr": str(cell_val(5, 5) or "").strip(),
                "team": str(cell_val(5, 6) or "").strip(),
                "id": vn_mgr_id,
            }
        if opp_mgr_id:
            match_meta["opp_mgr"] = {
                "mgr": str(cell_val(5, 11) or "").strip(),
                "team": str(cell_val(5, 10) or "").strip(),
                "id": opp_mgr_id,
            }

        no = 1
        for r in range(9, 20):
            vn_id, opp_id = parse_id(cell_val(r, 4)), parse_id(cell_val(r, 12))
            if vn_id and opp_id:
                matches.append({
                    "no": no,
                    "vn": {"mgr": str(cell_val(r, 5) or "").strip(), "team": str(cell_val(r, 6) or "").strip(), "id": vn_id},
                    "opp": {"mgr": str(cell_val(r, 11) or "").strip(), "team": str(cell_val(r, 10) or "").strip(), "id": opp_id},
                })
                no += 1
        for r in range(21, max_row + 1):
            if str(cell_val(r, 6) or "").strip().upper() in ("POINT", "SCORE", "FINAL SCORE", "GOALSCORER"):
                break
            vn_id, opp_id = parse_id(cell_val(r, 4)), parse_id(cell_val(r, 12))
            if vn_id:
                vn_subs.append({"mgr": str(cell_val(r, 5) or "").strip(), "team": str(cell_val(r, 6) or "").strip(), "id": vn_id})
            if opp_id:
                opp_subs.append({"mgr": str(cell_val(r, 11) or "").strip(), "team": str(cell_val(r, 10) or "").strip(), "id": opp_id})
        return matches, vn_subs, opp_subs, match_meta

    # Mẫu gọn matchups/ (cột D/H): Hàng 1 = Tên 2 đội (B1/F1), Hàng 2 = Manager (A2='M', D2/H2), Hàng 3-13 = 11 cặp, Hàng 15+ = Dự bị
    home_nm_1 = str(cell_val(1, 2) or "").strip()
    away_nm_1 = str(cell_val(1, 6) or "").strip()
    if home_nm_1 and home_nm_1.lower() not in ("player", "name", "manager", "vn", "vietnam"):
        match_meta["home_team_name"] = home_nm_1
    if away_nm_1 and away_nm_1.lower() not in ("player", "name", "manager", "opp", "opponent"):
        match_meta["away_team_name"] = away_nm_1

    a2_lbl = str(cell_val(2, 1) or "").strip().lower()
    vn_mgr_id_2, opp_mgr_id_2 = parse_id(cell_val(2, 4)), parse_id(cell_val(2, 8))
    if a2_lbl in ("m", "mgr", "manager", "c", "cpt") or vn_mgr_id_2 or opp_mgr_id_2:
        if vn_mgr_id_2:
            match_meta["vn_mgr"] = {
                "mgr": str(cell_val(2, 2) or "").strip(),
                "team": str(cell_val(2, 3) or "").strip(),
                "id": vn_mgr_id_2,
            }
        if opp_mgr_id_2:
            match_meta["opp_mgr"] = {
                "mgr": str(cell_val(2, 6) or "").strip(),
                "team": str(cell_val(2, 7) or "").strip(),
                "id": opp_mgr_id_2,
            }

    for r in range(3, 14):
        vn_id, opp_id = parse_id(cell_val(r, 4)), parse_id(cell_val(r, 8))
        if vn_id and opp_id:
            matches.append({
                "no": cell_val(r, 1),
                "vn": {"mgr": str(cell_val(r, 2) or "").strip(), "team": str(cell_val(r, 3) or "").strip(), "id": vn_id},
                "opp": {"mgr": str(cell_val(r, 6) or "").strip(), "team": str(cell_val(r, 7) or "").strip(), "id": opp_id},
            })
    for r in range(15, max_row + 1):
        vn_id, opp_id = parse_id(cell_val(r, 4)), parse_id(cell_val(r, 8))
        if vn_id:
            vn_subs.append({"mgr": str(cell_val(r, 2) or "").strip(), "team": str(cell_val(r, 3) or "").strip(), "id": vn_id})
        if opp_id:
            opp_subs.append({"mgr": str(cell_val(r, 6) or "").strip(), "team": str(cell_val(r, 7) or "").strip(), "id": opp_id})
    return matches, vn_subs, opp_subs, match_meta


def _norm_txt(s):
    if not s:
        return ""
    s = unicodedata.normalize("NFKD", str(s))
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return "".join(ch for ch in s.lower() if ch.isalnum())


def extract_solio_xpts(raw_json, target_gw, bs_data):
    """Đọc schema thực tế của Solio Analytics (/api/data/latest.json) theo đúng target_gw."""
    if not isinstance(raw_json, dict):
        return {}, {}

    solio_gw = raw_json.get("gameweek") or raw_json.get("gw")
    if solio_gw is not None and int(solio_gw) != int(target_gw):
        return {}, {}

    team_short_by_id = {t["id"]: t["short_name"].upper() for t in bs_data["teams"]}
    team_id_by_key = {}
    for t in bs_data["teams"]:
        team_id_by_key[_norm_txt(t["short_name"])] = t["id"]
        team_id_by_key[_norm_txt(t["name"])] = t["id"]

    by_name_team, by_second_team, by_full_team, by_name_pos = {}, {}, {}, {}
    by_name_only = defaultdict(list)

    for p in bs_data["elements"]:
        pid = p["id"]
        tshort = team_short_by_id.get(p["team"], "")
        pos_str = POS_MAP.get(p["element_type"], "")
        wn = _norm_txt(p.get("web_name"))
        sn = _norm_txt(p.get("second_name"))
        fn = _norm_txt(f"{p.get('first_name', '')} {p.get('second_name', '')}")

        if wn:
            by_name_team[(wn, tshort)] = pid
            by_name_pos[(wn, pos_str)] = pid
            by_name_only[wn].append(pid)
        if sn:
            by_second_team[(sn, tshort)] = pid
        if fn:
            by_full_team[(fn, tshort)] = pid

    xpts = {}
    player_list_keys = (
        "topProjected", "topCaptains", "topDifferentials",
        "topGoals", "topAssists", "topBonus", "topDefCon",
        "topTransfersIn", "topTransfersOut",
    )

    for key in player_list_keys:
        items = raw_json.get(key)
        if not isinstance(items, list):
            continue
        for rec in items:
            if not isinstance(rec, dict):
                continue
            pr_pts = rec.get("prPoints")
            if not isinstance(pr_pts, (int, float)):
                continue
            nm = _norm_txt(rec.get("name"))
            tshort = str(rec.get("team") or "").strip().upper()
            pos_str = str(rec.get("position") or "").strip().upper()

            pid = (
                by_name_team.get((nm, tshort))
                or by_full_team.get((nm, tshort))
                or by_second_team.get((nm, tshort))
                or by_name_pos.get((nm, pos_str))
                or (by_name_only[nm][0] if len(by_name_only.get(nm, [])) == 1 else None)
            )
            if pid and 0.0 <= float(pr_pts) <= 30.0:
                xpts[pid] = round(float(pr_pts), 2)

    team_proj = {}
    for key in ("bestCleanSheets", "bestAttackingFixtures"):
        items = raw_json.get(key)
        if not isinstance(items, list):
            continue
        for rec in items:
            if not isinstance(rec, dict):
                continue
            tid = team_id_by_key.get(_norm_txt(rec.get("team")))
            if not tid:
                continue
            entry = team_proj.setdefault(tid, {})
            if isinstance(rec.get("csProb"), (int, float)):
                entry["cs_prob"] = float(rec["csProb"])
            if isinstance(rec.get("prGoalsFor"), (int, float)):
                entry["pr_gf"] = float(rec["prGoalsFor"])
            if isinstance(rec.get("prGoalsAgainst"), (int, float)):
                entry["pr_ga"] = float(rec["prGoalsAgainst"])

    return xpts, team_proj


def build_fallback_xpts(bs_data, fixtures, solio_team_proj=None):
    """Mô hình xPts cho các cầu thủ ngoài các bảng Top của Solio (tận dụng csProb & prGoals của Solio)."""
    solio_team_proj = solio_team_proj or {}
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
        starts = p.get("starts", 0)
        mins = p.get("minutes", 0)
        avg_min = min(90.0, mins / starts) if starts > 0 else (min(60.0, mins) if mins > 0 else 0.0)
        min_factor = avg_min / 90.0

        xg90 = float(p.get("expected_goals_per_90") or 0.0)
        xa90 = float(p.get("expected_assists_per_90") or 0.0)
        xgc90 = float(p.get("expected_goals_conceded_per_90") or 1.4)
        st_proj = solio_team_proj.get(tid, {})

        total_xp = 0.0
        for opp_id, is_home in fxs:
            ts, to = teams[tid], teams[opp_id]
            att_r = (ts["strength_attack_home"] / max(to["strength_defence_away"], 1)) if is_home else (ts["strength_attack_away"] / max(to["strength_defence_home"], 1))
            def_r = (to["strength_attack_away"] / max(ts["strength_defence_home"], 1)) if is_home else (to["strength_attack_home"] / max(ts["strength_defence_away"], 1))

            gf_boost = (st_proj["pr_gf"] / 1.45) if ("pr_gf" in st_proj and len(fxs) == 1) else (att_r ** 0.8)
            exp_g = xg90 * min_factor * gf_boost
            exp_a = xa90 * min_factor * gf_boost

            if "cs_prob" in st_proj and len(fxs) == 1:
                p_cs = st_proj["cs_prob"] if avg_min >= 55 else 0.0
                exp_gc = st_proj.get("pr_ga", max(0.3, xgc90 * (def_r ** 0.8)))
            else:
                exp_gc = max(0.3, xgc90 * (def_r ** 0.8))
                p_cs = math.exp(-exp_gc) if avg_min >= 55 else 0.0

            app_pts = 2.0 if avg_min >= 58 else (1.0 if avg_min > 0 else 0.0)
            bonus_est = exp_g * 1.1 + exp_a * 0.6 + p_cs * (0.4 if pos <= 2 else 0.0)
            match_xp = app_pts + exp_g * goal_pts[pos] + exp_a * 3.0 + p_cs * cs_pts[pos] + bonus_est
            if pos <= 2:
                match_xp -= max(0.0, (exp_gc - 1.5) * 0.45)
            total_xp += max(0.0, match_xp) * p_play

        ep_this = float(p.get("ep_this") or 0.0)
        xpts_map[pid] = round(0.55 * total_xp + 0.45 * ep_this, 2) if ep_this > 0 else round(total_xp, 2)

    return xpts_map


def load_xpts(bs_data, fixtures, gw, force_refresh_solio=False):
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    cache_candidates = [CACHE_DIR / f"solio_gw{gw}.json", Path(f"solio_gw{gw}.json")]
    solio_xpts, solio_team_proj = {}, {}
    source_label = "FPL Model"

    if not force_refresh_solio:
        for cf in cache_candidates:
            if cf.exists():
                try:
                    raw = json.loads(cf.read_text(encoding="utf-8"))
                    solio_xpts, solio_team_proj = extract_solio_xpts(raw, gw, bs_data)
                    if len(solio_xpts) >= 5:
                        source_label = f"Solio Analytics ({len(solio_xpts)} top + FPL Model)"
                        break
                except Exception as e:
                    print(f"[Cảnh báo] Lỗi đọc cache {cf}: {e}")

    if len(solio_xpts) < 5:
        try:
            resp = requests.get(SOLIO_URL, headers=HEADERS, timeout=20)
            if resp.status_code == 200:
                raw = resp.json()
                parsed_p, parsed_t = extract_solio_xpts(raw, gw, bs_data)
                if len(parsed_p) >= 5:
                    solio_xpts, solio_team_proj = parsed_p, parsed_t
                    out_cf = CACHE_DIR / f"solio_gw{gw}.json"
                    out_cf.write_text(json.dumps(raw, ensure_ascii=False), encoding="utf-8")
                    source_label = f"Solio Analytics ({len(solio_xpts)} top + FPL Model)"
        except Exception as e:
            print(f"[Cảnh báo] Không kết nối được Solio Analytics ({e}).")

    merged = build_fallback_xpts(bs_data, fixtures, solio_team_proj=solio_team_proj)
    merged.update(solio_xpts)
    return merged, source_label


def compact_fixtures(fixtures):
    keep_stats = {"goals_scored", "assists", "own_goals", "penalties_saved", "penalties_missed", "red_cards", "bonus", "bps"}
    out = []
    for fx in fixtures:
        ko_ms = 0
        if fx.get("kickoff_time"):
            try:
                ko_ms = int(datetime.fromisoformat(fx["kickoff_time"].replace("Z", "+00:00")).timestamp() * 1000)
            except Exception:
                ko_ms = 0
        st_clean = []
        for s in fx.get("stats", []):
            if s.get("identifier") in keep_stats:
                st_clean.append({
                    "i": s["identifier"],
                    "h": [[x["element"], x["value"]] for x in s.get("h", [])],
                    "a": [[x["element"], x["value"]] for x in s.get("a", [])],
                })
        out.append({
            "id": fx["id"],
            "h": fx["team_h"],
            "a": fx["team_a"],
            "hs": fx.get("team_h_score"),
            "as": fx.get("team_a_score"),
            "st": bool(fx.get("started")),
            "fp": bool(fx.get("finished_provisional")),
            "fin": bool(fx.get("finished")),
            "min": fx.get("minutes") or 0,
            "ko": ko_ms,
            "stats": st_clean,
        })
    return out


def compact_live_elements(live_raw):
    """Đóng gói dữ liệu live theo mảng [pts, mins, g, a, cs, gc, og, ps, pm, rc, bon, defcon_pts, defcon_val]."""
    out = {}
    for e in live_raw:
        s = e.get("stats", {})
        if s.get("minutes", 0) > 0 or s.get("total_points", 0) != 0 or s.get("red_cards", 0) > 0:
            defcon_val = s.get("defensive_contribution", 0) or 0
            defcon_pts = 0
            for ex in e.get("explain") or []:
                for st in ex.get("stats") or []:
                    if st.get("identifier") == "defensive_contribution":
                        defcon_pts += st.get("points", 0) or 0
            out[str(e["id"])] = [
                s.get("total_points", 0),
                s.get("minutes", 0),
                s.get("goals_scored", 0),
                s.get("assists", 0),
                s.get("clean_sheets", 0),
                s.get("goals_conceded", 0),
                s.get("own_goals", 0),
                s.get("penalties_saved", 0),
                s.get("penalties_missed", 0),
                s.get("red_cards", 0),
                s.get("bonus", 0),
                defcon_pts,
                defcon_val,
            ]
    return out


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

    clubs = {str(t["id"]): {"s": t["short_name"], "n": t["name"], "c": t["code"]} for t in bs["teams"]}
    players = {}
    for p in bs["elements"]:
        photo_code = str(p.get("code") or str(p.get("photo", "")).replace(".jpg", ""))
        players[p["id"]] = {
            "name": p["web_name"],
            "pos": p["element_type"],
            "team": p["team"],
            "cost": round((p.get("now_cost") or 0) / 10.0, 1),
            "photo_code": photo_code,
        }

    fixtures = requests.get(f"{FPL_BASE}/fixtures/?event={gw}", headers=HEADERS, timeout=20).json()
    live_raw = requests.get(f"{FPL_BASE}/event/{gw}/live/", headers=HEADERS, timeout=20).json()["elements"]

    all_fx_finished = bool(fixtures) and all(f.get("finished_provisional") or f.get("finished") for f in fixtures)
    gw_finished = bool(ev_info.get("finished")) or all_fx_finished
    gw_official = bool(ev_info.get("finished")) and bool(ev_info.get("data_checked"))

    if gw_finished:
        xpts_map, xpts_source = {}, "Chung cuộc"
    else:
        xpts_map, xpts_source = load_xpts(bs, fixtures, gw, force_refresh_solio=force_refresh_solio)

    # Khung giờ thi đấu [khai cuộc - 5p, khai cuộc + 3.5h] cho auto-poll
    raw_windows = []
    for fx in fixtures:
        if fx.get("finished"):
            continue
        ko = fx.get("kickoff_time")
        if ko:
            try:
                dt_ko = datetime.fromisoformat(ko.replace("Z", "+00:00"))
                raw_windows.append([
                    int((dt_ko - timedelta(minutes=5)).timestamp() * 1000),
                    int((dt_ko + timedelta(hours=3, minutes=30)).timestamp() * 1000),
                ])
            except Exception:
                pass
    raw_windows.sort()
    live_windows = []
    for s_ms, e_ms in raw_windows:
        if live_windows and s_ms <= live_windows[-1][1]:
            live_windows[-1][1] = max(live_windows[-1][1], e_ms)
        else:
            live_windows.append([s_ms, e_ms])

    players_compact = {
        str(pid): [p["name"], p["pos"], p["team"], p["cost"], p["photo_code"], round(xpts_map.get(pid, 2.5), 2)]
        for pid, p in players.items()
    }

    next_expected_gw = fpl_current_gw if waiting_for_current_gw else (fpl_next_ev["id"] if fpl_next_ev else gw + 1)
    next_deadline_vn = ""
    if not waiting_for_current_gw and fpl_next_ev and fpl_next_ev.get("deadline_time"):
        try:
            dt_utc = datetime.fromisoformat(fpl_next_ev["deadline_time"].replace("Z", "+00:00"))
            next_deadline_vn = dt_utc.astimezone(timezone(timedelta(hours=7))).strftime("%H:%M %d/%m/%Y")
        except Exception:
            next_deadline_vn = ""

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
    return gw_meta, excel_path, clubs, players_compact, compact_fixtures(fixtures), compact_live_elements(live_raw), xpts_source


def fetch_team_picks(team_info, gw, is_starter=True):
    """Lấy đội hình 15 cầu thủ (picks), chip, hits, overall và lịch sử Hit (/history/) của từng đội."""
    tid = team_info["id"]
    team_name = team_info.get("team", "").strip()

    if not team_name:
        try:
            entry_meta = requests.get(f"{FPL_BASE}/entry/{tid}/", headers=HEADERS, timeout=10).json()
            team_name = entry_meta.get("name") or ""
        except Exception:
            team_name = ""

    hist_current = []
    if is_starter is not None:
        try:
            h_resp = requests.get(f"{FPL_BASE}/entry/{tid}/history/", headers=HEADERS, timeout=12)
            if h_resp.status_code == 200:
                hist_current = h_resp.json().get("current") or []
        except Exception:
            hist_current = []

    try:
        resp = requests.get(f"{FPL_BASE}/entry/{tid}/event/{gw}/picks/", headers=HEADERS, timeout=15)
        data = resp.json()
        if "picks" not in data:
            raise ValueError(data.get("detail", "Không có dữ liệu picks"))
    except Exception as e:
        disc = eval_discipline(hist_current, gw, is_starter=is_starter, current_gw_cost=0) if is_starter is not None else None
        return {
            **team_info, "team": team_name, "error": str(e),
            "hits": 0, "chip": "", "overall_static": 0, "eh_points": 0, "picks": [], "disc": disc,
        }

    eh = data.get("entry_history", {})
    hit_cost = eh.get("event_transfers_cost", 0) or 0
    disc = eval_discipline(hist_current, gw, is_starter=is_starter, current_gw_cost=hit_cost) if is_starter is not None else None
    picks_compact = [
        [p["element"], p["position"], 1 if p["is_captain"] else 0, 1 if p["is_vice_captain"] else 0]
        for p in data["picks"]
    ]
    return {
        **team_info,
        "team": team_name,
        "hits": hit_cost,
        "chip": data.get("active_chip") or "",
        "overall_static": eh.get("total_points", 0),
        "eh_points": eh.get("points", 0),
        "picks": picks_compact,
        "disc": disc,
    }


def build_html(gw_meta, clubs, players_compact, fixtures_compact, live_compact, xpts_source, matches_raw, vn_subs_raw, opp_subs_raw, server_vn_subs, server_opp_subs, has_server_subs_file, match_meta=None):
    gw = gw_meta["gw"]
    vn_tz = timezone(timedelta(hours=7))
    updated_str = datetime.now(vn_tz).strftime("%H:%M %d/%m/%Y (GMT+7)")
    build_id = str(int(datetime.now(timezone.utc).timestamp()))

    payload = json.dumps({
        "gw": gw,
        "build_id": build_id,
        "worker_url": WORKER_URL,
        "poll_seconds": LIVE_POLL_SECONDS,
        "fpl_current_gw": gw_meta["fpl_current_gw"],
        "gw_finished": gw_meta["gw_finished"],
        "gw_official": gw_meta["gw_official"],
        "waiting_for_current_gw": gw_meta["waiting_for_current_gw"],
        "next_expected_gw": gw_meta["next_expected_gw"],
        "next_deadline_vn": gw_meta["next_deadline_vn"],
        "live_windows": gw_meta["live_windows"],
        "updated": updated_str,
        "xpts_source": xpts_source,
        "github_repo": GITHUB_REPO,
        "github_branch": GITHUB_BRANCH,
        "max_vn_subs": MAX_VN_SUBS,
        "max_opp_subs": MAX_OPP_SUBS,
        "hit_rule_start_gw": HIT_RULE_START_GW,
        "hit_rule_apply_gw": HIT_RULE_APPLY_GW,
        "server_vn_subs": server_vn_subs,
        "server_opp_subs": server_opp_subs,
        "has_server_subs_file": has_server_subs_file,
        "clubs": clubs,
        "players": players_compact,
        "fixtures": fixtures_compact,
        "live": live_compact,
        "home_team_name": (match_meta or {}).get("home_team_name") or "VIETNAM GOLDEN WARRIORS",
        "away_team_name": (match_meta or {}).get("away_team_name") or "OPPONENT TEAM",
        "vn_mgr": (match_meta or {}).get("vn_mgr"),
        "opp_mgr": (match_meta or {}).get("opp_mgr"),
        "matches": matches_raw,
        "vn_subs": vn_subs_raw,
        "opp_subs": opp_subs_raw,
    }, ensure_ascii=False)

    page_title = f"FPL GW{gw} — Vietnam Team Live" if not gw_meta["gw_finished"] else f"FPL GW{gw} — Kết Quả Chung Cuộc"
    h1_badge = (
        '<span class="status-pill pill-final">🏆 KẾT QUẢ CHUNG CUỘC</span>'
        if gw_meta["gw_official"]
        else (
            '<span class="status-pill pill-final-prov">🏁 CHUNG CUỘC</span>'
            if gw_meta["gw_finished"]
            else '<span class="status-pill pill-live" id="liveBadge">● LIVE</span>'
        )
    )

    html = f"""<!DOCTYPE html>
<html lang="vi">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<meta name="fpl-build" content="{build_id}">
<title>{page_title}</title>
<script src="https://cdn.jsdelivr.net/npm/html2canvas@1.4.1/dist/html2canvas.min.js" defer></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"
  onerror="var s=document.createElement('script');s.src='https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';document.head.appendChild(s);"></script>
<style>
  * {{ box-sizing: border-box; }}
  body {{ font-family: Inter, Segoe UI, Arial, sans-serif; background: #0f172a; color: #e2e8f0; margin: 16px; }}
  h1 {{ margin: 0 0 6px 0; font-size: 21px; display: flex; align-items: center; gap: 10px; flex-wrap: wrap; }}
  h2 {{ margin: 18px 0 10px 0; font-size: 16px; color: #f8fafc; }}
  .status-pill {{ font-size: 11.5px; font-weight: 800; padding: 3px 10px; border-radius: 999px; letter-spacing: 0.4px; }}
  .pill-live {{ background: #14532d; color: #4ade80; border: 1px solid #22c55e; }}
  .pill-final {{ background: #713f12; color: #fde047; border: 1px solid #eab308; }}
  .pill-final-prov {{ background: #1e3a8a; color: #93c5fd; border: 1px solid #3b82f6; }}
  .subtitle {{ font-size: 12.5px; color: #94a3b8; margin-bottom: 14px; line-height: 1.5; display: flex; align-items: center; gap: 10px; flex-wrap: wrap; }}
  .summary {{ display: flex; gap: 12px; margin-bottom: 14px; flex-wrap: wrap; }}
  .card {{ background: #1e293b; padding: 12px 16px; border-radius: 10px; border: 1px solid #334155; min-width: 185px; flex: 1; }}
  .card-title {{ font-size: 12px; color: #94a3b8; margin-bottom: 4px; }}
  .score-big {{ font-size: 22px; font-weight: 700; color: #38bdf8; }}
  .score-sub {{ font-size: 12px; color: #cbd5e1; margin-top: 2px; }}
  .confirm-banner {{
    background: #064e3b; border: 1px solid #10b981; border-radius: 10px;
    padding: 10px 15px; margin-bottom: 14px; display: none;
    justify-content: space-between; align-items: center; gap: 10px; flex-wrap: wrap;
  }}
  .confirm-banner.show {{ display: flex; }}
  .confirm-banner-text {{ font-size: 13px; color: #d1fae5; line-height: 1.5; }}
  .mgr-duel-box {{
    background: linear-gradient(90deg, #172554 0%, #1e1b4b 50%, #3b0764 100%);
    border: 1px solid #6366f1; border-radius: 10px;
    padding: 10px 14px; margin-bottom: 14px;
    display: flex; align-items: center; justify-content: space-between; gap: 12px; flex-wrap: wrap;
  }}
  .mgr-side {{ display: flex; align-items: center; gap: 10px; flex-wrap: wrap; }}
  .mgr-pts-pill {{ font-size: 18px; font-weight: 800; color: #38bdf8; background: rgba(15,23,42,0.75); padding: 3px 10px; border-radius: 8px; border: 1px solid #334155; }}
  .mgr-pts-pill.opp {{ color: #e9d5ff; }}
  .alert-box {{ background: #3b1219; border: 1px solid #ef4444; border-radius: 10px; padding: 12px 16px; margin-bottom: 16px; }}
  .alert-title {{ font-weight: 700; color: #fca5a5; margin-bottom: 6px; font-size: 14px; }}
  .plan-box {{ background: #172554; border: 1px solid #3b82f6; border-radius: 10px; padding: 12px 16px; margin-bottom: 18px; }}
  .section-bar {{ display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px; margin: 12px 0 10px 0; }}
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
  .badge-lost {{ display: inline-block; background: #451a1a; color: #fca5a5; font-size: 11px; padding: 2px 6px; border-radius: 4px; margin-top: 4px; border: 1px solid #991b1b; }}
  .badge-down {{ display: inline-block; background: #334155; color: #fdba74; font-size: 11px; padding: 2px 6px; border-radius: 4px; margin-top: 4px; border: 1px solid #64748b; }}
  .badge-neutral {{ display: inline-block; background: #334155; color: #cbd5e1; font-size: 11px; padding: 2px 6px; border-radius: 4px; margin-top: 4px; border: 1px solid #475569; }}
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
  select {{ background: #0f172a; color: #f8fafc; border: 1px solid #475569; padding: 4px 6px; border-radius: 6px; font-size: 11.5px; width: 150px; }}
  select.sel-opp {{ border-color: #7e22ce; }}
  .btn {{ background: #2563eb; color: #fff; border: none; padding: 6px 11px; border-radius: 6px; cursor: pointer; font-size: 12px; font-weight: 600; text-decoration: none; display: inline-block; }}
  .btn:hover {{ background: #1d4ed8; }}
  .btn:disabled {{ opacity: 0.45; cursor: not-allowed; }}
  .btn-confirm {{ background: #16a34a; }}
  .btn-confirm:hover {{ background: #15803d; }}
  .btn-green {{ background: #15803d; }}
  .btn-green:hover {{ background: #166534; }}
  .disc-alert-box {{
    background: #1c1917; border: 1.5px solid #ef4444; border-radius: 10px;
    padding: 11px 14px; margin-bottom: 14px; font-size: 12.5px; line-height: 1.55;
  }}
  .disc-grid {{ display: grid; grid-template-columns: 1fr 1fr; gap: 14px; }}
  @media (max-width: 900px) {{ .disc-grid {{ grid-template-columns: 1fr; }} }}
  .disc-badge {{ display: inline-block; font-size: 10.5px; font-weight: 700; padding: 1px 6px; border-radius: 4px; margin-left: 4px; vertical-align: middle; }}
  .disc-red {{ background: #991b1b; color: #fecaca; border: 1px solid #ef4444; }}
  .disc-orange {{ background: #9a3412; color: #fed7aa; border: 1px solid #f97316; }}
  .disc-yellow {{ background: #713f12; color: #fef08a; border: 1px solid #eab308; }}
  .disc-muted {{ background: #334155; color: #cbd5e1; }}
  .btn-github {{ background: #7c3aed; }}
  .btn-github:hover {{ background: #6d28d9; }}
  .btn-active {{ background: #16a34a; }}
  .btn-snap {{ background: #0d9488; }}
  .btn-snap:hover {{ background: #0f766e; }}
  .btn-reset {{ background: #475569; }}
  .btn-reset:hover {{ background: #334155; }}
  .btn-refresh {{ background: #0284c7; padding: 4px 10px; font-size: 11.5px; }}
  .btn-refresh:hover {{ background: #0369a1; }}
  .btn-view {{ background: #4f46e5; padding: 3px 8px; font-size: 11px; margin-top: 5px; display: inline-block; }}
  .btn-view:hover {{ background: #4338ca; }}
  .sub-active {{ background: #172554 !important; }}
  .sub-confirmed {{ background: #0b3b2c !important; }}
  .opp-sub-row {{ box-shadow: inset -4px 0 0 #a855f7; }}
  .opp-target {{ box-shadow: inset 4px 0 0 #ef4444; }}
  .hidden {{ display: none !important; }}
  .grid2 {{ display: grid; grid-template-columns: 1fr 1fr; gap: 18px; }}
  @media (max-width: 1100px) {{ .grid2 {{ grid-template-columns: 1fr; }} }}

  /* ===== LIVE EVENTS FEED (Phong cách LiveFPL — Gộp Bàn thắng + Kiến tạo) ===== */
  .feed-box {{
    background: #1e293b; border: 1px solid #334155; border-radius: 12px;
    padding: 14px 16px; margin-bottom: 18px;
  }}
  .feed-head {{
    display: flex; justify-content: space-between; align-items: center;
    flex-wrap: wrap; gap: 10px; margin-bottom: 10px; padding-bottom: 10px;
    border-bottom: 1px solid #334155;
  }}
  .feed-controls {{ display: flex; align-items: center; gap: 10px; flex-wrap: wrap; }}
  .feed-select {{ width: auto; min-width: 175px; font-size: 12px; padding: 5px 8px; }}
  .feed-list {{
    max-height: 620px; overflow-y: auto; display: flex; flex-direction: column;
    gap: 6px; padding-right: 8px;
    scrollbar-width: thin; scrollbar-color: #64748b #0f172a;
  }}
  .feed-list.expanded {{ max-height: 1150px; }}
  .feed-list::-webkit-scrollbar {{ width: 8px; }}
  .feed-list::-webkit-scrollbar-track {{ background: #0f172a; border-radius: 8px; }}
  .feed-list::-webkit-scrollbar-thumb {{ background: #64748b; border-radius: 8px; }}
  .feed-list::-webkit-scrollbar-thumb:hover {{ background: #94a3b8; }}
  .feed-item {{
    display: flex; align-items: flex-start; justify-content: space-between; gap: 10px;
    background: #0f172a; border: 1px solid #334155; border-radius: 9px;
    padding: 7px 11px; transition: border-color 0.15s;
  }}
  .feed-item.impact-pos {{ border-left: 4px solid #22c55e; }}
  .feed-item.impact-neg {{ border-left: 4px solid #ef4444; }}
  .feed-item.impact-mix {{ border-left: 4px solid #f59e0b; }}
  .feed-item.is-new {{ background: #132238; border-color: #38bdf8; }}
  .feed-left {{ display: flex; align-items: flex-start; gap: 10px; min-width: 0; }}
  .feed-icon {{
    width: 30px; height: 30px; border-radius: 50%; display: flex; align-items: center;
    justify-content: center; font-size: 14px; font-weight: 800; flex-shrink: 0;
  }}
  .fi-goal {{ background: #14532d; color: #4ade80; }}
  .fi-assist {{ background: #1e3a8a; color: #60a5fa; }}
  .fi-red {{ background: #7f1d1d; color: #fca5a5; }}
  .fi-yellow {{ background: #713f12; color: #fde047; }}
  .fi-pen {{ background: #78350f; color: #fde047; }}
  .fi-bonus {{ background: #581c87; color: #e9d5ff; }}
  .fi-defcon {{ background: #115e59; color: #5eead4; border: 1px solid #14b8a6; }}
  .fi-score {{ background: #334155; color: #f8fafc; }}
  .feed-title {{ font-size: 13.5px; font-weight: 700; color: #f8fafc; }}
  .feed-assist-sub {{ color: #93c5fd; font-weight: 600; }}
  .feed-meta {{ font-size: 11.5px; color: #94a3b8; margin-top: 2px; }}
  .feed-impacts {{ display: flex; flex-wrap: wrap; gap: 5px; justify-content: flex-end; max-width: 48%; }}
  @media (max-width: 720px) {{
    .feed-item {{ flex-direction: column; }}
    .feed-impacts {{ max-width: 100%; justify-content: flex-start; }}
  }}
  .imp-tag {{ font-size: 11px; font-weight: 700; padding: 2px 7px; border-radius: 999px; white-space: nowrap; }}
  .imp-vn {{ background: #14532d; color: #86efac; border: 1px solid #22c55e; }}
  .imp-opp {{ background: #7f1d1d; color: #fecaca; border: 1px solid #ef4444; }}
  .imp-neu {{ background: #334155; color: #cbd5e1; }}

  /* ===== MODAL XEM & TẢI ẢNH TỔNG HỢP ===== */
  .snap-backdrop {{
    display: none; position: fixed; inset: 0; background: rgba(15, 23, 42, 0.72);
    backdrop-filter: blur(3px); z-index: 10000; align-items: center; justify-content: center; padding: 16px;
  }}
  .snap-backdrop.open {{ display: flex; }}
  .snap-modal {{
    background: #1e293b; border: 1px solid #475569; border-radius: 14px;
    width: min(1020px, 100%); max-height: calc(100vh - 32px);
    display: flex; flex-direction: column; overflow: hidden;
    box-shadow: 0 24px 60px rgba(0,0,0,0.55);
  }}
  .snap-head {{
    display: flex; justify-content: space-between; align-items: center; gap: 10px; flex-wrap: wrap;
    padding: 12px 16px; border-bottom: 1px solid #334155; background: #0f172a;
  }}
  .snap-body {{ overflow: auto; padding: 14px; text-align: center; background: #0b1120; }}
  .snap-body img {{ max-width: 100%; height: auto; border-radius: 8px; border: 1px solid #334155; }}
  .snap-note {{ font-size: 12px; color: #94a3b8; margin-top: 8px; }}

  /* Khung dựng ảnh ẩn (rộng cố định 1120px để ảnh chụp sắc nét trên cả điện thoại lẫn PC) */
  #exportStage {{
    position: fixed; left: -99999px; top: 0; width: 1120px;
    background: #0f172a; color: #e2e8f0; padding: 18px 20px;
    font-family: Inter, Segoe UI, Arial, sans-serif;
  }}
  #exportStage .exp-header {{
    display: flex; justify-content: space-between; align-items: center;
    background: #1e293b; border: 1px solid #334155; border-radius: 10px;
    padding: 12px 16px; margin-bottom: 12px;
  }}
  #exportStage table {{ margin-bottom: 0; font-size: 13px; }}
  #exportStage th, #exportStage td {{ padding: 7px 9px; }}

  .live-toast {{
    display: none; position: fixed; right: 18px; bottom: 18px; z-index: 9990;
    background: #0f766e; color: #f0fdfa; border: 1px solid #2dd4bf;
    padding: 10px 14px; border-radius: 10px; box-shadow: 0 12px 30px rgba(0,0,0,0.4);
    font-size: 13px; font-weight: 600; cursor: pointer;
  }}
  .live-toast.show {{ display: block; }}

  /* ===== RIVALS POPOVER ===== */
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
</style>
</head>
<body>
  <h1><span>FPL GW{gw} — Vietnam Team Matchup</span> {h1_badge}</h1>
  <div class="subtitle">
    <span>Cập nhật: <b id="lastUpdatedTxt">{updated_str}</b></span>
    <span id="liveStatusTxt"></span>
    <button class="btn btn-refresh hidden" id="manualRefreshBtn" onclick="pollLiveNow(true)">🔄 Làm mới ngay</button>
  </div>

  <!-- 1. TỔNG QUAN TỶ SỐ -->
  <div class="summary" id="summary"></div>
  <div id="editFinalBanner" style="display:none; background:#451a03; border:1px solid #f59e0b; color:#fde68a; padding:8px 12px; border-radius:8px; margin-bottom:10px; font-size:12.5px;">
    ✏️ <b>Đang mở chế độ Sửa thay người sau Chung cuộc:</b> Chỉnh lại dự bị VN / Đối thủ ở cột cuối bảng rồi bấm <b>✅ Xác nhận thay dự bị</b> để lưu đè và cập nhật lại FINAL SCORE.
  </div>
  <div id="confirmBanner" class="confirm-banner"></div>

  <!-- 2. BẢNG ĐỐI CHIẾU 11 CẶP ĐẤU CHÍNH THỨC -->
  <div class="section-bar">
    <h2 id="mainTableTitle">Bảng Đối chiếu 11 Cặp Đấu Chính Thức — GW{gw}</h2>
    <div class="toolbar-actions">
      <label class="toggle-label">
        <input type="checkbox" id="hoverToggle">
        Xem nhanh khi rê chuột vào 🔍 Soi
      </label>
      <button class="btn btn-confirm" id="confirmBtn" onclick="confirmSubstitutions()">✅ Xác nhận thay dự bị</button>
      <button class="btn btn-snap" id="snapBtn" onclick="captureSummaryImage()">📸 Tổng hợp</button>
      <button class="btn btn-green" onclick="exportResultExcel()" title="Xuất file Excel kết quả theo mẫu BTC để nộp">📥 Xuất Excel nộp BTC</button>
      <button id="btnEditFinalSubs" class="btn" style="background:#d97706; display:none;" onclick="toggleEditFinalSubs()" title="Mở lại cột chọn dự bị để chỉnh sửa sau khi vòng đấu đã kết thúc">✏️ Sửa thay người</button>
      <button class="btn btn-reset" id="resetBtn" onclick="resetSubs()">Khôi phục đội hình gốc</button>
    </div>
  </div>
  <div class="table-wrap">
    <table id="mainMatchTable">
      <thead id="matchHead"></thead>
      <tbody id="matchBody"></tbody>
    </table>
  </div>

  <!-- 2B. ĐỐI ĐẦU MANAGER & CẢNH BÁO HIT / THẺ PHẠT -->
  <div id="managerDuelBox" class="mgr-duel-box hidden"></div>
  <div id="discAlertBox" class="disc-alert-box hidden"></div>

  <!-- 3. LIVE EVENTS FEED (GỘP BÀN THẮNG + KIẾN TẠO NHƯ LIVEFPL) -->
  <div class="feed-box" id="eventsFeedSection">
    <div class="feed-head">
      <div style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
        <span style="font-size:16px;">⚡</span>
        <h2 style="margin:0;">Live Events Feed — Diễn biến ảnh hưởng 11 cặp đấu</h2>
        <span id="feedCountBadge" class="rem"></span>
      </div>
      <div class="feed-controls">
        <select id="feedGameFilter" class="feed-select" onchange="renderEventsFeed()"></select>
        <label class="toggle-label">
          <input type="checkbox" id="feedImpactOnly" checked onchange="renderEventsFeed()">
          Chỉ hiện sự kiện ảnh hưởng 11 cặp đấu
        </label>
        <label class="toggle-label">
          <input type="checkbox" id="feedShowBonus" onchange="renderEventsFeed()">
          Hiện biến động Bonus (BPS) &amp; Mất CS
        </label>
        <button class="btn btn-reset" id="feedExpandBtn" onclick="toggleFeedHeight()">↕️ Mở rộng</button>
      </div>
    </div>
    <div class="feed-list" id="feedList"></div>
  </div>

  <!-- 4. CẢNH BÁO ĐỐI THỦ PHẢN CÔNG -->
  <div id="oppAlertBox"></div>

  <!-- 5. TOP 5 PHƯƠNG ÁN THAY DỰ BỊ VN TỐI ƯU -->
  <div class="plan-box" id="topPlansSection">
    <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:8px; flex-wrap:wrap; gap:8px;">
      <div style="font-weight:700; color:#93c5fd; font-size:14.5px;" id="topPlansTitle">Top 5 Phương án Thay Dự bị VN Tối ưu</div>
      <span class="rem">Tự động cập nhật lại theo điểm Live và phương án thay người của Đối thủ</span>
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

  <!-- 6. DANH SÁCH DỰ BỊ HAI ĐỘI -->
  <div class="grid2">
    <div class="table-wrap">
      <h2>Dự bị Vietnam Team</h2>
      <table>
        <thead id="vnSubHead"></thead>
        <tbody id="vnSubBody"></tbody>
      </table>
    </div>
    <div class="table-wrap">
      <h2>Dự bị Đối thủ</h2>
      <table>
        <thead id="oppSubHead"></thead>
        <tbody id="oppSubBody"></tbody>
      </table>
    </div>
  </div>

  <!-- Khung dựng ảnh ẩn & Modal xem ảnh Tổng hợp -->
  <div id="exportStage"></div>
  <div id="snapBackdrop" class="snap-backdrop" onclick="if(event.target===this) closeSnapModal()">
    <div class="snap-modal">
      <div class="snap-head">
        <div style="font-weight:700; font-size:14.5px; color:#f8fafc;">📸 Ảnh Tổng hợp 11 Cặp Đấu — GW{gw}</div>
        <div style="display:flex; gap:8px; flex-wrap:wrap;">
          <button class="btn btn-confirm" id="snapCopyImgBtn" onclick="copySnapImage()">📋 Copy ảnh</button>
          <button class="btn" onclick="downloadSnapImage()">⬇️ Tải ảnh PNG</button>
          <button class="btn btn-reset" onclick="closeSnapModal()">✕ Đóng</button>
        </div>
      </div>
      <div class="snap-body">
        <img id="snapPreviewImg" alt="Tổng hợp 11 cặp đấu">
        <div class="snap-note" id="snapStatusNote">Trên máy tính: bấm Copy ảnh rồi Ctrl+V vào Zalo/Messenger. Trên điện thoại: bấm Tải ảnh PNG hoặc nhấn giữ trực tiếp vào ảnh để Lưu/Sao chép.</div>
      </div>
    </div>
  </div>

  <div id="rvBackdrop" class="rv-backdrop" onclick="closeRivalsModal()"></div>
  <div id="rvPopover" class="rv-popover" onmouseenter="cancelHideRivals()" onmouseleave="scheduleHideRivals()"></div>
  <div id="liveToast" class="live-toast" onclick="window.location.reload()">🔄 Đã có dữ liệu mới — Bấm để tải lại</div>

<script>
const DATA = {payload};
const POS_MAP = {{ 1: 'GKP', 2: 'DEF', 3: 'MID', 4: 'FWD' }};
const STORAGE_SUBS_KEY = `fpl_confirmed_subs_v2_gw${{DATA.gw}}`;
const STORAGE_EVT_TIME_KEY = `fpl_evt_times_v3_gw${{DATA.gw}}`;
const STORAGE_EVT_LIST_KEY = `fpl_evt_list_v3_gw${{DATA.gw}}`;

let currentFixtures = DATA.fixtures || [];
let currentLive = DATA.live || {{}};
let currentGwFinished = !!DATA.gw_finished;
let computedMatches = [];
let computedVnSubs = [];
let computedOppSubs = [];
let computedVnMgr = null;
let computedOppMgr = null;
let baseEvLive = 0;

let serverEvents = [];

function fmtEventTimeVN(ts) {{
  if (!ts) return '';
  const d = new Date(ts);
  const t = d.toLocaleTimeString('vi-VN', {{ hour: '2-digit', minute: '2-digit', hour12: false }});
  const day = d.toLocaleDateString('vi-VN', {{ day: '2-digit', month: '2-digit' }});
  return `${{t}} ${{day}}`;
}}

function formatServerEvent(ev) {{
  const tStr = fmtEventTimeVN(ev.ts);
  const minTxt = ev.min ? ` • ${{ev.min}}'` : '';
  const titleHtml = (ev.type === 'goal' && ev.assisterName)
    ? `GOAL — ${{ev.scorerName || ev.title.replace(/^GOAL — /, '')}} <span class="feed-assist-sub">(Assist: ${{ev.assisterName}})</span>`
    : ev.title;
  return {{
    ...ev,
    title: titleHtml,
    meta: `${{tStr}} • ${{ev.matchLabel || ''}} • ${{ev.score || ''}}${{minTxt}}`,
    isNew: ev.ts ? (Date.now() - ev.ts <= 3 * 60 * 1000) : false,
  }};
}}

async function fetchServerEvents(shouldRender = true) {{
  if (!DATA.worker_url) return;
  try {{
    const res = await fetch(`${{DATA.worker_url}}/events?event=${{DATA.gw}}&_t=${{Date.now()}}`, {{ cache: 'no-store' }});
    if (!res.ok) return;
    const doc = await res.json();
    if (doc && Array.isArray(doc.events)) {{
      serverEvents = doc.events.map(formatServerEvent);
      if (shouldRender) renderEventsFeed();
    }}
  }} catch (e) {{
    console.warn('Fetch server events failed:', e);
  }}
}}

let realtimeEvents = [];
try {{
  const savedEvts = JSON.parse(localStorage.getItem(STORAGE_EVT_LIST_KEY) || '[]');
  if (Array.isArray(savedEvts)) {{
    realtimeEvents = savedEvts.map(e => ({{ ...e, isNew: false }}));
  }}
}} catch (e) {{}}
let eventTimeCache = {{}};
try {{ eventTimeCache = JSON.parse(localStorage.getItem(STORAGE_EVT_TIME_KEY) || '{{}}'); }} catch (e) {{}}

let vnSubChoices = {{}};
let oppSubChoices = {{}};
let isConfirmed = false;
let confirmedSource = '';
let editFinalSubs = false;
let applyDisciplineZero = (DATA.gw >= (DATA.hit_rule_apply_gw || 15));
let activePlanIdx = null;
let currentTopPlans = [];
let lastRenderState = {{}};
let rvHoverTimer = null;
let rvHideTimer = null;
let rvPinned = false;
let rvCurrentIdx = null;
let isPolling = false;
let lastPollError = '';
let nextPollAt = 0;
let lastSnapBlob = null;
let lastSnapDataUrl = '';

/* ================= TÍNH TOÁN ĐIỂM LIVE TỪ FIXTURES + LIVE API ================= */
function buildLiveContext(fixtures, liveMap) {{
  const teamFixtures = {{}};
  const provBonus = {{}};

  fixtures.forEach(fx => {{
    if (!teamFixtures[fx.h]) teamFixtures[fx.h] = [];
    if (!teamFixtures[fx.a]) teamFixtures[fx.a] = [];
    teamFixtures[fx.h].push(fx);
    teamFixtures[fx.a].push(fx);

    const hasOfficialBonus = (fx.stats || []).some(s => s.i === 'bonus' && (s.h.length || s.a.length));
    if (fx.st && !hasOfficialBonus) {{
      const bpsStat = (fx.stats || []).find(s => s.i === 'bps');
      if (bpsStat) {{
        const bpsList = [];
        bpsStat.h.forEach(([el, val]) => bpsList.push([val, el]));
        bpsStat.a.forEach(([el, val]) => bpsList.push([val, el]));
        bpsList.sort((a, b) => b[0] - a[0]);
        const ranks = [];
        let idx = 0;
        while (idx < bpsList.length && ranks.length < 3) {{
          const score = bpsList[idx][0];
          const tied = bpsList.filter(x => x[0] === score).map(x => x[1]);
          ranks.push(tied);
          idx += tied.length;
        }}
        let award = 3;
        ranks.forEach(grp => {{
          if (award <= 0) return;
          grp.forEach(el => {{ provBonus[el] = (provBonus[el] || 0) + award; }});
          award -= grp.length;
        }});
      }}
    }}
  }});

  function teamStatus(teamId) {{
    const fxs = teamFixtures[teamId] || [];
    if (!fxs.length) return 'finished';
    if (fxs.every(f => f.fp || f.fin)) return 'finished';
    if (fxs.some(f => f.st && !f.fp && !f.fin)) return 'in_play';
    return 'to_play';
  }}

  function teamNextKo(teamId) {{
    const fxs = (teamFixtures[teamId] || []).filter(f => !f.fp && !f.fin && f.ko > 0);
    if (!fxs.length) return 0;
    return Math.min(...fxs.map(f => f.ko));
  }}

  return {{ teamFixtures, provBonus, teamStatus, teamNextKo }};
}}

function computeTeamLive(rawTeam, ctx, liveMap) {{
  const picks = rawTeam.picks || [];
  const chip = rawTeam.chip || '';
  const hits = rawTeam.hits || 0;

  const pStat = pid => liveMap[String(pid)] || [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
  const pPts = pid => pStat(pid)[0] + (ctx.provBonus[pid] || 0);
  const pMin = pid => pStat(pid)[1];
  const pMeta = pid => DATA.players[String(pid)] || ['Unknown', 3, 0, 0, '0', 2.5];
  const pDoneZero = pid => pMin(pid) === 0 && ctx.teamStatus(pMeta(pid)[2]) === 'finished';

  let active = [];
  if (!picks.length) {{
    active = [];
  }} else if (chip === 'bboost') {{
    active = [...picks];
  }} else {{
    const starters = picks.filter(p => p[1] <= 11);
    const bench = picks.filter(p => p[1] > 11);
    active = [...starters];

    if (active.length >= 1 && bench.length >= 1 && pDoneZero(active[0][0]) && pMin(bench[0][0]) > 0) {{
      active[0] = bench[0];
    }}
    const outfieldBench = bench.slice(1).filter(b => pMin(b[0]) > 0);
    for (let i = 1; i < Math.min(11, active.length); i++) {{
      if (pDoneZero(active[i][0])) {{
        for (let bi = 0; bi < outfieldBench.length; bi++) {{
          const b = outfieldBench[bi];
          const test = [...active.slice(0, i), b, ...active.slice(i + 1)];
          const defs = test.filter(x => pMeta(x[0])[1] === 2).length;
          const fwds = test.filter(x => pMeta(x[0])[1] === 4).length;
          if (defs >= 3 && fwds >= 1) {{
            active[i] = b;
            outfieldBench.splice(bi, 1);
            break;
          }}
        }}
      }}
    }}
  }}

  const capPick = picks.find(p => p[2] === 1);
  const vcPick = picks.find(p => p[3] === 1);
  const capMult = chip === '3xc' ? 3 : 2;
  let effCapId = capPick ? capPick[0] : null;
  if (capPick && pDoneZero(capPick[0]) && vcPick && pMin(vcPick[0]) > 0) {{
    effCapId = vcPick[0];
  }}

  let totalPts = 0, remXptsTotal = 0;
  const remaining = [], lineup = [];
  let capInfo = null;

  active.forEach(pk => {{
    const pid = pk[0];
    const [name, pos, teamId, cost, photo, baseXp] = pMeta(pid);
    const club = DATA.clubs[String(teamId)] || {{ s: '???', c: 0 }};
    const mult = pid === effCapId ? capMult : 1;
    const rawPts = pPts(pid);
    const scored = rawPts * mult;
    totalPts += scored;
    const st = ctx.teamStatus(teamId);
    const ko = ctx.teamNextKo(teamId);

    let remXp = 0;
    if (st !== 'finished' && !currentGwFinished) {{
      const mins = pMin(pid);
      if (st === 'to_play') {{
        remXp = baseXp;
      }} else {{
        if (mins === 0) remXp = Math.round(baseXp * 0.25 * 100) / 100;
        else {{
          const remFrac = Math.max(0, (90 - mins) / 90);
          const extra60 = mins < 60 ? 1 : 0;
          remXp = Math.round((extra60 + Math.max(0, baseXp - 2) * remFrac) * 100) / 100;
        }}
      }}
      remXptsTotal += remXp * mult;
      remaining.push({{ id: pid, name, mult, status: st, xp: remXp, ko }});
    }}

    const item = {{
      id: pid, name, pos, pos_name: POS_MAP[pos] || 'MID',
      club: club.s, club_code: club.c, cost, photo,
      mult, pts: scored, raw_pts: rawPts, status: st, xp: remXp
    }};
    lineup.push(item);
    if (pid === effCapId) capInfo = item;
  }});

  lineup.sort((a, b) => (a.pos - b.pos) || (b.pts - a.pts) || a.name.localeCompare(b.name));
  const fplNet = totalPts - hits;
  const disc = rawTeam.disc || null;
  const isPenalizedZero = Boolean(applyDisciplineZero && disc && disc.force_zero);
  const net = isPenalizedZero ? 0 : fplNet;
  const effRemaining = isPenalizedZero ? [] : remaining;
  const effRemXpts = isPenalizedZero ? 0 : (Math.round(remXptsTotal * 100) / 100);
  const liveOverall = (rawTeam.overall_static || 0) + (totalPts - (rawTeam.eh_points || 0));

  return {{
    id: rawTeam.id, mgr: rawTeam.mgr, team: rawTeam.team,
    net, fpl_net: fplNet, gross: totalPts, hits,
    disc, is_penalized_zero: isPenalizedZero,
    overall: liveOverall > 0 ? liveOverall : (rawTeam.overall_static || 0),
    chip, cap: effCapId ? pMeta(effCapId)[0] : '',
    cap_info: capInfo, lineup, remaining: effRemaining,
    rem_xpts_total: effRemXpts,
    proj_net: Math.round((net + effRemXpts) * 100) / 100,
  }};
}}

function recomputeAllTeams() {{
  const ctx = buildLiveContext(currentFixtures, currentLive);
  if (currentFixtures.length && currentFixtures.every(f => f.fp || f.fin)) {{
    currentGwFinished = true;
  }}
  computedMatches = DATA.matches.map(m => ({{
    no: m.no,
    vn: computeTeamLive(m.vn, ctx, currentLive),
    opp: computeTeamLive(m.opp, ctx, currentLive),
  }}));
  computedVnSubs = DATA.vn_subs.map(s => computeTeamLive(s, ctx, currentLive));
  computedOppSubs = DATA.opp_subs.map(s => computeTeamLive(s, ctx, currentLive));
  computedVnMgr = DATA.vn_mgr ? computeTeamLive(DATA.vn_mgr, ctx, currentLive) : null;
  computedOppMgr = DATA.opp_mgr ? computeTeamLive(DATA.opp_mgr, ctx, currentLive) : null;

  baseEvLive = computedMatches.reduce((acc, m) => acc + calcMatchProbs(m.vn, m.opp).ev, 0);
  return ctx;
}}

/* ================= LIVE POLLING 45s QUA CLOUDFLARE WORKER ================= */
function normalizeWorkerFixtures(rawFxs) {{
  const keep = new Set(['goals_scored', 'assists', 'own_goals', 'penalties_saved', 'penalties_missed', 'red_cards', 'bonus', 'bps']);
  return rawFxs.map(fx => ({{
    id: fx.id, h: fx.team_h, a: fx.team_a,
    hs: fx.team_h_score, as: fx.team_a_score,
    st: !!fx.started, fp: !!fx.finished_provisional, fin: !!fx.finished,
    min: fx.minutes || 0,
    ko: fx.kickoff_time ? Date.parse(fx.kickoff_time) : 0,
    stats: (fx.stats || []).filter(s => keep.has(s.identifier)).map(s => ({{
      i: s.identifier,
      h: (s.h || []).map(x => [x.element, x.value]),
      a: (s.a || []).map(x => [x.element, x.value]),
    }})),
  }}));
}}

function normalizeWorkerLive(rawLiveJson) {{
  const out = {{}};
  (rawLiveJson.elements || []).forEach(e => {{
    const s = e.stats || {{}};
    if ((s.minutes || 0) > 0 || (s.total_points || 0) !== 0 || (s.red_cards || 0) > 0) {{
      const defconVal = s.defensive_contribution || 0;
      let defconPts = 0;
      (e.explain || []).forEach(ex => {{
        (ex.stats || []).forEach(st => {{
          if (st.identifier === 'defensive_contribution') defconPts += (st.points || 0);
        }});
      }});
      out[String(e.id)] = [
        s.total_points || 0, s.minutes || 0, s.goals_scored || 0, s.assists || 0,
        s.clean_sheets || 0, s.goals_conceded || 0, s.own_goals || 0,
        s.penalties_saved || 0, s.penalties_missed || 0, s.red_cards || 0, s.bonus || 0,
        defconPts, defconVal
      ];
    }}
  }});
  return out;
}}

function nowClockStr() {{
  return new Date().toLocaleTimeString('vi-VN', {{ hour: '2-digit', minute: '2-digit', hour12: false }});
}}

function goalPtsByPos(pos) {{
  return pos <= 2 ? 6 : (pos === 3 ? 5 : 4);
}}

function detectRealtimeDiffs(oldFxs, newFxs, oldLive, newLive, oldCtx, newCtx) {{
  const nowTs = Date.now();
  const nowStr = nowClockStr();
  const fxByClub = {{}};
  newFxs.forEach(f => {{ fxByClub[f.h] = f; fxByClub[f.a] = f; }});

  const newGoalsByTeam = {{}};
  const newAssistsByTeam = {{}};

  const otherStatDefs = [
    {{ idx: 6, type: 'own_goal', label: 'OWN GOAL', ptsFn: () => -2 }},
    {{ idx: 7, type: 'pen_save', label: 'PENALTY SAVED', ptsFn: () => 5 }},
    {{ idx: 8, type: 'pen_miss', label: 'PENALTY MISSED', ptsFn: () => -2 }},
    {{ idx: 9, type: 'red', label: 'RED CARD', ptsFn: () => -3 }},
  ];

  Object.entries(newLive).forEach(([pidStr, ns]) => {{
    const os = oldLive[pidStr] || [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
    const pmeta = DATA.players[pidStr];
    if (!pmeta) return;
    const pid = Number(pidStr);
    const [pName, pos, clubId] = pmeta;
    const fx = fxByClub[clubId];
    const fxId = fx ? fx.id : 0;
    const hc = fx ? (DATA.clubs[String(fx.h)]?.s || '') : '';
    const ac = fx ? (DATA.clubs[String(fx.a)]?.s || '') : '';
    const scoreTxt = fx ? `${{hc}}-${{ac}} • ${{fx.hs ?? 0}}-${{fx.as ?? 0}}` : '';
    const minTxt = fx && fx.min ? ` • ${{fx.min}}'` : '';
    const teamKey = `${{fxId}}_${{clubId}}`;

    const gDiff = (ns[2] || 0) - (os[2] || 0);
    for (let k = 0; k < gDiff; k++) {{
      if (!newGoalsByTeam[teamKey]) newGoalsByTeam[teamKey] = [];
      newGoalsByTeam[teamKey].push({{
        pid, name: pName, pos, ptsUnit: goalPtsByPos(pos), clubId, fxId,
        seq: (os[2] || 0) + k + 1, scoreTxt, minTxt,
      }});
    }}

    const aDiff = (ns[3] || 0) - (os[3] || 0);
    for (let k = 0; k < aDiff; k++) {{
      if (!newAssistsByTeam[teamKey]) newAssistsByTeam[teamKey] = [];
      newAssistsByTeam[teamKey].push({{
        pid, name: pName, pos, ptsUnit: 3, clubId, fxId,
        seq: (os[3] || 0) + k + 1, scoreTxt, minTxt,
      }});
    }}

    otherStatDefs.forEach(sd => {{
      const diff = (ns[sd.idx] || 0) - (os[sd.idx] || 0);
      if (diff > 0) {{
        const key = `${{sd.type}}_${{fxId}}_${{pid}}_${{ns[sd.idx]}}`;
        eventTimeCache[key] = nowStr;
        realtimeEvents.unshift({{
          key, type: sd.type, fxId, clubId, ts: nowTs, isBonusOrCs: false, isNew: true, time: nowStr,
          players: [{{ pid, ptsUnit: sd.ptsFn(pos) * diff, role: sd.type }}],
          title: `${{sd.label}} — ${{pName}}${{diff > 1 ? ` (x${{diff}})` : ''}}`,
          meta: `${{nowStr}} • ${{scoreTxt}}${{minTxt}}`,
        }});
      }}
    }});

    if (pos <= 3 && ns[1] > 0 && ns[5] > os[5]) {{
      const lostCs = (os[5] === 0 && ns[5] > 0);
      const ptsLoss = lostCs ? (pos <= 2 ? -4 : -1) : (pos <= 2 && Math.floor(ns[5]/2) > Math.floor(os[5]/2) ? -1 : 0);
      if (ptsLoss < 0) {{
        const key = `cs_${{fxId}}_${{pid}}_${{ns[5]}}`;
        eventTimeCache[key] = nowStr;
        realtimeEvents.unshift({{
          key, type: 'lost_cs', fxId, clubId, ts: nowTs, isBonusOrCs: true, isNew: true, time: nowStr,
          players: [{{ pid, ptsUnit: ptsLoss, role: 'lost_cs' }}],
          title: `${{lostCs ? 'Mất Clean Sheet' : 'Thủng lưới'}} — ${{pName}}`,
          meta: `${{nowStr}} • ${{scoreTxt}}${{minTxt}}`,
        }});
      }}
    }}

    const oldDcPts = os[11] || 0;
    const newDcPts = ns[11] || 0;
    if (newDcPts > oldDcPts) {{
      const dcGain = newDcPts - oldDcPts;
      const dcVal = ns[12] || 0;
      const key = `defcon_${{fxId}}_${{pid}}_${{newDcPts}}`;
      eventTimeCache[key] = nowStr;
      realtimeEvents.unshift({{
        key, type: 'defcon', fxId, clubId, ts: nowTs, isBonusOrCs: false, isNew: true, time: nowStr,
        players: [{{ pid, ptsUnit: dcGain, role: 'defcon' }}],
        title: `DefCon (+${{dcGain}}) — ${{pName}}${{dcVal ? ` (${{dcVal}})` : ''}}`,
        meta: `${{nowStr}} • ${{scoreTxt}}${{minTxt}}`,
      }});
    }}

    const oldBon = (os[10] || 0) + (oldCtx.provBonus[pid] || 0);
    const newBon = (ns[10] || 0) + (newCtx.provBonus[pid] || 0);
    if (newBon !== oldBon && newBon > 0) {{
      const key = `bon_${{fxId}}_${{pid}}_${{newBon}}`;
      realtimeEvents.unshift({{
        key, type: 'bonus', fxId, clubId, ts: nowTs, isBonusOrCs: true, isNew: true, time: nowStr,
        players: [{{ pid, ptsUnit: newBon - oldBon, role: 'bonus' }}],
        title: `Bonus tạm tính (+${{newBon}}) — ${{pName}}`,
        meta: `${{nowStr}} • ${{scoreTxt}}${{minTxt}}`,
      }});
    }}
  }});

  const allTeamKeys = new Set([...Object.keys(newGoalsByTeam), ...Object.keys(newAssistsByTeam)]);
  allTeamKeys.forEach(tk => {{
    const goals = newGoalsByTeam[tk] || [];
    const assists = newAssistsByTeam[tk] || [];

    goals.forEach(g => {{
      const aIdx = assists.findIndex(a => a.pid !== g.pid);
      const pairedA = aIdx >= 0 ? assists.splice(aIdx, 1)[0] : null;
      const key = `goal_${{g.fxId}}_${{g.pid}}_${{g.seq}}`;
      eventTimeCache[key] = nowStr;
      const evPlayers = [{{ pid: g.pid, ptsUnit: g.ptsUnit, role: 'goal' }}];
      let titleHtml = `GOAL — ${{g.name}}`;
      if (pairedA) {{
        evPlayers.push({{ pid: pairedA.pid, ptsUnit: 3, role: 'assist' }});
        titleHtml = `GOAL — ${{g.name}} <span class="feed-assist-sub">(Assist: ${{pairedA.name}})</span>`;
      }}
      realtimeEvents.unshift({{
        key, type: 'goal', fxId: g.fxId, clubId: g.clubId, ts: nowTs,
        scorerPid: g.pid, assisterPid: pairedA ? pairedA.pid : null,
        isBonusOrCs: false, isNew: true, time: nowStr,
        players: evPlayers,
        title: titleHtml,
        meta: `${{nowStr}} • ${{g.scoreTxt}}${{g.minTxt}}`,
      }});
    }});

    assists.forEach(a => {{
      const recentGoal = realtimeEvents.find(ev =>
        ev.type === 'goal' && ev.fxId === a.fxId && ev.clubId === a.clubId &&
        !ev.assisterPid && ev.scorerPid !== a.pid && (nowTs - (ev.ts || 0)) <= 5 * 60 * 1000
      );
      if (recentGoal) {{
        recentGoal.assisterPid = a.pid;
        recentGoal.players.push({{ pid: a.pid, ptsUnit: 3, role: 'assist' }});
        recentGoal.title = `${{recentGoal.title}} <span class="feed-assist-sub">(Assist: ${{a.name}})</span>`;
        recentGoal.isNew = true;
      }} else {{
        const key = `assist_${{a.fxId}}_${{a.pid}}_${{a.seq}}`;
        eventTimeCache[key] = nowStr;
        realtimeEvents.unshift({{
          key, type: 'assist', fxId: a.fxId, clubId: a.clubId, ts: nowTs,
          isBonusOrCs: false, isNew: true, time: nowStr,
          players: [{{ pid: a.pid, ptsUnit: 3, role: 'assist' }}],
          title: `Assist — ${{a.name}}`,
          meta: `${{nowStr}} • ${{a.scoreTxt}}${{a.minTxt}}`,
        }});
      }}
    }});
  }});

  if (realtimeEvents.length > 300) realtimeEvents = realtimeEvents.slice(0, 300);
  try {{
    localStorage.setItem(STORAGE_EVT_TIME_KEY, JSON.stringify(eventTimeCache));
    localStorage.setItem(STORAGE_EVT_LIST_KEY, JSON.stringify(realtimeEvents));
  }} catch (e) {{}}
}}

async function pollLiveNow(manual = false, forceOnce = false) {{
  if (isPolling) return;
  if (!DATA.worker_url) {{
    if (manual) window.location.reload();
    return;
  }}
  if (!manual && !forceOnce && (currentGwFinished || document.visibilityState !== 'visible' || !isWithinMatchWindow())) {{
    updateLiveStatusIndicator();
    return;
  }}

  isPolling = true;
  const btn = document.getElementById('manualRefreshBtn');
  if (btn) {{ btn.disabled = true; btn.textContent = '⏳ Đang tải...'; }}

  try {{
    const [fxRes, lvRes] = await Promise.all([
      fetch(`${{DATA.worker_url}}/fixtures?event=${{DATA.gw}}&_t=${{Date.now()}}`, {{ cache: 'no-store' }}),
      fetch(`${{DATA.worker_url}}/live?event=${{DATA.gw}}&_t=${{Date.now()}}`, {{ cache: 'no-store' }}),
    ]);
    if (!fxRes.ok || !lvRes.ok) throw new Error(`HTTP ${{fxRes.status}}/${{lvRes.status}}`);

    const [rawFx, rawLv] = await Promise.all([fxRes.json(), lvRes.json()]);
    const nextFxs = normalizeWorkerFixtures(rawFx);
    const nextLive = normalizeWorkerLive(rawLv);
    const oldCtx = buildLiveContext(currentFixtures, currentLive);
    const newCtx = buildLiveContext(nextFxs, nextLive);

    detectRealtimeDiffs(currentFixtures, nextFxs, currentLive, nextLive, oldCtx, newCtx);

    currentFixtures = nextFxs;
    currentLive = nextLive;
    hasPolledWorker = true;
    lastPollError = '';
    nextPollAt = Date.now() + (DATA.poll_seconds || 45) * 1000;
    recomputeAllTeams();
    document.getElementById('lastUpdatedTxt').textContent = `${{nowClockStr()}} (Live)`;
    fetchServerEvents(true);
    renderAll();
  }} catch (e) {{
    lastPollError = e.message || 'Lỗi kết nối';
    nextPollAt = Date.now() + (DATA.poll_seconds || 45) * 1000;
    console.warn('Worker live poll failed:', e);
  }} finally {{
    isPolling = false;
    if (btn) {{ btn.disabled = false; btn.textContent = '🔄 Làm mới ngay'; }}
    syncLiveTimers();
  }}
}}

/* ================= EVENTS FEED (GỘP GOAL + ASSIST KIỂU LIVEFPL) ================= */
function buildAllFeedEvents(activeVnLineup, activeOppLineup) {{
  const ctx = buildLiveContext(currentFixtures, currentLive);
  const derived = [];

  const primaryEvents = serverEvents.length ? serverEvents : realtimeEvents;
  const rtGoalUsed = {{}};
  const rtAssistUsed = {{}};
  const rtDefconPts = {{}};
  const seenKeys = new Set();
  primaryEvents.forEach(ev => {{
    seenKeys.add(ev.key);
    (ev.players || []).forEach(p => {{
      const ck = `${{ev.fxId}}_${{p.pid}}`;
      if (p.role === 'goal') rtGoalUsed[ck] = (rtGoalUsed[ck] || 0) + 1;
      if (p.role === 'assist') rtAssistUsed[ck] = (rtAssistUsed[ck] || 0) + 1;
      if (p.role === 'defcon' || ev.type === 'defcon') rtDefconPts[p.pid] = (rtDefconPts[p.pid] || 0) + (p.ptsUnit || 2);
    }});
  }});

  const startedFxs = [...currentFixtures].filter(f => f.st).sort((a, b) => (b.ko || 0) - (a.ko || 0));

  const otherStatMap = {{
    own_goals: {{ type: 'own_goal', label: 'OWN GOAL', ptsFn: () => -2 }},
    penalties_saved: {{ type: 'pen_save', label: 'PENALTY SAVED', ptsFn: () => 5 }},
    penalties_missed: {{ type: 'pen_miss', label: 'PENALTY MISSED', ptsFn: () => -2 }},
    red_cards: {{ type: 'red', label: 'RED CARD', ptsFn: () => -3 }},
  }};

  startedFxs.forEach(fx => {{
    const hc = DATA.clubs[String(fx.h)]?.s || 'HOM';
    const ac = DATA.clubs[String(fx.a)]?.s || 'AWY';
    const stTxt = (fx.fp || fx.fin) ? 'FT' : (fx.min ? `${{fx.min}}'` : 'LIVE');
    const scoreTxt = `${{hc}}-${{ac}} • ${{fx.hs ?? 0}}-${{fx.as ?? 0}} • ${{stTxt}}`;

    const goalStat = (fx.stats || []).find(s => s.i === 'goals_scored');
    const assistStat = (fx.stats || []).find(s => s.i === 'assists');

    ['h', 'a'].forEach(side => {{
      const clubId = side === 'h' ? fx.h : fx.a;
      const gList = [];
      const aList = [];

      ((goalStat && goalStat[side]) || []).forEach(([pid, val]) => {{
        const ck = `${{fx.id}}_${{pid}}`;
        const already = rtGoalUsed[ck] || 0;
        const remain = Math.max(0, val - already);
        const pmeta = DATA.players[String(pid)];
        if (!pmeta) return;
        for (let k = 0; k < remain; k++) {{
          gList.push({{ pid, name: pmeta[0], pos: pmeta[1], seq: already + k + 1 }});
        }}
      }});

      ((assistStat && assistStat[side]) || []).forEach(([pid, val]) => {{
        const ck = `${{fx.id}}_${{pid}}`;
        const already = rtAssistUsed[ck] || 0;
        const remain = Math.max(0, val - already);
        const pmeta = DATA.players[String(pid)];
        if (!pmeta) return;
        for (let k = 0; k < remain; k++) {{
          aList.push({{ pid, name: pmeta[0], pos: pmeta[1], seq: already + k + 1 }});
        }}
      }});

      gList.forEach(g => {{
        const aIdx = aList.findIndex(a => a.pid !== g.pid);
        const pairedA = aIdx >= 0 ? aList.splice(aIdx, 1)[0] : null;
        const key = `dgoal_${{fx.id}}_${{g.pid}}_${{g.seq}}`;
        const evPlayers = [{{ pid: g.pid, ptsUnit: goalPtsByPos(g.pos), role: 'goal' }}];
        let titleHtml = `GOAL — ${{g.name}}`;
        if (pairedA) {{
          evPlayers.push({{ pid: pairedA.pid, ptsUnit: 3, role: 'assist' }});
          titleHtml = `GOAL — ${{g.name}} <span class="feed-assist-sub">(Assist: ${{pairedA.name}})</span>`;
        }}
        const cachedTime = eventTimeCache[`goal_${{fx.id}}_${{g.pid}}_${{g.seq}}`];
        derived.push({{
          key, type: 'goal', fxId: fx.id, clubId, isBonusOrCs: false, isNew: false,
          players: evPlayers,
          title: titleHtml,
          meta: `${{cachedTime ? cachedTime + ' • ' : ''}}${{scoreTxt}}`,
        }});
      }});

      aList.forEach(a => {{
        const key = `dassist_${{fx.id}}_${{a.pid}}_${{a.seq}}`;
        const cachedTime = eventTimeCache[`assist_${{fx.id}}_${{a.pid}}_${{a.seq}}`];
        derived.push({{
          key, type: 'assist', fxId: fx.id, clubId, isBonusOrCs: false, isNew: false,
          players: [{{ pid: a.pid, ptsUnit: 3, role: 'assist' }}],
          title: `Assist — ${{a.name}}`,
          meta: `${{cachedTime ? cachedTime + ' • ' : ''}}${{scoreTxt}}`,
        }});
      }});
    }});

    (fx.stats || []).forEach(s => {{
      const cfg = otherStatMap[s.i];
      if (!cfg) return;
      [...s.h, ...s.a].forEach(([pid, val]) => {{
        const pmeta = DATA.players[String(pid)];
        if (!pmeta || val <= 0) return;
        const key = `${{cfg.type}}_${{fx.id}}_${{pid}}_${{val}}`;
        if (seenKeys.has(key)) return;
        seenKeys.add(key);
        derived.push({{
          key, type: cfg.type, fxId: fx.id, isBonusOrCs: false, isNew: false,
          players: [{{ pid, ptsUnit: cfg.ptsFn(pmeta[1]) * val, role: cfg.type }}],
          title: `${{cfg.label}} — ${{pmeta[0]}}${{val > 1 ? ` (x${{val}})` : ''}}`,
          meta: scoreTxt,
        }});
      }});
    }});

    const bonMap = {{}};
    const offBon = (fx.stats || []).find(s => s.i === 'bonus');
    if (offBon && (offBon.h.length || offBon.a.length)) {{
      [...offBon.h, ...offBon.a].forEach(([pid, val]) => {{ bonMap[pid] = val; }});
    }} else {{
      Object.entries(ctx.provBonus).forEach(([pidStr, val]) => {{
        const pmeta = DATA.players[pidStr];
        if (pmeta && (pmeta[2] === fx.h || pmeta[2] === fx.a)) bonMap[Number(pidStr)] = val;
      }});
    }}
    Object.entries(bonMap).sort((a, b) => b[1] - a[1]).forEach(([pidStr, val]) => {{
      const pid = Number(pidStr);
      const pmeta = DATA.players[pidStr];
      if (!pmeta) return;
      const key = `bon_${{fx.id}}_${{pid}}_${{val}}`;
      if (seenKeys.has(key)) return;
      seenKeys.add(key);
      derived.push({{
        key, type: 'bonus', fxId: fx.id, isBonusOrCs: true, isNew: false,
        players: [{{ pid, ptsUnit: val, role: 'bonus' }}],
        title: `Bonus (+${{val}}) — ${{pmeta[0]}}`,
        meta: scoreTxt,
      }});
    }});

    Object.entries(currentLive).forEach(([pidStr, arr]) => {{
      const dcPts = arr[11] || 0;
      const dcVal = arr[12] || 0;
      if (dcPts <= 0) return;
      const pid = Number(pidStr);
      const pmeta = DATA.players[pidStr];
      if (!pmeta || (pmeta[2] !== fx.h && pmeta[2] !== fx.a)) return;
      const alreadyPts = rtDefconPts[pid] || 0;
      if (alreadyPts >= dcPts) return;
      const remPts = dcPts - alreadyPts;
      const key = `defcon_${{fx.id}}_${{pid}}_${{dcPts}}`;
      if (seenKeys.has(key)) return;
      seenKeys.add(key);
      rtDefconPts[pid] = dcPts;
      const cachedTime = eventTimeCache[key];
      derived.push({{
        key, type: 'defcon', fxId: fx.id, clubId: pmeta[2], isBonusOrCs: false, isNew: false,
        players: [{{ pid, ptsUnit: remPts, role: 'defcon' }}],
        title: `DefCon (+${{remPts}}) — ${{pmeta[0]}}${{dcVal ? ` (${{dcVal}})` : ''}}`,
        meta: `${{cachedTime ? cachedTime + ' • ' : ''}}${{scoreTxt}}`,
      }});
    }});
  }});

  const allEvents = [...primaryEvents, ...derived];

  return allEvents.map(ev => {{
    const evPlayers = ev.players || (ev.pid ? [{{ pid: ev.pid, ptsUnit: ev.ptsUnit || 0, role: ev.type }}] : []);
    if (!evPlayers.length) {{
      return {{ ...ev, impacts: [], netSwing: 0, hasImpact: ev.type === 'score' }};
    }}
    const impacts = [];
    let netSwing = 0;
    computedMatches.forEach((m, idx) => {{
      const vn = activeVnLineup[idx];
      const opp = activeOppLineup[idx];
      let matchDelta = 0;
      let hasCap = false;
      evPlayers.forEach(ep => {{
        const pA = (vn.lineup || []).find(p => p.id === ep.pid);
        const pB = (opp.lineup || []).find(p => p.id === ep.pid);
        const multDiff = (pA ? pA.mult : 0) - (pB ? pB.mult : 0);
        if (multDiff !== 0) {{
          matchDelta += multDiff * ep.ptsUnit;
          if ((pA && pA.mult > 1) || (pB && pB.mult > 1)) hasCap = true;
        }}
      }});
      if (matchDelta !== 0) {{
        netSwing += matchDelta;
        impacts.push({{
          matchNo: m.no,
          ptsDelta: matchDelta,
          label: `#${{m.no}} ${{matchDelta > 0 ? 'VN +' + matchDelta : 'ĐT +' + (-matchDelta)}}đ${{hasCap ? ' (C)' : ''}}`,
        }});
      }}
    }});
    return {{ ...ev, impacts, netSwing, hasImpact: impacts.length > 0 }};
  }});
}}

function toggleFeedHeight() {{
  const el = document.getElementById('feedList');
  const btn = document.getElementById('feedExpandBtn');
  if (!el || !btn) return;
  const expanded = el.classList.toggle('expanded');
  btn.textContent = expanded ? '↕️ Thu gọn' : '↕️ Mở rộng';
}}

function renderFeedGameOptions() {{
  const sel = document.getElementById('feedGameFilter');
  if (!sel) return;
  const prev = sel.value || 'all';
  const opts = ['<option value="all">Tất cả trận đấu</option>'];
  const fxs = [...currentFixtures].sort((a, b) => (a.ko || 0) - (b.ko || 0));
  fxs.forEach(fx => {{
    const hc = DATA.clubs[String(fx.h)]?.s || 'HOM';
    const ac = DATA.clubs[String(fx.a)]?.s || 'AWY';
    const sc = fx.st ? ` (${{fx.hs ?? 0}}-${{fx.as ?? 0}})` : ' (Chưa đá)';
    opts.push(`<option value="${{fx.id}}">${{hc}} vs ${{ac}}${{sc}}</option>`);
  }});
  sel.innerHTML = opts.join('');
  sel.value = opts.some(o => o.includes(`value="${{prev}}"`)) ? prev : 'all';
}}

function renderEventsFeed() {{
  const listEl = document.getElementById('feedList');
  if (!listEl) return;
  const gameFilter = document.getElementById('feedGameFilter')?.value || 'all';
  const impactOnly = document.getElementById('feedImpactOnly')?.checked ?? true;
  const showBonus = document.getElementById('feedShowBonus')?.checked ?? false;

  const activeVn = computedMatches.map((m, idx) => vnSubChoices[idx] ? computedVnSubs.find(s => s.id === Number(vnSubChoices[idx])) : m.vn);
  const activeOpp = computedMatches.map((m, idx) => oppSubChoices[idx] ? computedOppSubs.find(s => s.id === Number(oppSubChoices[idx])) : m.opp);

  const events = buildAllFeedEvents(activeVn, activeOpp).filter(ev => {{
    if (gameFilter !== 'all' && String(ev.fxId) !== String(gameFilter)) return false;
    if (!showBonus && ev.isBonusOrCs) return false;
    if (impactOnly && !ev.hasImpact) return false;
    return true;
  }});

  const badge = document.getElementById('feedCountBadge');
  if (badge) badge.textContent = `(${{events.length}} sự kiện)`;

  if (!events.length) {{
    listEl.innerHTML = '<div class="rem" style="padding:12px 4px;">Chưa có sự kiện nào khớp bộ lọc hiện tại.</div>';
    return;
  }}

  const iconCfg = {{
    goal: ['⚽', 'fi-goal'],
    assist: ['A', 'fi-assist'],
    red: ['🟥', 'fi-red'],
    yellow: ['🟨', 'fi-yellow'],
    own_goal: ['OG', 'fi-red'],
    pen_save: ['🧤', 'fi-pen'],
    pen_miss: ['✕', 'fi-red'],
    lost_cs: ['CS', 'fi-red'],
    defcon: ['🛡️', 'fi-defcon'],
    bonus: ['⭐', 'fi-bonus'],
    score: ['🔔', 'fi-score'],
  }};

  listEl.innerHTML = events.map(ev => {{
    const [ic, icCls] = iconCfg[ev.type] || ['•', 'fi-score'];
    const posCnt = ev.impacts.filter(x => x.ptsDelta > 0).length;
    const negCnt = ev.impacts.filter(x => x.ptsDelta < 0).length;
    const borderCls = (posCnt > 0 && negCnt > 0) ? 'impact-mix' : (posCnt > 0 ? 'impact-pos' : (negCnt > 0 ? 'impact-neg' : ''));
    const impHtml = ev.impacts.length
      ? ev.impacts.map(x => `<span class="imp-tag ${{x.ptsDelta > 0 ? 'imp-vn' : 'imp-opp'}}">${{x.label}}</span>`).join('')
      : '<span class="imp-tag imp-neu">Không lệch cặp nào</span>';

    return `
      <div class="feed-item ${{borderCls}} ${{ev.isNew ? 'is-new' : ''}}">
        <div class="feed-left">
          <div class="feed-icon ${{icCls}}">${{ic}}</div>
          <div>
            <div class="feed-title">${{ev.title}}</div>
            <div class="feed-meta">${{ev.meta}}</div>
          </div>
        </div>
        <div class="feed-impacts">${{impHtml}}</div>
      </div>`;
  }}).join('');
}}

/* ================= CHỤP ẢNH TỔNG HỢP 11 CẶP (CỘT # -> KHÁC BIỆT CÒN LẠI) ================= */
async function captureSummaryImage() {{
  const snapBtn = document.getElementById('snapBtn');
  if (typeof html2canvas === 'undefined') {{
    alert('Thư viện chụp ảnh đang tải, vui lòng thử lại sau 2 giây.');
    return;
  }}

  const origText = snapBtn.textContent;
  snapBtn.disabled = true;
  snapBtn.textContent = '⏳ Đang chụp...';

  try {{
    const st = lastRenderState;
    const stage = document.getElementById('exportStage');
    const srcTable = document.getElementById('mainMatchTable');
    const clonedTable = srcTable.cloneNode(true);
    clonedTable.removeAttribute('id');

    // Chỉ giữ lại 7 cột đầu (từ cột "#" đến cột "Khác biệt còn lại (+xPts)" hoặc "Kết quả")
    const keepCols = 7;
    clonedTable.querySelectorAll('tr').forEach(tr => {{
      const cells = Array.from(tr.children);
      cells.forEach((cell, idx) => {{
        if (idx >= keepCols) cell.remove();
      }});
      tr.querySelectorAll('.btn-view').forEach(b => b.remove());
    }});

    const isFinalView = currentGwFinished && !editFinalSubs;
    const scoreLine = isFinalView
      ? `FINAL SCORE: VN ${{st.liveVnFinal}} – ${{st.liveOppFinal}} Đối thủ (Hiệu số ${{st.liveVnScore}}–${{st.liveOppScore}} • Cách biệt ≥25đ: +${{st.totalBonusGoals}} • Cặp ${{st.liveW}}W-${{st.liveD}}D-${{st.liveL}}L)`
      : `FINAL SCORE: VN ${{st.liveVnFinal}} – ${{st.liveOppFinal}} Đối thủ (Cặp ${{st.liveW}}–${{st.liveL}}, Hòa ${{st.liveD}} • Cách biệt ≥25đ: +${{st.totalBonusGoals}}) • Dự kiến: ${{st.expVnFinal.toFixed(1)}}–${{st.expOppFinal.toFixed(1)}}`;
      
    const vnSubEntries = Object.entries(vnSubChoices);
    const oppSubEntries = Object.entries(oppSubChoices);
    const subLines = [];
    if (vnSubEntries.length) {{
      subLines.push('VN thay: ' + vnSubEntries.map(([i, sid]) => `#${{computedMatches[Number(i)].no}} ${{(computedVnSubs.find(x => x.id === Number(sid)) || {{}}).mgr || ''}}`).join(', '));
    }}
    if (oppSubEntries.length) {{
      subLines.push('ĐT thay: ' + oppSubEntries.map(([i, sid]) => `#${{computedMatches[Number(i)].no}} ${{(computedOppSubs.find(x => x.id === Number(sid)) || {{}}).mgr || ''}}`).join(', '));
    }}

    stage.innerHTML = `
      <div class="exp-header">
        <div>
          <div style="font-size:18px; font-weight:800; color:#f8fafc;">FPL GW${{DATA.gw}} — TỔNG HỢP 11 CẶP ĐẤU VIETNAM TEAM</div>
          <div style="font-size:13px; color:#38bdf8; font-weight:700; margin-top:4px;">${{scoreLine}}</div>
          ${{(st.vnGoalscorers && st.vnGoalscorers.length) || (st.oppGoalscorers && st.oppGoalscorers.length) ? `<div style="font-size:12px; color:#fde047; margin-top:3px;">⚽ Ghi bàn — VN: <b>${{fmtGoalscorers(st.vnGoalscorers)}}</b>${{(st.oppGoalscorers && st.oppGoalscorers.length) ? ` | ĐT: <b>${{fmtGoalscorers(st.oppGoalscorers)}}</b>` : ''}}</div>` : ''}}
          ${{(computedVnMgr && computedOppMgr) ? `<div style="font-size:12px; color:#c7d2fe; margin-top:3px;">👔 Manager: ${{computedVnMgr.mgr}} (<b>${{computedVnMgr.net}}</b>) vs ${{computedOppMgr.mgr}} (<b>${{computedOppMgr.net}}</b>)</div>` : ''}}
          ${{subLines.length ? `<div style="font-size:12px; color:#6ee7b7; margin-top:3px;">${{subLines.join(' • ')}}</div>` : ''}}
        </div>
        <div style="text-align:right; font-size:12px; color:#94a3b8;">
          <div>Cập nhật lúc</div>
          <div style="font-size:14px; font-weight:700; color:#e2e8f0;">${{document.getElementById('lastUpdatedTxt').textContent}}</div>
        </div>
      </div>
    `;
    stage.appendChild(clonedTable);

    const canvas = await html2canvas(stage, {{
      scale: 2,
      backgroundColor: '#0f172a',
      useCORS: true,
      logging: false,
    }});

    lastSnapDataUrl = canvas.toDataURL('image/png');
    lastSnapBlob = await new Promise(resolve => canvas.toBlob(resolve, 'image/png'));

    document.getElementById('snapPreviewImg').src = lastSnapDataUrl;
    document.getElementById('snapBackdrop').classList.add('open');

    const copyBtn = document.getElementById('snapCopyImgBtn');
    const noteEl = document.getElementById('snapStatusNote');
    if (navigator.clipboard && window.ClipboardItem && lastSnapBlob) {{
      try {{
        await navigator.clipboard.write([new ClipboardItem({{ 'image/png': lastSnapBlob }})]);
        copyBtn.textContent = '✓ Đã copy ảnh!';
        noteEl.textContent = '✓ Đã tự động copy ảnh vào bộ nhớ tạm — bạn chỉ cần bấm Ctrl+V dán thẳng vào Zalo/Messenger!';
        setTimeout(() => {{ copyBtn.textContent = '📋 Copy ảnh'; }}, 3000);
      }} catch (err) {{
        noteEl.textContent = 'Bấm nút Copy ảnh hoặc Tải ảnh PNG phía trên (trên điện thoại có thể nhấn giữ vào ảnh để Lưu/Sao chép).';
      }}
    }}
  }} catch (e) {{
    alert('Không thể chụp ảnh tổng hợp: ' + (e.message || e));
  }} finally {{
    snapBtn.disabled = false;
    snapBtn.textContent = origText;
  }}
}}

/* ================= TÍNH NGƯỜI GHI BÀN (GOALSCORER THEO LUẬT BTC) ================= */
function computeGoalscorers(teamEntries, totalGoals) {{
  // Luật BTC:
  // 1. Sắp xếp 11 cầu thủ thi đấu chính thức theo điểm từ cao xuống thấp (hòa điểm ưu tiên hiệu số cao hơn).
  // 2. Cầu thủ cao điểm nhất ghi 1 bàn cơ bản + cứ mỗi 20 điểm chênh lệch dương (+20, +40...) được thêm 1 bàn (VD: +31đ = 1+1 = 2 bàn; +40đ = 1+2 = 3 bàn).
  // 3. Tiếp tục cho người kế tiếp đến khi chia hết tổng số bàn FINAL SCORE của đội (người cuối bị giới hạn bởi số bàn còn lại).
  if (!totalGoals || totalGoals <= 0) return [];
  const ranked = [...teamEntries].sort((a, b) => (b.pts - a.pts) || (b.gap - a.gap) || ((a.no || 0) - (b.no || 0)));
  let rem = totalGoals;
  const list = [];
  for (const p of ranked) {{
    if (rem <= 0) break;
    const extra = Math.floor(Math.max(0, p.gap) / 20);
    const goals = Math.min(rem, 1 + extra);
    list.push({{ mgr: p.mgr, pts: p.pts, gap: p.gap, goals }});
    rem -= goals;
  }}
  return list;
}}

function fmtGoalscorers(list) {{
  if (!list || !list.length) return '-';
  return list.map(s => s.goals > 1 ? `${{s.mgr}} (${{s.goals}})` : s.mgr).join(', ');
}}

function fmtGoalscorersDetail(list) {{
  if (!list || !list.length) return '-';
  return list.map(s => `${{s.mgr}}: ${{s.goals}} bàn [${{s.pts}}đ, ${{s.gap >= 0 ? '+' : ''}}${{s.gap}}]`).join(' | ');
}}

function renderManagerDuel(isFinalView) {{
  const box = document.getElementById('managerDuelBox');
  if (!box) return;
  if (!computedVnMgr && !computedOppMgr) {{
    box.classList.add('hidden');
    return;
  }}
  box.classList.remove('hidden');
  const vm = computedVnMgr;
  const om = computedOppMgr;
  const delta = (vm && om) ? (vm.net - om.net) : 0;
  let badgeHtml = '';
  if (vm && om) {{
    if (delta > 0) {{
      badgeHtml = isFinalView
        ? `<span class="res-pill res-win">🏆 VN Manager THẮNG (+${{delta}}đ • Nhận điểm thưởng)</span>`
        : `<span class="res-pill res-win">🔥 VN Manager đang dẫn (+${{delta}}đ)</span>`;
    }} else if (delta < 0) {{
      badgeHtml = isFinalView
        ? `<span class="res-pill res-lose">❌ ĐT Manager thắng (+${{-delta}}đ • VN 0đ, không bị trừ)</span>`
        : `<span class="res-pill res-lose">⬇️ ĐT Manager đang dẫn (+${{-delta}}đ)</span>`;
    }} else {{
      badgeHtml = `<span class="res-pill res-draw">🤝 Hòa nhau (0đ thưởng)</span>`;
    }}
  }}
  const vmTxt = vm
    ? `<div><b>${{vm.mgr}}</b> <span class="rem">(${{vm.team || vm.id}})</span>${{vm.chip ? `<span class="chip">${{vm.chip}}</span>` : ''}}<div class="rem">${{isFinalView ? `C: ${{vm.cap || '—'}}` : `C: ${{vm.cap || '—'}} • Còn: ${{fmtRemCount(vm.remaining)}} • Dự kiến: <b>${{vm.proj_net.toFixed(1)}}</b>`}}</div></div><div class="mgr-pts-pill">${{vm.net}}${{vm.hits ? `<span class="hits">(-${{vm.hits}})</span>` : ''}}</div>`
    : `<span class="rem">Chưa nhập Manager VN</span>`;
  const omTxt = om
    ? `<div class="mgr-pts-pill opp">${{om.net}}${{om.hits ? `<span class="hits">(-${{om.hits}})</span>` : ''}}</div><div style="text-align:right;"><b>${{om.mgr}}</b> <span class="rem">(${{om.team || om.id}})</span>${{om.chip ? `<span class="chip">${{om.chip}}</span>` : ''}}<div class="rem">${{isFinalView ? `C: ${{om.cap || '—'}}` : `Dự kiến: <b>${{om.proj_net.toFixed(1)}}</b> • Còn: ${{fmtRemCount(om.remaining)}}`}}</div></div>`
    : `<span class="rem">Chưa nhập Manager ĐT</span>`;

  box.innerHTML = `
    <div style="width:100%; display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:6px; border-bottom:1px solid rgba(99,102,241,0.35); padding-bottom:6px;">
      <div style="font-size:12.5px; font-weight:700; color:#c7d2fe;">👔 ĐỐI ĐẦU MANAGER — ${{DATA.home_team_name}} vs ${{DATA.away_team_name}} <span class="rem" style="font-weight:400;">(Chỉ tính điểm thưởng đấu giá nếu thắng, thua không trừ • Không tính vào tỷ số trận)</span></div>
      <div style="display:flex; align-items:center; gap:8px;">
        ${{badgeHtml}}
        ${{(vm && om) ? `<button class="btn btn-view" style="margin-top:0;" onclick="openRivalsModal('mgr', event)">🔍 Soi Manager</button>` : ''}}
      </div>
    </div>
    <div style="width:100%; display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px;">
      <div class="mgr-side">${{vmTxt}}</div>
      <div style="font-weight:800; color:#818cf8; font-size:13px;">VS</div>
      <div class="mgr-side">${{omTxt}}</div>
    </div>
  `;
}}

function exportResultExcel() {{
  if (typeof XLSX === 'undefined') {{
    alert('Thư viện xuất Excel (XLSX) chưa tải xong. Vui lòng đợi 2 giây hoặc bấm Ctrl+F5 rồi thử lại.');
    return;
  }}
  if (!lastRenderState || !Array.isArray(lastRenderState.exportPairs) || !lastRenderState.exportPairs.length) {{
    alert('Chưa có dữ liệu kết quả để xuất.');
    return;
  }}

  const pairs = lastRenderState.exportPairs;
  const activeVnIds = new Set(pairs.map(p => p.vn.id));
  const activeOppIds = new Set(pairs.map(p => p.opp.id));

  // Tập hợp dự bị: dự bị chưa vào sân + người đá chính bị thay ra (kèm nhãn thay người)
  const vnBenchAll = [
    ...(computedVnSubs || []).filter(s => !activeVnIds.has(s.id)).map(s => ({{ ...s, subOutNote: '' }})),
    ...pairs.filter(p => p.subbedVn).map(p => ({{ ...p.subbedVn, subOutNote: `Sub OUT #${{p.no}} → ${{p.vn.mgr}}` }}))
  ];
  const oppBenchAll = [
    ...(computedOppSubs || []).filter(s => !activeOppIds.has(s.id)).map(s => ({{ ...s, subOutNote: '' }})),
    ...pairs.filter(p => p.subbedOpp).map(p => ({{ ...p.subbedOpp, subOutNote: `Sub OUT #${{p.no}} → ${{p.opp.mgr}}` }}))
  ];

  const getBenchPts = s => {{
    if (!s) return '';
    return (s.net != null) ? Number(s.net) : 0;
  }};

  // Số hàng dự bị động (mặc định 8 theo mẫu BTC; tự mở rộng lên 9, 10... nếu đội có nhiều hơn 8 dự bị)
  const benchCount = Math.max(8, vnBenchAll.length, oppBenchAll.length);
  const rPoint = 22 + benchCount;    // 8 dự bị -> Hàng 30; 9 dự bị -> Hàng 31
  const rScore = rPoint + 1;
  const rFinal = rPoint + 2;
  const rScorer = rPoint + 3;
  const rSubNote = rScorer + 2;
  const rMgrNote = rSubNote + 1;
  const rGoalNote = rMgrNote + 1;

  const aoa = Array.from({{ length: rGoalNote }}, () => new Array(16).fill(''));

  // Hàng 3–5: Tên đội & Manager 2 bên (không ảnh hưởng kết quả 11 cặp, chỉ tính thưởng nếu thắng)
  aoa[2][4] = DATA.home_team_name || 'VIETNAM GOLDEN WARRIORS';
  aoa[2][10] = DATA.away_team_name || 'OPPONENT TEAM';

  aoa[3][1] = 'Win'; aoa[3][2] = 'Gap (+)';
  aoa[3][3] = 'FPL ID'; aoa[3][4] = 'Manager'; aoa[3][5] = 'Squad Name'; aoa[3][6] = 'PTS';
  aoa[3][7] = 'VS';
  aoa[3][8] = 'PTS'; aoa[3][9] = 'Squad Name'; aoa[3][10] = 'Manager'; aoa[3][11] = 'FPL ID';
  aoa[3][12] = 'Gap (+)'; aoa[3][13] = 'Win';

  const vm = computedVnMgr;
  const om = computedOppMgr;
  aoa[4][1] = {{ f: 'IF(AND(ISNUMBER(G5),ISNUMBER(I5),G5>I5),1,0)' }};
  aoa[4][2] = {{ f: 'IF(AND(ISNUMBER(G5),ISNUMBER(I5),G5>I5),G5-I5,0)' }};
  aoa[4][3] = vm ? vm.id : '';
  aoa[4][4] = vm ? vm.mgr : '';
  aoa[4][5] = vm ? (vm.team || '') : '';
  aoa[4][6] = vm ? Number(vm.net || 0) : '';
  aoa[4][7] = 'VS';
  aoa[4][8] = om ? Number(om.net || 0) : '';
  aoa[4][9] = om ? (om.team || '') : '';
  aoa[4][10] = om ? om.mgr : '';
  aoa[4][11] = om ? om.id : '';
  aoa[4][12] = {{ f: 'IF(AND(ISNUMBER(G5),ISNUMBER(I5),I5>G5),I5-G5,0)' }};
  aoa[4][13] = {{ f: 'IF(AND(ISNUMBER(G5),ISNUMBER(I5),I5>G5),1,0)' }};
  if (vm && om) {{
    aoa[4][15] = vm.net > om.net
      ? `VN Manager thắng (+${{vm.net - om.net}}đ thưởng)`
      : (om.net > vm.net ? `ĐT Manager thắng (+${{om.net - vm.net}}đ thưởng • VN không bị trừ)` : 'Manager hòa (0đ thưởng)');
  }}

  // Hàng 7 (index 6): Đếm số cặp cách biệt >24 điểm & Tiêu đề STARTING XI
  aoa[6][0] = {{ f: 'COUNTIF(A9:A19,"Goal")' }};
  aoa[6][6] = 'STARTING XI';
  aoa[6][14] = {{ f: 'COUNTIF(O9:O19,"Goal")' }};

  // Hàng 8 (index 7): Header chuẩn BTC (+ cột P ghi chú thay người)
  aoa[7] = ['Goal', 'Win', 'Gap', 'ID FPL', 'Player', 'Squad Name', 'Point', 'VS', 'Point', 'Squad Name', 'Player', 'ID FPL', 'Gap', 'Win', 'Goal', 'Ghi chú thay người'];

  const vnSubLogs = [];
  const oppSubLogs = [];

  // Hàng 9..19 (index 8..18): 11 cặp đấu chính thức kèm điểm thực tế
  for (let i = 0; i < 11; i++) {{
    const r = 9 + i;
    const p = pairs[i];
    const vnPts = p ? Number(p.vn.net || 0) : '';
    const oppPts = p ? Number(p.opp.net || 0) : '';
    const rowNotes = [];
    if (p && p.subbedVn) {{
      rowNotes.push(`VN Sub IN (thay ${{p.subbedVn.mgr}} [${{p.subbedVn.net}}đ])`);
      vnSubLogs.push(`#${{p.no}}: ${{p.subbedVn.mgr}} (${{p.subbedVn.net}}đ) → ${{p.vn.mgr}} (${{vnPts}}đ)`);
    }}
    if (p && p.subbedOpp) {{
      rowNotes.push(`ĐT Sub IN (thay ${{p.subbedOpp.mgr}} [${{p.subbedOpp.net}}đ])`);
      oppSubLogs.push(`#${{p.no}}: ${{p.subbedOpp.mgr}} (${{p.subbedOpp.net}}đ) → ${{p.opp.mgr}} (${{oppPts}}đ)`);
    }}

    aoa[r - 1] = [
      {{ f: `IF(C${{r}}>24,"Goal","-")` }},
      {{ f: `IF(G${{r}}>I${{r}},1,0)` }},
      {{ f: `G${{r}}-I${{r}}` }},
      p ? p.vn.id : '',
      p ? p.vn.mgr : '',
      p ? (p.vn.team || '') : '',
      vnPts,
      'VS',
      oppPts,
      p ? (p.opp.team || '') : '',
      p ? p.opp.mgr : '',
      p ? p.opp.id : '',
      {{ f: `I${{r}}-G${{r}}` }},
      {{ f: `IF(G${{r}}<I${{r}},1,0)` }},
      {{ f: `IF(M${{r}}>24,"Goal","-")` }},
      rowNotes.join(' | ')
    ];
  }}

  // Hàng 20 (index 19): BENCH PLAYER
  aoa[19][6] = 'BENCH PLAYER';

  // Hàng 21..(20+benchCount): Toàn bộ dự bị mỗi bên (8, 9, 10...) kèm điểm & ghi chú nếu bị thay ra từ đội hình chính
  for (let i = 0; i < benchCount; i++) {{
    const r = 21 + i;
    const vs = vnBenchAll[i];
    const os = oppBenchAll[i];
    aoa[r - 1][2] = (vs && vs.subOutNote) ? vs.subOutNote : '';
    aoa[r - 1][3] = vs ? vs.id : '';
    aoa[r - 1][4] = vs ? vs.mgr : '';
    aoa[r - 1][5] = vs ? (vs.team || '') : '';
    aoa[r - 1][6] = vs ? getBenchPts(vs) : '';
    aoa[r - 1][8] = os ? getBenchPts(os) : '';
    aoa[r - 1][9] = os ? (os.team || '') : '';
    aoa[r - 1][10] = os ? os.mgr : '';
    aoa[r - 1][11] = os ? os.id : '';
    aoa[r - 1][12] = (os && os.subOutNote) ? os.subOutNote : '';
  }}

  // Tính Goalscorer theo đúng luật BTC (Điểm cao nhất → 1 bàn + mỗi 20đ chênh lệch thêm 1 bàn, dừng khi đủ FINAL SCORE)
  const vnScorers = lastRenderState.vnGoalscorers || [];
  const oppScorers = lastRenderState.oppGoalscorers || [];

  // Hàng tổng kết chuẩn BTC (tự dịch xuống nếu có >8 dự bị)
  aoa[rPoint - 1][5] = 'POINT';       aoa[rPoint - 1][6] = {{ f: 'SUM(B9:B19)' }};                                                                              aoa[rPoint - 1][8] = {{ f: 'SUM(N9:N19)' }};
  aoa[rScore - 1][5] = 'SCORE';       aoa[rScore - 1][6] = {{ f: `IF(G${{rPoint}}>I${{rPoint}},G${{rPoint}}-I${{rPoint}},0)` }};                                aoa[rScore - 1][8] = {{ f: `IF(G${{rPoint}}<I${{rPoint}},I${{rPoint}}-G${{rPoint}},0)` }};
  aoa[rFinal - 1][5] = 'FINAL SCORE'; aoa[rFinal - 1][6] = {{ f: `G${{rScore}}+IF(G${{rPoint}}>I${{rPoint}},O7,IF(G${{rPoint}}<I${{rPoint}},A7,A7+O7))` }};     aoa[rFinal - 1][8] = {{ f: `I${{rScore}}+IF(G${{rPoint}}>I${{rPoint}},O7,IF(G${{rPoint}}<I${{rPoint}},A7,A7+O7))` }};
  aoa[rScorer - 1][5] = 'Goalscorer'; aoa[rScorer - 1][6] = fmtGoalscorers(vnScorers);                                                                          aoa[rScorer - 1][8] = fmtGoalscorers(oppScorers);

  // Bảng ghi chú đối chiếu (nằm dưới vùng công thức BTC)
  aoa[rSubNote - 1][5] = 'SUBSTITUTIONS';
  aoa[rSubNote - 1][6] = vnSubLogs.length ? vnSubLogs.join(' ; ') : 'Không thay người';
  aoa[rSubNote - 1][8] = oppSubLogs.length ? oppSubLogs.join(' ; ') : 'Không thay người';

  aoa[rMgrNote - 1][5] = 'MANAGER BONUS';
  aoa[rMgrNote - 1][6] = {{ f: 'IF(AND(ISNUMBER(G5),ISNUMBER(I5)),IF(G5>I5,"THẮNG (+"&(G5-I5)&"đ thưởng)",IF(G5<I5,"THUA (0đ - Không trừ)","HÒA (0đ)")),"-")' }};
  aoa[rMgrNote - 1][8] = {{ f: 'IF(AND(ISNUMBER(G5),ISNUMBER(I5)),IF(I5>G5,"THẮNG (+"&(I5-G5)&"đ thưởng)",IF(I5<G5,"THUA (0đ - Không trừ)","HÒA (0đ)")),"-")' }};

  aoa[rGoalNote - 1][5] = 'GOALSCORER DETAIL';
  aoa[rGoalNote - 1][6] = fmtGoalscorersDetail(vnScorers);
  aoa[rGoalNote - 1][8] = fmtGoalscorersDetail(oppScorers);

  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!merges'] = [
    {{ s: {{ r: 6, c: 6 }}, e: {{ r: 6, c: 8 }} }},
    {{ s: {{ r: 19, c: 6 }}, e: {{ r: 19, c: 8 }} }}
  ];
  ws['!cols'] = [
    {{ wch: 7 }}, {{ wch: 6 }}, {{ wch: 18 }}, {{ wch: 10 }}, {{ wch: 22 }}, {{ wch: 22 }},
    {{ wch: 10 }}, {{ wch: 5 }}, {{ wch: 10 }}, {{ wch: 22 }}, {{ wch: 22 }}, {{ wch: 10 }},
    {{ wch: 18 }}, {{ wch: 6 }}, {{ wch: 7 }}, {{ wch: 34 }}
  ];

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, `GW${{DATA.gw}}`);
  XLSX.writeFile(wb, `VN Team - Result - GW${{DATA.gw}}.xlsx`);
}}

async function copySnapImage() {{
  if (!lastSnapBlob) return;
  const btn = document.getElementById('snapCopyImgBtn');
  try {{
    await navigator.clipboard.write([new ClipboardItem({{ 'image/png': lastSnapBlob }})]);
    btn.textContent = '✓ Đã copy! Dán Ctrl+V';
    setTimeout(() => {{ btn.textContent = '📋 Copy ảnh'; }}, 2500);
  }} catch (e) {{
    alert('Trình duyệt trên thiết bị này không hỗ trợ copy ảnh trực tiếp — hãy bấm "⬇️ Tải ảnh PNG" hoặc nhấn giữ vào ảnh.');
  }}
}}

function downloadSnapImage() {{
  if (!lastSnapDataUrl) return;
  const a = document.createElement('a');
  a.href = lastSnapDataUrl;
  a.download = `FPL_GW${{DATA.gw}}_TongHop_11Cap.png`;
  document.body.appendChild(a);
  a.click();
  a.remove();
}}

function closeSnapModal() {{
  document.getElementById('snapBackdrop').classList.remove('open');
}}

/* ================= THAY NGƯỜI HAI CHIỀU & LƯU TRỮ ================= */
function matchNoToIdx(matchNoStr) {{
  return DATA.matches.findIndex(m => String(m.no) === String(matchNoStr));
}}
function parsePairParam(str, validList) {{
  const res = {{}};
  if (!str) return res;
  str.split(',').forEach(pair => {{
    const [mNo, sId] = pair.split(':');
    const idx = matchNoToIdx(mNo);
    if (idx >= 0 && validList.some(s => String(s.id) === String(sId))) res[idx] = String(sId);
  }});
  return res;
}}
function mapToChoiceObj(rawMap, validList) {{
  const res = {{}};
  if (!rawMap) return res;
  Object.entries(rawMap).forEach(([mNo, sId]) => {{
    const idx = matchNoToIdx(mNo);
    if (idx >= 0 && validList.some(s => String(s.id) === String(sId))) res[idx] = String(sId);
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
      isConfirmed = true; confirmedSource = 'url'; return;
    }}
  }}
  const srvVn = mapToChoiceObj(DATA.server_vn_subs, DATA.vn_subs);
  const srvOpp = mapToChoiceObj(DATA.server_opp_subs, DATA.opp_subs);
  if (Object.keys(srvVn).length || Object.keys(srvOpp).length) {{
    vnSubChoices = srvVn; oppSubChoices = srvOpp;
    isConfirmed = true; confirmedSource = 'github'; return;
  }}
  try {{
    const saved = JSON.parse(localStorage.getItem(STORAGE_SUBS_KEY) || 'null');
    if (saved) {{
      vnSubChoices = mapToChoiceObj(saved.vn_subs, DATA.vn_subs);
      oppSubChoices = mapToChoiceObj(saved.opp_subs, DATA.opp_subs);
      if (Object.keys(vnSubChoices).length || Object.keys(oppSubChoices).length) {{
        isConfirmed = true; confirmedSource = 'local';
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
    if (includeSubs && vnPairs.length) url.searchParams.set('vn', vnPairs.join(',')); else url.searchParams.delete('vn');
    if (includeSubs && oppPairs.length) url.searchParams.set('opp', oppPairs.join(',')); else url.searchParams.delete('opp');
    window.history.replaceState({{}}, '', url.toString());
  }} catch (e) {{}}
}}

function confirmSubstitutions() {{
  const vnMap = choicesToMatchNoMap(vnSubChoices);
  const oppMap = choicesToMatchNoMap(oppSubChoices);
  if (!Object.keys(vnMap).length && !Object.keys(oppMap).length) {{
    alert('Bạn chưa chọn đội dự bị nào.');
    return;
  }}
  isConfirmed = true; editFinalSubs = false; confirmedSource = 'local';
  try {{ localStorage.setItem(STORAGE_SUBS_KEY, JSON.stringify({{ gw: DATA.gw, vn_subs: vnMap, opp_subs: oppMap }})); }} catch (e) {{}}
  syncUrlWithSubs(true);
  renderAll();
}}

function unlockSubstitutions() {{
  isConfirmed = false; confirmedSource = '';
  if (currentGwFinished) editFinalSubs = true;
  try {{ localStorage.removeItem(STORAGE_SUBS_KEY); }} catch (e) {{}}
  syncUrlWithSubs(false);
  renderAll();
}}

function toggleEditFinalSubs() {{
  editFinalSubs = !editFinalSubs;
  if (editFinalSubs) isConfirmed = false;
  renderAll();
}}

function syncEditFinalUi() {{
  const btn = document.getElementById('btnEditFinalSubs');
  const banner = document.getElementById('editFinalBanner');
  if (btn) {{
    btn.style.display = currentGwFinished ? '' : 'none';
    btn.textContent = editFinalSubs ? '🔒 Xong (Về Chung cuộc)' : '✏️ Sửa thay người';
    btn.style.background = editFinalSubs ? '#475569' : '#d97706';
  }}
  if (banner) {{
    banner.style.display = (currentGwFinished && editFinalSubs) ? 'block' : 'none';
  }}
}}

function saveSubsToGitHub() {{
  const vnMap = choicesToMatchNoMap(vnSubChoices);
  const oppMap = choicesToMatchNoMap(oppSubChoices);
  const jsonText = JSON.stringify({{ vn_subs: vnMap, opp_subs: oppMap }}, null, 2);
  const fileName = `subs_gw${{DATA.gw}}.json`;
  const repo = DATA.github_repo || 'DucLMN/vn-fpl-live';
  const branch = DATA.github_branch || 'main';
  if (navigator.clipboard) navigator.clipboard.writeText(jsonText).catch(() => {{}});
  if (DATA.has_server_subs_file) {{
    window.open(`https://github.com/${{repo}}/edit/${{branch}}/matchups/${{fileName}}`, '_blank');
  }} else {{
    window.open(`https://github.com/${{repo}}/new/${{branch}}/matchups?filename=${{encodeURIComponent(fileName)}}&value=${{encodeURIComponent(jsonText)}}`, '_blank');
  }}
}}

/* ================= XÁC SUẤT THẮNG & TỐI ƯU THAY NGƯỜI ================= */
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
    const sdP = Math.max(2.5, 2.0 * Math.sqrt(Math.max(xp, 0.3)));
    varRem += Math.pow(netMult * sdP, 2);
    if (netMult > 0) diffA.push(`${{names[id]}}${{netMult > 1 ? '(x'+netMult+')' : ''}}${{star}} [${{(netMult*xp).toFixed(1)}}]`);
    if (netMult < 0) diffB.push(`${{names[id]}}${{netMult < -1 ? '(x'+(-netMult)+')' : ''}}${{star}} [${{(-netMult*xp).toFixed(1)}}]`);
  }});

  const projMargin = (teamA.net - teamB.net) + expDiff;
  const t4Cdf = t => 0.5 + (t * (t * t + 6)) / (2 * Math.pow(t * t + 4, 1.5));
  const isDecided = (varRem === 0);
  let pw, pd, pl, pVnGoal, pOppGoal;
  if (isDecided) {{
    pw = projMargin > 0 ? 1 : 0; pd = projMargin === 0 ? 1 : 0; pl = projMargin < 0 ? 1 : 0;
    pVnGoal = projMargin > 24 ? 1 : 0; pOppGoal = projMargin < -24 ? 1 : 0;
  }} else {{
    const scale = Math.sqrt(varRem) * 0.85;
    const cdf = x => t4Cdf((x - projMargin) / scale);
    pw = 1 - cdf(0.5); pd = cdf(0.5) - cdf(-0.5); pl = cdf(-0.5);
    pVnGoal = 1 - cdf(24.5); pOppGoal = cdf(-24.5);
  }}
  return {{ projMargin, pw, pd, pl, ev: pw + 0.5 * pd, pVnGoal, pOppGoal, isDecided, diffA, diffB }};
}}

function analyzeOppAmbush(activeVnLineup, activeOppLineup, usedOppChoices) {{
  const nM = computedMatches.length;
  const usedOppSubIds = new Set(Object.values(usedOppChoices).filter(Boolean).map(String));
  const usedOppMatchIdxs = new Set(Object.keys(usedOppChoices).filter(k => usedOppChoices[k]).map(Number));
  const remOppQuota = Math.max(0, DATA.max_opp_subs - usedOppMatchIdxs.size);

  const availOppSubs = computedOppSubs.map((s, origIdx) => ({{ sub: s, origIdx }})).filter(x => !usedOppSubIds.has(String(x.sub.id)) && !(x.sub.disc && x.sub.disc.can_sub_in === false));
  const perMatchThreat = [];
  const dropMat = Array.from({{ length: nM }}, () => Array(availOppSubs.length).fill(0));

  for (let i = 0; i < nM; i++) {{
    const vn = activeVnLineup[i], opp = activeOppLineup[i];
    const base = calcMatchProbs(vn, opp);
    let worst = {{ drop: 0, sub: null, newPw: base.pw, newEv: base.ev, alreadySubbed: usedOppMatchIdxs.has(i) }};
    const oppCanOut = !(opp.disc && opp.disc.can_sub_out === false);
    if (remOppQuota > 0 && !usedOppMatchIdxs.has(i) && oppCanOut) {{
      for (let j = 0; j < availOppSubs.length; j++) {{
        const osub = availOppSubs[j].sub;
        const after = calcMatchProbs(vn, osub);
        const drop = Math.max(0, base.ev - after.ev);
        dropMat[i][j] = drop;
        if (drop > worst.drop) worst = {{ drop, sub: osub, newPw: after.pw, newEv: after.ev, alreadySubbed: false }};
      }}
    }}
    perMatchThreat.push(worst);
  }}

  let bestDrop = 0, bestMoves = [];
  const eligM = [];
  for (let i = 0; i < nM; i++) if (!usedOppMatchIdxs.has(i) && !(activeOppLineup[i].disc && activeOppLineup[i].disc.can_sub_out === false)) eligM.push(i);

  if (remOppQuota >= 1 && availOppSubs.length >= 1) {{
    for (const i of eligM) {{
      for (let j = 0; j < availOppSubs.length; j++) {{
        if (dropMat[i][j] > bestDrop) {{ bestDrop = dropMat[i][j]; bestMoves = [[i, availOppSubs[j].origIdx]]; }}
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
            if (d > bestDrop) {{ bestDrop = d; bestMoves = [[i1, availOppSubs[j1].origIdx], [i2, availOppSubs[j2].origIdx]]; }}
          }}
        }}
      }}
    }}
  }}
  return {{ perMatchThreat, bestDrop, bestMoves, remOppQuota }};
}}

function computeDynamicTopPlans(activeOppLineup) {{
  const nM = computedMatches.length, nS = computedVnSubs.length;
  const baseVnLineup = computedMatches.map(m => m.vn);
  const baseEv = [];
  const subEv = Array.from({{ length: nM }}, () => Array(nS).fill(0));
  for (let i = 0; i < nM; i++) {{
    baseEv.push(calcMatchProbs(baseVnLineup[i], activeOppLineup[i]).ev);
    for (let s = 0; s < nS; s++) subEv[i][s] = calcMatchProbs(computedVnSubs[s], activeOppLineup[i]).ev;
  }}
  const baseTotal = baseEv.reduce((a, b) => a + b, 0);
  const canOut = i => !(baseVnLineup[i].disc && baseVnLineup[i].disc.can_sub_out === false);
  const canIn = s => !(computedVnSubs[s].disc && computedVnSubs[s].disc.can_sub_in === false);
  const candidates = [];
  if (DATA.max_vn_subs >= 1) {{
    for (let i = 0; i < nM; i++) {{
      if (!canOut(i)) continue;
      for (let s = 0; s < nS; s++) {{
        if (!canIn(s)) continue;
        const gain = subEv[i][s] - baseEv[i];
        if (gain > 0.005) candidates.push({{ gain, newTot: baseTotal + gain, pairs: [[i, s]] }});
      }}
    }}
  }}
  if (DATA.max_vn_subs >= 2 && nS >= 2) {{
    for (let i1 = 0; i1 < nM; i1++) {{
      if (!canOut(i1)) continue;
      for (let i2 = i1 + 1; i2 < nM; i2++) {{
        if (!canOut(i2)) continue;
        for (let s1 = 0; s1 < nS; s1++) {{
          if (!canIn(s1)) continue;
          for (let s2 = 0; s2 < nS; s2++) {{
            if (s1 === s2 || !canIn(s2)) continue;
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
      testVn[mi] = computedVnSubs[si];
      return {{
        matchIdx: mi, matchNo: computedMatches[mi].no,
        outMgr: baseVnLineup[mi].mgr, inSubId: computedVnSubs[si].id, inMgr: computedVnSubs[si].mgr,
        evBefore: baseEv[mi], evAfter: subEv[mi][si],
      }};
    }});
    const oppCounter = analyzeOppAmbush(testVn, activeOppLineup, oppSubChoices);
    return {{
      gain: c.gain, newTotalEv: c.newTot,
      afterOppCounterEv: c.newTot - oppCounter.bestDrop,
      oppMaxDrop: oppCounter.bestDrop, remOppQuota: oppCounter.remOppQuota, moves,
    }};
  }});
}}

/* ================= HIỂN THỊ CẦU THỦ CÒN LẠI & RIVALS CARD ================= */
function countLiveStatus(rem) {{
  const now = Date.now();
  let inPlay = 0, toPlay = 0, hasCap = false;
  (rem || []).forEach(p => {{
    let st = p.status;
    if (st === 'to_play' && p.ko > 0 && now >= p.ko && now <= p.ko + 125 * 60 * 1000) st = 'in_play';
    if (st === 'in_play') {{ inPlay++; if (p.mult > 1) hasCap = true; }}
    else if (st === 'to_play') {{ toPlay++; if (p.mult > 1) hasCap = true; }}
  }});
  return {{ inPlay, toPlay, total: inPlay + toPlay, hasCap }};
}}

function fmtRemCount(rem) {{
  const c = countLiveStatus(rem);
  if (c.total === 0) return 'Hết';
  const parts = [];
  if (c.inPlay > 0) parts.push(`<span style="color:#4ade80;"><b>${{c.inPlay}}</b> đang đá</span>`);
  if (c.toPlay > 0) parts.push(`<b>${{c.toPlay}}</b> sắp đá`);
  return `${{parts.join(' • ')}}${{c.hasCap ? ' <span style="color:#facc15;">(+C)</span>' : ''}}`;
}}

function fmtRem(rem) {{
  return rem.map(p => `${{p.name}}${{p.mult > 1 ? '(C'+(p.mult===3?'3':'')+')' : ''}}${{p.status==='in_play' ? '*' : ''}} [${{(p.xp*p.mult).toFixed(1)}}]`).join(', ') || 'Hết';
}}

function playerImgUrl(code) {{ return `https://resources.premierleague.com/premierleague/photos/players/110x140/p${{code}}.png`; }}
function badgeImgUrl(code) {{ return `https://resources.premierleague.com/premierleague/badges/70/t${{code}}.png`; }}
const FALLBACK_AVATAR = "https://resources.premierleague.com/premierleague/photos/players/110x140/Photo-Missing.png";

function renderPlayerItem(p, isRival) {{
  const capBadge = p.mult > 1 ? `<span class="rv-cap-tag">${{p.mult}}x (C)</span>` : '';
  let stBadge = '';
  if (!currentGwFinished) {{
    if (p.status === 'to_play') stBadge = `<span class="rv-st-rem">Sắp đá • +${{(p.xp * p.mult).toFixed(1)}} xPts</span>`;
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
        ${{(!currentGwFinished && p.status !== 'finished') ? `<div class="rv-p-xp">xPts: ${{(p.xp * p.mult).toFixed(1)}}</div>` : ''}}
      </div>
    </div>`;
}}

function renderCapBox(cap, label, isRival) {{
  if (!cap) return `<div class="rv-cap-card ${{isRival ? 'rival' : ''}}"><span class="rv-sec-sub">Chưa có dữ liệu Captain</span></div>`;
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
          <div class="rv-p-meta">${{cap.club}} • £${{cap.cost.toFixed(1)}}m ${{(!currentGwFinished && cap.status !== 'finished') ? `• +${{(cap.xp * cap.mult).toFixed(1)}} xPts` : ''}}</div>
        </div>
      </div>
      <div class="rv-p-pts ${{isRival ? 'rival' : ''}}" style="font-size:18px;">${{cap.pts}} pts</div>
    </div>`;
}}

function buildRivalsCardHtml(matchIdx) {{
  const isMgrDuel = (matchIdx === 'mgr');
  const m = isMgrDuel ? {{ no: 'MANAGER', vn: computedVnMgr, opp: computedOppMgr }} : computedMatches[matchIdx];
  if (!m || !m.vn || !m.opp) return '';
  const chosenVnId = isMgrDuel ? null : vnSubChoices[matchIdx];
  const chosenOppId = isMgrDuel ? null : oppSubChoices[matchIdx];
  const vn = chosenVnId ? computedVnSubs.find(s => s.id === Number(chosenVnId)) : m.vn;
  const opp = chosenOppId ? computedOppSubs.find(s => s.id === Number(chosenOppId)) : m.opp;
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
  if (chosenVnId) tags.push(`<span style="color:#059669;font-weight:700;">VN thay: ${{vn.mgr}}</span>`);
  if (chosenOppId) tags.push(`<span style="color:#9333ea;font-weight:700;">ĐT thay: ${{opp.mgr}}</span>`);

  const topMeta = currentGwFinished
    ? `• Chung cuộc: <b>${{vn.net}} – ${{opp.net}}</b>`
    : `• Dự kiến: <b>${{vn.proj_net.toFixed(1)}} – ${{opp.proj_net.toFixed(1)}}</b> (VN thắng: <b>${{Math.round(pr.pw*100)}}%</b>)`;

  return `
    <div class="rv-topbar">
      <div class="rv-topbar-hint"><b>${{isMgrDuel ? '👔 Đối đầu Manager (Thưởng đấu giá)' : 'Cặp #' + m.no}}</b> ${{tags.length ? '• ' + tags.join(' • ') : ''}} ${{topMeta}}</div>
      <button class="rv-close-btn" onclick="closeRivalsModal()">✕ Đóng</button>
    </div>
    <div class="rv-head-grid">
      <div class="rv-team-card">
        <div class="rv-label">VIETNAM TEAM ${{chosenVnId ? '• SUB IN' : ''}} ${{vn.chip ? `• ${{vn.chip.toUpperCase()}}` : ''}}</div>
        <div class="rv-team-title"><span>${{vn.team || vn.mgr}}</span><a class="rv-team-link" href="${{vnUrl}}" target="_blank">↗</a></div>
        <div class="rv-mgr-sub">${{vn.mgr}} (ID: ${{vn.id}})${{vn.hits ? ` • Hits: -${{vn.hits}}` : ''}}</div>
        <div class="rv-score-row">
          <div>
            <div class="rv-pts-label">GW ${{DATA.gw}} POINTS (NET)</div>
            <div><span class="rv-pts-num">${{vn.net}}</span><span class="rv-delta-pill ${{deltaCls}}">${{deltaTxt}}</span></div>
          </div>
          <div class="rv-ovr-pill">Overall: <b>${{vn.overall || '—'}}</b></div>
        </div>
      </div>
      <div class="rv-team-card rival">
        <div class="rv-label">RIVAL TEAM ${{chosenOppId ? '• SUB IN' : ''}} ${{opp.chip ? `• ${{opp.chip.toUpperCase()}}` : ''}}</div>
        <div class="rv-team-title"><a class="rv-team-link" href="${{oppUrl}}" target="_blank">↗</a><span>${{opp.team || opp.mgr}}</span></div>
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
      <div class="rv-share-bar"><div class="rv-share-fill-l" style="width:${{shareL}}%"></div><div class="rv-share-fill-r"></div></div>
    </div>
    <div class="rv-sec-head"><div class="rv-sec-title">👑 Captaincy Face-off</div><div class="rv-sec-sub">Double / Triple Points Multiplier</div></div>
    <div class="rv-cap-grid">${{renderCapBox(vn.cap_info, 'VN CAPTAIN', false)}}${{renderCapBox(opp.cap_info, 'RIVAL CAPTAIN', true)}}</div>
    <div class="rv-diff-grid">
      <div class="rv-diff-col">
        <div class="rv-diff-header vn"><span>🛡️ VN Starting Differentials (${{vnDiffs.length}})</span><span class="rv-sec-sub">Active Lineup</span></div>
        ${{vnDiffs.length ? vnDiffs.map(p => renderPlayerItem(p, false)).join('') : '<div class="rv-sec-sub" style="padding:10px 0;">Trùng 100%.</div>'}}
      </div>
      <div class="rv-diff-col">
        <div class="rv-diff-header opp"><span>🔥 Rival Starting Differentials (${{oppDiffs.length}})</span><span class="rv-sec-sub">Active Lineup</span></div>
        ${{oppDiffs.length ? oppDiffs.map(p => renderPlayerItem(p, true)).join('') : '<div class="rv-sec-sub" style="padding:10px 0;">Trùng 100%.</div>'}}
      </div>
    </div>`;
}}

function scheduleShowRivals(idx) {{
  if (rvPinned) return;
  const toggle = document.getElementById('hoverToggle');
  if (!toggle || !toggle.checked) return;
  clearTimeout(rvHideTimer); clearTimeout(rvHoverTimer);
  rvHoverTimer = setTimeout(() => {{
    rvCurrentIdx = idx;
    const pop = document.getElementById('rvPopover');
    pop.innerHTML = buildRivalsCardHtml(idx);
    pop.classList.add('open', 'hover-mode');
  }}, 240);
}}
function cancelHideRivals() {{ clearTimeout(rvHideTimer); }}
function scheduleHideRivals() {{
  clearTimeout(rvHoverTimer);
  if (rvPinned) return;
  clearTimeout(rvHideTimer);
  rvHideTimer = setTimeout(() => {{ if (!rvPinned) document.getElementById('rvPopover').classList.remove('open', 'hover-mode'); }}, 220);
}}
function openRivalsModal(idx, ev) {{
  if (ev) ev.stopPropagation();
  clearTimeout(rvHoverTimer); clearTimeout(rvHideTimer);
  rvPinned = true; rvCurrentIdx = idx;
  const pop = document.getElementById('rvPopover');
  pop.innerHTML = buildRivalsCardHtml(idx);
  pop.classList.remove('hover-mode');
  pop.classList.add('open');
  document.getElementById('rvBackdrop').classList.add('pinned');
}}
function closeRivalsModal() {{
  rvPinned = false;
  clearTimeout(rvHoverTimer); clearTimeout(rvHideTimer);
  document.getElementById('rvPopover').classList.remove('open', 'hover-mode');
  document.getElementById('rvBackdrop').classList.remove('pinned');
}}
document.addEventListener('keydown', e => {{
  if (e.key === 'Escape') {{ closeRivalsModal(); closeSnapModal(); }}
}});

/* ================= ACTIONS & RENDER CHÍNH ================= */
function applyPlan(planIdx) {{
  const plan = currentTopPlans[planIdx];
  if (!plan) return;
  isConfirmed = false; confirmedSource = '';
  vnSubChoices = {{}};
  plan.moves.forEach(mv => {{ vnSubChoices[mv.matchIdx] = String(mv.inSubId); }});
  activePlanIdx = planIdx;
  renderAll();
  window.scrollTo({{ top: 0, behavior: 'smooth' }});
}}
function resetSubs() {{
  vnSubChoices = {{}}; oppSubChoices = {{}};
  isConfirmed = false; confirmedSource = ''; activePlanIdx = null;
  try {{ localStorage.removeItem(STORAGE_SUBS_KEY); }} catch (e) {{}}
  syncUrlWithSubs(false);
  renderAll();
}}
function onVnSub(idx, val) {{ if (val) vnSubChoices[idx] = val; else delete vnSubChoices[idx]; activePlanIdx = null; renderAll(); }}
function onOppSub(idx, val) {{ if (val) oppSubChoices[idx] = val; else delete oppSubChoices[idx]; activePlanIdx = null; renderAll(); }}

function renderTopPlans(activeOppLineup) {{
  const sec = document.getElementById('topPlansSection');
  if (currentGwFinished) {{ sec.classList.add('hidden'); currentTopPlans = []; return; }}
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

function renderDiscTag(disc) {{
  if (!disc) return '';
  if (disc.status === 'OK' && disc.gw_hits === 0) return '';
  let cls = 'disc-muted';
  if (disc.violation || disc.status === 'RED' || disc.status === 'INJURY' || disc.status === 'BANNED_BENCH') cls = 'disc-red';
  else if (disc.status === 'INJURY_ACCUM' || disc.status === 'CHECK_ROLE') cls = 'disc-orange';
  else if (disc.status === 'YELLOW' || disc.status === 'RISK_4' || disc.status === 'HIT1') cls = 'disc-yellow';
  const tip = `${{disc.action || ''}}${{disc.total_hits != null ? ' • Tổng GW1+: ' + disc.total_hits + ' hits' : ''}}${{disc.log && disc.log.length ? ' • ' + disc.log.join(' | ') : ''}}`.replace(/"/g, '&quot;');
  return `<span class="disc-badge ${{cls}}" title="${{tip}}">${{disc.badge}}</span>`;
}}

function toggleDisciplineZero(checked) {{
  applyDisciplineZero = Boolean(checked);
  recomputeAllTeams();
  renderAll();
}}

function renderDisciplineAlerts() {{
  const box = document.getElementById('discAlertBox');
  if (!box) return;
  const vnWarns = [];
  const oppWarns = [];
  let hasAnyForceZero = false;

  const pushItem = (arr, item, roleLabel, isOpp, subbedOutMatchNo = null) => {{
    const d = item && item.disc;
    if (!d) return;
    if (d.force_zero) hasAnyForceZero = true;
    if (d.status === 'OK' && d.gw_hits === 0) return;
    let color = '#fde047';
    if (d.violation || d.status === 'RED' || d.status === 'INJURY') color = '#f87171';
    else if (d.status === 'INJURY_ACCUM' || d.status === 'BANNED_BENCH') color = '#fb923c';
    const prefix = (isOpp && (d.violation || d.pre_check_role)) ? '🚨 BẮT LỖI: ' : '';
    const escapedNote = (subbedOutMatchNo && d.status === 'INJURY_ACCUM')
      ? ' <span style="color:#4ade80; font-weight:700;">[✓ Đã thay ra — Thoát 0đ]</span>'
      : '';
    const hitsDetail = d.gw_hits > 0 ? `Hit GW${{DATA.gw}}: -${{d.gw_hits * 4}} • ` : '';
    arr.push(`<div style="margin:3px 0; color:${{color}};">• <b>${{prefix}}${{item.mgr}}</b> (${{roleLabel}}): <b>${{d.badge}}</b> — ${{d.action || ''}}${{escapedNote}} <span style="color:#94a3b8;">(${{hitsDetail}}Tổng: ${{d.total_hits}}h)</span></div>`);
  }};

  computedMatches.forEach((m, idx) => {{
    pushItem(vnWarns, m.vn, `Cặp #${{m.no}} Chính`, false, vnSubChoices[idx] ? m.no : null);
    pushItem(oppWarns, m.opp, `Cặp #${{m.no}} Chính`, true, oppSubChoices[idx] ? m.no : null);
  }});
  computedVnSubs.forEach((s, i) => pushItem(vnWarns, s, `Dự bị #${{i + 1}}`, false));
  computedOppSubs.forEach((s, i) => pushItem(oppWarns, s, `Dự bị ĐT #${{i + 1}}`, true));

  if (!vnWarns.length && !oppWarns.length) {{
    box.classList.add('hidden');
    return;
  }}
  box.classList.remove('hidden');
  const toggleHtml = (DATA.gw >= (DATA.hit_rule_apply_gw || 15) && hasAnyForceZero)
    ? `<div style="margin-top:8px; padding-top:7px; border-top:1px solid #44403c; display:flex; align-items:center; justify-content:space-between; flex-wrap:wrap; gap:8px;">
         <label class="toggle-label" style="background:#292524; border-color:#78716c;">
           <input type="checkbox" ${{applyDisciplineZero ? 'checked' : ''}} onchange="toggleDisciplineZero(this.checked)">
           Áp dụng 0 điểm cho cầu thủ bị Thẻ đỏ / Chấn thương chưa thay ra (Luật BTC từ GW${{DATA.hit_rule_apply_gw || 15}})
         </label>
         <span class="rem">Tích lũy từ GW${{DATA.hit_rule_start_gw || 1}} • Trừ 5 hits sau mỗi vòng thụ án</span>
       </div>`
    : '';

  box.innerHTML = `
    <div class="disc-grid">
      <div>
        <div style="font-weight:700; color:#7dd3fc; margin-bottom:4px;">🇻🇳 Cảnh báo Hit &amp; Thẻ phạt — Vietnam Team (GW${{DATA.gw}})</div>
        ${{vnWarns.length ? vnWarns.join('') : '<div style="color:#4ade80;">✓ Không có thành viên VN nào hit hoặc dính án phạt vòng này.</div>'}}
      </div>
      <div>
        <div style="font-weight:700; color:#fda4af; margin-bottom:4px;">🕵️ Soi lỗi &amp; Thẻ phạt — Đối thủ (GW${{DATA.gw}})</div>
        ${{oppWarns.length ? oppWarns.join('') : '<div style="color:#94a3b8;">Không phát hiện đối thủ nào phạm luật hoặc hit vòng này.</div>'}}
      </div>
    </div>
    ${{toggleHtml}}
  `;
}}

function renderAll() {{
  const usedVnSubs = Object.values(vnSubChoices).filter(Boolean);
  const usedOppSubs = Object.values(oppSubChoices).filter(Boolean);
  const totalUsedBoth = usedVnSubs.length + usedOppSubs.length;
  const isFinalView = currentGwFinished && !editFinalSubs;
  syncEditFinalUi();

  const activeVnLineup = computedMatches.map((m, idx) => vnSubChoices[idx] ? computedVnSubs.find(s => s.id === Number(vnSubChoices[idx])) : m.vn);
  const activeOppLineup = computedMatches.map((m, idx) => oppSubChoices[idx] ? computedOppSubs.find(s => s.id === Number(oppSubChoices[idx])) : m.opp);

  const ambush = isFinalView
    ? {{ perMatchThreat: [], bestDrop: 0, bestMoves: [], remOppQuota: 0 }}
    : analyzeOppAmbush(activeVnLineup, activeOppLineup, oppSubChoices);
  const oppTargetSet = new Set(ambush.bestMoves.map(x => x[0]));

  document.getElementById('mainTableTitle').textContent = isFinalView
    ? `Kết Quả Chung Cuộc 11 Cặp Đấu Chính Thức — GW${{DATA.gw}}`
    : `Bảng Đối chiếu 11 Cặp Đấu Chính Thức — GW${{DATA.gw}}`;

  const confirmBtn = document.getElementById('confirmBtn');
  const resetBtn = document.getElementById('resetBtn');
  const banner = document.getElementById('confirmBanner');
  renderDisciplineAlerts();

  if (isFinalView) {{
    confirmBtn.style.display = 'none';
    resetBtn.style.display = 'none';
    if (totalUsedBoth > 0) {{
      const vnSum = Object.entries(vnSubChoices).map(([idx, sid]) => {{
        const m = computedMatches[Number(idx)], s = computedVnSubs.find(x => x.id === Number(sid));
        return `<b>#${{m.no}}</b> (${{m.vn.mgr}} → <b>${{s.mgr}}</b>)`;
      }}).join(' • ');
      const oppSum = Object.entries(oppSubChoices).map(([idx, sid]) => {{
        const m = computedMatches[Number(idx)], s = computedOppSubs.find(x => x.id === Number(sid));
        return `<b>#${{m.no}}</b> (${{m.opp.mgr}} → <b>${{s.mgr}}</b>)`;
      }}).join(' • ');
      banner.className = 'confirm-banner show';
      banner.innerHTML = `
        <div class="confirm-banner-text">
          ✅ <b>Thay người đã áp dụng GW${{DATA.gw}}:</b>
          ${{vnSum ? ` VN: ${{vnSum}}` : ''}}${{oppSum ? ` | Đối thủ: ${{oppSum}}` : ''}}
        </div>
        ${{confirmedSource === 'local' ? `<button class="btn btn-github" onclick="saveSubsToGitHub()">☁️ Lưu cố định</button>` : ''}}
      `;
    }} else {{
      banner.className = 'confirm-banner'; banner.innerHTML = '';
    }}
  }} else {{
    resetBtn.style.display = 'inline-block';
    if (isConfirmed && totalUsedBoth > 0) {{
      confirmBtn.style.display = 'none';
      const vnSum = Object.entries(vnSubChoices).map(([idx, sid]) => {{
        const m = computedMatches[Number(idx)], s = computedVnSubs.find(x => x.id === Number(sid));
        return `<b>#${{m.no}}</b> (${{m.vn.mgr}} → <b>${{s.mgr}}</b>)`;
      }}).join(' • ');
      const oppSum = Object.entries(oppSubChoices).map(([idx, sid]) => {{
        const m = computedMatches[Number(idx)], s = computedOppSubs.find(x => x.id === Number(sid));
        return `<b>#${{m.no}}</b> (${{m.opp.mgr}} → <b>${{s.mgr}}</b>)`;
      }}).join(' • ');
      banner.className = 'confirm-banner show';
      banner.innerHTML = `
        <div class="confirm-banner-text">
          ✅ <b>Đội hình chính thức sau thay dự bị:</b>
          ${{vnSum ? ` <span>VN (${{usedVnSubs.length}}/${{DATA.max_vn_subs}}): ${{vnSum}}</span>` : ''}}
          ${{oppSum ? ` • <span>Đối thủ (${{usedOppSubs.length}}/${{DATA.max_opp_subs}}): ${{oppSum}}</span>` : ''}}
        </div>
        <div style="display:flex; gap:8px; flex-wrap:wrap;">
          ${{confirmedSource === 'local' ? `<button class="btn btn-github" onclick="saveSubsToGitHub()">☁️ Lưu cố định</button>` : ''}}
          <button class="btn btn-reset" onclick="unlockSubstitutions()">✏️ Sửa thay người</button>
        </div>
      `;
    }} else {{
      confirmBtn.style.display = 'inline-block';
      confirmBtn.disabled = totalUsedBoth === 0;
      confirmBtn.textContent = totalUsedBoth > 0 ? `✅ Xác nhận (VN:${{usedVnSubs.length}}, ĐT:${{usedOppSubs.length}})` : '✅ Xác nhận thay dự bị';
      banner.className = 'confirm-banner'; banner.innerHTML = '';
    }}
  }}

  const thead = document.getElementById('matchHead');
  if (isFinalView) {{
    thead.innerHTML = `
      <tr>
        <th>#</th><th>Vietnam Team</th><th>Điểm VN</th><th>Đối thủ</th><th>Điểm Đối thủ</th><th>Chênh</th><th>Kết quả</th><th>Thay người</th>
      </tr>`;
  }} else {{
    thead.innerHTML = `
      <tr>
        <th>#</th><th>Vietnam Team</th><th>Net → Dự kiến</th><th>Đối thủ (Net → Dự kiến)</th>
        <th>Chênh (Dự kiến)</th><th>Xác suất VN Thắng</th><th>Khác biệt còn lại (+xPts)</th>
        <th>Nguy cơ Dự bị ĐThủ</th><th>Thay Dự bị (VN / ĐT)</th>
      </tr>`;
  }}

  let liveW = 0, liveD = 0, liveL = 0, totalEv = 0, vnTotalPts = 0, oppTotalPts = 0;
  let liveVnGoals = 0, liveOppGoals = 0, expVnGoals = 0, expOppGoals = 0;
  const exportPairs = [];
  const tbody = document.getElementById('matchBody');
  tbody.innerHTML = '';

  computedMatches.forEach((m, idx) => {{
    const chosenVnId = vnSubChoices[idx];
    const chosenOppId = oppSubChoices[idx];
    const vn = activeVnLineup[idx];
    const opp = activeOppLineup[idx];
    const liveDelta = vn.net - opp.net;
    vnTotalPts += vn.net; oppTotalPts += opp.net;
    exportPairs.push({{
  no: m.no || (idx + 1),
  vn: {{ id: vn.id, mgr: vn.mgr, team: vn.team || '', net: vn.net }},
  opp: {{ id: opp.id, mgr: opp.mgr, team: opp.team || '', net: opp.net }},
  subbedVn: (vn.id !== m.vn.id) ? m.vn : null,
  subbedOpp: (opp.id !== m.opp.id) ? m.opp : null
    }});
    if (liveDelta > 0) liveW++; else if (liveDelta < 0) liveL++; else liveD++;
    const isVnGoal = liveDelta > 24;
    const isOppGoal = liveDelta < -24;
    if (isVnGoal) liveVnGoals++;
    if (isOppGoal) liveOppGoals++;
    const goalBadgeHtml = isVnGoal
      ? '<div><span class="badge-sub-in" style="margin-left:0;">⚽ VN +1 GOAL</span></div>'
      : (isOppGoal ? '<div><span class="badge-warn" style="margin-top:2px;">⚽ ĐT +1 GOAL</span></div>' : '');
    const hoverBtnEvents = `onmouseenter="scheduleShowRivals(${{idx}})" onmouseleave="scheduleHideRivals()"`;
    const oppRowMark = chosenOppId ? 'opp-sub-row' : '';

    if (isFinalView) {{
      const deltaCls = liveDelta > 0 ? 'win' : (liveDelta < 0 ? 'lose' : 'draw');
      const resHtml = liveDelta > 0 ? '<span class="res-pill res-win">🏆 THẮNG</span>'
        : (liveDelta < 0 ? '<span class="res-pill res-lose">❌ THUA</span>' : '<span class="res-pill res-draw">🤝 HÒA</span>');
      const subParts = [];
      if (chosenVnId) subParts.push(`<div><span class="badge-sub-in" style="margin-left:0;">VN thay</span> <span class="rem">ra ${{m.vn.mgr}} (${{m.vn.net}}đ)</span></div>`);
      if (chosenOppId) subParts.push(`<div><span class="badge-opp-in" style="margin-left:0;">ĐT thay</span> <span class="rem">ra ${{m.opp.mgr}} (${{m.opp.net}}đ)</span></div>`);

      tbody.innerHTML += `
        <tr class="match-row ${{chosenVnId ? 'sub-confirmed' : ''}} ${{oppRowMark}}">
          <td><b>${{m.no}}</b><br><button class="btn btn-view" ${{hoverBtnEvents}} onclick="openRivalsModal(${{idx}}, event)">🔍 Soi</button></td>
          <td><b>${{vn.mgr}}</b> <span class="rem">(${{vn.team}})</span>${{vn.chip ? `<span class="chip">${{vn.chip}}</span>` : ''}}${{chosenVnId ? '<span class="badge-sub-in">SUB IN</span>' : ''}}${{renderDiscTag(vn.disc)}}<br><span class="rem">C: ${{vn.cap}} | Overall: ${{vn.overall || '—'}}</span></td>
          <td><b style="font-size:15px; color:${{vn.is_penalized_zero ? '#f87171' : '#38bdf8'}};">${{vn.net}}</b>${{vn.hits ? `<span class="hits"> (-${{vn.hits}})</span>` : ''}}${{vn.is_penalized_zero ? `<div class="hits" style="color:#f87171;">0đ phạt (FPL: ${{vn.fpl_net}}đ)</div>` : ''}}</td>
          <td><b>${{opp.mgr}}</b> ${{opp.team ? `<span class="rem">(${{opp.team}})</span>` : ''}}${{opp.chip ? `<span class="chip">${{opp.chip}}</span>` : ''}}${{chosenOppId ? '<span class="badge-opp-in">SUB IN</span>' : ''}}${{renderDiscTag(opp.disc)}}<br><span class="rem">C: ${{opp.cap}} | Overall: ${{opp.overall || '—'}}</span></td>
          <td><b style="font-size:15px; color:${{opp.is_penalized_zero ? '#f87171' : '#e2e8f0'}};">${{opp.net}}</b>${{opp.hits ? `<span class="hits"> (-${{opp.hits}})</span>` : ''}}${{opp.is_penalized_zero ? `<div class="hits" style="color:#f87171;">0đ phạt (FPL: ${{opp.fpl_net}}đ)</div>` : ''}}</td>
          <td class="${{deltaCls}}" style="font-size:14.5px;"><div>${{liveDelta > 0 ? '+'+liveDelta : liveDelta}}</div>${{goalBadgeHtml}}</td>
          <td>${{resHtml}}</td>
          <td>${{subParts.length ? subParts.join('') : '<span class="rem">—</span>'}}</td>
        </tr>`;
      return;
    }}

    const pr = calcMatchProbs(vn, opp);
    totalEv += pr.ev;
    expVnGoals += pr.pVnGoal;
    expOppGoals += pr.pOppGoal;
    const deltaCls = pr.projMargin > 0.5 ? 'win' : (pr.projMargin < -0.5 ? 'lose' : 'draw');
    const pwPct = pr.isDecided
      ? (liveDelta > 0 ? 100 : (liveDelta === 0 ? 50 : 0))
      : Math.min(99, Math.max(1, Math.round(pr.pw * 100)));
    const winPctLabel = pr.isDecided
      ? (liveDelta > 0 ? '100% ✓' : (liveDelta < 0 ? '0% ✕' : 'Hòa ✓'))
      : `${{pwPct}}%`;
    const threat = ambush.perMatchThreat[idx];
    const isTopOppTarget = oppTargetSet.has(idx);

    let threatHtml = '';
    if (threat.alreadySubbed) {{
      threatHtml = '<span class="badge-opp-in" style="margin-left:0;">✓ ĐThủ đã thay</span>';
    }} else if (ambush.remOppQuota <= 0) {{
      if (pr.isDecided && liveDelta < 0) threatHtml = '<span class="badge-lost">❌ Đã thua cặp</span>';
      else if (pr.ev <= 0.20) threatHtml = '<span class="badge-lost">📉 Gần như hết cơ hội</span><div class="rem">ĐThủ hết quyền thay</div>';
      else if (pr.ev <= 0.35) threatHtml = '<span class="badge-down">⬇️ Đang bị dẫn sâu</span><div class="rem">ĐThủ hết quyền thay</div>';
      else threatHtml = '<span class="badge-safe">ĐThủ hết quyền thay</span>';
    }} else if (threat.sub && threat.drop >= 0.25) {{
      threatHtml = `<span class="badge-warn">${{isTopOppTarget ? '🎯 MỤC TIÊU #1: ' : '⚠️ Nguy cơ cao: '}}${{threat.sub.mgr}}</span><div class="rem">VN: <b>${{pwPct}}% → ${{Math.round(threat.newPw*100)}}%</b></div>`;
    }} else if (threat.sub && threat.drop >= 0.10) {{
      threatHtml = `<span class="badge-mid">⚡ Cảnh giác: ${{threat.sub.mgr}}</span><div class="rem">VN: ${{pwPct}}% → ${{Math.round(threat.newPw*100)}}%</div>`;
    }} else if (pr.isDecided && liveDelta < 0) {{
      threatHtml = '<span class="badge-lost">❌ Đã thua cặp</span>';
    }} else if (pr.ev <= 0.20) {{
      threatHtml = '<span class="badge-lost">📉 Gần như hết cơ hội</span><div class="rem">ĐThủ không cần thay</div>';
    }} else if (pr.ev <= 0.35) {{
      threatHtml = '<span class="badge-down">⬇️ Đang bị dẫn sâu</span><div class="rem">Ít nguy cơ ĐThủ thay</div>';
    }} else if (pr.ev < 0.50) {{
      threatHtml = '<span class="badge-neutral">⚖️ Bất lợi • ĐThủ ít thay</span>';
    }} else {{
      threatHtml = '<span class="badge-safe">✓ An toàn</span>';
    }}

    let subCellHtml = '';
    if (isConfirmed) {{
      const parts = [];
      if (chosenVnId) parts.push(`<div><span class="badge-sub-in" style="margin-left:0;">✓ VN thay</span> <span class="rem">ra ${{m.vn.mgr}}</span></div>`);
      if (chosenOppId) parts.push(`<div><span class="badge-opp-in" style="margin-left:0;">✓ ĐT thay</span> <span class="rem">ra ${{m.opp.mgr}}</span></div>`);
      subCellHtml = parts.length ? parts.join('') : '<span class="rem">Giữ gốc</span>';
    }} else {{
      const vnOpts = ['<option value="">-- Giữ chính --</option>'].concat(
        [...computedVnSubs].sort((a, b) => b.proj_net - a.proj_net).map(s => {{
          const taken = usedVnSubs.includes(String(s.id)) && String(chosenVnId) !== String(s.id);
          const blockedIn = s.disc && s.disc.can_sub_in === false;
          const dis = (taken || blockedIn || (!chosenVnId && usedVnSubs.length >= DATA.max_vn_subs)) ? 'disabled' : '';
          const sel = String(chosenVnId) === String(s.id) ? 'selected' : '';
          const bTag = blockedIn ? ' [⛔ CẤM VÀO]' : '';
          return `<option value="${{s.id}}" ${{sel}} ${{dis}}>${{s.mgr}} (${{s.net}}→${{s.proj_net.toFixed(1)}})${{bTag}}</option>`;
        }})
      ).join('');
      const oppOpts = ['<option value="">-- Giữ chính --</option>'].concat(
        [...computedOppSubs].sort((a, b) => b.proj_net - a.proj_net).map(s => {{
          const taken = usedOppSubs.includes(String(s.id)) && String(chosenOppId) !== String(s.id);
          const blockedIn = s.disc && s.disc.can_sub_in === false;
          const dis = (taken || blockedIn || (!chosenOppId && usedOppSubs.length >= DATA.max_opp_subs)) ? 'disabled' : '';
          const sel = String(chosenOppId) === String(s.id) ? 'selected' : '';
          const bTag = blockedIn ? ' [⛔ CẤM VÀO]' : '';
          return `<option value="${{s.id}}" ${{sel}} ${{dis}}>${{s.mgr}} (${{s.net}}→${{s.proj_net.toFixed(1)}})${{bTag}}</option>`;
        }})
      ).join('');
      const vnNoSubOut = m.vn.disc && m.vn.disc.can_sub_out === false;
      const vnNeedSubOut = !chosenVnId && m.vn.disc && m.vn.disc.status === 'INJURY_ACCUM';
      const oppNoSubOut = m.opp.disc && m.opp.disc.can_sub_out === false;
      subCellHtml = `
        <div class="sub-pick-group">
          <div class="sub-pick-row"><span class="sub-lbl sub-lbl-vn">VN</span><select onchange="onVnSub(${{idx}}, this.value)" ${{vnNoSubOut ? 'disabled title="Thẻ đỏ — Cấm thay ra theo luật BTC"' : ''}}>${{vnOpts}}</select></div>
          ${{vnNoSubOut ? '<div style="font-size:10.5px; color:#f87171;">⛔ VN Thẻ đỏ — CẤM thay ra</div>' : (vnNeedSubOut ? '<div style="font-size:10.5px; color:#fb923c; font-weight:700;">🏥 Chấn thương H1 — THAY NGAY!</div>' : '')}}
          <div class="sub-pick-row"><span class="sub-lbl sub-lbl-opp">ĐT</span><select class="sel-opp" onchange="onOppSub(${{idx}}, this.value)" ${{oppNoSubOut ? 'disabled title="Đối thủ dính thẻ đỏ — Cấm thay ra"' : ''}}>${{oppOpts}}</select></div>
          ${{oppNoSubOut ? '<div style="font-size:10.5px; color:#fda4af;">⛔ ĐT Thẻ đỏ — Cấm thay ra</div>' : ''}}
        </div>`;
    }}

    const rowHighlight = chosenVnId ? (isConfirmed ? 'sub-confirmed' : 'sub-active') : '';
    const vnBadge = chosenVnId ? (isConfirmed ? `<span class="badge-sub-in">✓ ĐÃ THAY</span>` : `<span class="badge-sub-draft">THỬ</span>`) : '';
    const oppBadge = chosenOppId ? (isConfirmed ? `<span class="badge-opp-in">✓ ĐT THAY</span>` : `<span class="badge-opp-draft">ĐT THỬ</span>`) : '';

    tbody.innerHTML += `
      <tr class="match-row ${{rowHighlight}} ${{oppRowMark}} ${{isTopOppTarget && threat.drop >= 0.15 ? 'opp-target' : ''}}">
        <td><b>${{m.no}}</b><br><button class="btn btn-view" ${{hoverBtnEvents}} onclick="openRivalsModal(${{idx}}, event)">🔍 Soi</button></td>
        <td>
          <b>${{vn.mgr}}</b> <span class="rem">(${{vn.team}})</span>${{vn.chip ? `<span class="chip">${{vn.chip}}</span>` : ''}}${{vnBadge}}${{renderDiscTag(vn.disc)}}<br>
          <span class="rem">C: ${{vn.cap}} | Còn: ${{fmtRemCount(vn.remaining)}} (+${{vn.rem_xpts_total.toFixed(1)}} xPts)</span>
          ${{chosenVnId ? `<div class="sub-note">Thay cho: ${{m.vn.mgr}} (${{m.vn.net}}đ)</div>` : ''}}
        </td>
        <td><b style="color:${{vn.is_penalized_zero ? '#f87171' : '#e2e8f0'}}">${{vn.net}}</b>${{vn.hits ? `<span class="hits">(-${{vn.hits}})</span>` : ''}} → <b style="color:#38bdf8">${{vn.proj_net.toFixed(1)}}</b>${{vn.is_penalized_zero ? `<div class="hits" style="color:#f87171;">0đ phạt (FPL: ${{vn.fpl_net}})</div>` : ''}}</td>
        <td>
          <b>${{opp.mgr}}</b> ${{opp.team ? `<span class="rem">(${{opp.team}})</span>` : ''}}${{opp.chip ? `<span class="chip">${{opp.chip}}</span>` : ''}}${{oppBadge}}${{renderDiscTag(opp.disc)}}<br>
          <b style="color:${{opp.is_penalized_zero ? '#f87171' : '#e2e8f0'}}">${{opp.net}}</b>${{opp.hits ? `<span class="hits">(-${{opp.hits}})</span>` : ''}} → <b>${{opp.proj_net.toFixed(1)}}</b>${{opp.is_penalized_zero ? ` <span class="hits" style="color:#f87171;">(FPL: ${{opp.fpl_net}})</span>` : ''}}
          <div class="rem">Còn: ${{fmtRemCount(opp.remaining)}}</div>
          ${{chosenOppId ? `<div class="opp-note">Thay cho: ${{m.opp.mgr}} (${{m.opp.net}}đ)</div>` : ''}}
        </td>
        <td class="${{deltaCls}}"><div>Hiện tại: ${{liveDelta > 0 ? '+'+liveDelta : liveDelta}}</div><div>Dự kiến: ${{pr.projMargin > 0 ? '+' : ''}}${{pr.projMargin.toFixed(1)}}</div>${{goalBadgeHtml}}</td>
        <td><b class="${{pwPct >= 55 ? 'win' : (pwPct <= 45 ? 'lose' : 'draw')}}">${{winPctLabel}}</b> <span class="rem">(EV: ${{pr.ev.toFixed(2)}})</span><div class="bar-wrap"><div class="bar-fill" style="width:${{pwPct}}%"></div></div></td>
        <td><div class="diff-vn">VN: ${{pr.diffA.join(', ') || '—'}}</div><div class="diff-opp">ĐThủ: ${{pr.diffB.join(', ') || '—'}}</div></td>
        <td>${{threatHtml}}</td>
        <td>${{subCellHtml}}</td>
      </tr>`;
  }});

    const totalBonusGoals = liveW > liveL ? liveOppGoals : (liveL > liveW ? liveVnGoals : (liveVnGoals + liveOppGoals));
    const liveVnScore = liveW > liveL ? (liveW - liveL) : 0;
    const liveOppScore = liveL > liveW ? (liveL - liveW) : 0;
    const liveVnFinal = liveVnScore + totalBonusGoals;
    const liveOppFinal = liveOppScore + totalBonusGoals;
    const expDiffWins = (2 * totalEv) - computedMatches.length;
    const expTotalGoals = expVnGoals + expOppGoals;
    const expVnFinal = (expDiffWins > 0 ? expDiffWins : 0) + expTotalGoals;
    const expOppFinal = (expDiffWins < 0 ? -expDiffWins : 0) + expTotalGoals;
    const vnGoalscorers = computeGoalscorers(
      exportPairs.map(p => ({{ no: p.no, mgr: p.vn.mgr, pts: p.vn.net, gap: p.vn.net - p.opp.net }})),
      liveVnFinal
    );
    const oppGoalscorers = computeGoalscorers(
      exportPairs.map(p => ({{ no: p.no, mgr: p.opp.mgr, pts: p.opp.net, gap: p.opp.net - p.vn.net }})),
      liveOppFinal
    );

    lastRenderState = {{
    liveW, liveD, liveL, liveVnScore, liveOppScore, liveVnGoals, liveOppGoals, totalBonusGoals,
    liveVnFinal, liveOppFinal, expVnFinal, expOppFinal, expTotalGoals, totalEv, vnTotalPts, oppTotalPts, ambush,
    exportPairs, vnGoalscorers, oppGoalscorers
    }};
    renderManagerDuel(isFinalView);

  if (rvPinned && rvCurrentIdx !== null) {{
    document.getElementById('rvPopover').innerHTML = buildRivalsCardHtml(rvCurrentIdx);
  }}

  if (isFinalView) {{
    const outcomeText = liveW > liveL ? '🇻🇳 VIETNAM THẮNG!' : (liveW < liveL ? '❌ VIETNAM THUA' : '🤝 HÒA NHAU');
    const outcomeColor = liveW > liveL ? '#4ade80' : (liveW < liveL ? '#f87171' : '#facc15');
    const ptsDiff = vnTotalPts - oppTotalPts;
    document.getElementById('summary').innerHTML = `
      <div class="card">
        <div class="card-title">FINAL SCORE Chung cuộc (GW${{DATA.gw}})</div>
        <div class="score-big" style="color:${{outcomeColor}}">VN ${{liveVnFinal}} – ${{liveOppFinal}} ĐThủ</div>
        <div class="score-sub"><b>${{outcomeText}}</b> • Hiệu số cặp: ${{liveVnScore}}–${{liveOppScore}} • Cách biệt ≥25đ: +${{totalBonusGoals}} (VN:${{liveVnGoals}}, ĐT:${{liveOppGoals}}) • Cặp: ${{liveW}}W-${{liveD}}D-${{liveL}}L</div>
        <div class="score-sub" style="color:#fde047; margin-top:4px;">⚽ Ghi bàn — VN: <b>${{fmtGoalscorers(vnGoalscorers)}}</b>${{oppGoalscorers.length ? ` | ĐT: <b>${{fmtGoalscorers(oppGoalscorers)}}</b>` : ''}}</div>
      </div>
      <div class="card">
        <div class="card-title">Tổng điểm 11 cặp</div>
        <div class="score-big">${{vnTotalPts}} – ${{oppTotalPts}}</div>
        <div class="score-sub">Chênh lệch: <b class="${{ptsDiff >= 0 ? 'win' : 'lose'}}">${{ptsDiff >= 0 ? '+' : ''}}${{ptsDiff}}</b></div>
      </div>
      <div class="card">
        <div class="card-title">Thay dự bị đã dùng</div>
        <div class="score-big">VN ${{usedVnSubs.length}}/${{DATA.max_vn_subs}} • ĐT ${{usedOppSubs.length}}/${{DATA.max_opp_subs}}</div>
        <div class="score-sub">Vòng ${{DATA.gw}} đã khép lại</div>
      </div>
      <div class="card">
        <div class="card-title">Vòng tiếp theo</div>
        <div class="score-big" style="color:#a5b4fc; font-size:19px;">GW${{DATA.next_expected_gw}}</div>
        <div class="score-sub">${{DATA.next_deadline_vn ? 'Deadline: ' + DATA.next_deadline_vn : 'Đang chờ lịch đối đầu mới'}}</div>
      </div>
    `;
    document.getElementById('oppAlertBox').innerHTML = '';
  }} else {{
    const oppWorstCardSub = ambush.remOppQuota > 0
      ? `ĐThủ còn ${{ambush.remOppQuota}} quyền thay (kéo tối đa -${{ambush.bestDrop.toFixed(2)}} EV)`
      : `Đối thủ đã hết quyền thay`;
    document.getElementById('summary').innerHTML = `
      <div class="card">
        <div class="card-title">FINAL SCORE hiện tại (BTC)</div>
        <div class="score-big">VN ${{liveVnFinal}} – ${{liveOppFinal}} ĐThủ</div>
        <div class="score-sub">Hiệu số cặp: ${{liveVnScore}}–${{liveOppScore}} • Cách biệt ≥25đ: +${{totalBonusGoals}} (VN:${{liveVnGoals}}, ĐT:${{liveOppGoals}}) • Cặp: ${{liveW}}–${{liveL}} (Hòa ${{liveD}})</div>
        ${{(vnGoalscorers.length || oppGoalscorers.length) ? `<div class="score-sub" style="color:#fde047; margin-top:4px;">⚽ Ghi bàn tạm tính — VN: <b>${{fmtGoalscorers(vnGoalscorers)}}</b>${{oppGoalscorers.length ? ` | ĐT: <b>${{fmtGoalscorers(oppGoalscorers)}}</b>` : ''}}</div>` : ''}}
      </div>
      <div class="card">
        <div class="card-title">FINAL SCORE Kỳ vọng (xPts)</div>
        <div class="score-big" style="color:#4ade80">${{expVnFinal.toFixed(1)}} – ${{expOppFinal.toFixed(1)}}</div>
        <div class="score-sub">Cặp EV: ${{totalEv.toFixed(2)}}–${{(computedMatches.length - totalEv).toFixed(2)}} • xGoal ≥25đ: +${{expTotalGoals.toFixed(1)}}</div>
      </div>
      <div class="card">
        <div class="card-title">Nếu ĐThủ phản công tối ưu</div>
        <div class="score-big" style="color:${{ambush.remOppQuota > 0 ? '#f87171' : '#4ade80'}}">${{(totalEv - ambush.bestDrop).toFixed(2)}} – ${{(computedMatches.length - totalEv + ambush.bestDrop).toFixed(2)}}</div>
        <div class="score-sub">${{oppWorstCardSub}}</div>
      </div>
      <div class="card">
        <div class="card-title">Quyền thay người đã dùng</div>
        <div class="score-big">VN ${{usedVnSubs.length}}/${{DATA.max_vn_subs}} • ĐT ${{usedOppSubs.length}}/${{DATA.max_opp_subs}}</div>
        <div class="score-sub">${{isConfirmed ? 'Đã xác nhận thay người' : 'Chọn ở cột cuối → bấm Xác nhận'}}</div>
      </div>
    `;

    const alertDiv = document.getElementById('oppAlertBox');
    if (ambush.remOppQuota > 0 && ambush.bestMoves.length && ambush.bestDrop >= 0.15) {{
      const lines = ambush.bestMoves.map(([mi, oi]) => {{
        const m = computedMatches[mi], osub = computedOppSubs[oi];
        const vn = activeVnLineup[mi], oppNow = activeOppLineup[mi];
        const b = calcMatchProbs(vn, oppNow), a = calcMatchProbs(vn, osub);
        return `<li><b>Cặp #${{m.no}}</b> (${{vn.mgr}} vs ${{oppNow.mgr}}): Đối thủ có thể tung <b>${{osub.mgr}}</b> (${{osub.net}}→${{osub.proj_net.toFixed(1)}}đ), kéo cửa thắng VN từ <b>${{Math.round(b.pw*100)}}% → ${{Math.round(a.pw*100)}}%</b> (mất <b>-${{(b.ev - a.ev).toFixed(2)}} EV</b>).</li>`;
      }}).join('');
      alertDiv.innerHTML = `<div class="alert-box"><div class="alert-title">🚨 Cảnh báo Đối thủ Phản công (Còn ${{ambush.remOppQuota}} quyền thay)</div><ul style="margin:0; padding-left:18px; font-size:13px;">${{lines}}</ul></div>`;
    }} else {{
      alertDiv.innerHTML = '';
    }}
  }}

  renderFeedGameOptions();
  renderEventsFeed();
  renderTopPlans(activeOppLineup);
  renderSubs(computedVnSubs, 'vnSubHead', 'vnSubBody', vnSubChoices, false, isFinalView);
  renderSubs(computedOppSubs, 'oppSubHead', 'oppSubBody', oppSubChoices, true, isFinalView);

}}

function renderSubs(list, headId, bodyId, choicesMap, isOpp, isFinalView) {{
  const usedMap = {{}};
  Object.entries(choicesMap).forEach(([idx, sid]) => {{ usedMap[String(sid)] = computedMatches[Number(idx)].no; }});
  const headEl = document.getElementById(headId);
  const bodyEl = document.getElementById(bodyId);
  if (isFinalView) {{
    headEl.innerHTML = '<tr><th>HLV / Đội</th><th>Điểm chung cuộc</th><th>Captain</th><th>Trạng thái</th></tr>';
    const sorted = [...list].sort((a, b) => b.net - a.net);
    bodyEl.innerHTML = sorted.map(s => {{
      const mNo = usedMap[String(s.id)];
      const tag = mNo ? (isOpp ? `<span class="badge-opp-in" style="margin-left:0;">✓ Vào Cặp #${{mNo}}</span>` : `<span class="badge-sub-in" style="margin-left:0;">✓ Vào Cặp #${{mNo}}</span>`) : '<span class="rem">Không dùng</span>';
      return `<tr><td><b>${{s.mgr}}</b> <span class="rem">(${{s.team || s.id}})</span>${{s.chip ? `<span class="chip">${{s.chip}}</span>` : ''}}${{renderDiscTag(s.disc)}}</td><td><b style="color:${{s.is_penalized_zero ? '#f87171' : '#38bdf8'}}">${{s.net}}</b>${{s.hits ? `<span class="hits"> (-${{s.hits}})</span>` : ''}}${{s.is_penalized_zero ? `<div class="hits" style="color:#f87171;">FPL: ${{s.fpl_net}}đ</div>` : ''}}</td><td class="rem">${{s.cap || '—'}}</td><td>${{tag}}</td></tr>`;
    }}).join('');
  }} else {{
    headEl.innerHTML = '<tr><th>HLV / Đội</th><th>Net</th><th>+xPts còn lại</th><th>Dự kiến</th><th>Danh sách còn lại</th></tr>';
    const sorted = [...list].sort((a, b) => b.proj_net - a.proj_net);
    bodyEl.innerHTML = sorted.map(s => {{
      const mNo = usedMap[String(s.id)];
      const tag = mNo ? (isOpp ? (isConfirmed ? `<span class="badge-opp-in">✓ Vào #${{mNo}}</span>` : `<span class="badge-opp-draft">Thử #${{mNo}}</span>`) : (isConfirmed ? `<span class="badge-sub-in">✓ Vào #${{mNo}}</span>` : `<span class="badge-sub-draft">Thử #${{mNo}}</span>`)) : '';
      return `<tr><td><b>${{s.mgr}}</b> <span class="rem">(${{s.team || s.id}})</span>${{s.chip ? `<span class="chip">${{s.chip}}</span>` : ''}}${{tag}}${{renderDiscTag(s.disc)}}</td><td><b style="color:${{s.is_penalized_zero ? '#f87171' : '#e2e8f0'}}">${{s.net}}</b>${{s.hits ? `<span class="hits">(-${{s.hits}})</span>` : ''}}${{s.is_penalized_zero ? `<div class="hits" style="color:#f87171;">FPL: ${{s.fpl_net}}</div>` : ''}}</td><td>+${{s.rem_xpts_total.toFixed(1)}} <span class="rem">(${{fmtRemCount(s.remaining)}})</span></td><td><b style="color:#38bdf8">${{s.proj_net.toFixed(1)}}</b></td><td class="rem">${{fmtRem(s.remaining)}}</td></tr>`;
    }}).join('');
  }}
}}

/* ================= AUTO POLLING 45s CHỈ KHI CÓ TRẬN ĐANG ĐÁ ================= */
let hasPolledWorker = false;
let liveTickTimer = null;
let wakeUpTimer = null;

function isWithinMatchWindow() {{
  if (currentGwFinished) return false;
  const now = Date.now();
  return currentFixtures.some(f => {{
    if (f.fp || f.fin) return false;
    // 1. Trận đã bắt đầu và chưa hết giờ (giới hạn tối đa 4h tránh treo nếu trận bị hoãn giữa chừng)
    if (f.st) {{
      return !f.ko || now <= f.ko + 4 * 60 * 60 * 1000;
    }}
    // 2. Chưa có cờ started: chỉ kích hoạt khi đã tới giờ khai cuộc
    //    (lần đầu mở trang kiểm tra luôn để đồng bộ từ HTML tĩnh; sau đó chỉ đợi tối đa 20p nếu trận bị trễ)
    if (f.ko > 0 && now >= f.ko) {{
      return !hasPolledWorker || now <= f.ko + 20 * 60 * 1000;
    }}
    return false;
  }});
}}

function getNextUpcomingFixture() {{
  const now = Date.now();
  const upcoming = currentFixtures
    .filter(f => !f.st && !f.fp && !f.fin && f.ko > now)
    .sort((a, b) => a.ko - b.ko);
  return upcoming.length ? upcoming[0] : null;
}}

function fmtShortKickoff(ms) {{
  const d = new Date(ms);
  const t = d.toLocaleTimeString('vi-VN', {{ hour: '2-digit', minute: '2-digit', hour12: false }});
  const day = d.toLocaleDateString('vi-VN', {{ day: '2-digit', month: '2-digit' }});
  return `${{t}} ${{day}}`;
}}

function updateLiveStatusIndicator() {{
  const el = document.getElementById('liveStatusTxt');
  const btn = document.getElementById('manualRefreshBtn');
  if (!el) return;
  if (currentGwFinished) {{
    el.innerHTML = '';
    if (btn) btn.classList.add('hidden');
    return;
  }}
  if (DATA.worker_url) {{
    if (btn) btn.classList.remove('hidden');
    if (lastPollError) {{
      el.innerHTML = `<span style="color:#fbbf24;">• ⚠️ Tạm gián đoạn Live (${{lastPollError}}) — tự thử lại sau ${{DATA.poll_seconds}}s</span>`;
    }} else if (isWithinMatchWindow()) {{
      const secLeft = nextPollAt > Date.now() ? Math.ceil((nextPollAt - Date.now()) / 1000) : DATA.poll_seconds;
      el.innerHTML = `<span style="color:#4ade80;">• Live tự động mỗi ${{DATA.poll_seconds}}s (cập nhật sau ${{secLeft}}s)</span>`;
    }} else {{
      const nextFx = getNextUpcomingFixture();
      if (nextFx) {{
        const hc = DATA.clubs[String(nextFx.h)]?.s || '';
        const ac = DATA.clubs[String(nextFx.a)]?.s || '';
        el.innerHTML = `<span style="color:#94a3b8;">• Đang tạm nghỉ — tự bật Live lúc <b>${{fmtShortKickoff(nextFx.ko)}}</b> (${{hc}} vs ${{ac}})</span>`;
      }} else {{
        el.innerHTML = `<span style="color:#94a3b8;">• Đang tạm nghỉ (chưa có trận diễn ra)</span>`;
      }}
    }}
  }} else {{
    el.innerHTML = `<span style="color:#94a3b8;">• Chế độ cập nhật định kỳ</span>`;
  }}
}}

function syncLiveTimers() {{
  if (liveTickTimer) {{ clearInterval(liveTickTimer); liveTickTimer = null; }}
  if (wakeUpTimer) {{ clearTimeout(wakeUpTimer); wakeUpTimer = null; }}
  updateLiveStatusIndicator();
  if (currentGwFinished || !DATA.worker_url) return;

  if (isWithinMatchWindow()) {{
    if (!nextPollAt || nextPollAt < Date.now()) {{
      nextPollAt = Date.now() + (DATA.poll_seconds || 45) * 1000;
    }}
    liveTickTimer = setInterval(() => {{
      if (currentGwFinished || !isWithinMatchWindow()) {{
        syncLiveTimers();
        return;
      }}
      updateLiveStatusIndicator();
      if (document.visibilityState === 'visible' && nextPollAt > 0 && Date.now() >= nextPollAt) {{
        pollLiveNow(false, false);
      }}
    }}, 1000);
  }} else {{
    // Ngủ đông hoàn toàn — đặt 1 hẹn giờ duy nhất để thức dậy đúng giờ bóng lăn trận kế tiếp
    const nextFx = getNextUpcomingFixture();
    if (nextFx) {{
      const waitMs = Math.max(5000, Math.min(nextFx.ko - Date.now() + 2000, 30 * 60 * 1000));
      wakeUpTimer = setTimeout(() => {{
        if (isWithinMatchWindow()) pollLiveNow(false, false);
        else syncLiveTimers();
      }}, waitMs);
    }}
  }}
}}

function startLiveEngine() {{
  updateLiveStatusIndicator();
  if (DATA.worker_url) fetchServerEvents(true);
  if (currentGwFinished || !DATA.worker_url) return;

  // Chỉ gọi Worker ngay lúc mở trang nếu ĐANG có trận diễn ra
  if (isWithinMatchWindow()) {{
    pollLiveNow(false, true);
  }} else {{
    syncLiveTimers();
  }}

  document.addEventListener('visibilitychange', () => {{
    if (document.visibilityState === 'visible') {{
      if (isWithinMatchWindow()) pollLiveNow(false, false);
      else syncLiveTimers();
    }}
  }});
}}

recomputeAllTeams();
initSubstitutions();
renderAll();
startLiveEngine();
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

    gw_meta, excel_path, clubs, players_compact, fixtures_compact, live_compact, xpts_source = get_fpl_context(
        gw_override=gw_override,
        explicit_excel=file_args[0] if file_args else None,
        force_refresh_solio=force_solio,
    )
    gw = gw_meta["gw"]
    matches, vn_subs, opp_subs, match_meta = read_excel(excel_path)
    server_vn_subs, server_opp_subs, has_server_subs_file, subs_path = load_confirmed_subs(gw)

    all_jobs = (
        [("vn", m["vn"], True) for m in matches]
        + [("opp", m["opp"], True) for m in matches]
        + [("vn_sub", s, False) for s in vn_subs]
        + [("opp_sub", s, False) for s in opp_subs]
    )
    if match_meta.get("vn_mgr"):
        all_jobs.append(("vn_mgr", match_meta["vn_mgr"], None))
    if match_meta.get("opp_mgr"):
        all_jobs.append(("opp_mgr", match_meta["opp_mgr"], None))

    print(f"File: {excel_path.name} | GW{gw} | {len(all_jobs)} đội (gồm Manager nếu có) | xPts: {xpts_source} | Worker: {WORKER_URL}")

    with ThreadPoolExecutor(max_workers=12) as ex:
        results = list(ex.map(lambda job: (job[0], fetch_team_picks(job[1], gw, is_starter=job[2])), all_jobs))

    by_role_id = {(role, r["id"]): r for role, r in results}
    matches_raw = [{"no": m["no"], "vn": by_role_id[("vn", m["vn"]["id"])], "opp": by_role_id[("opp", m["opp"]["id"])]} for m in matches]
    vn_subs_raw = [by_role_id[("vn_sub", s["id"])] for s in vn_subs]
    opp_subs_raw = [by_role_id[("opp_sub", s["id"])] for s in opp_subs]
    if match_meta.get("vn_mgr"):
        match_meta["vn_mgr"] = by_role_id[("vn_mgr", match_meta["vn_mgr"]["id"])]
    if match_meta.get("opp_mgr"):
        match_meta["opp_mgr"] = by_role_id[("opp_mgr", match_meta["opp_mgr"]["id"])]

    out_path = build_html(
        gw_meta, clubs, players_compact, fixtures_compact, live_compact,
        xpts_source, matches_raw, vn_subs_raw, opp_subs_raw,
        server_vn_subs, server_opp_subs, has_server_subs_file,
        match_meta=match_meta,
    )
    print(f"Xong! Đã xuất: {out_path}")
    if not no_browser:
        webbrowser.open(out_path.as_uri())


if __name__ == "__main__":
    main()
