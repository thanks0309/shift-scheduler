import io
from datetime import date
import openpyxl
import pandas as pd
import streamlit as st
from ortools.sat.python import cp_model

st.set_page_config(page_title="小夜班排班工具（支援人員異動與師徒）", layout="wide")
st.title("小夜班排班工具（OR-Tools）")
st.caption("自動忽略轉調人員、支援新增人員 7 站複選與新進師徒（生化/CBC）綁定，並回填原 Excel「A」下方。")

DEFAULT_STAFF_ORDER = ["興", "倢", "萍", "叡", "偉", "鳳", "靈", "霈", "儀", "庭", "菲"]
WEEKDAY_STATIONS = ["ER", "S", "10F", "OPD", "助", "生化", "OPD2", "CBC"]
WEEKEND_STATIONS = ["ER", "S", "10F", "生化", "CBC"]
FULL_STATIONS = ["ER", "S", "10F", "OPD", "助", "生化", "OPD2", "CBC"]
NEW_STAFF_STATIONS = ["ER", "S", "生化", "助", "CBC", "OPD", "OPD2"]
MENTOR_TRAIN_STATIONS = ["生化", "CBC"]
SEVEN_FULL = ["興", "倢", "萍", "偉", "鳳", "儀", "庭"]
STREAK_EXCLUDE = {"霈", "菲"}

SEVEN_TARGET_STATIONS = ["ER", "S", "10F", "OPD", "助", "生化", "CBC"]
LING_TARGET_STATIONS = ["ER", "S", "OPD", "OPD2"]

BASE_ALLOWED_MAP = {
    "興": set(FULL_STATIONS),
    "倢": set(FULL_STATIONS),
    "萍": set(FULL_STATIONS),
    "偉": set(FULL_STATIONS),
    "鳳": set(FULL_STATIONS),
    "儀": set(FULL_STATIONS),
    "庭": set(FULL_STATIONS),
    "靈": {"ER", "S", "OPD", "OPD2"},
    "叡": {"ER", "S", "OPD", "生化", "OPD2"},
    "菲": {"OPD"},
    "霈": {"ER", "S", "OPD", "助", "生化", "OPD2", "CBC"},
}

with st.sidebar:
    st.header("排班規則參數")
    year_val = st.number_input("排班年份", min_value=2025, max_value=2035, value=2027, step=1)
    month_val = st.number_input("排班月份", min_value=1, max_value=12, value=2, step=1)
    max_consec_work = st.number_input("最長連續上班天數", min_value=1, max_value=12, value=12)
    max_opd_per_day = st.number_input("平日每日 OPD 上限（含菲）", min_value=1, max_value=5, value=3)
    fairness_delta = st.number_input("站點次數公平誤差（±次）", min_value=0, max_value=5, value=1)
    streak_weight = st.slider("同站 2–5 天（最佳 3–4 天）權重", min_value=0, max_value=200, value=60)

    st.divider()
    st.subheader("既有師徒綁定（倢 × 霈）")
    mentor_bonus = st.slider("同日上班且霈上「助」時，倢綁定「CBC」獎勵", min_value=0, max_value=1000, value=500)
    mentor_strict = st.checkbox("強制綁定（倢 × 霈）", value=False)

    st.divider()
    st.subheader("新進師徒綁定（生化 / CBC）")
    new_mentor_bonus = st.slider("同日上班且老師排到綁定站時，學生跟隨獎勵", min_value=0, max_value=1000, value=450)
    new_mentor_strict = st.checkbox("強制綁定（新進師徒）", value=False)

    st.divider()
    range_mode = st.radio(
        "月度目標區間模式",
        ["軟目標（盡量落在區間內，避免無解）", "硬限制（嚴格落在區間內）"],
        index=0,
    )
    range_weight = st.slider("區間偏離懲罰權重（軟目標時有效）", min_value=50, max_value=500, value=250)
    soft_demand = st.checkbox("人力不足時允許缺站（軟限制，避免無解）", value=True)
    solver_sec = st.slider("求解時間上限（秒）", min_value=5, max_value=120, value=35)
    extra_holidays = st.text_input("額外國定假日（日期逗號分隔，若灰底已標可留空）", value="")

extra_holiday_set = {
    int(x.strip()) for x in extra_holidays.split(",") if x.strip().isdigit()
}

# === 新增人員能力設定表 ===
st.subheader("A. 新增人員設定（名稱需與預排班表一致；轉調人員不需處理，程式會自動忽略）")
init_new_staff = pd.DataFrame(
    [
        {
            "人員名稱": "",
            "ER": False,
            "S": False,
            "生化": True,
            "助": False,
            "CBC": True,
            "OPD": False,
            "OPD2": False,
            "排除連續天數軟限制": True,
        }
    ]
)
edited_new_staff = st.data_editor(
    init_new_staff,
    use_container_width=True,
    num_rows="dynamic",
    column_config={
        "人員名稱": st.column_config.TextColumn("人員名稱"),
        **{k: st.column_config.CheckboxColumn(k) for k in NEW_STAFF_STATIONS},
        "排除連續天數軟限制": st.column_config.CheckboxColumn("排除連續天數軟限制"),
    },
    key="new_staff_table",
)

def collect_new_staff_config():
    cfg = {}
    exclude_set = set()
    for _, row in edited_new_staff.iterrows():
        name = str(row.get("人員名稱") or "").strip()
        if not name:
            continue
        allowed = {k for k in NEW_STAFF_STATIONS if bool(row.get(k, False))}
        cfg[name] = allowed
        if bool(row.get("排除連續天數軟限制", True)):
            exclude_set.add(name)
    return cfg, exclude_set

new_staff_cfg, new_staff_streak_exclude = collect_new_staff_config()
all_known_names = list(dict.fromkeys(DEFAULT_STAFF_ORDER + list(new_staff_cfg.keys())))
senior_candidates = [n for n in DEFAULT_STAFF_ORDER if n != "菲"]

# === 新進人員專屬老師與 生化/CBC 綁定設定表 ===
st.subheader("B. 新進師徒綁定設定（指定專屬老師與「生化 / CBC」訓練綁定）")
init_pairings = pd.DataFrame(
    [
        {
            "新進人員": list(new_staff_cfg.keys())[0] if new_staff_cfg else "",
            "專屬老師": "倢",
            "綁定生化": True,
            "綁定CBC": True,
        }
    ]
)
edited_pairings = st.data_editor(
    init_pairings,
    use_container_width=True,
    num_rows="dynamic",
    column_config={
        "新進人員": st.column_config.SelectboxColumn(
            "新進人員",
            options=list(new_staff_cfg.keys()) if new_staff_cfg else [""],
        ),
        "專屬老師": st.column_config.SelectboxColumn("專屬老師", options=senior_candidates),
        "綁定生化": st.column_config.CheckboxColumn("綁定生化"),
        "綁定CBC": st.column_config.CheckboxColumn("綁定CBC"),
    },
    key="mentor_pairings_table",
)

def collect_mentor_pairings():
    pairings = []
    for _, row in edited_pairings.iterrows():
        student = str(row.get("新進人員") or "").strip()
        mentor = str(row.get("專屬老師") or "").strip()
        bind_bio = bool(row.get("綁定生化", False))
        bind_cbc = bool(row.get("綁定CBC", False))
        if student and mentor and (bind_bio or bind_cbc):
            stations = []
            if bind_bio:
                stations.append("生化")
            if bind_cbc:
                stations.append("CBC")
            pairings.append((mentor, student, stations))
    return pairings

def is_gray_fill(cell) -> bool:
    fill = cell.fill
    if not fill or fill.fill_type not in ("solid", "darkGray", "mediumGray", "lightGray"):
        return False
    fg = fill.fgColor
    if fg is None or fg.type == "auto":
        return False
    if fg.type == "rgb" and fg.rgb:
        rgb = fg.rgb[-6:].upper()
        if rgb in ("FFFFFF", "000000"):
            return False
        r, g, b = int(rgb[0:2], 16), int(rgb[2:4], 16), int(rgb[4:6], 16)
        if max(r, g, b) - min(r, g, b) <= 25 and 120 <= r <= 240:
            return True
    if fg.type == "indexed" and fg.indexed in (22, 23, 55, 56):
        return True
    if fg.type == "theme" and fg.theme in (0, 1, 2) and fg.tint is not None and fg.tint < -0.05:
        return True
    return False

def normalize_station_code(raw_val: str):
    txt = raw_val.strip()
    if not txt:
        return None
    upper = txt.upper()
    if upper in FULL_STATIONS:
        return upper
    if txt in FULL_STATIONS:
        return txt
    return None

def get_month_days(y: int, m: int) -> int:
    if m == 12:
        return (date(y + 1, 1, 1) - date(y, 12, 1)).days
    return (date(y, m + 1, 1) - date(y, m, 1)).days

def parse_workbook(file_bytes: bytes, active_names_hint: list, max_day: int):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes))
    ws = wb.active

    day_cols = {}
    for row_idx in range(1, 5):
        found = {}
        for col in range(1, ws.max_column + 1):
            val = ws.cell(row_idx, col).value
            if isinstance(val, (int, float)) and 1 <= int(val) <= max_day:
                found[int(val)] = col
            elif isinstance(val, str) and val.strip().isdigit():
                v = int(val.strip())
                if 1 <= v <= max_day:
                    found[v] = col
        if len(found) >= 27:
            day_cols = found
            break

    # 只抓取實際出現在預排班表中的人員（轉調人員不在表中會自動忽略）
    staff_a_row = {}
    active_staff = []
    for r in range(1, ws.max_row + 1):
        name = ws.cell(r, 1).value
        if isinstance(name, str):
            name = name.strip()
            if name in active_names_hint and name not in staff_a_row:
                for rr in range(r, min(r + 6, ws.max_row + 1)):
                    vals = [str(ws.cell(rr, c).value or "").strip() for c in day_cols.values()]
                    if "A" in vals:
                        staff_a_row[name] = rr
                        active_staff.append(name)
                        break

    days = sorted(day_cols.keys()) if day_cols else list(range(1, max_day + 1))

    is_holiday = {}
    for d in days:
        dt = date(int(year_val), int(month_val), d)
        weekend = dt.weekday() >= 5
        gray_detected = False
        c = day_cols.get(d)
        if c and staff_a_row:
            gray_votes = sum(1 for r in staff_a_row.values() if is_gray_fill(ws.cell(r, c)))
            if gray_votes >= max(1, len(staff_a_row) // 2):
                gray_detected = True
        is_holiday[d] = weekend or gray_detected or (d in extra_holiday_set)

    to_fill = {s: {d: False for d in days} for s in active_staff}
    fixed_station = {s: {d: None for d in days} for s in active_staff}
    preassigned_count = 0
    conflicts = []

    for s in active_staff:
        r = staff_a_row[s]
        for d in days:
            c = day_cols.get(d)
            if not c:
                continue
            a_val = str(ws.cell(r, c).value or "").strip()
            sub_val = str(ws.cell(r + 1, c).value or "").strip()
            station_code = normalize_station_code(sub_val)

            if station_code is not None:
                fixed_station[s][d] = station_code
                preassigned_count += 1
                if is_holiday[d] and station_code in ("OPD", "OPD2"):
                    conflicts.append(f"{month_val}/{d} {s} 預排 {station_code}（但當日為灰底假日/無門診）")
            elif a_val == "A":
                if sub_val == "":
                    if s == "菲":
                        continue
                    to_fill[s][d] = True
                else:
                    fixed_station[s][d] = sub_val
                    preassigned_count += 1

    for d in days:
        seen = {}
        for s in active_staff:
            k = fixed_station[s][d]
            if k and k != "OPD":
                if k in seen:
                    conflicts.append(f"{month_val}/{d} 崗位 {k} 同時被 {seen[k]} 與 {s} 人工預排")
                else:
                    seen[k] = s

    return wb, ws, day_cols, days, active_staff, staff_a_row, is_holiday, to_fill, fixed_station, preassigned_count, conflicts

# === 1. 新人訓練 / 指定保留位置（含 CBC） ===
st.subheader("1. 保留位置（新人訓練指定指派，含 CBC，空白列會自動忽略）")
init_reserved = pd.DataFrame(
    [
        {"人員": "霈", "日期": None, "工作位": None},
        {"人員": "倢", "日期": None, "工作位": None},
    ]
)
edited_reserved = st.data_editor(
    init_reserved,
    use_container_width=True,
    num_rows="dynamic",
    column_config={
        "人員": st.column_config.SelectboxColumn("人員", options=all_known_names),
        "日期": st.column_config.NumberColumn("日期", min_value=1, max_value=31, step=1),
        "工作位": st.column_config.SelectboxColumn("工作位", options=FULL_STATIONS),
    },
    key="reserved_slots",
)

def collect_reserved_slots():
    reserved = {}
    for _, row in edited_reserved.iterrows():
        s = str(row.get("人員") or "").strip()
        d = row.get("日期")
        k = str(row.get("工作位") or "").strip()
        if s in all_known_names and pd.notna(d) and k in FULL_STATIONS:
            reserved[(s, int(d))] = k
    return reserved

# === 2. 各人員該月崗位目標區間（Min ~ Max，含 CBC） ===
st.subheader("2. 各人員該月崗位目標區間（Min ~ Max，留白代表不限該側）")

def build_range_df(staff_list, station_list):
    cols = {}
    for k in station_list:
        cols[f"{k}_min"] = [None] * len(staff_list)
        cols[f"{k}_max"] = [None] * len(staff_list)
    df = pd.DataFrame(cols, index=staff_list)
    df.index.name = "人員"
    return df

col1, col2 = st.columns([2, 1])

with col1:
    st.markdown("**興、倢、萍、偉、鳳、儀、庭（ER / S / 10F / OPD / 助 / 生化 / CBC）**")
    seven_df = build_range_df(SEVEN_FULL, SEVEN_TARGET_STATIONS)
    edited_seven = st.data_editor(
        seven_df,
        use_container_width=True,
        num_rows="fixed",
        column_config={
            col: st.column_config.NumberColumn(col, min_value=0, max_value=31, step=1)
            for col in seven_df.columns
        },
        key="seven_ranges",
    )

with col2:
    st.markdown("**靈（ER / S / OPD / OPD2）**")
    ling_df = build_range_df(["靈"], LING_TARGET_STATIONS)
    edited_ling = st.data_editor(
        ling_df,
        use_container_width=True,
        num_rows="fixed",
        column_config={
            col: st.column_config.NumberColumn(col, min_value=0, max_value=31, step=1)
            for col in ling_df.columns
        },
        key="ling_ranges",
    )

def collect_range_targets():
    ranges = {}
    for s in SEVEN_FULL:
        for k in SEVEN_TARGET_STATIONS:
            mn = edited_seven.loc[s, f"{k}_min"]
            mx = edited_seven.loc[s, f"{k}_max"]
            if pd.notna(mn) or pd.notna(mx):
                ranges[(s, k)] = (
                    int(mn) if pd.notna(mn) else None,
                    int(mx) if pd.notna(mx) else None,
                )
    for k in LING_TARGET_STATIONS:
        mn = edited_ling.loc["靈", f"{k}_min"]
        mx = edited_ling.loc["靈", f"{k}_max"]
        if pd.notna(mn) or pd.notna(mx):
            ranges[("靈", k)] = (
                int(mn) if pd.notna(mn) else None,
                int(mx) if pd.notna(mx) else None,
            )
    return ranges

uploaded = st.file_uploader("上傳預排班表（.xlsx）", type=["xlsx"])

if uploaded is not None:
    max_day = get_month_days(int(year_val), int(month_val))
    (
        wb,
        ws,
        day_cols,
        days,
        active_staff,
        staff_a_row,
        is_holiday,
        to_fill,
        fixed_station,
        preassigned_count,
        conflicts,
    ) = parse_workbook(uploaded.getvalue(), all_known_names, max_day)

    missing_default = [s for s in DEFAULT_STAFF_ORDER if s not in active_staff]
    holiday_list = [d for d in days if is_holiday[d]]
    st.info(
        f"已辨識在籍人員 {len(active_staff)} 位：{active_staff}｜"
        f"已自動忽略未出現/轉調人員：{missing_default or '無'}｜"
        f"假日/灰底 {len(holiday_list)} 天｜已鎖定人工預排 {preassigned_count} 格"
    )
    if conflicts:
        st.warning("偵測到人工預排潛在衝突：\n- " + "\n- ".join(conflicts))

    if st.button("執行 OR-Tools 排班", type="primary"):
        reserved_slots = collect_reserved_slots()
        range_targets = collect_range_targets()
        mentor_pairings = collect_mentor_pairings()

        # 建立每位在籍人員的可勝任崗位對照
        allowed_map = {}
        for s in active_staff:
            if s in BASE_ALLOWED_MAP:
                allowed_map[s] = set(BASE_ALLOWED_MAP[s])
            elif s in new_staff_cfg:
                allowed_map[s] = set(new_staff_cfg[s])
            else:
                allowed_map[s] = set(FULL_STATIONS)

        model = cp_model.CpModel()
        x = {}
        for s in active_staff:
            for d in days:
                hol = is_holiday[d]
                stations_today = WEEKEND_STATIONS if hol else WEEKDAY_STATIONS
                fix = fixed_station[s][d]
                res_k = reserved_slots.get((s, d))

                for k in FULL_STATIONS:
                    var = model.NewBoolVar(f"x_{s}_{d}_{k}")
                    x[s, d, k] = var

                    if fix is not None:
                        model.Add(var == (1 if k == fix else 0))
                    elif res_k is not None:
                        model.Add(var == (1 if k == res_k else 0))
                    elif not to_fill[s][d]:
                        model.Add(var == 0)
                    else:
                        allowed = (k in allowed_map[s]) and (k in stations_today)
                        if s == "霈" and k == "CBC" and not hol:
                            allowed = False
                        if not allowed:
                            model.Add(var == 0)

                model.Add(sum(x[s, d, k] for k in FULL_STATIONS) <= 1)

        # 每日各站需求（人工已預排直接計入）
        missing_penalties = []
        for d in days:
            hol = is_holiday[d]
            req_stations = WEEKEND_STATIONS if hol else WEEKDAY_STATIONS
            fixed_today = [fixed_station[s][d] for s in active_staff if fixed_station[s][d]]
            for k in FULL_STATIONS:
                total_k = sum(x[s, d, k] for s in active_staff)
                if k == "OPD":
                    if not hol:
                        if soft_demand:
                            miss = model.NewIntVar(0, 1, f"miss_opd_{d}")
                            model.Add(total_k + miss >= 1)
                            missing_penalties.append(1000 * miss)
                        else:
                            model.Add(total_k >= 1)
                        effective_max_opd = max(int(max_opd_per_day), fixed_today.count("OPD"))
                        model.Add(total_k <= effective_max_opd)
                    elif "OPD" not in fixed_today:
                        model.Add(total_k == 0)
                elif k in req_stations:
                    if soft_demand:
                        short = model.NewIntVar(0, 1, f"short_{d}_{k}")
                        model.Add(total_k + short == 1)
                        missing_penalties.append(1000 * short)
                    else:
                        model.Add(total_k == 1)
                elif k not in fixed_today:
                    model.Add(total_k == 0)

        # 變形彈性工時：最長連續上班天數
        for s in active_staff:
            for i in range(len(days) - int(max_consec_work)):
                window = [
                    sum(x[s, days[j], k] for k in FULL_STATIONS)
                    for j in range(i, i + int(max_consec_work) + 1)
                ]
                model.Add(sum(window) <= int(max_consec_work))

        obj = list(missing_penalties)

        # 霈優先：平日「助」、灰底假日「CBC」
        if "霈" in active_staff:
            for d in days:
                if not is_holiday[d] and to_fill["霈"][d]:
                    obj.append(-200 * x["霈", d, "助"])
                if is_holiday[d] and to_fill["霈"][d]:
                    obj.append(-200 * x["霈", d, "CBC"])

        # 既有師徒綁定：倢與霈同日上班且霈上「助」時，倢綁定「CBC」
        if "倢" in active_staff and "霈" in active_staff:
            for d in days:
                pei_zhu = x["霈", d, "助"]
                chie_cbc = x["倢", d, "CBC"]
                both_work = model.NewBoolVar(f"both_work_{d}")
                pei_work = sum(x["霈", d, k] for k in FULL_STATIONS)
                chie_work = sum(x["倢", d, k] for k in FULL_STATIONS)
                model.Add(both_work <= pei_work)
                model.Add(both_work <= chie_work)
                model.Add(both_work >= pei_work + chie_work - 1)

                pair_active = model.NewBoolVar(f"pair_pei_zhu_chie_cbc_{d}")
                model.Add(pair_active <= both_work)
                model.Add(pair_active <= pei_zhu)
                model.Add(pair_active <= chie_cbc)
                model.Add(pair_active >= both_work + pei_zhu + chie_cbc - 2)

                if mentor_strict:
                    cond_var = model.NewBoolVar(f"cond_mentor_{d}")
                    model.Add(cond_var <= both_work)
                    model.Add(cond_var <= pei_zhu)
                    model.Add(cond_var >= both_work + pei_zhu - 1)
                    model.Add(chie_cbc >= cond_var)
                else:
                    obj.append(-int(mentor_bonus) * pair_active)

        # 新進師徒綁定：同日上班且老師排到綁定崗位（生化/CBC）時，學生跟隨同崗位
        for idx_p, (mentor, student, bind_stations) in enumerate(mentor_pairings):
            if mentor not in active_staff or student not in active_staff:
                continue
            for d in days:
                m_work = sum(x[mentor, d, k] for k in FULL_STATIONS)
                s_work = sum(x[student, d, k] for k in FULL_STATIONS)
                both_ms = model.NewBoolVar(f"both_ms_{idx_p}_{d}")
                model.Add(both_ms <= m_work)
                model.Add(both_ms <= s_work)
                model.Add(both_ms >= m_work + s_work - 1)

                for stn in bind_stations:
                    if stn not in allowed_map[student]:
                        continue
                    pair_v = model.NewBoolVar(f"pair_ms_{idx_p}_{d}_{stn}")
                    model.Add(pair_v <= both_ms)
                    model.Add(pair_v <= x[mentor, d, stn])
                    model.Add(pair_v <= x[student, d, stn])
                    model.Add(pair_v >= both_ms + x[mentor, d, stn] + x[student, d, stn] - 2)

                    if new_mentor_strict:
                        cond_ms = model.NewBoolVar(f"cond_ms_{idx_p}_{d}_{stn}")
                        model.Add(cond_ms <= both_ms)
                        model.Add(cond_ms <= x[mentor, d, stn])
                        model.Add(cond_ms >= both_ms + x[mentor, d, stn] - 1)
                        model.Add(x[student, d, stn] >= cond_ms)
                    else:
                        obj.append(-int(new_mentor_bonus) * pair_v)

        # 月度崗位目標區間（Min ~ Max）
        strict_range = range_mode.startswith("硬限制")
        for (s, k), (mn, mx) in range_targets.items():
            if s not in active_staff:
                continue
            cnt_var = sum(x[s, d, k] for d in days)
            if strict_range:
                if mn is not None:
                    model.Add(cnt_var >= mn)
                if mx is not None:
                    model.Add(cnt_var <= mx)
            else:
                if mn is not None:
                    under = model.NewIntVar(0, max_day, f"under_r_{s}_{k}")
                    model.Add(under >= mn - cnt_var)
                    obj.append(int(range_weight) * under)
                if mx is not None:
                    over = model.NewIntVar(0, max_day, f"over_r_{s}_{k}")
                    model.Add(over >= cnt_var - mx)
                    obj.append(int(range_weight) * over)

        # 仍在籍的 7 位全能人員各站次數平均與 ±delta
        active_seven = [s for s in SEVEN_FULL if s in active_staff]
        if active_seven:
            for k in FULL_STATIONS:
                counts = [sum(x[s, d, k] for d in days) for s in active_seven]
                if k == "OPD":
                    est_total = sum(0 if is_holiday[d] else 1 for d in days)
                else:
                    est_total = sum(
                        1 for d in days if k in (WEEKEND_STATIONS if is_holiday[d] else WEEKDAY_STATIONS)
                    )
                avg_floor = est_total // len(active_seven)
                low = max(0, avg_floor - int(fairness_delta))
                high = avg_floor + 1 + int(fairness_delta)
                for idx, s in enumerate(active_seven):
                    if (s, k) in range_targets:
                        continue
                    over = model.NewIntVar(0, max_day, f"over_{s}_{k}")
                    under = model.NewIntVar(0, max_day, f"under_{s}_{k}")
                    model.Add(counts[idx] - high <= over)
                    model.Add(low - counts[idx] <= under)
                    obj.append(20 * (over + under))

        # 同站連續天數軟限制（排除 霈、菲 與勾選排除的新進人員）
        streak_staff = [s for s in active_staff if s not in STREAK_EXCLUDE and s not in new_staff_streak_exclude]
        if streak_weight > 0 and len(days) >= 2:
            for s in streak_staff:
                for k in FULL_STATIONS:
                    starts = {}
                    for idx_d, d in enumerate(days):
                        st_var = model.NewBoolVar(f"st_{s}_{d}_{k}")
                        if idx_d == 0:
                            model.Add(st_var == x[s, d, k])
                        else:
                            prev_d = days[idx_d - 1]
                            model.Add(st_var >= x[s, d, k] - x[s, prev_d, k])
                            model.Add(st_var <= x[s, d, k])
                            model.Add(st_var <= 1 - x[s, prev_d, k] + st_var)
                        starts[d] = st_var

                    for idx_d, d in enumerate(days):
                        seg_window = days[idx_d : min(len(days), idx_d + 6)]
                        seg_len = sum(x[s, t, k] for t in seg_window)
                        short_1 = model.NewBoolVar(f"short1_{s}_{d}_{k}")
                        short_2 = model.NewBoolVar(f"short2_{s}_{d}_{k}")

                        if idx_d + 1 < len(days):
                            model.Add(short_1 >= starts[d] - x[s, days[idx_d + 1], k])
                            obj.append(int(streak_weight * 2.5) * short_1)
                        if idx_d + 2 < len(days):
                            model.Add(short_2 >= starts[d] + x[s, days[idx_d + 1], k] - x[s, days[idx_d + 2], k] - 1)
                            obj.append(int(streak_weight * 0.6) * short_2)
                        if idx_d + 5 < len(days):
                            over_5 = model.NewIntVar(0, 6, f"over5_{s}_{d}_{k}")
                            model.Add(over_5 >= seg_len - 5 - max_day * (1 - starts[d]))
                            obj.append(int(streak_weight * 1.2) * over_5)

        model.Minimize(sum(obj))

        solver = cp_model.CpSolver()
        solver.parameters.max_time_in_seconds = float(solver_sec)
        status = solver.Solve(model)

        if status in (cp_model.OPTIMAL, cp_model.FEASIBLE):
            st.success(
                f"排班完成（狀態：{solver.StatusName(status)}）｜"
                f"在籍 {len(active_staff)} 人｜人工鎖定 {preassigned_count} 格｜新進人員 {len(new_staff_cfg)} 位"
            )

            station_counts = {s: {k: 0 for k in FULL_STATIONS} for s in active_staff}
            streak_records = []
            preview_rows = []
            pair_hits = []

            for d in days:
                rec = {"日期": f"{month_val}/{d}", "屬性": "假日" if is_holiday[d] else "平日"}
                c = day_cols.get(d)
                day_assign = {}
                for s in active_staff:
                    assigned = ""
                    for k in FULL_STATIONS:
                        if solver.Value(x[s, d, k]) == 1:
                            assigned = k
                            station_counts[s][k] += 1
                            break
                    day_assign[s] = assigned
                    if s in staff_a_row and c and to_fill[s][d] and assigned:
                        ws.cell(staff_a_row[s] + 1, c).value = assigned
                    rec[s] = assigned if assigned else (fixed_station[s][d] or "")
                preview_rows.append(rec)

                for mentor, student, bind_stations in mentor_pairings:
                    m_k = day_assign.get(mentor, "")
                    s_k = day_assign.get(student, "")
                    if m_k in bind_stations and s_k == m_k:
                        pair_hits.append(f"{month_val}/{d}({mentor}→{student}:{m_k})")

            if pair_hits:
                st.caption(f"新進師徒同崗位命中：{', '.join(pair_hits)}")

            for s in streak_staff:
                runs = []
                prev_k, cur_len = None, 0
                for d in days:
                    k = ""
                    for cand in FULL_STATIONS:
                        if solver.Value(x[s, d, cand]) == 1:
                            k = cand
                            break
                    if k and k == prev_k:
                        cur_len += 1
                    else:
                        if prev_k:
                            runs.append(cur_len)
                        prev_k = k
                        cur_len = 1 if k else 0
                if prev_k:
                    runs.append(cur_len)
                streak_records.append({
                    "人員": s,
                    "總段數": len(runs),
                    "1天段": sum(1 for r in runs if r == 1),
                    "2天段": sum(1 for r in runs if r == 2),
                    "3-4天段(最佳)": sum(1 for r in runs if r in (3, 4)),
                    "5天段": sum(1 for r in runs if r == 5),
                    ">5天段": sum(1 for r in runs if r > 5),
                })

            stats_df = pd.DataFrame.from_dict(station_counts, orient="index")
            stats_df.index.name = "人員"
            stats_df["合計"] = stats_df.sum(axis=1)
            streak_df = pd.DataFrame(streak_records)

            if "站點統計" in wb.sheetnames:
                del wb["站點統計"]
            ws_stat = wb.create_sheet("站點統計")
            ws_stat.append(["人員"] + FULL_STATIONS + ["合計"])
            for s in active_staff:
                ws_stat.append([s] + [station_counts[s][k] for k in FULL_STATIONS] + [sum(station_counts[s].values())])

            if streak_records:
                if "同站連續統計" in wb.sheetnames:
                    del wb["同站連續統計"]
                ws_str = wb.create_sheet("同站連續統計")
                ws_str.append(list(streak_df.columns))
                for _, row in streak_df.iterrows():
                    ws_str.append(list(row.values))

            st.subheader("排班結果預覽")
            st.dataframe(pd.DataFrame(preview_rows), use_container_width=True)

            st.subheader("各站次數統計")
            st.dataframe(stats_df, use_container_width=True)

            if streak_records:
                st.subheader("同站連續天數統計")
                st.dataframe(streak_df, use_container_width=True)

            out = io.BytesIO()
            wb.save(out)
            out.seek(0)

            st.download_button(
                "下載已回填排班表（保留原格式 .xlsx）",
                data=out,
                file_name=f"{year_val}_{int(month_val):02d}_夜班組_已排班.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        else:
            st.error("目前條件無解（INFEASIBLE）。建議取消強制綁定、改回軟目標或勾選允許缺站。")
