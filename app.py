import io
from datetime import date
import openpyxl
import pandas as pd
import streamlit as st
from ortools.sat.python import cp_model

st.set_page_config(page_title="2027年1月 小夜班排班工具", layout="wide")
st.title("2027年1月 小夜班排班工具（OR-Tools）")
st.caption("人工已預排的「A」下方工作位完全鎖定不動，AI 自動補齊其餘欠缺崗位並回填原 Excel。")

STAFF_ORDER = ["興", "倢", "萍", "叡", "偉", "鳳", "靈", "霈", "儀", "庭", "菲"]
WEEKDAY_STATIONS = ["ER", "S", "10F", "OPD", "助", "生化", "OPD2", "CBC"]
WEEKEND_STATIONS = ["ER", "S", "10F", "生化", "CBC"]
FULL_STATIONS = ["ER", "S", "10F", "OPD", "助", "生化", "OPD2", "CBC"]
SEVEN_FULL = ["興", "倢", "萍", "偉", "鳳", "儀", "庭"]
STREAK_STAFF = [s for s in STAFF_ORDER if s not in ("霈", "菲")]

SEVEN_TARGET_STATIONS = ["ER", "S", "10F", "OPD", "助", "生化", "CBC"]
LING_TARGET_STATIONS = ["ER", "S", "OPD", "OPD2"]

ALLOWED_MAP = {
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
    max_consec_work = st.number_input("最長連續上班天數", min_value=1, max_value=12, value=12)
    max_opd_per_day = st.number_input("平日每日 OPD 上限（含菲）", min_value=1, max_value=5, value=3)
    fairness_delta = st.number_input("站點次數公平誤差（±次）", min_value=0, max_value=5, value=1)
    streak_weight = st.slider("同站 2–5 天（最佳 3–4 天）權重", min_value=0, max_value=200, value=60)

    st.divider()
    st.subheader("師徒綁定設定（倢 × 霈）")
    mentor_bonus = st.slider("同日上班且霈上「助」時，倢綁定「CBC」獎勵", min_value=0, max_value=1000, value=500)
    mentor_strict = st.checkbox("強制綁定（若當天可行必排 CBC，可能增加無解風險）", value=False)

    st.divider()
    range_mode = st.radio(
        "月度目標區間模式",
        ["軟目標（盡量落在區間內，避免無解）", "硬限制（嚴格落在區間內）"],
        index=0,
    )
    range_weight = st.slider("區間偏離懲罰權重（軟目標時有效）", min_value=50, max_value=500, value=250)
    soft_demand = st.checkbox("人力不足時允許缺站（軟限制，避免無解）", value=True)
    solver_sec = st.slider("求解時間上限（秒）", min_value=5, max_value=120, value=35)
    extra_holidays = st.text_input("額外國定假日（逗號分隔，若灰底已標可留空）", value="")

extra_holiday_set = {
    int(x.strip()) for x in extra_holidays.split(",") if x.strip().isdigit()
}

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

def parse_workbook(file_bytes: bytes):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes))
    ws = wb.active

    day_cols = {}
    for row_idx in range(1, 5):
        found = {}
        for col in range(1, ws.max_column + 1):
            val = ws.cell(row_idx, col).value
            if isinstance(val, (int, float)) and 1 <= int(val) <= 31:
                found[int(val)] = col
            elif isinstance(val, str) and val.strip().isdigit():
                v = int(val.strip())
                if 1 <= v <= 31:
                    found[v] = col
        if len(found) >= 28:
            day_cols = found
            break

    staff_a_row = {}
    for r in range(1, ws.max_row + 1):
        name = ws.cell(r, 1).value
        if isinstance(name, str):
            name = name.strip()
            if name in STAFF_ORDER:
                for rr in range(r, min(r + 6, ws.max_row + 1)):
                    vals = [str(ws.cell(rr, c).value or "").strip() for c in day_cols.values()]
                    if "A" in vals:
                        staff_a_row[name] = rr
                        break

    is_holiday = {}
    for d in range(1, 32):
        dt = date(2027, 1, d)
        weekend = dt.weekday() >= 5
        gray_detected = False
        c = day_cols.get(d)
        if c:
            gray_votes = sum(1 for r in staff_a_row.values() if is_gray_fill(ws.cell(r, c)))
            if gray_votes >= max(1, len(staff_a_row) // 2):
                gray_detected = True
        is_holiday[d] = weekend or gray_detected or (d in extra_holiday_set)

    to_fill = {s: {d: False for d in range(1, 32)} for s in STAFF_ORDER}
    fixed_station = {s: {d: None for d in range(1, 32)} for s in STAFF_ORDER}
    preassigned_count = 0
    conflicts = []

    for s in STAFF_ORDER:
        if s not in staff_a_row:
            continue
        r = staff_a_row[s]
        for d in range(1, 32):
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
                    conflicts.append(f"1/{d} {s} 預排 {station_code}（但當日為灰底假日/無門診）")
            elif a_val == "A":
                if sub_val == "":
                    if s == "菲":
                        continue
                    to_fill[s][d] = True
                else:
                    fixed_station[s][d] = sub_val
                    preassigned_count += 1

    for d in range(1, 32):
        seen = {}
        for s in STAFF_ORDER:
            k = fixed_station[s][d]
            if k and k != "OPD":
                if k in seen:
                    conflicts.append(f"1/{d} 崗位 {k} 同時被 {seen[k]} 與 {s} 人工預排")
                else:
                    seen[k] = s

    return wb, ws, day_cols, staff_a_row, is_holiday, to_fill, fixed_station, preassigned_count, conflicts

# === 1. 新人訓練 / 指定保留位置（含 CBC） ===
st.subheader("1. 保留位置（新人訓練指定指派，含 CBC，空白列會自動忽略）")
init_reserved = pd.DataFrame(
    [
        {"人員": "霈", "日期(1-31)": None, "工作位": None},
        {"人員": "倢", "日期(1-31)": None, "工作位": None},
        {"人員": "興", "日期(1-31)": None, "工作位": None},
    ]
)
edited_reserved = st.data_editor(
    init_reserved,
    use_container_width=True,
    num_rows="dynamic",
    column_config={
        "人員": st.column_config.SelectboxColumn("人員", options=STAFF_ORDER),
        "日期(1-31)": st.column_config.NumberColumn("日期(1-31)", min_value=1, max_value=31, step=1),
        "工作位": st.column_config.SelectboxColumn("工作位", options=FULL_STATIONS),
    },
    key="reserved_slots",
)

def collect_reserved_slots():
    reserved = {}
    for _, row in edited_reserved.iterrows():
        s = row.get("人員")
        d = row.get("日期(1-31)")
        k = row.get("工作位")
        if s in STAFF_ORDER and pd.notna(d) and k in FULL_STATIONS:
            reserved[(str(s), int(d))] = str(k)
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

uploaded = st.file_uploader("上傳 2027年1月 預排班表（.xlsx）", type=["xlsx"])

if uploaded is not None:
    raw_bytes = uploaded.getvalue()
    (
        wb,
        ws,
        day_cols,
        staff_a_row,
        is_holiday,
        to_fill,
        fixed_station,
        preassigned_count,
        conflicts,
    ) = parse_workbook(raw_bytes)
    holiday_list = [d for d in range(1, 32) if is_holiday[d]]
    st.info(
        f"已辨識 {len(staff_a_row)}/{len(STAFF_ORDER)} 位人員｜"
        f"假日/灰底 {len(holiday_list)} 天｜已鎖定人工預排 {preassigned_count} 格"
    )
    if conflicts:
        st.warning("偵測到人工預排潛在衝突（將盡量保留原值，但可能影響最佳化）：\n- " + "\n- ".join(conflicts))

    if st.button("執行 OR-Tools 排班", type="primary"):
        reserved_slots = collect_reserved_slots()
        range_targets = collect_range_targets()

        model = cp_model.CpModel()
        days = list(range(1, 32))

        x = {}
        for s in STAFF_ORDER:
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
                        allowed = (k in ALLOWED_MAP[s]) and (k in stations_today)
                        if s == "霈" and k == "CBC" and not hol:
                            allowed = False
                        if not allowed:
                            model.Add(var == 0)

                model.Add(sum(x[s, d, k] for k in FULL_STATIONS) <= 1)

        missing_penalties = []
        for d in days:
            hol = is_holiday[d]
            req_stations = WEEKEND_STATIONS if hol else WEEKDAY_STATIONS
            fixed_today = [fixed_station[s][d] for s in STAFF_ORDER if fixed_station[s][d]]
            for k in FULL_STATIONS:
                total_k = sum(x[s, d, k] for s in STAFF_ORDER)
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

        for s in STAFF_ORDER:
            for i in range(len(days) - int(max_consec_work)):
                window = [
                    sum(x[s, days[j], k] for k in FULL_STATIONS)
                    for j in range(i, i + int(max_consec_work) + 1)
                ]
                model.Add(sum(window) <= int(max_consec_work))

        obj = list(missing_penalties)

        for d in days:
            if not is_holiday[d] and to_fill["霈"][d]:
                obj.append(-200 * x["霈", d, "助"])
            if is_holiday[d] and to_fill["霈"][d]:
                obj.append(-200 * x["霈", d, "CBC"])

        for d in days:
            pei_zhu = x["霈", d, "助"]
            chie_cbc = x["倢", d, "CBC"]
            both_work = model.NewBoolVar(f"both_work_{d}")
            pei_
