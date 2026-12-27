import io
from datetime import date
import openpyxl
import pandas as pd
import streamlit as st
from ortools.sat.python import cp_model

st.set_page_config(page_title="2027年1月 小夜班排班工具", layout="wide")
st.title("2027年1月 小夜班排班工具（OR-Tools）")
st.caption("自動辨識灰底假日與空白欄位，回填原 Excel「A」下方；同站 2–5 天（最佳 3–4 天）以軟限制最佳化。")

STAFF_ORDER = ["興", "倢", "萍", "叡", "偉", "鳳", "靈", "霈", "儀", "庭", "菲"]
WEEKDAY_STATIONS = ["ER", "S", "10F", "OPD", "助", "生化", "OPD2", "CBC"]
WEEKEND_STATIONS = ["ER", "S", "10F", "生化", "CBC"]
FULL_STATIONS = ["ER", "S", "10F", "OPD", "助", "生化", "OPD2", "CBC"]
SEVEN_FULL = ["興", "倢", "萍", "偉", "鳳", "儀", "庭"]
STREAK_STAFF = [s for s in STAFF_ORDER if s not in ("霈", "菲")]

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
    soft_demand = st.checkbox("人力不足時允許缺站（軟限制，避免無解）", value=True)
    solver_sec = st.slider("求解時間上限（秒）", min_value=5, max_value=120, value=30)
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

            if a_val == "A":
                if sub_val == "":
                    if s == "菲":
                        continue
                    to_fill[s][d] = True
                else:
                    fixed_station[s][d] = sub_val

    return wb, ws, day_cols, staff_a_row, is_holiday, to_fill, fixed_station

uploaded = st.file_uploader("上傳 2027年1月 預排班表（.xlsx）", type=["xlsx"])

if uploaded is not None:
    raw_bytes = uploaded.getvalue()
    wb, ws, day_cols, staff_a_row, is_holiday, to_fill, fixed_station = parse_workbook(raw_bytes)
    holiday_list = [d for d in range(1, 32) if is_holiday[d]]
    st.info(
        f"已辨識 {len(staff_a_row)}/{len(STAFF_ORDER)} 位人員｜"
        f"偵測到假日/灰底共 {len(holiday_list)} 天：{holiday_list}"
    )

    if st.button("執行 OR-Tools 排班", type="primary"):
        model = cp_model.CpModel()
        days = list(range(1, 32))

        x = {}
        for s in STAFF_ORDER:
            for d in days:
                hol = is_holiday[d]
                stations_today = WEEKEND_STATIONS if hol else WEEKDAY_STATIONS
                fix = fixed_station[s][d]

                for k in FULL_STATIONS:
                    var = model.NewBoolVar(f"x_{s}_{d}_{k}")
                    x[s, d, k] = var

                    if fix is not None:
                        model.Add(var == (1 if k == fix else 0))
                    elif not to_fill[s][d]:
                        model.Add(var == 0)
                    else:
                        allowed = (k in ALLOWED_MAP[s]) and (k in stations_today)
                        if s == "霈" and k == "CBC" and not hol:
                            allowed = False
                        if not allowed:
                            model.Add(var == 0)

                model.Add(sum(x[s, d, k] for k in FULL_STATIONS) <= 1)

        # 每日各站需求
        missing_penalties = []
        for d in days:
            hol = is_holiday[d]
            req_stations = WEEKEND_STATIONS if hol else WEEKDAY_STATIONS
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
                        model.Add(total_k <= int(max_opd_per_day))
                    else:
                        model.Add(total_k == 0)
                elif k in req_stations:
                    if soft_demand:
                        short = model.NewIntVar(0, 1, f"short_{d}_{k}")
                        model.Add(total_k + short == 1)
                        missing_penalties.append(1000 * short)
                    else:
                        model.Add(total_k == 1)
                else:
                    model.Add(total_k == 0)

        # 變形彈性工時：最長連續上班天數
        for s in STAFF_ORDER:
            for i in range(len(days) - int(max_consec_work)):
                window = [
                    sum(x[s, days[j], k] for k in FULL_STATIONS)
                    for j in range(i, i + int(max_consec_work) + 1)
                ]
                model.Add(sum(window) <= int(max_consec_work))

        obj = list(missing_penalties)

        # 霈優先：平日「助」、灰底假日「CBC」
        for d in days:
            if not is_holiday[d] and to_fill["霈"][d]:
                obj.append(-200 * x["霈", d, "助"])
            if is_holiday[d] and to_fill["霈"][d]:
                obj.append(-200 * x["霈", d, "CBC"])

        # 7 位全能人員各站次數平均與 ±delta（用常數需求估算均值，避免 LinearExpr // int）
        for k in FULL_STATIONS:
            counts = [sum(x[s, d, k] for d in days) for s in SEVEN_FULL]
            if k == "OPD":
                est_total = sum(0 if is_holiday[d] else 1 for d in days)
            else:
                est_total = sum(
                    1 for d in days if k in (WEEKEND_STATIONS if is_holiday[d] else WEEKDAY_STATIONS)
                )
            avg_floor = est_total // len(SEVEN_FULL)
            low = max(0, avg_floor - int(fairness_delta))
            high = avg_floor + 1 + int(fairness_delta)
            for idx, s in enumerate(SEVEN_FULL):
                over = model.NewIntVar(0, 31, f"over_{s}_{k}")
                under = model.NewIntVar(0, 31, f"under_{s}_{k}")
                model.Add(counts[idx] - high <= over)
                model.Add(low - counts[idx] <= under)
                obj.append(20 * (over + under))

        # 同站連續天數軟限制（排除 霈 與 菲）：希望 2~5 天，最佳 3~4 天
        if streak_weight > 0:
            for s in STREAK_STAFF:
                for k in FULL_STATIONS:
                    # 偵測連續區間起點（d=1 或前一天不在 k）
                    starts = {}
                    for d in days:
                        st_var = model.NewBoolVar(f"st_{s}_{d}_{k}")
                        if d == 1:
                            model.Add(st_var == x[s, 1, k])
                        else:
                            # st_var >= x[s,d,k] - x[s,d-1,k]
                            model.Add(st_var >= x[s, d, k] - x[s, d - 1, k])
                            model.Add(st_var <= x[s, d, k])
                            model.Add(st_var <= 1 - x[s, d - 1, k] + st_var)
                        starts[d] = st_var

                    for d in days:
                        # 若 d 開始同站段，計算接下來最多 5 天的長度
                        seg_len = sum(
                            x[s, t, k] for t in range(d, min(31, d + 5) + 1)
                        )
                        # 只在 starts[d] == 1 時懲罰過短（1天）或過長（>5天）
                        short_1 = model.NewBoolVar(f"short1_{s}_{d}_{k}")
                        short_2 = model.NewBoolVar(f"short2_{s}_{d}_{k}")
                        long_6 = model.NewBoolVar(f"long6_{s}_{d}_{k}")

                        # 1 天段（d 開始且 d+1 不在 k）
                        if d < 31:
                            model.Add(short_1 >= starts[d] - x[s, d + 1, k])
                            obj.append(int(streak_weight * 2.5) * short_1)
                        # 2 天段（偏短，輕罰）
                        if d < 30:
                            model.Add(short_2 >= starts[d] + x[s, d + 1, k] - x[s, d + 2, k] - 1)
                            obj.append(int(streak_weight * 0.6) * short_2)
                        # 超過 5 天同站（偏長，懲罰）
                        if d <= 26:
                            over_5 = model.NewIntVar(0, 6, f"over5_{s}_{d}_{k}")
                            model.Add(over_5 >= seg_len - 5 - 31 * (1 - starts[d]))
                            obj.append(int(streak_weight * 1.2) * over_5)

        model.Minimize(sum(obj))

        solver = cp_model.CpSolver()
        solver.parameters.max_time_in_seconds = float(solver_sec)
        status = solver.Solve(model)

        if status in (cp_model.OPTIMAL, cp_model.FEASIBLE):
            st.success(f"排班完成（狀態：{solver.StatusName(status)}）")

            station_counts = {s: {k: 0 for k in FULL_STATIONS} for s in STAFF_ORDER}
            streak_records = []
            preview_rows = []

            for d in days:
                rec = {"日期": f"1/{d}", "屬性": "假日" if is_holiday[d] else "平日"}
                c = day_cols.get(d)
                for s in STAFF_ORDER:
                    assigned = ""
                    for k in FULL_STATIONS:
                        if solver.Value(x[s, d, k]) == 1:
                            assigned = k
                            station_counts[s][k] += 1
                            break

                    if s in staff_a_row and c and to_fill[s][d] and assigned:
                        ws.cell(staff_a_row[s] + 1, c).value = assigned

                    rec[s] = assigned if assigned else (fixed_station[s][d] or "")
                preview_rows.append(rec)

            # 統計每位人員（排除 霈、菲）同站連續區間長度分佈
            for s in STREAK_STAFF:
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
            for s in STAFF_ORDER:
                ws_stat.append([s] + [station_counts[s][k] for k in FULL_STATIONS] + [sum(station_counts[s].values())])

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

            st.subheader("同站連續天數統計（排除 霈、菲）")
            st.dataframe(streak_df, use_container_width=True)

            out = io.BytesIO()
            wb.save(out)
            out.seek(0)

            st.download_button(
                "下載已回填排班表（保留原格式 .xlsx）",
                data=out,
                file_name="2027_01_夜班組_已排班.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        else:
            st.error("目前條件無解（INFEASIBLE），請確認是否勾選「人力不足時允許缺站」。")
