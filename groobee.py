"""
Groobee 캠페인 전환 분석 보고서 v2
- 1일 / 3일 전환 기준 분석 (7일 제외)
- 주차별 드릴다운
- ROI·매출 효율 등락 원인 분해
- 다음 캠페인 추천 (대상자 수·예상 ROI 포함)
"""

import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
import io, os
from datetime import date, timedelta
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── 페이지 ─────────────────────────────────────────────────────────────────────
st.set_page_config(page_title="Groobee 캠페인 분석", page_icon="📊",
                   layout="wide", initial_sidebar_state="expanded")

st.markdown("""
<style>
[data-testid="stSidebar"] { background:#f0f4f8; }
.sec-title { font-size:1.15rem; font-weight:700; color:#1565C0;
             border-bottom:2px solid #1565C0; padding-bottom:5px; margin-bottom:14px; }
.kpi-box  { background:#f8faff; border:1px solid #c5d9f7; border-radius:8px;
            padding:13px; text-align:center; }
.kpi-val  { font-size:1.7rem; font-weight:700; color:#1565C0; }
.kpi-lbl  { font-size:0.8rem; color:#666; margin-top:3px; }
.good-box { background:#e8f5e9; border-left:4px solid #43a047;
            padding:10px 14px; border-radius:4px; margin:8px 0; }
.warn-box { background:#fff8e1; border-left:4px solid #f9a825;
            padding:10px 14px; border-radius:4px; margin:8px 0; }
.bad-box  { background:#fce4ec; border-left:4px solid #e53935;
            padding:10px 14px; border-radius:4px; margin:8px 0; }
.rec-card { background:#fff; border:1px solid #e0e0e0; border-radius:10px;
            padding:16px 20px; margin-bottom:14px;
            border-left:5px solid #1565C0; }
</style>
""", unsafe_allow_html=True)

COLORS = ["#1565C0","#43A047","#F9A825","#E53935","#7B1FA2","#00838F","#E65100","#455A64"]

WEEK_ORDER_MAP: dict[str, int] = {}   # 주차 문자열 → 정렬 키 (로드 시 채움)

# ── 데이터 로드 ────────────────────────────────────────────────────────────────
@st.cache_data(show_spinner="데이터 로딩 중…")
def load_data(fpath: str) -> dict[str, pd.DataFrame]:
    xl = pd.ExcelFile(fpath)
    result = {}
    for prefix, key in [("4.", "d1"), ("5.", "d3")]:
        sheet = next((s for s in xl.sheet_names if s.startswith(prefix)), None)
        if not sheet:
            continue
        df = pd.read_excel(fpath, sheet_name=sheet, header=3)
        df.columns = [str(c).replace("\n", " ").strip() for c in df.columns]
        df["발송일"] = pd.to_datetime(df["발송일"], errors="coerce")
        df = df[df["년도"].astype(str).str.match(r"^\d{4}", na=False)].copy()

        for c in df.columns:
            if c not in ["발송일","캠페인명","구분","발송 수단",
                         "프로모션 코드 여부","세그먼트1","주차"]:
                df[c] = pd.to_numeric(df[c], errors="coerce")

        for pat, std in [("발송비", "발송비(천 원)"), ("추가매출", "추가매출(천 원)")]:
            hits = [c for c in df.columns if pat in c]
            if hits:
                df = df.rename(columns={hits[0]: std})

        for col in ["ROI(배)", "ROI INC(배)", "ROI(KPI)", "ROI(데운팀)"]:
            if col in df.columns:
                df[col] = df[col].replace(-1, np.nan)

        # 주차 정렬 키 생성
        df["_week_sort"] = df["발송일"].dt.to_period("W").apply(
            lambda p: p.start_time.toordinal() if not pd.isna(p) else 0
        )
        result[key] = df.reset_index(drop=True)
    return result


def apply_filters(dfs: dict, start: date, end: date,
                  channels: list, types: list) -> dict:
    out = {}
    for k, df in dfs.items():
        m = (df["발송일"].dt.date >= start) & (df["발송일"].dt.date <= end)
        if "전체" not in channels and channels:
            m &= df["발송 수단"].isin(channels)
        if "전체" not in types and types:
            m &= df["구분"].isin(types)
        out[k] = df[m].copy()
    return out


# ── 주차 순서 생성 ─────────────────────────────────────────────────────────────
def sorted_weeks(df: pd.DataFrame) -> list[str]:
    wdf = df[["주차", "_week_sort"]].dropna(subset=["주차"]).drop_duplicates()
    wdf = wdf.sort_values("_week_sort")
    return wdf["주차"].tolist()


# ── 주차별 요약 ────────────────────────────────────────────────────────────────
def weekly_summary(df_d1: pd.DataFrame, df_d3: pd.DataFrame) -> pd.DataFrame:
    def agg(df, sfx):
        g = df.groupby("주차").agg(
            캠페인수=("캠페인명", "count"),
            총발송=("발송성공자", "sum"),
            평균클릭률=("클릭률", "mean"),
            평균전환율=("전체 주문전환율", "mean"),
            총매출=("매출액(천 원)", "sum"),
            총추가매출=("추가매출(천 원)", "sum"),
            평균ROI=("ROI(배)", "mean"),
            _week_sort=("_week_sort", "min"),
        ).reset_index()
        g.columns = ["주차", "캠페인수", "총발송",
                     f"클릭률", f"전환율_{sfx}",
                     f"총매출_{sfx}", f"총추가매출_{sfx}",
                     f"평균ROI_{sfx}", "_week_sort"]
        return g

    a1 = agg(df_d1, "1일")
    a3 = agg(df_d3, "3일")
    merged = a1.merge(a3[["주차", "전환율_3일", "총매출_3일",
                            "총추가매출_3일", "평균ROI_3일"]],
                      on="주차", how="outer")
    merged = merged.sort_values("_week_sort")
    return merged.reset_index(drop=True)


# ── ROI/매출 변동 기여 분석 ────────────────────────────────────────────────────
def contribution_breakdown(df_base: pd.DataFrame, df_curr: pd.DataFrame,
                           dim: str = "세그먼트1") -> pd.DataFrame:
    """dim 기준으로 매출/ROI 변동 기여도 계산"""
    def grp(df):
        return df.groupby(dim).agg(
            avg_roi=("ROI(배)", "mean"),
            total_rev=("매출액(천 원)", "sum"),
            cnt=("캠페인명", "count"),
        ).reset_index()

    g_base = grp(df_base).rename(columns={
        "avg_roi":"roi_base","total_rev":"rev_base","cnt":"cnt_base"})
    g_curr = grp(df_curr).rename(columns={
        "avg_roi":"roi_curr","total_rev":"rev_curr","cnt":"cnt_curr"})
    merged = g_base.merge(g_curr, on=dim, how="outer").fillna(0)
    merged["rev_delta"] = merged["rev_curr"] - merged["rev_base"]
    merged["roi_delta"] = merged["roi_curr"] - merged["roi_base"]
    return merged.sort_values("rev_delta", ascending=False)


# ── 추천 엔진 ──────────────────────────────────────────────────────────────────
def build_recommendations(df_d1_all: pd.DataFrame, df_d3_all: pd.DataFrame,
                           top_n: int = 8) -> pd.DataFrame:
    """
    (세그먼트1, 발송 수단) 조합별 성과 분석 → 상위 추천 생성
    """
    valid3 = df_d3_all[
        df_d3_all["ROI(배)"].notna() & (df_d3_all["ROI(배)"] > 0) &
        df_d3_all["세그먼트1"].notna()
    ].copy()

    if valid3.empty:
        return pd.DataFrame()

    combos = valid3.groupby(["세그먼트1", "발송 수단"]).agg(
        avg_roi_d3     = ("ROI(배)", "mean"),
        med_roi_d3     = ("ROI(배)", "median"),
        std_roi_d3     = ("ROI(배)", "std"),
        avg_ctr        = ("클릭률", "mean"),
        avg_cvr        = ("전체 주문전환율", "mean"),
        avg_revenue    = ("매출액(천 원)", "mean"),
        avg_inc        = ("추가매출(천 원)", "mean"),
        avg_audience   = ("대상자", "mean"),
        total_cnt      = ("캠페인명", "count"),
        last_sent      = ("발송일", "max"),
    ).reset_index()

    # 1일 ROI 병합
    valid1 = df_d1_all[df_d1_all["ROI(배)"].notna() & (df_d1_all["ROI(배)"] > 0) &
                        df_d1_all["세그먼트1"].notna()]
    roi1 = valid1.groupby(["세그먼트1", "발송 수단"])["ROI(배)"].mean().reset_index()
    roi1.columns = ["세그먼트1", "발송 수단", "avg_roi_d1"]
    combos = combos.merge(roi1, on=["세그먼트1", "발송 수단"], how="left")

    # 최적 대상자 구간 계산
    bins   = [0, 10_000, 30_000, 80_000, 200_000, float("inf")]
    labels = ["1만 미만", "1만~3만", "3만~8만", "8만~20만", "20만 이상"]

    opt_min, opt_max, opt_lbl = [], [], []
    for _, row in combos.iterrows():
        sub = valid3[
            (valid3["세그먼트1"] == row["세그먼트1"]) &
            (valid3["발송 수단"] == row["발송 수단"])
        ].copy()
        sub["_bin"] = pd.cut(sub["대상자"], bins=bins, labels=labels)
        if sub["_bin"].notna().sum() > 0:
            best_bin = sub.groupby("_bin", observed=True)["ROI(배)"].mean().idxmax()
            bin_sub  = sub[sub["_bin"] == best_bin]["대상자"]
            opt_min.append(int(bin_sub.quantile(0.25)))
            opt_max.append(int(bin_sub.quantile(0.75)))
            opt_lbl.append(str(best_bin))
        else:
            opt_min.append(int(row["avg_audience"] * 0.7))
            opt_max.append(int(row["avg_audience"] * 1.3))
            opt_lbl.append("데이터 부족")

    combos["opt_min"] = opt_min
    combos["opt_max"] = opt_max
    combos["opt_range_lbl"] = opt_lbl

    # 최근성 (days since last sent) → 오래될수록 재활성화 기회
    now = pd.Timestamp.now()
    combos["days_since"] = (now - combos["last_sent"]).dt.days.fillna(999)

    # 일관성 (표준편차 낮을수록 안정적)
    combos["consistency"] = 1 / (1 + combos["std_roi_d3"].fillna(9999))

    # 종합 점수: ROI × 일관성 × 재활성화 기회 보정
    max_days = combos["days_since"].clip(upper=90)
    recency_bonus = 1 + max_days / 90 * 0.3
    combos["score"] = combos["avg_roi_d3"] * combos["consistency"] * recency_bonus

    # 캠페인 수 최소 2개 이상만
    combos = combos[combos["total_cnt"] >= 2]

    return combos.sort_values("score", ascending=False).head(top_n).reset_index(drop=True)


# ── ROI 신뢰 구간 (간단 추정) ──────────────────────────────────────────────────
def roi_ci(mean, std, n, z=1.65):
    se = std / np.sqrt(max(n, 1))
    return max(0, mean - z * se), mean + z * se


# ── Excel 보고서 ────────────────────────────────────────────────────────────────
def make_excel(dfs_filtered: dict, weekly: pd.DataFrame,
               recs: pd.DataFrame, start: date, end: date) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "요약"

    H   = PatternFill("solid", fgColor="1565C0")
    S   = PatternFill("solid", fgColor="E3F2FD")
    hf  = Font(bold=True, color="FFFFFF")
    bf  = Font(bold=True)
    ctr = Alignment(horizontal="center", vertical="center", wrap_text=True)
    t   = Side(style="thin", color="CCCCCC")
    brd = Border(left=t, right=t, top=t, bottom=t)

    def wr(row, col, val, fill=None, font=None):
        c = ws.cell(row=row, column=col, value=val)
        if fill: c.fill = fill
        if font: c.font = font
        c.border = brd; c.alignment = ctr

    ws.merge_cells("A1:J1")
    ws["A1"] = f"Groobee 캠페인 분석 보고서  |  {start} ~ {end}"
    ws["A1"].font = Font(bold=True, size=14, color="1565C0")
    ws["A1"].alignment = ctr
    ws["A1"].fill = S
    ws.row_dimensions[1].height = 36

    # 주차별 요약
    row = 3
    ws.merge_cells(f"A{row}:J{row}")
    ws.cell(row=row, column=1, value="▶ 주차별 캠페인 성과").font = Font(bold=True, size=12)
    row += 1
    for ci, col_name in enumerate(weekly.columns, 1):
        if col_name.startswith("_"): continue
        wr(row, ci, col_name, fill=H, font=hf)
        ws.column_dimensions[get_column_letter(ci)].width = 16
    row += 1
    for _, data_row in weekly.iterrows():
        for ci, (cn, val) in enumerate(data_row.items(), 1):
            if cn.startswith("_"): continue
            wr(row, ci, val)
        row += 1

    # 추천 시트
    if not recs.empty:
        ws2 = wb.create_sheet("캠페인 추천")
        show_cols = ["세그먼트1","발송 수단","avg_roi_d1","avg_roi_d3",
                     "avg_ctr","avg_cvr","opt_min","opt_max",
                     "avg_revenue","avg_inc","days_since","total_cnt"]
        show_cols = [c for c in show_cols if c in recs.columns]
        for ci, cn in enumerate(show_cols, 1):
            ws2.cell(row=1, column=ci, value=cn).fill = H
            ws2.cell(row=1, column=ci).font = hf
            ws2.cell(row=1, column=ci).border = brd
            ws2.column_dimensions[get_column_letter(ci)].width = 18
        for ri, dr in recs[show_cols].iterrows():
            for ci, val in enumerate(dr, 1):
                ws2.cell(row=ri+2, column=ci, value=val).border = brd

    # 원본 시트
    for k, lbl in [("d1","1일"), ("d3","3일")]:
        df = dfs_filtered.get(k, pd.DataFrame())
        if df.empty: continue
        wsn = wb.create_sheet(f"원본_{lbl}")
        for ci, cn in enumerate(df.columns, 1):
            wsn.cell(row=1, column=ci, value=cn).fill = H
            wsn.cell(row=1, column=ci).font = hf
            wsn.column_dimensions[get_column_letter(ci)].width = 14
        for ri, dr in df.iterrows():
            for ci, val in enumerate(dr, 1):
                wsn.cell(row=ri+2, column=ci, value=val)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()


# ── 숫자 포맷 헬퍼 ─────────────────────────────────────────────────────────────
def fmt_pct(v):  return f"{v*100:.2f}%" if pd.notna(v) and v != 0 else "–"
def fmt_roi(v):  return f"{v:.1f}배"    if pd.notna(v) and v > 0 else "–"
def fmt_num(v):  return f"{v:,.0f}"     if pd.notna(v) else "–"
def fmt_won(v):  return f"{v:,.0f}천원" if pd.notna(v) else "–"


# ── 메인 ───────────────────────────────────────────────────────────────────────
def main():
    st.markdown(
        '<div style="font-size:1.85rem;font-weight:700;color:#1565C0;">'
        '📊 Groobee 캠페인 전환 분석 보고서</div>', unsafe_allow_html=True)
    st.caption("1일·3일 전환 기준 │ 주차별 현황 │ ROI/매출 기여 분석 │ 다음 캠페인 추천")

    # ── 사이드바 ──────────────────────────────────────────────────────────────
    with st.sidebar:
        st.markdown("## ⚙️ 설정")

        ws_file = next(
            (f for f in os.listdir(".")
             if ("Groobee" in f or "관리대장" in f) and f.endswith((".xlsx",".xls"))),
            None)
        use_ws = False
        if ws_file:
            st.success(f"📄 파일: **{ws_file}**")
            use_ws = st.checkbox("워크스페이스 파일 사용", value=True)
        uploaded = None
        if not use_ws:
            uploaded = st.file_uploader("Excel 파일 업로드", type=["xlsx","xls"])

        st.markdown("---")
        st.markdown("### 📅 분석 기간")
        c1, c2 = st.columns(2)
        default_end   = date(2026, 3, 9)
        default_start = date(2025, 11, 1)
        start_date = c1.date_input("시작일", value=default_start)
        end_date   = c2.date_input("종료일",  value=default_end)

        st.markdown("---")
        st.markdown("### 🔍 필터")
        ch_filter = st.multiselect(
            "채널", ["전체","친구톡(이미지)","알림이","LMS","브랜드(친구)"], default=["전체"])
        tp_filter = st.multiselect(
            "구분", ["전체","광고 Comm","CRM 자동화","마케팅정보"], default=["전체"])

        run_btn = st.button("🔍 분석 실행", type="primary", use_container_width=True)

    # ── 파일 로드 ─────────────────────────────────────────────────────────────
    fpath = ws_file if use_ws else (uploaded.name if uploaded else None)
    if fpath is None and uploaded:
        fpath = uploaded.name
        with open(fpath, "wb") as f: f.write(uploaded.read())
    if fpath is None:
        st.info("👈 파일을 선택하고 **분석 실행**을 눌러주세요.")
        return

    try:
        all_dfs = load_data(fpath)      # 전체 기간 (추천용)
    except Exception as e:
        st.error(f"로드 오류: {e}"); return

    if run_btn or "filtered" not in st.session_state:
        filtered = apply_filters(all_dfs, start_date, end_date, ch_filter, tp_filter)
        weekly   = weekly_summary(filtered.get("d1", pd.DataFrame()),
                                   filtered.get("d3", pd.DataFrame()))
        recs     = build_recommendations(all_dfs.get("d1", pd.DataFrame()),
                                          all_dfs.get("d3", pd.DataFrame()))
        st.session_state.update({
            "filtered": filtered, "weekly": weekly, "recs": recs,
            "s": start_date, "e": end_date,
        })

    filtered = st.session_state["filtered"]
    weekly   = st.session_state["weekly"]
    recs     = st.session_state["recs"]
    sdt, edt = st.session_state["s"], st.session_state["e"]

    df1 = filtered.get("d1", pd.DataFrame())
    df3 = filtered.get("d3", pd.DataFrame())

    if df1.empty and df3.empty:
        st.warning("⚠️ 선택 기간에 데이터가 없습니다."); return

    # ── 탭 ────────────────────────────────────────────────────────────────────
    tab_ov, tab_wk, tab_eff, tab_rec, tab_dl = st.tabs([
        "📋 전체 개요", "📅 주차별 현황", "📈 효율 등락 분석",
        "💡 다음 캠페인 추천", "📥 보고서 다운로드"])

    # ════════════════════════════════════════════════════════════════════════
    # TAB 1  전체 개요
    # ════════════════════════════════════════════════════════════════════════
    with tab_ov:
        st.markdown(f"### 분석 기간: **{sdt}** ~ **{edt}**")

        for df_w, lbl in [(df1,"1일"), (df3,"3일")]:
            if df_w.empty: continue
            st.markdown(f'<div class="sec-title">📌 {lbl} 전환 기준 KPI</div>',
                        unsafe_allow_html=True)
            cols_k = st.columns(7)
            vals = [
                ("캠페인수",    f"{len(df_w):,}건"),
                ("총 발송",     fmt_num(df_w['발송성공자'].sum()) + "명"),
                ("평균 클릭률", fmt_pct(df_w['클릭률'].mean())),
                ("평균 전환율", fmt_pct(df_w['전체 주문전환율'].mean())),
                ("총 구매자",   fmt_num(df_w['구매자합계'].sum()) + "명"),
                ("총 매출",     fmt_won(df_w['매출액(천 원)'].sum())),
                ("평균 ROI",    fmt_roi(df_w['ROI(배)'].mean())),
            ]
            for col, (lbl2, val) in zip(cols_k, vals):
                col.markdown(f'<div class="kpi-box"><div class="kpi-val">{val}</div>'
                             f'<div class="kpi-lbl">{lbl2}</div></div>',
                             unsafe_allow_html=True)
            st.markdown("")

        # 1일 vs 3일 ROI 상승 배율
        if not df1.empty and not df3.empty:
            roi1_avg = df1["ROI(배)"].mean()
            roi3_avg = df3["ROI(배)"].mean()
            mult = roi3_avg / roi1_avg if roi1_avg else 0
            st.markdown('<div class="sec-title">⏱️ 전환 기간 ROI 비교 (1일 → 3일)</div>',
                        unsafe_allow_html=True)
            c1, c2, c3, c4 = st.columns(4)
            c1.metric("1일 평균 ROI", fmt_roi(roi1_avg))
            c2.metric("3일 평균 ROI", fmt_roi(roi3_avg),
                      delta=f"1일 대비 {mult:.1f}x")
            c3.metric("추가 전환 비율",
                      f"{(1-1/mult)*100:.0f}%" if mult > 1 else "–",
                      help="1일 이후에 추가로 발생하는 전환 비율")
            rev_uplift = df3['매출액(천 원)'].sum() - df1['매출액(천 원)'].sum()
            c4.metric("3일 추가 매출", fmt_won(rev_uplift))

            if mult > 1:
                st.markdown(f"""
                <div class="good-box">
                💡 동일 캠페인 기준 <b>발송 3일 후</b>에는 ROI가 1일 대비 평균
                <b>{mult:.1f}배</b> 수준까지 상승합니다.
                전환의 약 <b>{(1-1/mult)*100:.0f}%</b>가 발송 1일 이후에 발생하므로
                성과 평가 시 <b>3일 기준</b>을 권장합니다.
                </div>""", unsafe_allow_html=True)

        # 발송 퍼널 (1일 기준)
        if not df1.empty:
            st.markdown('<div class="sec-title">🔽 발송 퍼널 (1일 기준)</div>',
                        unsafe_allow_html=True)
            funnel_vals = {
                "대상자":    df1["대상자"].sum(),
                "발송 성공": df1["발송성공자"].sum(),
                "클릭":      df1["클릭방문자"].sum(),
                "구매":      df1["구매자합계"].sum(),
            }
            fig = go.Figure(go.Funnel(
                y=list(funnel_vals.keys()), x=list(funnel_vals.values()),
                textinfo="value+percent initial",
                marker_color=["#1565C0","#42A5F5","#66BB6A","#FFA726"],
            ))
            fig.update_layout(height=320, paper_bgcolor="white")
            st.plotly_chart(fig, use_container_width=True)

        # 채널 분포 파이
        if not df1.empty and "발송 수단" in df1.columns:
            st.markdown('<div class="sec-title">📡 채널별 발송 비중</div>',
                        unsafe_allow_html=True)
            ch_cnt = df1.groupby("발송 수단")["발송성공자"].sum().reset_index()
            fig = px.pie(ch_cnt, names="발송 수단", values="발송성공자",
                         color_discrete_sequence=COLORS,
                         title="채널별 총 발송 수")
            fig.update_layout(height=320, paper_bgcolor="white")
            st.plotly_chart(fig, use_container_width=True)

    # ════════════════════════════════════════════════════════════════════════
    # TAB 2  주차별 현황
    # ════════════════════════════════════════════════════════════════════════
    with tab_wk:
        st.markdown('<div class="sec-title">📅 주차별 캠페인 성과 요약</div>',
                    unsafe_allow_html=True)

        if weekly.empty:
            st.info("주차 데이터가 없습니다."); 
        else:
            # 컬럼 표시용 rename
            disp = weekly.rename(columns={
                "평균클릭률":   "클릭률",
                "전환율_1일":   "전환율(1일)",
                "전환율_3일":   "전환율(3일)",
                "총매출_1일":   "매출(천원,1일)",
                "총매출_3일":   "매출(천원,3일)",
                "총추가매출_1일": "추가매출(1일)",
                "총추가매출_3일": "추가매출(3일)",
                "평균ROI_1일":  "ROI(1일)",
                "평균ROI_3일":  "ROI(3일)",
            })
            show_cols = [c for c in disp.columns if not c.startswith("_")]

            # 주간 ROI 추이 차트
            trend_df = weekly.dropna(subset=["평균ROI_1일","평균ROI_3일"])
            if not trend_df.empty:
                fig = go.Figure()
                fig.add_trace(go.Scatter(
                    x=trend_df["주차"], y=trend_df["평균ROI_1일"],
                    name="ROI(1일)", mode="lines+markers",
                    line=dict(color="#1565C0", width=2), marker=dict(size=7)))
                fig.add_trace(go.Scatter(
                    x=trend_df["주차"], y=trend_df["평균ROI_3일"],
                    name="ROI(3일)", mode="lines+markers",
                    line=dict(color="#43A047", width=2, dash="dot"), marker=dict(size=7)))
                fig.update_layout(
                    title="주차별 평균 ROI 추이 (1일 vs 3일)",
                    height=340, paper_bgcolor="white", plot_bgcolor="white",
                    yaxis_title="ROI (배)", xaxis_tickangle=-30,
                    legend=dict(orientation="h", y=1.05),
                )
                st.plotly_chart(fig, use_container_width=True)

            # 매출 추이
            rev_df = weekly.dropna(subset=["총매출_3일"])
            if not rev_df.empty:
                fig2 = px.bar(rev_df, x="주차", y="총매출_3일",
                              title="주차별 총 매출 (3일 기준, 천원)",
                              color_discrete_sequence=["#1565C0"],
                              text="총매출_3일")
                fig2.update_traces(texttemplate="%{text:,.0f}", textposition="outside")
                fig2.update_layout(height=320, paper_bgcolor="white",
                                   plot_bgcolor="white", xaxis_tickangle=-30)
                st.plotly_chart(fig2, use_container_width=True)

            # 요약 테이블 (포맷 적용)
            st.markdown("**주차별 상세 수치**")
            fmt_disp = disp[show_cols].copy()
            for c in ["클릭률", "전환율(1일)", "전환율(3일)"]:
                if c in fmt_disp.columns:
                    fmt_disp[c] = fmt_disp[c].apply(fmt_pct)
            for c in ["ROI(1일)", "ROI(3일)"]:
                if c in fmt_disp.columns:
                    fmt_disp[c] = fmt_disp[c].apply(lambda v: fmt_roi(v) if pd.notna(v) else "–")
            for c in ["매출(천원,1일)","매출(천원,3일)","추가매출(1일)","추가매출(3일)"]:
                if c in fmt_disp.columns:
                    fmt_disp[c] = fmt_disp[c].apply(lambda v: f"{v:,.0f}" if pd.notna(v) else "–")
            st.dataframe(fmt_disp, use_container_width=True, hide_index=True)

            # 주차별 드릴다운
            st.markdown("---")
            st.markdown("**🔍 주차별 캠페인 드릴다운**")
            weeks = sorted_weeks(df3 if not df3.empty else df1)

            for wk in weeks:
                sub1 = df1[df1["주차"] == wk] if not df1.empty else pd.DataFrame()
                sub3 = df3[df3["주차"] == wk] if not df3.empty else pd.DataFrame()
                n  = len(sub3) if not sub3.empty else len(sub1)
                r1 = sub1["ROI(배)"].mean() if not sub1.empty else np.nan
                r3 = sub3["ROI(배)"].mean() if not sub3.empty else np.nan
                rv = sub3["매출액(천 원)"].sum() if not sub3.empty else 0

                label = (f"📅 {wk}  |  캠페인 {n}건  |  "
                         f"ROI 1일 {fmt_roi(r1)} / 3일 {fmt_roi(r3)}  |  "
                         f"매출 {fmt_won(rv)}")
                with st.expander(label):
                    show_c = [c for c in ["발송일","캠페인명","구분","발송 수단",
                               "세그먼트1","대상자","발송성공자","클릭률",
                               "전체 주문전환율","ROI(배)","매출액(천 원)",
                               "추가매출(천 원)"] if c in sub3.columns]
                    if show_c and not sub3.empty:
                        tbl = sub3[show_c].sort_values("ROI(배)", ascending=False)
                        tbl["클릭률"] = tbl["클릭률"].apply(fmt_pct)
                        tbl["전체 주문전환율"] = tbl["전체 주문전환율"].apply(fmt_pct)
                        tbl["ROI(배)"] = tbl["ROI(배)"].apply(lambda v: fmt_roi(v) if pd.notna(v) else "–")
                        st.dataframe(tbl.reset_index(drop=True),
                                     use_container_width=True, hide_index=True)

    # ════════════════════════════════════════════════════════════════════════
    # TAB 3  효율 등락 분석
    # ════════════════════════════════════════════════════════════════════════
    with tab_eff:
        st.markdown('<div class="sec-title">📈 ROI·매출 효율 등락 원인 분석</div>',
                    unsafe_allow_html=True)

        if weekly.empty or len(weekly) < 2:
            st.info("주차 데이터가 2주 이상 필요합니다.")
        else:
            # 주 선택
            weeks = sorted_weeks(df3 if not df3.empty else df1)
            if len(weeks) < 2:
                st.info("비교할 주차가 부족합니다.")
            else:
                col_a, col_b = st.columns(2)
                wk_base = col_a.selectbox("📌 기준 주차 (이전)", weeks,
                                          index=max(0, len(weeks)-2))
                wk_curr = col_b.selectbox("📌 비교 주차 (현재)", weeks,
                                          index=len(weeks)-1)

                base1 = df1[df1["주차"] == wk_base] if not df1.empty else pd.DataFrame()
                curr1 = df1[df1["주차"] == wk_curr] if not df1.empty else pd.DataFrame()
                base3 = df3[df3["주차"] == wk_base] if not df3.empty else pd.DataFrame()
                curr3 = df3[df3["주차"] == wk_curr] if not df3.empty else pd.DataFrame()

                # ─── 핵심 지표 변화 ───────────────────────────────────────────
                st.markdown("#### 📊 핵심 지표 변화 (3일 기준)")
                def delta_metric(label, b_df, c_df, col, fmt_fn):
                    bv = b_df[col].mean() if (not b_df.empty and col in b_df.columns) else np.nan
                    cv = c_df[col].mean() if (not c_df.empty and col in c_df.columns) else np.nan
                    d  = cv - bv if pd.notna(bv) and pd.notna(cv) else None
                    d_str = (f"+{fmt_fn(d)}" if d and d>0 else fmt_fn(d)) if d is not None else None
                    return label, fmt_fn(cv), d_str

                metrics = [
                    delta_metric("평균 ROI", base3, curr3, "ROI(배)", fmt_roi),
                    delta_metric("평균 클릭률", base3, curr3, "클릭률", fmt_pct),
                    delta_metric("평균 전환율", base3, curr3, "전체 주문전환율", fmt_pct),
                ]
                rev_base = base3["매출액(천 원)"].sum() if not base3.empty else 0
                rev_curr = curr3["매출액(천 원)"].sum() if not curr3.empty else 0
                rev_d    = rev_curr - rev_base
                metrics.append(("총 매출", fmt_won(rev_curr),
                                 f"+{fmt_won(rev_d)}" if rev_d > 0 else fmt_won(rev_d)))

                inc_base = base3["추가매출(천 원)"].sum() if not base3.empty else 0
                inc_curr = curr3["추가매출(천 원)"].sum() if not curr3.empty else 0
                inc_d    = inc_curr - inc_base
                metrics.append(("추가매출(Incr.)", fmt_won(inc_curr),
                                 f"+{fmt_won(inc_d)}" if inc_d > 0 else fmt_won(inc_d)))

                m_cols = st.columns(len(metrics))
                for col_m, (lbl, val, dlt) in zip(m_cols, metrics):
                    col_m.metric(lbl, val, delta=dlt)

                st.markdown("---")

                # ─── 기여도 분해: 세그먼트별 ──────────────────────────────────
                st.markdown("#### 🎯 세그먼트별 매출 기여도 변화")
                if not base3.empty and not curr3.empty:
                    seg_contrib = contribution_breakdown(base3, curr3, "세그먼트1")
                    if not seg_contrib.empty:
                        # 폭포수 차트
                        seg_contrib_sorted = seg_contrib.sort_values("rev_delta", ascending=False)
                        colors_wf = ["#43A047" if v >= 0 else "#E53935"
                                     for v in seg_contrib_sorted["rev_delta"]]
                        fig_wf = go.Figure(go.Bar(
                            x=seg_contrib_sorted["세그먼트1"],
                            y=seg_contrib_sorted["rev_delta"],
                            marker_color=colors_wf,
                            text=seg_contrib_sorted["rev_delta"].apply(
                                lambda v: f"+{v:,.0f}" if v >= 0 else f"{v:,.0f}"),
                            textposition="outside",
                        ))
                        fig_wf.update_layout(
                            title=f"세그먼트별 매출 변화 ({wk_base} → {wk_curr}, 천원)",
                            height=380, paper_bgcolor="white", plot_bgcolor="white",
                            yaxis_title="매출 변화 (천원)", xaxis_tickangle=-30,
                        )
                        st.plotly_chart(fig_wf, use_container_width=True)

                        # ROI 변화
                        roi_contrib = seg_contrib.sort_values("roi_delta", ascending=False)
                        fig_roi = go.Figure(go.Bar(
                            x=roi_contrib["세그먼트1"],
                            y=roi_contrib["roi_delta"],
                            marker_color=["#43A047" if v >= 0 else "#E53935"
                                          for v in roi_contrib["roi_delta"]],
                            text=roi_contrib["roi_delta"].apply(
                                lambda v: f"+{v:.1f}배" if v >= 0 else f"{v:.1f}배"),
                            textposition="outside",
                        ))
                        fig_roi.update_layout(
                            title=f"세그먼트별 평균 ROI 변화 ({wk_base} → {wk_curr})",
                            height=360, paper_bgcolor="white", plot_bgcolor="white",
                            yaxis_title="ROI 변화 (배)", xaxis_tickangle=-30,
                        )
                        st.plotly_chart(fig_roi, use_container_width=True)

                # ─── 채널별 기여도 ────────────────────────────────────────────
                st.markdown("#### 📡 채널별 매출 기여도 변화")
                if not base3.empty and not curr3.empty:
                    ch_contrib = contribution_breakdown(base3, curr3, "발송 수단")
                    if not ch_contrib.empty:
                        fig_ch = go.Figure(go.Bar(
                            x=ch_contrib["발송 수단"],
                            y=ch_contrib["rev_delta"],
                            marker_color=["#43A047" if v >= 0 else "#E53935"
                                          for v in ch_contrib["rev_delta"]],
                            text=ch_contrib["rev_delta"].apply(
                                lambda v: f"+{v:,.0f}" if v >= 0 else f"{v:,.0f}"),
                            textposition="outside",
                        ))
                        fig_ch.update_layout(
                            title="채널별 매출 변화 (천원)",
                            height=320, paper_bgcolor="white", plot_bgcolor="white",
                        )
                        st.plotly_chart(fig_ch, use_container_width=True)

                # ─── AI 분석 코멘트 ───────────────────────────────────────────
                st.markdown("#### 🤖 AI 분석 코멘트")

                roi_b = base3["ROI(배)"].mean() if not base3.empty else 0
                roi_c = curr3["ROI(배)"].mean() if not curr3.empty else 0
                direction = "📈 개선" if roi_c > roi_b else "📉 하락"
                diff_pct  = abs(roi_c - roi_b) / (roi_b + 1e-9) * 100

                # 세그먼트 분석 코멘트 생성
                seg_up   = seg_contrib[seg_contrib["rev_delta"] > 0].sort_values(
                    "rev_delta", ascending=False) if (not base3.empty and not curr3.empty) else pd.DataFrame()
                seg_down = seg_contrib[seg_contrib["rev_delta"] < 0].sort_values(
                    "rev_delta") if (not base3.empty and not curr3.empty) else pd.DataFrame()

                box_cls  = "good-box" if roi_c >= roi_b else "bad-box"
                top_up   = seg_up.iloc[0]["세그먼트1"]   if len(seg_up)   > 0 else "–"
                top_down = seg_down.iloc[0]["세그먼트1"] if len(seg_down) > 0 else "–"

                st.markdown(f"""
                <div class="{box_cls}">
                <b>{wk_base} → {wk_curr} | ROI {direction} ({diff_pct:.1f}%)</b><br><br>
                {'✅' if roi_c >= roi_b else '⚠️'} 평균 ROI가
                <b>{fmt_roi(roi_b)} → {fmt_roi(roi_c)}</b>로 변화했습니다.<br>
                📈 <b>매출 상승 기여 1위 세그먼트</b>: {top_up}
                {f"(+{seg_up.iloc[0]['rev_delta']:,.0f}천원)" if len(seg_up) > 0 else ""}<br>
                {'📉 <b>매출 하락 기여 세그먼트</b>: ' + top_down +
                 (f" ({seg_down.iloc[0]['rev_delta']:,.0f}천원)" if len(seg_down) > 0 else "")
                 if len(seg_down) > 0 else ""}
                </div>""", unsafe_allow_html=True)

                # 구분별 기여도
                st.markdown("#### 🏷️ 캠페인 구분별 효율 변화")
                if not base3.empty and not curr3.empty:
                    type_b = base3.groupby("구분")["ROI(배)"].mean().reset_index()
                    type_c = curr3.groupby("구분")["ROI(배)"].mean().reset_index()
                    type_m = type_b.merge(type_c, on="구분", suffixes=("_기준","_비교"))
                    type_m["ROI 변화"] = type_m["ROI(배)_비교"] - type_m["ROI(배)_기준"]
                    st.dataframe(type_m.round(2), use_container_width=True, hide_index=True)

                # 개별 캠페인 기여 top 5
                st.markdown("#### 🔝 매출 기여 상위 캠페인 vs 하위 캠페인")
                if not curr3.empty:
                    top5 = curr3.nlargest(5, "매출액(천 원)")[
                        ["캠페인명","세그먼트1","발송 수단","ROI(배)","매출액(천 원)","추가매출(천 원)"]
                    ].reset_index(drop=True)
                    bot5 = curr3[curr3["ROI(배)"].notna()].nsmallest(5, "ROI(배)")[
                        ["캠페인명","세그먼트1","발송 수단","ROI(배)","매출액(천 원)","추가매출(천 원)"]
                    ].reset_index(drop=True)
                    cl, cr = st.columns(2)
                    cl.markdown("**🏆 매출 상위 5개**")
                    cl.dataframe(top5, use_container_width=True, hide_index=True)
                    cr.markdown("**⚠️ ROI 하위 5개**")
                    cr.dataframe(bot5, use_container_width=True, hide_index=True)

    # ════════════════════════════════════════════════════════════════════════
    # TAB 4  다음 캠페인 추천
    # ════════════════════════════════════════════════════════════════════════
    with tab_rec:
        st.markdown('<div class="sec-title">💡 다음 캠페인 추천</div>',
                    unsafe_allow_html=True)
        st.caption("전체 데이터(11월~3월) 기반 성과 패턴 분석 → 최우선 발송 캠페인 도출")

        if recs.empty:
            st.info("추천 생성을 위한 데이터가 부족합니다.")
        else:
            # 포트폴리오 요약
            st.markdown("#### 📊 현재 포트폴리오 성과 요약")
            df_all3 = all_dfs.get("d3", pd.DataFrame())
            if not df_all3.empty:
                seg_perf = df_all3.groupby("세그먼트1").agg(
                    avg_roi=("ROI(배)", "mean"),
                    total_rev=("매출액(천 원)", "sum"),
                    cnt=("캠페인명", "count"),
                ).reset_index().dropna(subset=["avg_roi"])
                seg_perf = seg_perf[seg_perf["avg_roi"] > 0].sort_values(
                    "avg_roi", ascending=False)

                if not seg_perf.empty:
                    fig = px.bar(
                        seg_perf, x="세그먼트1", y="avg_roi",
                        color="avg_roi", color_continuous_scale="Blues",
                        title="세그먼트별 평균 ROI (3일, 전체 기간)",
                        text="avg_roi",
                    )
                    fig.update_traces(texttemplate="%{text:.1f}배", textposition="outside")
                    fig.update_layout(height=380, paper_bgcolor="white",
                                      plot_bgcolor="white", showlegend=False,
                                      xaxis_tickangle=-30, coloraxis_showscale=False)
                    st.plotly_chart(fig, use_container_width=True)

            st.markdown("---")
            st.markdown("#### 🎯 추천 캠페인 목록")

            overall_roi3 = df_all3["ROI(배)"].mean() if not df_all3.empty else 0

            for rank, (_, row) in enumerate(recs.iterrows(), 1):
                seg  = row["세그먼트1"]
                ch   = row["발송 수단"]
                r1   = row.get("avg_roi_d1", np.nan)
                r3   = row["avg_roi_d3"]
                r3s  = row["std_roi_d3"]
                n    = row["total_cnt"]
                ctr  = row["avg_ctr"]
                cvr  = row["avg_cvr"]
                aud  = row["avg_audience"]
                omin = row["opt_min"]
                omax = row["opt_max"]
                olbl = row["opt_range_lbl"]
                rev  = row["avg_revenue"]
                inc  = row["avg_inc"]
                days = row["days_since"]
                r3lo, r3hi = roi_ci(r3, r3s, n)

                vs_avg = (r3 / overall_roi3 - 1) * 100 if overall_roi3 else 0
                recency_tag = (
                    f"⚠️ 최근 {int(days)}일 미발송" if days > 14
                    else f"✅ 최근 {int(days)}일 전 발송"
                )
                stability = "안정적" if r3s < r3 * 0.5 else "변동 있음"
                roi_color = "#1565C0" if r3 >= overall_roi3 else "#E53935"

                st.markdown(f"""
                <div class="rec-card">
                  <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:10px;">
                    <span style="font-size:1.1rem;font-weight:700;">
                      #{rank} &nbsp; 세그먼트: <span style="color:#1565C0">{seg}</span>
                      &nbsp;|&nbsp; 채널: <span style="color:#43A047">{ch}</span>
                    </span>
                    <span style="background:#E3F2FD;color:#1565C0;padding:3px 10px;
                                 border-radius:12px;font-size:12px;font-weight:600;">
                      전체 평균 대비 ROI {vs_avg:+.0f}%
                    </span>
                  </div>
                  <table style="width:100%;font-size:13px;border-collapse:collapse;">
                    <tr>
                      <td style="padding:4px 12px 4px 0;color:#888;width:150px;">👥 권장 대상자 수</td>
                      <td style="font-weight:700;color:#1565C0;">
                        {omin:,} ~ {omax:,}명
                        <span style="color:#888;font-weight:normal;font-size:11px;">
                          (최적 구간: {olbl}, 역대 평균 {int(aud):,}명)
                        </span>
                      </td>
                    </tr>
                    <tr>
                      <td style="padding:4px 12px 4px 0;color:#888;">📈 예상 ROI (3일)</td>
                      <td style="font-weight:700;color:{roi_color};">
                        {r3:.1f}배 (범위: {r3lo:.1f} ~ {r3hi:.1f}배, {stability})
                      </td>
                    </tr>
                    <tr>
                      <td style="padding:4px 12px 4px 0;color:#888;">📊 예상 ROI (1일)</td>
                      <td>{fmt_roi(r1)}</td>
                    </tr>
                    <tr>
                      <td style="padding:4px 12px 4px 0;color:#888;">🖱️ 클릭률 / 전환율</td>
                      <td>{fmt_pct(ctr)} / {fmt_pct(cvr)}</td>
                    </tr>
                    <tr>
                      <td style="padding:4px 12px 4px 0;color:#888;">💰 평균 매출 / 추가매출</td>
                      <td>{fmt_won(rev)} / {fmt_won(inc)}</td>
                    </tr>
                    <tr>
                      <td style="padding:4px 12px 4px 0;color:#888;">📋 근거 캠페인 수</td>
                      <td>{int(n)}건 &nbsp;|&nbsp; {recency_tag}</td>
                    </tr>
                  </table>
                </div>""", unsafe_allow_html=True)

            # 최적 대상자 수 vs ROI 산점도
            st.markdown("---")
            st.markdown("#### 📐 대상자 수 vs ROI 관계 (최적 구간 파악)")
            df_all3_valid = df_all3[
                df_all3["ROI(배)"].notna() & (df_all3["ROI(배)"] > 0) &
                df_all3["대상자"].notna() & df_all3["세그먼트1"].notna()
            ].copy()

            if not df_all3_valid.empty:
                sel_seg = st.selectbox(
                    "세그먼트 선택 (산점도)",
                    ["전체"] + df_all3_valid["세그먼트1"].dropna().unique().tolist()
                )
                plot_df = (df_all3_valid if sel_seg == "전체"
                           else df_all3_valid[df_all3_valid["세그먼트1"] == sel_seg])
                if not plot_df.empty:
                    fig_sc = px.scatter(
                        plot_df, x="대상자", y="ROI(배)",
                        color="발송 수단", hover_name="캠페인명",
                        trendline="lowess",
                        title=f"대상자 수 vs ROI (3일, {sel_seg})",
                        color_discrete_sequence=COLORS,
                        opacity=0.75,
                    )
                    fig_sc.update_layout(height=430, paper_bgcolor="white",
                                         plot_bgcolor="white")
                    st.plotly_chart(fig_sc, use_container_width=True)

                    # 구간별 평균 ROI
                    bins   = [0, 10_000, 30_000, 80_000, 200_000, float("inf")]
                    labels = ["1만 미만","1만~3만","3만~8만","8만~20만","20만 이상"]
                    plot_df = plot_df.copy()
                    plot_df["구간"] = pd.cut(plot_df["대상자"], bins=bins, labels=labels)
                    bin_roi = (plot_df.groupby("구간", observed=True)["ROI(배)"]
                               .agg(["mean","count"]).reset_index())
                    bin_roi.columns = ["대상자 구간","평균 ROI","캠페인수"]
                    fig_bin = px.bar(
                        bin_roi, x="대상자 구간", y="평균 ROI",
                        text="평균 ROI", color="평균 ROI",
                        color_continuous_scale="Blues",
                        title=f"대상자 구간별 평균 ROI ({sel_seg})",
                    )
                    fig_bin.update_traces(texttemplate="%{text:.1f}배", textposition="outside")
                    fig_bin.update_layout(height=340, paper_bgcolor="white",
                                          plot_bgcolor="white", showlegend=False,
                                          coloraxis_showscale=False)
                    st.plotly_chart(fig_bin, use_container_width=True)

                    best_bin = bin_roi.dropna().loc[bin_roi["평균 ROI"].idxmax()]
                    st.markdown(f"""
                    <div class="good-box">
                    💡 <b>{sel_seg}</b> 세그먼트의 최적 대상자 구간은
                    <b>{best_bin['대상자 구간']}</b>입니다
                    (평균 ROI {best_bin['평균 ROI']:.1f}배,
                    {int(best_bin['캠페인수'])}건 기반).
                    </div>""", unsafe_allow_html=True)

    # ════════════════════════════════════════════════════════════════════════
    # TAB 5  보고서 다운로드
    # ════════════════════════════════════════════════════════════════════════
    with tab_dl:
        st.markdown("### 📥 분석 보고서 다운로드")
        excel_bytes = make_excel(filtered, weekly, recs, sdt, edt)
        st.download_button(
            "📊 Excel 보고서 다운로드",
            data=excel_bytes,
            file_name=f"Groobee_분석_{sdt}_{edt}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )

        st.markdown("""
        | 시트 | 내용 |
        |------|------|
        | 요약 | 주차별 캠페인 성과 테이블 |
        | 캠페인 추천 | 추천 캠페인 전체 목록 + 대상자·ROI |
        | 원본_1일 | 1일 전환 기준 전체 데이터 |
        | 원본_3일 | 3일 전환 기준 전체 데이터 |
        """)

        # 1일 원본 미리보기
        if not df1.empty:
            st.markdown("**1일 기준 캠페인 목록 미리보기**")
            preview_cols = [c for c in ["발송일","주차","캠페인명","구분","발송 수단",
                                         "세그먼트1","대상자","발송성공자","클릭률",
                                         "전체 주문전환율","ROI(배)",
                                         "매출액(천 원)","추가매출(천 원)"]
                            if c in df1.columns]
            st.dataframe(
                df1[preview_cols].sort_values("발송일", ascending=False).reset_index(drop=True),
                use_container_width=True, hide_index=True,
            )


if __name__ == "__main__":
    main()
