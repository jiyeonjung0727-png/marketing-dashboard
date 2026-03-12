import streamlit as st
import pandas as pd
from datetime import datetime, timedelta, date
import io
import calendar
import os
from itertools import groupby
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

st.set_page_config(
    page_title="CRM 마케팅 플랜 자동화",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
[data-testid="stSidebar"] { background: #f0f4f8; }
.card { border-radius: 10px; padding: 15px 18px; margin-bottom: 10px; border-left: 5px solid; }
.fixed-card  { background: #fff5f5; border-left-color: #e53935; }
.special-card { background: #fffde7; border-left-color: #f9a825; }
.variable-card { background: #f1f8e9; border-left-color: #43a047; }
.badge { display:inline-block; padding:2px 9px; border-radius:12px; font-size:12px; color:white; font-weight:600; }
.day-header { font-size:17px; font-weight:700; color:#1565C0; margin: 18px 0 6px 0; padding-bottom:4px; border-bottom:2px solid #1565C0; }
</style>
""", unsafe_allow_html=True)

# ─── 상수 ───────────────────────────────────────────────────────────────────────
WEEKDAY_MAP  = {"월": 0, "화": 1, "수": 2, "목": 3, "금": 4, "토": 5, "일": 6}
WEEKDAY_KR   = ["월요일", "화요일", "수요일", "목요일", "금요일", "토요일", "일요일"]
WEEKDAY_SHORT = ["월", "화", "수", "목", "금", "토", "일"]

FIXED = {
    1: {"name": "도미노스데이", "keyword": "도미노스데이"},
    3: {"name": "목1+1",      "keyword": "목1+1"},
}

CHANNEL_COLOR = {"친구톡": "#4CAF50", "알림이": "#2196F3", "LMS": "#FF9800"}

# 요일별 기본 캠페인 템플릿 (히스토리 없을 때 사용)
DEFAULT_TEMPLATE = {
    0: ("주간 오프닝 쿠폰",    "14일 이상 미구매 이탈 위기 회원"),
    2: ("이번 주 추천 메뉴",   "주기 6개월 이내 앱 설치 후 미구매 회원"),
    4: ("주말 예고 특별 혜택", "주말 구매 패턴 보유 회원"),
    5: ("주말 가족 세트 특가", "2인 이상 주문 패턴 회원"),
    6: ("주말 마감 세일",      "최근 이탈 위기 회원"),
}

# 예산 배분 비율 (합 = 1.0)
DAY_BUDGET_RATIO = {0: 0.10, 1: 0.25, 2: 0.10, 3: 0.25, 4: 0.12, 5: 0.13, 6: 0.05}

# 이슈 키워드 → 캠페인 제안
ISSUE_TEMPLATES = {
    "비":       ("비 오는 날 집에서 따뜻하게 도미노 피자",       "배달 주문 패턴 회원"),
    "눈":       ("눈 오는 날 따뜻한 피자 배달",                  "배달 주문 패턴 회원"),
    "추위":     ("추운 날씨 따뜻한 피자 특별 할인",              "전체 활성 회원"),
    "더위":     ("더운 여름 시원하게 즐기는 피자 할인",          "전체 활성 회원"),
    "명절":     ("명절 가족과 함께하는 특별 세트",               "가족 구매 패턴 회원"),
    "연휴":     ("연휴 특별 혜택 안내",                          "전체 활성 회원"),
    "스포츠":   ("경기 관람 + 피자 세트 특별 할인",              "배달 주문 패턴 회원"),
    "크리스마스": ("크리스마스 파티 특별 세트",                  "전체 활성 회원"),
    "할로윈":   ("할로윈 스페셜 에디션 이벤트",                  "20–30대 활성 회원"),
    "발렌타인": ("발렌타인 커플 세트 할인",                      "2인 주문 패턴 회원"),
    "졸업":     ("졸업 시즌 축하 할인",                          "20대 회원"),
    "입학":     ("입학 시즌 새 출발 특별 할인",                  "20대 신규 회원"),
    "신메뉴":   ("신메뉴 출시 기념 특별 혜택",                   "앱 설치 후 미구매 회원"),
    "할인":     ("특별 할인 프로모션 안내",                      "휴면 전환 위기 회원"),
    "이벤트":   ("특별 이벤트 참여 안내",                        "전체 활성 회원"),
    "시즌":     ("시즌 한정 특별 혜택",                          "전체 활성 회원"),
}

# ─── 데이터 로드 ────────────────────────────────────────────────────────────────
def load_excel(source) -> pd.DataFrame:
    """모든 시트를 읽어 통합 DataFrame 반환"""
    sheets = pd.read_excel(source, sheet_name=None, dtype=str)
    all_rows = []

    for sheet_name, raw in sheets.items():
        df = raw.copy()
        cols = list(df.columns)

        # ─ 컬럼 위치 매핑 (이름 기반 → 위치 기반 fallback)
        def find_col(keywords, fallback_idx):
            for i, c in enumerate(cols):
                cs = str(c).replace(" ", "")
                if any(k in cs for k in keywords):
                    return c
            return cols[fallback_idx] if fallback_idx < len(cols) else None

        date_col    = find_col(["날짜", "일자", "date"],                     0)
        wd_col      = find_col(["요일"],                                      1)
        ch_col      = find_col(["채널", "알림이", "channel"],                 2)
        issue_col   = find_col(["주요이슈", "이슈", "issue"],                 3)
        content_col = find_col(["내용", "캠페인", "메시지", "content"],       4)
        target_col  = find_col(["타겟", "대상", "target"],                    5)
        reach_col   = find_col(["예상모수", "예상", "expected"],              6)
        actual_col  = find_col(["실발송", "발송수", "actual"],                7)
        cost_col    = find_col(["비용", "예산", "cost", "budget"],            8)

        rename = {}
        for new_name, old_name in [
            ("date", date_col), ("weekday", wd_col), ("channel", ch_col),
            ("issue", issue_col), ("content", content_col), ("target", target_col),
            ("expected_reach", reach_col), ("actual_send", actual_col), ("cost", cost_col),
        ]:
            if old_name and old_name in df.columns and old_name not in rename.values():
                rename[old_name] = new_name

        df = df.rename(columns=rename)
        df["_sheet"] = sheet_name

        keep = [c for c in ["date","weekday","channel","issue","content",
                             "target","expected_reach","actual_send","cost","_sheet"]
                if c in df.columns]
        all_rows.append(df[keep])

    if not all_rows:
        return pd.DataFrame()

    combined = pd.concat(all_rows, ignore_index=True)

    # ─ 타입 변환
    if "date" in combined.columns:
        combined["date"] = pd.to_datetime(combined["date"], errors="coerce")
    for c in ["expected_reach", "actual_send", "cost"]:
        if c in combined.columns:
            combined[c] = pd.to_numeric(combined[c], errors="coerce")

    # ─ 요일 숫자 파생
    if "weekday" in combined.columns:
        combined["weekday_num"] = combined["weekday"].map(WEEKDAY_MAP)
    if "date" in combined.columns:
        mask = combined.get("weekday_num", pd.Series(dtype=float)).isna()
        combined.loc[mask, "weekday_num"] = combined.loc[mask, "date"].dt.dayofweek

    # ─ 소계/합계 행 제거 (날짜·내용 둘 다 없는 행)
    combined = combined[combined["date"].notna() | combined["content"].notna()]
    combined = combined[combined["content"].notna()]

    return combined.reset_index(drop=True)


# ─── 패턴 분석 ──────────────────────────────────────────────────────────────────
def analyze(df: pd.DataFrame) -> dict:
    if df.empty:
        return {}

    result = {
        "total": len(df),
        "by_weekday": {},
        "by_channel": {},
        "weekday_detail": {},
        "cost_per_send": {},
        "avg_reach": 0,
    }

    valid = df[df["date"].notna()].copy() if "date" in df.columns else df.copy()

    if "expected_reach" in valid.columns:
        result["avg_reach"] = valid["expected_reach"].mean()

    # 요일별 통계
    if "weekday_num" in valid.columns and "expected_reach" in valid.columns:
        g = valid.groupby("weekday_num")["expected_reach"].agg(["mean", "count"])
        result["by_weekday"] = {int(k): {"avg": float(r["mean"]), "cnt": int(r["count"])}
                                 for k, r in g.iterrows()}

    # 채널별 통계
    if "channel" in valid.columns and "expected_reach" in valid.columns:
        g = valid.groupby("channel")["expected_reach"].agg(["mean", "count"])
        result["by_channel"] = {k: {"avg": float(r["mean"]), "cnt": int(r["count"])}
                                  for k, r in g.iterrows()}

    # 채널별 건당 비용
    if "channel" in valid.columns and "cost" in valid.columns and "expected_reach" in valid.columns:
        for ch, grp in valid.groupby("channel"):
            g2 = grp.dropna(subset=["cost", "expected_reach"])
            g2 = g2[(g2["cost"] > 0) & (g2["expected_reach"] > 0)]
            if len(g2):
                result["cost_per_send"][ch] = float((g2["cost"] / g2["expected_reach"]).median())

    # 요일별 세부 패턴 (상위 내용/타겟/채널)
    if "weekday_num" in valid.columns and "content" in valid.columns:
        for wd in range(7):
            sub = valid[valid["weekday_num"] == wd]
            if sub.empty:
                continue
            result["weekday_detail"][wd] = {
                "top_content": sub["content"].value_counts().head(3).index.tolist(),
                "top_target":  sub["target"].value_counts().head(3).index.tolist()
                               if "target" in sub.columns else [],
                "top_channel": sub["channel"].value_counts().head(3).index.tolist()
                               if "channel" in sub.columns else [],
                "avg_reach":   float(sub["expected_reach"].mean())
                               if "expected_reach" in sub.columns else 0,
                "count":       len(sub),
            }

    return result


# ─── 이슈 파싱 ──────────────────────────────────────────────────────────────────
def parse_issues(text: str) -> list[dict]:
    if not text:
        return []
    return [
        {"keyword": kw, "content": content, "target": target}
        for kw, (content, target) in ISSUE_TEMPLATES.items()
        if kw in text
    ]


# ─── 주간 플랜 생성 ─────────────────────────────────────────────────────────────
def generate_plan(
    next_monday_dt: datetime,
    monthly_budget: float,
    cost_map: dict[str, float],
    issues_text: str,
    hist: dict,
    num_weeks: int,
) -> list[dict]:
    weekly_budget = monthly_budget / max(num_weeks, 1)
    default_cost  = cost_map.get("친구톡", 5.6)
    issue_list    = parse_issues(issues_text)
    issue_pool    = list(issue_list)  # 소비용 복사본

    plan = []

    for wd in range(7):
        cur_date   = next_monday_dt + timedelta(days=wd)
        day_budget = weekly_budget * DAY_BUDGET_RATIO.get(wd, 0.08)
        detail     = hist.get("weekday_detail", {}).get(wd, {})

        if wd in FIXED:
            # ── 고정 캠페인 ──────────────────────────────────────────────────────
            kw = FIXED[wd]["keyword"]
            content = kw

            # 히스토리에서 같은 요일 상위 캠페인명 찾기
            for c in detail.get("top_content", []):
                if kw in str(c) or "도미노" in str(c) or "1+1" in str(c):
                    content = c
                    break

            target   = detail.get("top_target",  ["주기 6개월 이내 구매 이력이 있는 회원"])[0]
            channels = detail.get("top_channel", ["친구톡"])[:2] or ["친구톡"]
            hist_avg = detail.get("avg_reach", 0)

            for ch in channels:
                ch_cost = cost_map.get(ch, default_cost)
                reach   = _calc_reach(day_budget / len(channels), ch_cost, hist_avg / len(channels))
                plan.append(_make_row(cur_date, wd, ch, kw, content, target, reach, ch_cost, "fixed"))

            # 이슈가 있으면 같은 날 이슈 캠페인도 추가
            if issue_pool:
                iss = issue_pool.pop(0)
                ch  = channels[0]
                ch_cost = cost_map.get(ch, default_cost)
                reach   = _calc_reach(day_budget * 0.3, ch_cost, hist_avg * 0.3)
                plan.append(_make_row(cur_date, wd, ch, iss["keyword"],
                                      iss["content"], iss["target"], reach, ch_cost, "special"))

        else:
            # ── 변동 캠페인 ──────────────────────────────────────────────────────
            # 발송 비중이 낮은 일(일요일)은 이슈 없으면 건너뜀
            if wd == 6 and not issue_pool:
                continue

            if issue_pool:
                iss     = issue_pool.pop(0)
                content = iss["content"]
                target  = iss["target"]
                c_type  = "special"
            elif detail.get("top_content"):
                content = detail["top_content"][0]
                target  = detail.get("top_target", ["주기 6개월 이내 구매 이력이 있는 회원"])[0]
                c_type  = "variable"
            elif wd in DEFAULT_TEMPLATE:
                content, target = DEFAULT_TEMPLATE[wd]
                c_type = "variable"
            else:
                continue

            channels = detail.get("top_channel", ["친구톡"])[:1] or ["친구톡"]
            hist_avg = detail.get("avg_reach", 0)

            for ch in channels:
                ch_cost = cost_map.get(ch, default_cost)
                reach   = _calc_reach(day_budget / len(channels), ch_cost, hist_avg / len(channels))
                plan.append(_make_row(cur_date, wd, ch, "", content, target, reach, ch_cost, c_type))

    return plan


def _calc_reach(budget: float, cost_per: float, hist_avg: float) -> int:
    """예산 기반 + 히스토리 평균을 함께 고려해 모수 계산"""
    budget_reach = int(budget / cost_per) if cost_per > 0 else 0
    if hist_avg > 0 and budget_reach > 0:
        # 두 값의 가중평균 (히스토리 60%, 예산 40%)
        return max(int(hist_avg * 0.6 + budget_reach * 0.4), 5_000)
    return max(budget_reach or int(hist_avg), 5_000)


def _make_row(cur_date, wd, ch, issue, content, target, reach, cost_per, ctype) -> dict:
    return {
        "date":          cur_date,
        "weekday":       WEEKDAY_SHORT[wd],
        "weekday_full":  WEEKDAY_KR[wd],
        "channel":       ch,
        "issue":         issue,
        "content":       content,
        "target":        target,
        "expected_reach": reach,
        "budget":        reach * cost_per,
        "type":          ctype,
    }


# ─── Excel 내보내기 ─────────────────────────────────────────────────────────────
def to_excel(plan: list[dict], next_monday_dt: datetime,
             monthly_budget: float, weekly_budget: float) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "주간 마케팅 플랜"

    H_FILL  = PatternFill("solid", fgColor="1565C0")
    FX_FILL = PatternFill("solid", fgColor="FFEBEE")
    SP_FILL = PatternFill("solid", fgColor="FFF8E1")
    VA_FILL = PatternFill("solid", fgColor="E8F5E9")
    TO_FILL = PatternFill("solid", fgColor="BBDEFB")
    TI_FILL = PatternFill("solid", fgColor="E3F2FD")

    thin   = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left   = Alignment(horizontal="left",   vertical="center", wrap_text=True)

    # 제목
    ws.merge_cells("A1:I1")
    ws["A1"] = f"📊 CRM 마케팅 주간 플랜  |  {next_monday_dt.strftime('%Y년 %m월 %d일')} 주"
    ws["A1"].font  = Font(bold=True, size=14, color="1565C0")
    ws["A1"].alignment = center
    ws["A1"].fill  = TI_FILL
    ws.row_dimensions[1].height = 40

    # 예산 요약
    week_end = next_monday_dt + timedelta(days=6)
    ws.merge_cells("A2:I2")
    ws["A2"] = (f"기간: {next_monday_dt.strftime('%m/%d')} ~ {week_end.strftime('%m/%d')}    "
                f"월 예산: {monthly_budget:,.0f}원    주간 배정 예산: {weekly_budget:,.0f}원")
    ws["A2"].font      = Font(size=10, color="555555")
    ws["A2"].alignment = center
    ws.row_dimensions[2].height = 22

    # 헤더
    headers = ["날짜", "요일", "채널", "주요 이슈", "발송 내용", "타겟", "예상 모수", "예상 예산(원)", "유형"]
    widths  = [12,     8,     12,     16,          44,          40,    12,         14,             8]
    for i, (h, w) in enumerate(zip(headers, widths), 1):
        c = ws.cell(row=3, column=i, value=h)
        c.fill = H_FILL
        c.font = Font(bold=True, color="FFFFFF", size=11)
        c.alignment = center
        c.border = border
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[3].height = 28

    TYPE_FILL  = {"fixed": FX_FILL, "special": SP_FILL, "variable": VA_FILL}
    TYPE_LABEL = {"fixed": "고정",   "special": "이슈",  "variable": "정기"}
    total_reach = total_budget = 0
    row = 4

    for item in plan:
        fill  = TYPE_FILL.get(item["type"], VA_FILL)
        label = TYPE_LABEL.get(item["type"], "정기")
        data  = [
            item["date"].strftime("%Y-%m-%d"),
            item["weekday_full"],
            item["channel"],
            item.get("issue", ""),
            item["content"],
            item["target"],
            item["expected_reach"],
            int(item["budget"]),
            label,
        ]
        for j, val in enumerate(data, 1):
            c = ws.cell(row=row, column=j, value=val)
            c.fill      = fill
            c.border    = border
            c.alignment = center if j in [1, 2, 3, 7, 8, 9] else left
            if j in [7, 8]:
                c.number_format = "#,##0"
        total_reach  += item["expected_reach"]
        total_budget += item["budget"]
        ws.row_dimensions[row].height = 55
        row += 1

    # 합계 행
    ws.merge_cells(f"A{row}:F{row}")
    ws[f"A{row}"] = "주간 합계"
    ws[f"A{row}"].font = Font(bold=True)
    ws[f"A{row}"].alignment = center
    ws[f"A{row}"].fill = TO_FILL
    ws[f"A{row}"].border = border
    for j, val in [(7, total_reach), (8, int(total_budget))]:
        c = ws.cell(row=row, column=j, value=val)
        c.font = Font(bold=True)
        c.fill = TO_FILL
        c.border = border
        c.alignment = center
        c.number_format = "#,##0"
    ws.row_dimensions[row].height = 28

    # 범례
    row += 2
    for fill, label in [
        (FX_FILL, "🔴 고정 캠페인 (도미노스데이, 목1+1)"),
        (SP_FILL, "⭐ 이슈 기반 특별 캠페인"),
        (VA_FILL, "🟢 정기 변동 캠페인"),
    ]:
        ws.cell(row=row, column=1).fill   = fill
        ws.cell(row=row, column=1).border = border
        ws.merge_cells(f"B{row}:I{row}")
        ws.cell(row=row, column=2, value=label)
        row += 1

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()


# ─── 메인 앱 ────────────────────────────────────────────────────────────────────
def main():
    st.markdown('<div style="font-size:2rem;font-weight:700;color:#1565C0;">📊 CRM 마케팅 플랜 자동화</div>', unsafe_allow_html=True)
    st.caption("과거 캠페인 데이터를 분석해 다음 주 CRM 마케팅 플랜을 자동 생성합니다.")

    # ── 사이드바 ────────────────────────────────────────────────────────────────
    with st.sidebar:
        st.markdown("## ⚙️ 설정")

        # 파일
        st.markdown("### 📁 데이터 파일")
        workspace_xlsx = next(
            (f for f in os.listdir(".") if f.endswith((".xlsx", ".xls"))
             and "app" not in f.lower() and "requirements" not in f.lower()),
            None,
        )
        use_workspace = False
        if workspace_xlsx:
            st.success(f"📄 파일 감지: **{workspace_xlsx}**")
            use_workspace = st.checkbox("워크스페이스 파일 사용", value=True)

        uploaded_file = None
        if not use_workspace:
            uploaded_file = st.file_uploader("Excel 파일 업로드", type=["xlsx", "xls"])

        st.markdown("---")

        # 날짜
        st.markdown("### 📅 플랜 기간")
        today = date.today()
        gap   = (7 - today.weekday()) % 7 or 7
        next_mon = st.date_input("다음 주 시작일 (월요일)", value=today + timedelta(days=gap))

        st.markdown("---")

        # 예산
        st.markdown("### 💰 예산")
        month_names = {i: f"{i}월" for i in range(1, 13)}
        sel_month = st.selectbox(
            "예산 적용 월",
            list(month_names.keys()),
            format_func=lambda x: month_names[x],
            index=today.month - 1,
        )
        monthly_budget = st.number_input(
            "월 예산 (원)", min_value=0, value=15_000_000, step=1_000_000, format="%d"
        )
        with st.expander("채널별 발송 단가 설정"):
            cost_ft  = st.number_input("친구톡 (원/건)",  value=5.6,  step=0.1, format="%.1f")
            cost_noti = st.number_input("알림이 (원/건)", value=3.9,  step=0.1, format="%.1f")
            cost_lms  = st.number_input("LMS (원/건)",    value=26.0, step=1.0, format="%.1f")

        num_weeks    = len(calendar.monthcalendar(today.year, sel_month))
        weekly_budget = monthly_budget / max(num_weeks, 1)
        st.info(f"주간 예산: **{weekly_budget:,.0f}원**\n({sel_month}월 = {num_weeks}주 기준)")

        cost_map = {"친구톡": cost_ft, "알림이": cost_noti, "LMS": cost_lms}

        st.markdown("---")

        # 이슈
        st.markdown("### 🚨 주요 이슈")
        issues_input = st.text_area(
            "이번 주 이슈 / 이벤트",
            placeholder="예: 비, 눈, 명절, 신메뉴, 스포츠 경기, 크리스마스 …",
            help="키워드를 입력하면 이슈 기반 캠페인이 자동 추가됩니다",
            height=90,
        )

        st.markdown("---")
        gen_btn = st.button("🚀 플랜 생성하기", type="primary", use_container_width=True)

    # ── 데이터 로드 ─────────────────────────────────────────────────────────────
    df: pd.DataFrame = pd.DataFrame()
    hist: dict = {}

    source = workspace_xlsx if use_workspace else uploaded_file
    if source is not None:
        try:
            df   = load_excel(source)
            hist = analyze(df)
            st.session_state["df"]   = df
            st.session_state["hist"] = hist
        except Exception as e:
            st.error(f"파일 로드 오류: {e}")
    elif "df" in st.session_state:
        df   = st.session_state["df"]
        hist = st.session_state.get("hist", {})

    # ── 탭 ─────────────────────────────────────────────────────────────────────
    tab1, tab2, tab3 = st.tabs(["📈 과거 데이터 분석", "📋 다음 주 플랜", "📥 내보내기"])

    # ──────────── TAB 1 ──────────────────────────────────────────────────────────
    with tab1:
        if not df.empty:
            st.success(f"✅ 총 **{len(df):,}건** 캠페인 데이터 로드 완료")

            c1, c2, c3, c4 = st.columns(4)
            avg_r = hist.get("avg_reach", 0)
            cps   = hist.get("cost_per_send", {})
            c1.metric("총 캠페인 수",  f"{hist.get('total', len(df)):,}건")
            c2.metric("평균 예상 모수", f"{avg_r:,.0f}명" if avg_r else "–")
            c3.metric("친구톡 단가",   f"{cps.get('친구톡', cost_ft):.1f}원/건")
            c4.metric("LMS 단가",      f"{cps.get('LMS', cost_lms):.1f}원/건")

            st.markdown("---")

            if hist.get("by_weekday"):
                st.markdown("#### 📅 요일별 평균 예상 모수")
                rows = [
                    {"요일": WEEKDAY_KR[wd], "평균 예상 모수": int(v["avg"]), "캠페인 횟수": v["cnt"]}
                    for wd, v in hist["by_weekday"].items()
                ]
                st.bar_chart(pd.DataFrame(rows).set_index("요일")["평균 예상 모수"])

            if hist.get("by_channel"):
                st.markdown("#### 📡 채널별 통계")
                ch_cols = st.columns(len(hist["by_channel"]))
                for i, (ch, v) in enumerate(hist["by_channel"].items()):
                    c_unit = cps.get(ch, "–")
                    c_str  = f"{c_unit:.1f}원/건" if isinstance(c_unit, float) else "–"
                    ch_cols[i].metric(ch, f"{int(v['avg']):,}명", delta=f"단가 {c_str}")

            if hist.get("weekday_detail"):
                st.markdown("#### 🗓️ 요일별 캠페인 패턴")
                detail_rows = []
                for wd in range(7):
                    d = hist["weekday_detail"].get(wd)
                    if not d:
                        continue
                    detail_rows.append({
                        "요일":        WEEKDAY_KR[wd],
                        "주요 캠페인": d["top_content"][0] if d["top_content"] else "–",
                        "주요 타겟":   d["top_target"][0]  if d["top_target"]  else "–",
                        "주요 채널":   ", ".join(d["top_channel"][:2]) if d["top_channel"] else "–",
                        "평균 모수":   f"{int(d['avg_reach']):,}명" if d["avg_reach"] else "–",
                        "발송 횟수":   d["count"],
                    })
                st.dataframe(pd.DataFrame(detail_rows), use_container_width=True, hide_index=True)

            with st.expander("📄 원본 데이터 미리보기 (30행)"):
                st.dataframe(df.head(30), use_container_width=True)

        else:
            st.info("👈 좌측 사이드바에서 Excel 파일을 선택하거나 업로드하세요.")
            st.markdown("#### 📋 권장 Excel 파일 형식")
            sample = pd.DataFrame({
                "날짜":      ["2025-12-02", "2025-12-03", "2025-12-09"],
                "요일":      ["화", "수", "화"],
                "채널":      ["친구톡", "친구톡", "친구톡"],
                "주요 이슈": ["도미노스데이", "", "도미노스데이"],
                "내용":      ["도미노스데이 특별 할인", "메뉴 추천 쿠폰", "도미노스데이 특별 할인"],
                "타겟":      ["주기 6개월 이내 구매 회원", "앱 설치 후 미구매 회원", "주기 6개월 이내 구매 회원"],
                "예상 모수": [200000, 50000, 200000],
                "실 발송 모수": [61000, 15000, 59000],
                "비용":      [1120000, 280000, 1120000],
            })
            st.dataframe(sample, use_container_width=True, hide_index=True)

    # ──────────── TAB 2 ──────────────────────────────────────────────────────────
    with tab2:
        if gen_btn:
            next_mon_dt = datetime.combine(next_mon, datetime.min.time())
            plan = generate_plan(next_mon_dt, monthly_budget, cost_map,
                                 issues_input, hist, num_weeks)
            st.session_state["plan"]    = plan
            st.session_state["w_budget"] = weekly_budget
            st.session_state["next_mon"] = next_mon

        plan     = st.session_state.get("plan", [])
        w_budget = st.session_state.get("w_budget", weekly_budget)
        saved_mon = st.session_state.get("next_mon", next_mon)

        if plan:
            st.markdown(f"### 📋 {saved_mon.strftime('%Y년 %m월 %d일')} 주 CRM 마케팅 플랜")

            total_reach  = sum(c["expected_reach"] for c in plan)
            total_budget = sum(c["budget"] for c in plan)
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("총 캠페인 수",    f"{len(plan)}건")
            m2.metric("총 예상 모수",    f"{total_reach:,}명")
            m3.metric("예상 총 비용",    f"{total_budget:,.0f}원")
            ratio = (total_budget / w_budget * 100) if w_budget > 0 else 0
            m4.metric("주간 예산 대비",  f"{ratio:.1f}%")

            st.markdown("---")

            # 카드형 표시
            for day_dt, grp in groupby(sorted(plan, key=lambda x: x["date"]), key=lambda x: x["date"]):
                items = list(grp)
                wfull = items[0]["weekday_full"]
                st.markdown(f'<div class="day-header">📅 {day_dt.strftime("%m/%d")} ({wfull})</div>',
                            unsafe_allow_html=True)
                for item in items:
                    t = item.get("type", "variable")
                    cls  = {"fixed": "fixed-card", "special": "special-card"}.get(t, "variable-card")
                    bcol = {"fixed": "#e53935",    "special": "#f9a825"      }.get(t, "#43a047")
                    blab = {"fixed": "고정",        "special": "이슈"         }.get(t, "정기")
                    ccol = CHANNEL_COLOR.get(item.get("channel", "친구톡"), "#607d8b")
                    issue_badge = (f'<span class="badge" style="background:#795548;">'
                                   f'{item["issue"]}</span> ' if item.get("issue") else "")
                    st.markdown(f"""
                    <div class="card {cls}">
                      <div style="display:flex;align-items:center;gap:8px;margin-bottom:10px;flex-wrap:wrap;">
                        <span style="font-weight:700;font-size:15px;">{item['content']}</span>
                        <span class="badge" style="background:{bcol};">{blab}</span>
                        <span class="badge" style="background:{ccol};">{item.get('channel','친구톡')}</span>
                        {issue_badge}
                      </div>
                      <table style="width:100%;font-size:13px;">
                        <tr><td style="color:#888;width:80px;padding:3px 0;">🎯 타겟</td>
                            <td>{item['target']}</td></tr>
                        <tr><td style="color:#888;padding:3px 0;">👥 예상 모수</td>
                            <td><strong style="color:{bcol};">{item['expected_reach']:,}명</strong></td></tr>
                        <tr><td style="color:#888;padding:3px 0;">💰 예상 비용</td>
                            <td>{item['budget']:,.0f}원</td></tr>
                      </table>
                    </div>""", unsafe_allow_html=True)

            # 표 형식
            st.markdown("---")
            st.markdown("#### 📊 표 형식")
            tdf = pd.DataFrame([{
                "날짜":      c["date"].strftime("%m/%d"),
                "요일":      c["weekday_full"],
                "채널":      c.get("channel", "–"),
                "주요 이슈": c.get("issue", ""),
                "발송 내용": c["content"],
                "타겟":      c["target"],
                "예상 모수": f"{c['expected_reach']:,}",
                "예상 비용": f"{c['budget']:,.0f}원",
                "유형":      {"fixed":"고정","special":"이슈","variable":"정기"}.get(c.get("type","variable"),"정기"),
            } for c in plan])
            st.dataframe(tdf, use_container_width=True, hide_index=True)

        else:
            st.info("👈 사이드바에서 설정을 완료하고 **'플랜 생성하기'** 버튼을 눌러주세요.")
            st.markdown("""
            #### 🗓️ 고정 캠페인 (매주 자동 포함)
            | 요일 | 캠페인명 |
            |------|---------|
            | 화요일 | 🍕 도미노스데이 |
            | 목요일 | 🍕 목1+1 |
            """)

    # ──────────── TAB 3 ──────────────────────────────────────────────────────────
    with tab3:
        plan     = st.session_state.get("plan", [])
        w_budget = st.session_state.get("w_budget", weekly_budget)
        saved_mon = st.session_state.get("next_mon", next_mon)

        if plan:
            st.markdown("### 📥 Excel 파일 다운로드")
            next_mon_dt  = datetime.combine(saved_mon, datetime.min.time())
            excel_bytes  = to_excel(plan, next_mon_dt, monthly_budget, w_budget)
            fname        = f"CRM_플랜_{saved_mon.strftime('%Y%m%d')}.xlsx"

            st.download_button(
                "📊 Excel 다운로드",
                data=excel_bytes,
                file_name=fname,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )

            total_reach  = sum(c["expected_reach"] for c in plan)
            total_budget = sum(c["budget"] for c in plan)
            st.markdown(f"""
            #### 📋 주간 플랜 요약
            - **기간**: {saved_mon.strftime('%Y년 %m월 %d일')} ~ {(saved_mon + timedelta(days=6)).strftime('%m월 %d일')}
            - **총 캠페인**: {len(plan)}건
            - **총 예상 모수**: {total_reach:,}명
            - **예상 총 비용**: {total_budget:,.0f}원
            - **주간 배정 예산**: {w_budget:,.0f}원
            """)

            prev = pd.DataFrame([{
                "날짜":      c["date"].strftime("%Y-%m-%d"),
                "요일":      c["weekday_full"],
                "채널":      c.get("channel", "–"),
                "내용":      c["content"],
                "타겟":      c["target"],
                "예상 모수": c["expected_reach"],
                "예상 비용(원)": int(c["budget"]),
            } for c in plan])
            st.dataframe(prev, use_container_width=True, hide_index=True)
        else:
            st.info("먼저 **'다음 주 플랜'** 탭에서 플랜을 생성해주세요.")


if __name__ == "__main__":
    main()
