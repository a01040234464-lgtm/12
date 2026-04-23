import streamlit as st
import pandas as pd
from datetime import datetime
import plotly.graph_objects as go

# -----------------------------
# 기본 설정
# -----------------------------
st.set_page_config(page_title="큐빅 발주내역 2019~2026", layout="wide")

st.markdown("""
<style>
.block-container {
    padding-top: 1.2rem;
    padding-left: 2rem;
    padding-right: 2rem;
    padding-bottom: 2rem;
    max-width: 98%;
}
.divider-line {
    border-top: 2px solid #e5e7eb;
    margin: 28px 0 22px 0;
}
.sub-title {
    font-size: 1.05rem;
    font-weight: 700;
    margin-top: 0.2rem;
    margin-bottom: 0.6rem;
}
</style>
""", unsafe_allow_html=True)

EXCEL_FILE = "년도별 큐빅테크 발주내역(금액X).xlsx"

# -----------------------------
# 색상 정의
# -----------------------------
ITEM_COLOR_MAP = {
    "GV-CNC": "#d62728",   # 빨강
    "V-AMT": "#1f77b4",    # 파랑
    "기타": "#808080"      # 회색
}

REGION_COLOR_MAP = {
    "부산,경남": "#2ca02c",
    "대구,경북,울산": "#ff7f0e",
    "광주,전남": "#9467bd",
    "기타": "#7f7f7f"
}

# -----------------------------
# 공통 함수
# -----------------------------
def format_number(x):
    return f"{int(x):,}"

def format_excel_date(x):
    if pd.isna(x):
        return ""

    if isinstance(x, (pd.Timestamp, datetime)):
        return pd.to_datetime(x).strftime("%m/%d")

    if isinstance(x, (int, float)):
        if x <= 0:
            return ""
        try:
            dt = pd.to_datetime(x, unit="D", origin="1899-12-30")
            return dt.strftime("%m/%d")
        except:
            return ""

    s = str(x).strip()
    if s == "" or s.lower() == "nan":
        return ""

    if s.isdigit() and len(s) == 4:
        return ""

    if s.isdigit():
        try:
            num = float(s)
            dt = pd.to_datetime(num, unit="D", origin="1899-12-30")
            return dt.strftime("%m/%d")
        except:
            return ""

    try:
        dt = pd.to_datetime(s, errors="coerce")
        if pd.isna(dt):
            return ""
        return dt.strftime("%m/%d")
    except:
        return ""

def format_month_only(x):
    if pd.isna(x):
        return ""
    s = str(x).strip()
    if s == "" or s.lower() == "nan":
        return ""
    try:
        m = int(float(s))
        if 1 <= m <= 12:
            return f"{m:02d}"
    except:
        pass
    return ""

def make_order_date_display(row):
    date_text = format_excel_date(row["발주일자"]) if "발주일자" in row.index else ""
    if date_text:
        return date_text

    month_text = format_month_only(row["월"]) if "월" in row.index else ""
    if month_text:
        return f"{month_text}월"

    return ""

def get_year_age(year_text):
    try:
        year_num = int(str(year_text).strip())
        current_year = datetime.now().year
        return current_year - year_num
    except:
        return None

def get_year_color(year_text):
    age = get_year_age(year_text)
    if age is None:
        return ""
    if age >= 5:
        return "red"
    elif age >= 3:
        return "orange"
    return ""

def clean_text(x, default=""):
    if pd.isna(x):
        return default
    s = str(x).strip()
    if s == "" or s.lower() == "nan" or s == "-":
        return default
    return s

def remove_empty_rows(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df = df.dropna(how="all")

    if "NO" in df.columns:
        no_text = df["NO"].astype(str).str.strip()
        df = df[~no_text.str.contains("요약", na=False)]

    key_cols = [c for c in ["기관명", "학과", "내역", "수량", "발주일자", "지역", "기관"] if c in df.columns]

    if key_cols:
        def has_meaningful_data(row):
            for col in key_cols:
                val = row[col]

                if col == "수량":
                    num = pd.to_numeric(pd.Series([val]), errors="coerce").iloc[0]
                    if pd.notna(num) and float(num) > 0:
                        return True
                    continue

                text = clean_text(val, default="")
                if text != "":
                    return True
            return False

        df = df[df.apply(has_meaningful_data, axis=1)]

    return df.reset_index(drop=True)

def map_region_group(region_value):
    text = clean_text(region_value, default="")
    if text == "":
        return "기타"

    text = text.replace("/", ",").replace(" ", "")

    if any(keyword in text for keyword in ["부산", "경남"]):
        return "부산,경남"
    elif any(keyword in text for keyword in ["대구", "경북", "울산"]):
        return "대구,경북,울산"
    elif any(keyword in text for keyword in ["광주", "전남"]):
        return "광주,전남"
    else:
        return "기타"

def map_item_group(item_value):
    text = clean_text(item_value, default="")
    if text == "GV-CNC":
        return "GV-CNC"
    elif text == "V-AMT":
        return "V-AMT"
    else:
        return "기타"

@st.cache_data
def load_data():
    excel_data = pd.read_excel(EXCEL_FILE, sheet_name=None, header=None)
    all_data = []

    for sheet_name, raw_df in excel_data.items():
        header_row = None

        for i in range(min(15, len(raw_df))):
            row_values = raw_df.iloc[i].astype(str).tolist()
            if "기관명" in row_values:
                header_row = i
                break

        if header_row is None:
            continue

        df = pd.read_excel(EXCEL_FILE, sheet_name=sheet_name, header=header_row)
        df.columns = df.columns.astype(str).str.strip()

        if "제품" in df.columns and "내역" not in df.columns:
            df = df.rename(columns={"제품": "내역"})

        if "No" in df.columns and "NO" not in df.columns:
            df = df.rename(columns={"No": "NO"})
        if "번호" in df.columns and "NO" not in df.columns:
            df = df.rename(columns={"번호": "NO"})

        df["년도"] = str(sheet_name)
        df = remove_empty_rows(df)
        all_data.append(df)

    if not all_data:
        return pd.DataFrame()

    result = pd.concat(all_data, ignore_index=True)
    result = remove_empty_rows(result)
    return result

def style_by_year(row):
    color = get_year_color(row["년도"])
    if color == "red":
        return ["color: red; font-weight: bold;"] * len(row)
    elif color == "orange":
        return ["color: orange; font-weight: bold;"] * len(row)
    return [""] * len(row)

def make_display_table(source_df):
    display_df = source_df.copy()

    drop_cols = [
        "NO", "업체명", "단가", "공급가액", "합계", "세금계산서 수취일",
        "송금일", "월", "제품", "발주일자표시", "지역분류", "내역분류"
    ]
    display_df = display_df.drop(
        columns=[c for c in drop_cols if c in display_df.columns],
        errors="ignore"
    )

    if "발주일자" in display_df.columns and "발주일자표시" in source_df.columns:
        display_df["발주일자"] = source_df["발주일자표시"]

    desired_cols = ["년도", "발주일자", "지역", "기관", "기관명", "학과", "내역", "수량"]
    display_df = display_df[[c for c in desired_cols if c in display_df.columns]]

    for col in ["지역", "기관", "기관명", "학과", "내역", "발주일자"]:
        if col in display_df.columns:
            display_df[col] = display_df[col].apply(lambda x: clean_text(x, default=""))

    if "수량" in display_df.columns:
        display_df["수량"] = pd.to_numeric(display_df["수량"], errors="coerce").fillna(0).astype(int)
        display_df["수량"] = display_df["수량"].apply(format_number)

    return display_df

# -----------------------------
# Plotly 차트 함수
# -----------------------------
def draw_donut_chart(dataframe, group_col, title, color_map):
    if dataframe.empty or group_col not in dataframe.columns:
        st.write("차트 데이터 없음")
        return

    chart_df = dataframe.groupby(group_col)["수량"].sum().reset_index()
    chart_df = chart_df[chart_df["수량"] > 0]

    if chart_df.empty:
        st.write("차트 데이터 없음")
        return

    labels = chart_df[group_col].tolist()
    values = chart_df["수량"].tolist()
    colors = [color_map.get(label, "#808080") for label in labels]
    legend_labels = [f"{label} ({format_number(val)}개)" for label, val in zip(labels, values)]

    fig = go.Figure(
        data=[
            go.Pie(
                labels=legend_labels,
                values=values,
                hole=0.45,
                sort=False,
                marker=dict(colors=colors),
                textinfo="percent",
                textfont_size=14
            )
        ]
    )

    fig.update_layout(
        title=dict(text=title, x=0.5),
        height=360,
        margin=dict(l=20, r=20, t=50, b=20),
        legend=dict(
            orientation="v",
            x=1.02,
            y=0.5,
            xanchor="left",
            yanchor="middle"
        )
    )

    st.plotly_chart(fig, use_container_width=True)

def draw_search_bar_chart(dataframe, title="검색 결과 내역별 수량"):
    if dataframe.empty or "내역분류" not in dataframe.columns:
        st.write("차트 데이터 없음")
        return

    chart_df = dataframe.groupby("내역분류")["수량"].sum().reset_index()
    chart_df = chart_df[chart_df["수량"] > 0]

    if chart_df.empty:
        st.write("차트 데이터 없음")
        return

    labels = chart_df["내역분류"].tolist()
    values = chart_df["수량"].tolist()
    colors = [ITEM_COLOR_MAP.get(label, "#808080") for label in labels]

    fig = go.Figure()
    for label, value, color in zip(labels, values, colors):
        fig.add_trace(
            go.Bar(
                x=[label],
                y=[value],
                marker_color=color,
                text=[f"{format_number(value)}개"],
                textposition="outside",
                name=label
            )
        )

    fig.update_layout(
        title=dict(text=title, x=0.5),
        height=320,
        margin=dict(l=20, r=20, t=50, b=20),
        showlegend=False,
        xaxis_title="내역",
        yaxis_title="수량"
    )

    st.plotly_chart(fig, use_container_width=True)

# -----------------------------
# 데이터 불러오기
# -----------------------------
df = load_data()

if df.empty:
    st.error("엑셀 데이터를 읽지 못했습니다. 시트 헤더나 컬럼명을 확인하세요.")
    st.stop()

if "수량" not in df.columns:
    st.error(f"'수량' 컬럼을 찾지 못했습니다. 현재 컬럼: {list(df.columns)}")
    st.stop()

df = df[~df["년도"].astype(str).str.contains("미송금", na=False)].copy()
df["수량"] = pd.to_numeric(df["수량"], errors="coerce").fillna(0)
df["발주일자표시"] = df.apply(make_order_date_display, axis=1)

if "지역" in df.columns:
    df["지역분류"] = df["지역"].apply(map_region_group)
else:
    df["지역분류"] = "기타"

if "내역" in df.columns:
    df["내역분류"] = df["내역"].apply(map_item_group)
else:
    df["내역분류"] = "기타"

year_list = sorted(
    [y for y in df["년도"].astype(str).unique() if str(y).strip().isdigit()],
    key=lambda x: int(x)
)

region_options = ["선택하세요", "부산,경남", "대구,경북,울산", "광주,전남", "기타"]

# -----------------------------
# 화면
# -----------------------------
st.title("큐빅 발주내역 2019~2026")

top_left, top_right = st.columns([1.15, 1])

with top_left:
    st.markdown('<div class="sub-title">기관명 입력</div>', unsafe_allow_html=True)
    company = st.text_input("", placeholder="기관명을 일부만 입력하세요", label_visibility="collapsed")

    filtered = pd.DataFrame()
    if company:
        filtered = df[df["기관명"].astype(str).str.contains(company, case=False, na=False)].copy()
        filtered = remove_empty_rows(filtered)

    if company and not filtered.empty:
        st.markdown("### 검색 결과")

        search_text_col, search_chart_col = st.columns([1.1, 0.9])

        with search_text_col:
            summary = (
                filtered.groupby(["년도", "발주일자표시", "내역"], dropna=False)["수량"]
                .sum()
                .reset_index()
            )

            summary["년도정렬"] = pd.to_numeric(summary["년도"], errors="coerce")
            summary = summary.sort_values(
                ["년도정렬", "발주일자표시", "내역"],
                na_position="last"
            )

            current_header = None

            for _, row in summary.iterrows():
                year = row["년도"]
                order_date = clean_text(row["발주일자표시"], default="")
                item = clean_text(row["내역"], default="")
                qty = int(row["수량"])

                if item == "":
                    continue

                header_text = f"{year}년"
                if order_date:
                    header_text += f" {order_date}"

                if current_header != header_text:
                    color = get_year_color(year)
                    if color == "red":
                        st.markdown(f"<h4 style='color:red;'>📅 {header_text}</h4>", unsafe_allow_html=True)
                    elif color == "orange":
                        st.markdown(f"<h4 style='color:orange;'>📅 {header_text}</h4>", unsafe_allow_html=True)
                    else:
                        st.markdown(f"#### 📅 {header_text}")
                    current_header = header_text

                line_text = f"- {item} : {format_number(qty)}개"

                color = get_year_color(year)
                if color == "red":
                    st.markdown(f"<span style='color:red; font-weight:bold;'>{line_text}</span>", unsafe_allow_html=True)
                elif color == "orange":
                    st.markdown(f"<span style='color:orange; font-weight:bold;'>{line_text}</span>", unsafe_allow_html=True)
                else:
                    st.write(line_text)

        with search_chart_col:
            draw_search_bar_chart(filtered, "검색 결과 내역별 수량")

    elif company and filtered.empty:
        st.warning("데이터 없음")

with top_right:
    st.markdown('<div class="sub-title">전체내역별 집계</div>', unsafe_allow_html=True)

    if company and not filtered.empty:
        total_summary = (
            filtered.groupby(["내역", "학과"])["수량"]
            .sum()
            .reset_index()
            .sort_values("내역")
        )

        for _, row in total_summary.iterrows():
            item = clean_text(row["내역"], default="")
            dept = clean_text(row["학과"], default="")
            qty = int(row["수량"])

            if item == "":
                continue

            if dept:
                st.write(f"- {item} : {format_number(qty)}개 - {dept}")
            else:
                st.write(f"- {item} : {format_number(qty)}개")
    else:
        st.write("")

    st.markdown("---")
    st.markdown('<div class="sub-title">상세내역</div>', unsafe_allow_html=True)

    if company and not filtered.empty:
        detail_df = filtered.copy()

        if "발주일자" in detail_df.columns:
            detail_df["발주일자"] = detail_df["발주일자표시"]

        detail_cols = ["년도", "발주일자", "기관명", "학과", "내역", "수량"]
        detail_df = detail_df[[c for c in detail_cols if c in detail_df.columns]]

        if "수량" in detail_df.columns:
            detail_df["수량"] = pd.to_numeric(
                detail_df["수량"], errors="coerce"
            ).fillna(0).astype(int).apply(format_number)

        for col in ["기관명", "학과", "내역", "발주일자"]:
            if col in detail_df.columns:
                detail_df[col] = detail_df[col].apply(lambda x: clean_text(x, default=""))

        if "내역" in detail_df.columns:
            detail_df = detail_df[detail_df["내역"] != ""]

        st.dataframe(
            detail_df.style.apply(style_by_year, axis=1),
            use_container_width=True,
            height=420
        )

st.markdown('<div class="divider-line"></div>', unsafe_allow_html=True)

bottom_left, bottom_right = st.columns(2)

with bottom_left:
    st.markdown('<div class="sub-title">연도별 전체 조회</div>', unsafe_allow_html=True)
    selected_year = st.selectbox(
        "",
        options=["선택하세요"] + year_list,
        index=0,
        key="year_select",
        label_visibility="collapsed"
    )

    if selected_year != "선택하세요":
        year_df = df[df["년도"].astype(str) == str(selected_year)].copy()
        year_df = remove_empty_rows(year_df)

        year_color = get_year_color(selected_year)
        if year_color == "red":
            st.markdown(
                f"<h4 style='color:red;'>📌 {selected_year}년도 전체 데이터 (5년 이상 경과)</h4>",
                unsafe_allow_html=True
            )
        elif year_color == "orange":
            st.markdown(
                f"<h4 style='color:orange;'>📌 {selected_year}년도 전체 데이터 (3년 이상 경과)</h4>",
                unsafe_allow_html=True
            )
        else:
            st.markdown(f"#### 📌 {selected_year}년도 전체 데이터")

        chart_col1, chart_col2 = st.columns(2)
        with chart_col1:
            draw_donut_chart(year_df, "지역분류", "지역 비중", REGION_COLOR_MAP)
        with chart_col2:
            draw_donut_chart(year_df, "내역분류", "내역 비중", ITEM_COLOR_MAP)

        display_df = make_display_table(year_df)

        st.dataframe(
            display_df.style.apply(style_by_year, axis=1),
            use_container_width=True,
            height=420
        )

with bottom_right:
    st.markdown('<div class="sub-title">지역별 전체 조회</div>', unsafe_allow_html=True)
    selected_region = st.selectbox(
        "",
        options=region_options,
        index=0,
        key="region_select",
        label_visibility="collapsed"
    )

    if selected_region != "선택하세요":
        region_df = df[df["지역분류"] == selected_region].copy()
        region_df = remove_empty_rows(region_df)

        st.markdown(f"#### 📌 {selected_region} 전체 데이터")

        left_space, center_chart, right_space = st.columns([0.15, 0.7, 0.15])
        with center_chart:
            draw_donut_chart(region_df, "내역분류", "내역 비중", ITEM_COLOR_MAP)

        display_region_df = make_display_table(region_df)

        st.dataframe(
            display_region_df.style.apply(style_by_year, axis=1),
            use_container_width=True,
            height=420
        )