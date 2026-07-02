# -*- coding: utf-8 -*-
"""
Y26 Media Investment Dashboard
Streamlit 本地Web应用：上传Excel → 字段提取 + 表头模糊匹配 + 清洗 + 合并 → 预览 + 下载
Author: Haoyu Shi
"""

import io
import re
import pandas as pd
import numpy as np
import streamlit as st
import plotly.express as px
import plotly.graph_objects as go
from rapidfuzz import fuzz
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

# =========================================================
# 全局配置
# =========================================================
st.set_page_config(
    page_title="Y26 Media Investment Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

PRIMARY = "#1B3A5C"           # 主色调 深蓝
ACCENT  = "#D4A574"           # 辅助色 暖金
SEQ_BLUE = ["#EAF0F6", "#C7D6E8", "#96B3D3", "#5F86B5", "#2E5C8A", "#1B3A5C"]

st.markdown(f"""
<style>
    .main .block-container {{padding-top: 1.5rem; padding-bottom: 2rem;}}
    h1, h2, h3, h4 {{color: {PRIMARY};}}
    [data-testid="stMetricValue"] {{color: {PRIMARY}; font-weight: 700;}}
    .stDownloadButton button {{background-color: {PRIMARY}; color: white;}}
</style>
""", unsafe_allow_html=True)


# =========================================================
# 一、标准字段字典 & 常量
# =========================================================
STANDARD_COLUMNS = {
    "CBU": ["cbu", "cub", "business unit", "bu"],
    "Brand": ["brand", "品牌", "品线"],
    "Budget Type": ["budget type", "budget", "预算类型"],
    "Campaign": ["campaign", "campaign name", "战役"],
    "Finalize (Y/N)": ["finalize", "finalize (y/n)", "finalize y/n", "final", "是否终稿"],
    "Media type": ["media type", "媒体类型", "media_type"],
    "Rebate Category 1": ["rebate category 1", "rebate cat 1"],
    "Rebate Category": ["rebate category", "rebate category (与mp表一致)"],
    "Media(媒体名+投放format)": ["media(媒体名+投放format)", "media 媒体名+投放format", "media format", "媒体名+投放format"],
    "Media(For rebate)": ["media(for rebate)", "media for rebate", "rebate media"],
    "Format(For rebate)": ["format(for rebate)", "format for rebate"],
    "Total Spend": ["total spend (rmb) incl. vat", "total spend", "合计", "总花费", "total"],
}
PERIODS = [f"P{i}" for i in range(1, 14)]
QUARTER_MAP = {
    "Q1": ["P1", "P2", "P3"],
    "Q2": ["P4", "P5", "P6"],
    "Q3": ["P7", "P8", "P9"],
    "Q4": ["P10", "P11", "P12", "P13"],
}


# =========================================================
# 二、表头模糊匹配 & 数据清洗
# =========================================================
def fuzzy_match_columns(df_cols):
    mapping = {}
    lower_cols = {c: str(c).strip().lower() for c in df_cols}
    for std, aliases in STANDARD_COLUMNS.items():
        best_score, best_col = 0, None
        candidates = [std.lower()] + [a.lower() for a in aliases]
        for orig, low in lower_cols.items():
            if low in candidates:
                best_col, best_score = orig, 100
                break
            for a in candidates:
                s = fuzz.ratio(low, a)
                if s > best_score:
                    best_score, best_col = s, orig
        if best_col and best_score >= 75:
            mapping[best_col] = std
    # P1-P13 精确匹配
    for c in df_cols:
        cs = str(c).strip().upper()
        if re.fullmatch(r"P\d{1,2}", cs) and cs in PERIODS:
            mapping[c] = cs
    return mapping


def find_header_row(raw_df, max_scan=10):
    """自动扫描前 N 行，找 P1/P2/P3 都出现的那一行作为表头"""
    for i in range(min(max_scan, len(raw_df))):
        row_vals = [str(v).strip().upper() for v in raw_df.iloc[i].tolist()]
        if {"P1", "P2", "P3"}.issubset(set(row_vals)):
            return i
    return 0


@st.cache_data(show_spinner=False)
def load_and_clean(file_bytes, sheet_name, header_row=None):
    # 先读一次不设 header 用于探测
    if header_row is None:
        raw = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet_name,
                            header=None, engine="openpyxl", nrows=10)
        header_row = find_header_row(raw)

    df = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet_name,
                       header=header_row, engine="openpyxl")
    df = df.dropna(how="all").reset_index(drop=True)

    col_map = fuzzy_match_columns(df.columns.tolist())
    df = df.rename(columns=col_map)

    keep = [v for v in STANDARD_COLUMNS.keys() if v in df.columns] + \
           [p for p in PERIODS if p in df.columns]
    # 去重列
    seen, dedup = set(), []
    for c in keep:
        if c not in seen:
            dedup.append(c); seen.add(c)
    df = df[dedup].copy()

    # 数值化 P1-P13
    for p in PERIODS:
        if p in df.columns:
            df[p] = pd.to_numeric(df[p], errors="coerce").fillna(0)

    # Total Spend 兜底
    p_exist = [p for p in PERIODS if p in df.columns]
    if "Total Spend" not in df.columns:
        df["Total Spend"] = df[p_exist].sum(axis=1) if p_exist else 0
    else:
        df["Total Spend"] = pd.to_numeric(df["Total Spend"], errors="coerce").fillna(0)
        # 若 total 为 0 但 P1-P13 有值，则用 P1-P13
        mask = (df["Total Spend"] == 0) & (df[p_exist].sum(axis=1) > 0)
        df.loc[mask, "Total Spend"] = df.loc[mask, p_exist].sum(axis=1)

    # 季度列
    for q, ps in QUARTER_MAP.items():
        c_ex = [p for p in ps if p in df.columns]
        df[q] = df[c_ex].sum(axis=1) if c_ex else 0

    # 字符串清洗
    str_cols = ["CBU", "Brand", "Budget Type", "Campaign", "Finalize (Y/N)",
                "Media type", "Media(媒体名+投放format)", "Media(For rebate)",
                "Format(For rebate)", "Rebate Category", "Rebate Category 1"]
    for c in str_cols:
        if c in df.columns:
            df[c] = (df[c].astype(str).str.strip()
                     .replace({"nan": np.nan, "None": np.nan, "": np.nan})
                     .fillna("Unknown"))

    # Media type 统一大写去空格
    if "Media type" in df.columns:
        df["Media type"] = df["Media type"].str.upper().str.strip()

    # 过滤空值行
    df = df[df["Total Spend"] > 0].reset_index(drop=True)
    return df, col_map, header_row


# =========================================================
# 三、图表工具
# =========================================================
def fmt(x): return f"{x:,.0f}"

def bar_with_sos(data, dim_col, title, top_n=None, height=None):
    d = data.groupby(dim_col, dropna=False)["Total Spend"].sum().reset_index()
    d = d.sort_values("Total Spend", ascending=False)
    if top_n: d = d.head(top_n)
    total = d["Total Spend"].sum()
    d["SOS(%)"] = (d["Total Spend"] / total * 100).round(2) if total > 0 else 0
    d["花费(千分位)"] = d["Total Spend"].apply(fmt)
    d["SOS_str"] = d["SOS(%)"].apply(lambda x: f"{x:.2f}%")

    plot_d = d.sort_values("Total Spend", ascending=True)
    fig = go.Figure(go.Bar(
        x=plot_d["Total Spend"], y=plot_d[dim_col], orientation="h",
        marker=dict(color=PRIMARY, line=dict(color="white", width=1)),
        text=plot_d["SOS_str"], textposition="outside",
        customdata=np.stack([plot_d["花费(千分位)"], plot_d["SOS_str"]], axis=-1),
        hovertemplate=f"<b>%{{y}}</b><br>花费: %{{customdata[0]}} RMB<br>SOS: %{{customdata[1]}}<extra></extra>",
    ))
    fig.update_layout(
        title=dict(text=f"<b>{title}</b>", font=dict(size=16, color=PRIMARY)),
        xaxis=dict(title="花费 (RMB)", tickformat=",.0f", gridcolor="#EEE"),
        yaxis=dict(title=""),
        height=height or max(400, 28 * len(plot_d) + 120),
        plot_bgcolor="white", paper_bgcolor="white",
        margin=dict(l=10, r=60, t=60, b=40),
    )
    return fig, d[[dim_col, "Total Spend", "SOS(%)"]].rename(columns={"Total Spend": "花费"})


def quarter_trend_chart(data, title):
    q_sum = {q: float(data[q].sum()) for q in QUARTER_MAP.keys()}
    d = pd.DataFrame({"Quarter": list(q_sum.keys()), "Spend": list(q_sum.values())})
    total = d["Spend"].sum()
    d["SOS(%)"] = (d["Spend"] / total * 100).round(2) if total > 0 else 0
    d["SpendFmt"] = d["Spend"].apply(fmt)
    d["Label"] = d.apply(lambda r: f"{r['SpendFmt']}<br>{r['SOS(%)']:.1f}%", axis=1)

    fig = go.Figure()
    fig.add_trace(go.Bar(
        x=d["Quarter"], y=d["Spend"],
        marker=dict(color=PRIMARY),
        text=d["Label"], textposition="outside",
        customdata=np.stack([d["SpendFmt"], d["SOS(%)"]], axis=-1),
        hovertemplate="<b>%{x}</b><br>花费: %{customdata[0]} RMB<br>SOS: %{customdata[1]}%<extra></extra>",
        name="花费",
    ))
    fig.add_trace(go.Scatter(
        x=d["Quarter"], y=d["Spend"],
        mode="lines+markers",
        line=dict(color=ACCENT, width=3),
        marker=dict(size=12, color=ACCENT),
        hoverinfo="skip", showlegend=False,
    ))
    fig.update_layout(
        title=dict(text=f"<b>{title}</b>", font=dict(size=16, color=PRIMARY)),
        xaxis=dict(title="季度"),
        yaxis=dict(title="花费 (RMB)", tickformat=",.0f", gridcolor="#EEE"),
        height=450, plot_bgcolor="white", paper_bgcolor="white",
        margin=dict(l=10, r=20, t=60, b=40), showlegend=False,
    )
    return fig, d[["Quarter", "Spend", "SOS(%)"]].rename(columns={"Spend": "花费"})


def crosstab_heatmap(data, row_col, title, top_n=15):
    order = (data.groupby(row_col)["Total Spend"].sum()
                 .sort_values(ascending=False).head(top_n).index.tolist())
    sub = data[data[row_col].isin(order)]
    ct = sub.groupby(row_col)[list(QUARTER_MAP.keys())].sum().reindex(order)
    # 按总和升序展示（下多上少），Heatmap 显示更直观
    ct_disp = ct.loc[ct.sum(axis=1).sort_values(ascending=True).index]

    text_matrix = [[fmt(v) for v in row] for row in ct_disp.values]
    fig = go.Figure(data=go.Heatmap(
        z=ct_disp.values, x=list(ct_disp.columns), y=list(ct_disp.index),
        text=text_matrix, texttemplate="%{text}", textfont=dict(size=11),
        colorscale=[[i/(len(SEQ_BLUE)-1), c] for i, c in enumerate(SEQ_BLUE)],
        hovertemplate="<b>%{y}</b><br>%{x}: %{text} RMB<extra></extra>",
        colorbar=dict(title="花费", tickformat=",.0f"),
    ))
    fig.update_layout(
        title=dict(text=f"<b>{title}</b>", font=dict(size=16, color=PRIMARY)),
        height=max(420, 30 * len(ct_disp) + 150),
        plot_bgcolor="white", paper_bgcolor="white",
        margin=dict(l=10, r=10, t=60, b=40),
        xaxis=dict(title="季度"), yaxis=dict(title=""),
    )
    return fig, ct.reset_index()


# =========================================================
# 四、下载工具
# =========================================================
def to_excel_bytes(sheets: dict):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        wb = writer.book
        header_fmt = wb.add_format({"bold": True, "bg_color": PRIMARY,
                                    "font_color": "white", "align": "center",
                                    "border": 1})
        num_fmt = wb.add_format({"num_format": "#,##0"})
        for name, df in sheets.items():
            df.to_excel(writer, sheet_name=name[:31], index=False)
            ws = writer.sheets[name[:31]]
            for col_i, col in enumerate(df.columns):
                ws.write(0, col_i, col, header_fmt)
                width = min(max(len(str(col)) + 2, 12), 40)
                ws.set_column(col_i, col_i, width, num_fmt if df[col].dtype != object else None)
    return output.getvalue()


def build_pptx(kpi: dict, tables: dict):
    """简单 PPT 汇总（无图片，纯表格摘要）"""
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.33), Inches(7.5)

    # 封面
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    tb = slide.shapes.add_textbox(Inches(0.5), Inches(2.5), Inches(12), Inches(2))
    tf = tb.text_frame
    tf.text = "Y26 Media Investment Dashboard"
    tf.paragraphs[0].font.size = Pt(44)
    tf.paragraphs[0].font.bold = True
    tf.paragraphs[0].font.color.rgb = RGBColor(0x1B, 0x3A, 0x5C)
    p2 = tf.add_paragraph()
    p2.text = f"总花费: {kpi.get('total', 0):,.0f} RMB   |   品线数: {kpi.get('brands', 0)}   |   Campaigns: {kpi.get('camps', 0)}"
    p2.font.size = Pt(18)
    p2.font.color.rgb = RGBColor(0x55, 0x55, 0x55)

    # 每张汇总表一页
    for tname, df in tables.items():
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(12), Inches(0.6))
        title_box.text_frame.text = tname
        title_box.text_frame.paragraphs[0].font.size = Pt(22)
        title_box.text_frame.paragraphs[0].font.bold = True
        title_box.text_frame.paragraphs[0].font.color.rgb = RGBColor(0x1B, 0x3A, 0x5C)

        show = df.head(15)
        rows, cols = show.shape[0] + 1, show.shape[1]
        tbl = slide.shapes.add_table(rows, cols, Inches(0.5), Inches(1.1),
                                      Inches(12.3), Inches(min(0.35 * rows, 6))).table
        for j, col in enumerate(show.columns):
            cell = tbl.cell(0, j)
            cell.text = str(col)
            cell.fill.solid(); cell.fill.fore_color.rgb = RGBColor(0x1B, 0x3A, 0x5C)
            for r in cell.text_frame.paragraphs:
                r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF); r.font.bold = True; r.font.size = Pt(11)
        for i in range(show.shape[0]):
            for j, col in enumerate(show.columns):
                v = show.iloc[i, j]
                if isinstance(v, (int, float, np.number)) and not isinstance(v, bool):
                    txt = f"{v:,.2f}" if abs(v) < 100 and v != int(v) else f"{v:,.0f}"
                else:
                    txt = str(v)
                tbl.cell(i + 1, j).text = txt
                for r in tbl.cell(i + 1, j).text_frame.paragraphs:
                    r.font.size = Pt(10)

    bio = io.BytesIO(); prs.save(bio); return bio.getvalue()


# =========================================================
# 五、主界面
# =========================================================
st.title("📊 Y26 Media Investment Dashboard")
st.caption("上传 Excel → 表头模糊匹配 → 数据清洗 → 交互式看板 → 一键下载")

with st.sidebar:
    st.header("① 上传数据")
    up_file = st.file_uploader("请选择 Excel 文件（.xlsx）", type=["xlsx"])
    st.markdown("---")
    st.header("② 读取选项")
    auto_header = st.checkbox("自动识别表头行", value=True)
    manual_header = st.number_input("手动指定表头行(0-based)",
                                     min_value=0, max_value=20, value=0,
                                     disabled=auto_header)

if up_file is None:
    st.info("👈 请在左侧上传 Excel 原始文件开始使用。")
    st.markdown("""
    ### 📌 应用功能
    - **表头模糊匹配**：自动识别 CBU / Brand / Media type 等字段变体
    - **数据清洗**：数值化 P1-P13、生成 Q1-Q4、字符串规范化
    - **8 张交互式图表**：季度趋势、Brand/Media 分布、季度×维度交叉表
    - **多维度筛选**：CBU / Brand / Budget Type / Campaign / Finalize / Media type
    - **一键下载**：Excel（多 Sheet）+ CSV + PPT
    """)
    st.stop()

# 读取
try:
    file_bytes = up_file.getvalue()
    xls = pd.ExcelFile(io.BytesIO(file_bytes), engine="openpyxl")
    sheet = st.sidebar.selectbox("选择 Sheet", xls.sheet_names, index=0)
    hr = None if auto_header else manual_header
    with st.spinner("正在读取并清洗数据..."):
        df, col_map, used_hr = load_and_clean(file_bytes, sheet, hr)
    st.success(f"✅ 加载成功！识别表头行: 第 {used_hr} 行 | 有效记录: {len(df):,} 条")
except Exception as e:
    st.error(f"❌ 读取失败：{e}")
    st.stop()

with st.expander("🔧 表头模糊匹配结果", expanded=False):
    map_df = pd.DataFrame(list(col_map.items()), columns=["原始列名", "映射为标准列"])
    st.dataframe(map_df, use_container_width=True, height=280)

# =========================================================
# 六、筛选器
# =========================================================
st.sidebar.markdown("---")
st.sidebar.header("③ 数据筛选")

def multi(label, col):
    if col not in df.columns: return None
    opts = sorted([x for x in df[col].dropna().unique().tolist()], key=str)
    return st.sidebar.multiselect(label, opts, default=opts)

sel_cbu      = multi("CBU", "CBU")
sel_brand    = multi("Brand", "Brand")
sel_budget   = multi("Budget Type", "Budget Type")
sel_campaign = multi("Campaign", "Campaign")
sel_final    = multi("Finalize (Y/N)", "Finalize (Y/N)")
sel_mtype    = multi("Media type", "Media type")

fdf = df.copy()
for col, sel in [("CBU", sel_cbu), ("Brand", sel_brand), ("Budget Type", sel_budget),
                 ("Campaign", sel_campaign), ("Finalize (Y/N)", sel_final),
                 ("Media type", sel_mtype)]:
    if sel is not None and col in fdf.columns:
        fdf = fdf[fdf[col].isin(sel)]

if fdf.empty:
    st.warning("⚠️ 当前筛选下无数据，请调整筛选条件。")
    st.stop()

# =========================================================
# 七、KPI 摘要
# =========================================================
total_spend = fdf["Total Spend"].sum()
brand_cnt   = fdf["Brand"].nunique() if "Brand" in fdf.columns else 0
camp_cnt    = fdf["Campaign"].nunique() if "Campaign" in fdf.columns else 0
media_cnt   = fdf["Media(For rebate)"].nunique() if "Media(For rebate)" in fdf.columns else 0

c1, c2, c3, c4 = st.columns(4)
c1.metric("💰 总花费 (RMB)", f"{total_spend:,.0f}")
c2.metric("🏷️ 品线数", f"{brand_cnt}")
c3.metric("🎯 Campaign 数", f"{camp_cnt}")
c4.metric("📺 Media 数", f"{media_cnt}")

st.markdown("---")

# =========================================================
# 八、图表
# =========================================================
result_sheets = {"0_清洗后明细": fdf}

# 1. 季度趋势
st.subheader("① Y26 By 季度投资趋势")
fig1, d1 = quarter_trend_chart(fdf, "Y26 By 季度投资趋势 (Q1=P1-P3, Q2=P4-P6, Q3=P7-P9, Q4=P10-P13)")
st.plotly_chart(fig1, use_container_width=True)
result_sheets["1_by季度"] = d1

# 2. By Brand
if "Brand" in fdf.columns:
    st.subheader("② Y26 By Brand 投资分布（花费 + SOS）")
    fig2, d2 = bar_with_sos(fdf, "Brand", "Y26 By Brand 投资分布（按花费降序）")
    st.plotly_chart(fig2, use_container_width=True)
    result_sheets["2_by_Brand"] = d2

# 3. Media(For rebate)
if "Media(For rebate)" in fdf.columns:
    st.subheader("③ Y26 By Media(For Rebate) 投资分布")
    fig3, d3 = bar_with_sos(fdf, "Media(For rebate)",
                             "Y26 By Media(For Rebate) 投资分布（按花费降序）")
    st.plotly_chart(fig3, use_container_width=True)
    result_sheets["3_by_Media_rebate"] = d3

# 4. Media(媒体名+投放format)
if "Media(媒体名+投放format)" in fdf.columns:
    st.subheader("④ Y26 By Media（媒体名+投放Format）投资分布 Top 20")
    fig4, d4 = bar_with_sos(fdf, "Media(媒体名+投放format)",
                             "Y26 By Media（媒体名+投放Format）投资 Top 20", top_n=20)
    st.plotly_chart(fig4, use_container_width=True)
    result_sheets["4_by_Media_format"] = d4

# 5. 季度 × 品线
if "Brand" in fdf.columns:
    st.subheader("⑤ Y26 By 季度 × 品线 交叉分析")
    fig5, d5 = crosstab_heatmap(fdf, "Brand", "Y26 By 季度 × 品线 花费矩阵")
    st.plotly_chart(fig5, use_container_width=True)
    result_sheets["5_季度x品线"] = d5

# 6. 季度 × Media(For rebate)
if "Media(For rebate)" in fdf.columns:
    st.subheader("⑥ Y26 By 季度 × Media(For Rebate) 交叉分析")
    fig6, d6 = crosstab_heatmap(fdf, "Media(For rebate)",
                                 "Y26 By 季度 × Media(For Rebate) 花费矩阵")
    st.plotly_chart(fig6, use_container_width=True)
    result_sheets["6_季度xMedia_rebate"] = d6

# 7. 季度 × Media(媒体名+投放format)
if "Media(媒体名+投放format)" in fdf.columns:
    st.subheader("⑦ Y26 By 季度 × Media（媒体名+投放Format）交叉分析 Top 15")
    fig7, d7 = crosstab_heatmap(fdf, "Media(媒体名+投放format)",
                                 "Y26 By 季度 × Media（媒体名+投放Format）花费矩阵 Top 15",
                                 top_n=15)
    st.plotly_chart(fig7, use_container_width=True)
    result_sheets["7_季度xMedia_format"] = d7

# 8. By Media Type
if "Media type" in fdf.columns:
    st.subheader("⑧ Y26 By Media Type 投资分布")
    fig8, d8 = bar_with_sos(fdf, "Media type",
                             "Y26 By Media Type 投资分布（按花费降序）")
    st.plotly_chart(fig8, use_container_width=True)
    result_sheets["8_by_MediaType"] = d8

# =========================================================
# 九、下载
# =========================================================
st.markdown("---")
st.subheader("📥 下载看板结果")

col1, col2, col3 = st.columns(3)
with col1:
    st.download_button(
        "⬇️ Excel (多 Sheet)",
        data=to_excel_bytes(result_sheets),
        file_name="Y26_Media_Investment_Dashboard.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
with col2:
    st.download_button(
        "⬇️ CSV (清洗后明细)",
        data=fdf.to_csv(index=False).encode("utf-8-sig"),
        file_name="Y26_cleaned_detail.csv",
        mime="text/csv",
        use_container_width=True,
    )
with col3:
    kpi = {"total": total_spend, "brands": brand_cnt, "camps": camp_cnt}
    ppt_tables = {k: v for k, v in result_sheets.items() if k != "0_清洗后明细"}
    st.download_button(
        "⬇️ PPT (汇总表)",
        data=build_pptx(kpi, ppt_tables),
        file_name="Y26_Media_Investment_Dashboard.pptx",
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        use_container_width=True,
    )

# 明细预览
with st.expander("🔍 预览清洗后明细数据", expanded=False):
    st.dataframe(fdf, use_container_width=True, height=420)

st.caption(f"数据行数：{len(fdf):,} | 总花费：{total_spend:,.0f} RMB | 主色 {PRIMARY}")
