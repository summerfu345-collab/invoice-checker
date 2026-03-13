# app.py - 开票申请与合同台账自动校验工具

import streamlit as st
import pandas as pd
from utils import (
    read_excel,
    check_required_fields,
    run_validation,
    get_statistics,
    to_excel_bytes,
)

# ─────────────────────────────────────────────
# 页面配置
# ─────────────────────────────────────────────
st.set_page_config(
    page_title="开票申请校验工具",
    page_icon="📋",
    layout="wide",
)

# ─────────────────────────────────────────────
# 自定义 CSS
# ─────────────────────────────────────────────
st.markdown("""
<style>
    /* 主标题 */
    .main-title {
        font-size: 1.8rem;
        font-weight: 700;
        color: #1a3e6e;
        padding-bottom: 0.3rem;
        border-bottom: 3px solid #4472C4;
        margin-bottom: 1rem;
    }
    /* 统计卡片 */
    .stat-card {
        background: #f0f4fb;
        border-left: 4px solid #4472C4;
        border-radius: 6px;
        padding: 0.8rem 1.2rem;
        margin-bottom: 0.5rem;
    }
    .stat-label { font-size: 0.85rem; color: #555; }
    .stat-value { font-size: 1.6rem; font-weight: 700; color: #1a3e6e; }
    /* 字段说明 */
    .field-box {
        background: #f8f9fa;
        border: 1px solid #dee2e6;
        border-radius: 6px;
        padding: 0.8rem 1rem;
        font-size: 0.88rem;
        line-height: 1.8;
    }
    /* 结果状态徽章 */
    .badge-green  { color: #276021; background: #C6EFCE; padding: 2px 8px; border-radius: 4px; font-weight: 600; }
    .badge-red    { color: #9C0006; background: #FFC7CE; padding: 2px 8px; border-radius: 4px; font-weight: 600; }
    .badge-yellow { color: #7d5a00; background: #FFEB9C; padding: 2px 8px; border-radius: 4px; font-weight: 600; }
    /* 去掉 dataframe 多余边距 */
    .stDataFrame { border-radius: 6px; }
    div[data-testid="stSidebar"] { background: #f0f4fb; }
</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────
# 标题
# ─────────────────────────────────────────────
st.markdown('<div class="main-title">📋 开票申请与合同台账自动校验工具</div>', unsafe_allow_html=True)
st.caption("上传两个 Excel 文件，系统将自动完成合同编号汇总、台账匹配与开票金额校验，并生成可下载的结果报告。")

st.divider()

# ─────────────────────────────────────────────
# 字段说明
# ─────────────────────────────────────────────
with st.expander("📌 文件字段要求说明（点击展开）", expanded=False):
    col_a, col_b = st.columns(2)
    with col_a:
        st.markdown("**① 开票申请表** — 至少需要以下字段：")
        st.markdown("""
<div class="field-box">
• <b>合同编号</b>（别名：合同号、编号）<br>
• <b>开票金额</b>（别名：本次开票金额、申请开票金额）
</div>
""", unsafe_allow_html=True)
    with col_b:
        st.markdown("**② 合同台账** — 至少需要以下字段：")
        st.markdown("""
<div class="field-box">
• <b>合同编号</b>（别名：合同号、编号）<br>
• <b>客户编码</b>（别名：客商编码）<br>
• <b>合同额</b>（别名：合同金额）<br>
• <b>税率</b>（别名：合同税率）<br>
• <b>前期开票收入</b>（别名：累计开票收入、已开票收入）<br>
• <b>未开票金额</b>（别名：未开票、剩余可开票金额）
</div>
""", unsafe_allow_html=True)

st.markdown("")

# ─────────────────────────────────────────────
# 文件上传
# ─────────────────────────────────────────────
col1, col2 = st.columns(2)

with col1:
    st.markdown("#### 📤 上传开票申请表")
    invoice_file = st.file_uploader(
        "选择文件（.xlsx / .xls）",
        type=["xlsx", "xls"],
        key="invoice_upload",
        help="系统将读取第一个 Sheet"
    )

with col2:
    st.markdown("#### 📤 上传合同台账")
    contract_file = st.file_uploader(
        "选择文件（.xlsx / .xls）",
        type=["xlsx", "xls"],
        key="contract_upload",
        help="系统将读取第一个 Sheet"
    )

st.markdown("")

# ─────────────────────────────────────────────
# 校验按钮
# ─────────────────────────────────────────────
run_btn = st.button("🚀 开始校验", type="primary", use_container_width=False)

# ─────────────────────────────────────────────
# 处理逻辑
# ─────────────────────────────────────────────
if run_btn:
    if invoice_file is None or contract_file is None:
        st.warning("⚠️ 请先上传**开票申请表**和**合同台账**两个文件后再开始校验。")
        st.stop()

    # 读取文件
    error_msgs = []

    try:
        invoice_df = read_excel(invoice_file)
    except Exception as e:
        st.error(f"❌ 开票申请表读取失败：{e}")
        st.stop()

    try:
        contract_df = read_excel(contract_file)
    except Exception as e:
        st.error(f"❌ 合同台账读取失败：{e}")
        st.stop()

    # 字段检查
    invoice_required = ["合同编号", "开票金额"]
    contract_required = ["合同编号", "客户编码", "合同额", "税率", "前期开票收入", "未开票金额"]

    missing_invoice  = check_required_fields(invoice_df,  invoice_required,  "开票申请表")
    missing_contract = check_required_fields(contract_df, contract_required, "合同台账")

    if missing_invoice:
        error_msgs.append(f"开票申请表缺少字段：**{'、'.join(missing_invoice)}**")
    if missing_contract:
        # 只有缺少合同编号或未开票金额才阻止运行；其他字段缺失给警告
        blocking = [f for f in missing_contract if f in ["合同编号", "未开票金额"]]
        non_blocking = [f for f in missing_contract if f not in ["合同编号", "未开票金额"]]
        if blocking:
            error_msgs.append(f"合同台账缺少关键字段：**{'、'.join(blocking)}**")
        if non_blocking:
            st.warning(f"⚠️ 合同台账缺少以下字段，相关列将显示为空：{'、'.join(non_blocking)}")

    if error_msgs:
        for msg in error_msgs:
            st.error(f"❌ {msg}")
        st.stop()

    # 执行校验
    with st.spinner("正在处理数据，请稍候…"):
        try:
            result_df = run_validation(invoice_df, contract_df)
        except Exception as e:
            st.error(f"❌ 校验过程中出现错误：{e}")
            st.stop()

    st.success("✅ 校验完成！")
    st.divider()

    # ─── 统计卡片 ───
    stats = get_statistics(result_df)
    st.markdown("#### 📊 校验结果统计")

    s1, s2, s3, s4 = st.columns(4)

    def stat_card(col, label, value, color="#1a3e6e"):
        col.markdown(f"""
        <div class="stat-card">
            <div class="stat-label">{label}</div>
            <div class="stat-value" style="color:{color}">{value}</div>
        </div>
        """, unsafe_allow_html=True)

    stat_card(s1, "📁 总合同数",    stats["总合同数"],    "#1a3e6e")
    stat_card(s2, "✅ 允许开票",    stats["允许开票"],    "#276021")
    stat_card(s3, "❌ 不允许开票",  stats["不允许开票"],  "#9C0006")
    stat_card(s4, "⚠️ 无法校验",   stats["无法校验"],    "#7d5a00")

    st.markdown("")

    # ─── 结果表展示（异常优先） ───
    st.markdown("#### 📋 校验结果明细")

    # 排序：不允许开票 > 无法校验 > 允许开票
    order_map = {"不允许开票": 0, "无法校验": 1, "允许开票": 2}
    display_df = result_df.copy()
    display_df["_sort"] = display_df["校验结果"].map(order_map).fillna(9)
    display_df = display_df.sort_values("_sort").drop(columns=["_sort"]).reset_index(drop=True)

    # 用 styler 高亮
    def highlight_result(val):
        if val == "允许开票":
            return "background-color: #C6EFCE; color: #276021; font-weight: 600;"
        elif val == "不允许开票":
            return "background-color: #FFC7CE; color: #9C0006; font-weight: 600;"
        elif val == "无法校验":
            return "background-color: #FFEB9C; color: #7d5a00; font-weight: 600;"
        return ""

    styled = display_df.style.applymap(highlight_result, subset=["校验结果"])

    # 数值列格式化
    for num_col in ["申请开票金额", "合同额", "前期开票收入", "未开票金额"]:
        if num_col in display_df.columns:
            styled = styled.format({num_col: lambda x: f"{x:,.2f}" if pd.notna(x) else ""})

    st.dataframe(styled, use_container_width=True, height=420)

    st.markdown("")

    # ─── 下载按钮 ───
    st.markdown("#### 📥 下载结果")
    try:
        excel_bytes = to_excel_bytes(display_df)
        st.download_button(
            label="⬇️ 下载校验结果 Excel",
            data=excel_bytes,
            file_name="开票校验结果.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )
    except Exception as e:
        st.error(f"导出 Excel 时出错：{e}")

# ─────────────────────────────────────────────
# 页脚
# ─────────────────────────────────────────────
st.divider()
st.caption("📌 本工具仅用于内部开票申请预校验，最终开票以财务审核为准。")
