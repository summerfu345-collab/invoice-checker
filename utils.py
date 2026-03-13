# utils.py - 数据处理工具函数

import pandas as pd
import io
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────
# 字段别名映射
# ─────────────────────────────────────────────
FIELD_ALIASES = {
    "合同编号": ["合同编号", "合同号", "编号"],
    "开票金额": ["开票金额", "本次开票金额", "申请开票金额"],
    "客户编码": ["客户编码", "客商编码"],
    "合同额":   ["合同额", "合同金额"],
    "税率":     ["税率", "合同税率"],
    "前期开票收入": ["前期开票收入", "累计开票收入", "已开票收入"],
    "未开票金额": ["未开票金额", "未开票", "剩余可开票金额"],
}

def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    """去除列名前后空格，并将别名统一映射为标准字段名。"""
    df.columns = [str(c).strip() for c in df.columns]
    rename_map = {}
    for standard, aliases in FIELD_ALIASES.items():
        for alias in aliases:
            if alias in df.columns and alias != standard:
                rename_map[alias] = standard
    if rename_map:
        df = df.rename(columns=rename_map)
    return df


def read_excel(file) -> pd.DataFrame:
    """读取 Excel 文件第一个 sheet，返回 DataFrame。"""
    df = pd.read_excel(file, sheet_name=0, dtype=str)
    df = normalize_columns(df)
    return df


def clean_numeric(series: pd.Series) -> pd.Series:
    """清洗金额字段：去除千分位逗号、空格、货币符号，转为 float。"""
    return (
        series.astype(str)
        .str.replace(",", "", regex=False)
        .str.replace("，", "", regex=False)
        .str.replace("¥", "", regex=False)
        .str.replace("￥", "", regex=False)
        .str.replace(" ", "", regex=False)
        .str.replace("%", "", regex=False)   # 税率有时带百分号
        .pipe(pd.to_numeric, errors="coerce")
    )


def check_required_fields(df: pd.DataFrame, required: list, file_label: str) -> list:
    """检查 DataFrame 中是否包含所有必要字段，返回缺失字段列表。"""
    missing = [f for f in required if f not in df.columns]
    return missing


def process_invoice_request(df: pd.DataFrame) -> pd.DataFrame:
    """
    处理开票申请表：
    - 按合同编号分组汇总开票金额
    返回：含 '合同编号' 和 '申请开票金额' 的 DataFrame
    """
    df["开票金额"] = clean_numeric(df["开票金额"])
    grouped = (
        df.groupby("合同编号", as_index=False)["开票金额"]
        .sum()
        .rename(columns={"开票金额": "申请开票金额"})
    )
    return grouped


def process_contract_ledger(df: pd.DataFrame) -> pd.DataFrame:
    """
    处理合同台账：
    - 清洗数值字段
    返回包含关键字段的 DataFrame
    """
    numeric_fields = ["合同额", "前期开票收入", "未开票金额"]
    for field in numeric_fields:
        if field in df.columns:
            df[field] = clean_numeric(df[field])
    # 税率保留原始字符串（可能为 "6%" 或 "0.06"），展示用
    return df


def run_validation(invoice_df: pd.DataFrame, contract_df: pd.DataFrame) -> pd.DataFrame:
    """
    主校验逻辑：
    1. 汇总开票申请
    2. 左连接合同台账
    3. 校验结果判断
    """
    # 汇总开票申请
    invoice_summary = process_invoice_request(invoice_df)

    # 清洗合同台账
    contract_clean = process_contract_ledger(contract_df)

    # 左连接
    needed_cols = ["合同编号"]
    for col in ["客户编码", "合同额", "税率", "前期开票收入", "未开票金额"]:
        if col in contract_clean.columns:
            needed_cols.append(col)

    merged = invoice_summary.merge(
        contract_clean[needed_cols],
        on="合同编号",
        how="left"
    )

    # 补齐可能缺失的台账字段（防止后续 KeyError）
    for col in ["客户编码", "合同额", "税率", "前期开票收入", "未开票金额"]:
        if col not in merged.columns:
            merged[col] = None

    # 校验判断
    results = []
    explanations = []

    for _, row in merged.iterrows():
        apply_amount = row["申请开票金额"]
        remaining = row["未开票金额"]

        # 合同台账中找不到该合同
        if pd.isna(row.get("客户编码")) and pd.isna(row.get("合同额")) and pd.isna(remaining):
            results.append("无法校验")
            explanations.append("合同台账未找到该合同编号")
            continue

        # 未开票金额为空
        if pd.isna(remaining):
            results.append("无法校验")
            explanations.append("未开票金额为空")
            continue

        # 申请金额本身异常
        if pd.isna(apply_amount):
            results.append("无法校验")
            explanations.append("申请开票金额无法解析")
            continue

        if apply_amount <= remaining:
            results.append("允许开票")
            explanations.append("")
        else:
            results.append("不允许开票")
            explanations.append("申请开票金额大于未开票金额")

    merged["校验结果"] = results
    merged["异常说明"] = explanations

    # 整理列顺序
    final_cols = ["合同编号", "申请开票金额", "客户编码", "合同额", "税率",
                  "前期开票收入", "未开票金额", "校验结果", "异常说明"]
    final_cols = [c for c in final_cols if c in merged.columns]
    return merged[final_cols]


def get_statistics(result_df: pd.DataFrame) -> dict:
    """统计汇总信息。"""
    total = len(result_df)
    counts = result_df["校验结果"].value_counts().to_dict()
    return {
        "总合同数": total,
        "允许开票": counts.get("允许开票", 0),
        "不允许开票": counts.get("不允许开票", 0),
        "无法校验": counts.get("无法校验", 0),
    }


def to_excel_bytes(result_df: pd.DataFrame) -> bytes:
    """
    将结果 DataFrame 导出为带样式的 Excel 字节流。
    - 允许开票：绿色
    - 不允许开票：红色
    - 无法校验：黄色
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "校验结果"

    # 颜色定义
    GREEN  = PatternFill("solid", fgColor="C6EFCE")
    RED    = PatternFill("solid", fgColor="FFC7CE")
    YELLOW = PatternFill("solid", fgColor="FFEB9C")
    HEADER_FILL = PatternFill("solid", fgColor="4472C4")
    HEADER_FONT = Font(color="FFFFFF", bold=True)

    COLOR_MAP = {
        "允许开票":   GREEN,
        "不允许开票": RED,
        "无法校验":   YELLOW,
    }

    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers = list(result_df.columns)
    result_col_idx = headers.index("校验结果") + 1  # 1-based

    # 写表头
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    # 写数据
    for row_idx, row in enumerate(result_df.itertuples(index=False), start=2):
        verdict = row[result_col_idx - 1]  # 0-based tuple
        row_fill = COLOR_MAP.get(verdict)

        for col_idx, value in enumerate(row, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.alignment = Alignment(horizontal="left", vertical="center")
            cell.border = border
            if row_fill:
                cell.fill = row_fill

    # 自动调整列宽
    for col_idx, col_cells in enumerate(ws.columns, start=1):
        max_len = 0
        for cell in col_cells:
            try:
                val_len = len(str(cell.value)) if cell.value is not None else 0
                max_len = max(max_len, val_len)
            except Exception:
                pass
        adjusted = min(max_len * 1.8 + 4, 40)
        ws.column_dimensions[get_column_letter(col_idx)].width = adjusted

    ws.row_dimensions[1].height = 22

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
