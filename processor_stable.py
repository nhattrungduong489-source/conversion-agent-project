# -*- coding: utf-8 -*-
"""Stable, minimal conversion data processor."""

from __future__ import annotations

import re
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from typing import Dict, List, Optional

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


ROOT = Path(__file__).resolve().parent
KNOWLEDGE_BASE_DIR = ROOT / "knowledge_base"
MAPPING_PATH = KNOWLEDGE_BASE_DIR / "商品ID映射表.xlsx"
EXPERIMENT_MAPPING_PATH = KNOWLEDGE_BASE_DIR / "商品id对照表_实验.xlsx"
STANDARD_CATALOG_PATH = KNOWLEDGE_BASE_DIR / "商品ID知识库_标准化.csv"

VALID_ORDER_STATUSES = {"支付成功", "换课后订单"}
ORDER_SHEET_CANDIDATES = ["订单池导出结果", "订单导出", "订单明细", "Sheet1"]

COLUMN_ALIASES = {
    "商品ID": ["商品ID", "商品id", "商品编号", "商品编码", "售卖商品ID", "售卖商品id"],
    "订单状态": ["订单状态", "支付状态", "状态"],
    "上游课程ID": ["上游课程ID", "上游课程id", "上游课ID", "来源课程ID", "课程ID"],
    "渠道": ["渠道", "渠道名称"],
    "账号ID": ["账号ID", "账号id", "UID", "uid", "用户ID"],
    "订单ID": ["订单ID", "订单id", "订单编号", "订单号"],
}

CATALOG_ALIASES = {
    "商品id": "商品ID",
    "商品ID": "商品ID",
    "商品编号": "商品ID",
    "商品编码": "商品ID",
    "售卖商品id": "商品ID",
    "售卖商品ID": "商品ID",
    "对应主讲+卡型": "对应主讲卡型",
    "对应主讲卡型": "对应主讲卡型",
    "主讲+卡型": "对应主讲卡型",
    "主讲卡型": "对应主讲卡型",
}

ALIAS_TO_CANONICAL = {
    re.sub(r"\s+", "", alias).lower(): canonical
    for canonical, aliases in COLUMN_ALIASES.items()
    for alias in aliases
}

OUTPUT_SHEETS = [
    "筛选漏斗",
    "有效订单明细",
    "按渠道张数汇总",
    "按老师_年级_卡型汇总",
    "老师转化简表",
    "渠道年级汇总",
    "商品ID未匹配备查",
    "上游ID未命中备查",
    "商品ID知识库_标准化",
]


class StableConfigError(RuntimeError):
    pass


@dataclass
class StableProcessResult:
    sheets: Dict[str, pd.DataFrame]
    metrics: Dict[str, int]
    excel_bytes: bytes
    catalog_source: str


def reset_source(source: object) -> None:
    if hasattr(source, "seek"):
        source.seek(0)


def source_name(source: object) -> str:
    return str(getattr(source, "name", source))


def source_suffix(source: object) -> str:
    return Path(source_name(source)).suffix.lower()


def norm_id(value: object) -> str:
    if value is None or pd.isna(value):
        return ""
    text = str(value).strip()
    if text.endswith(".0") and re.fullmatch(r"\d+\.0", text):
        text = text[:-2]
    return text


def compact(value: object) -> str:
    return re.sub(r"\s+", "", str(value)).strip()


def canonical_col(value: object) -> str:
    col = compact(value)
    return ALIAS_TO_CANONICAL.get(col.lower(), col)


def canonical_catalog_col(value: object) -> str:
    col = compact(value)
    return CATALOG_ALIASES.get(col, CATALOG_ALIASES.get(col.lower(), col))


def excel_sheet_names(source: object) -> List[str]:
    try:
        reset_source(source)
        xls = pd.ExcelFile(source)
        return list(xls.sheet_names)
    finally:
        reset_source(source)


def detect_header_row(raw: pd.DataFrame, required_cols: List[str], catalog: bool = False) -> int:
    canonical = canonical_catalog_col if catalog else canonical_col
    required = {canonical(col) for col in required_cols}
    for idx in range(min(30, len(raw))):
        values = {canonical(value) for value in raw.iloc[idx].tolist() if not pd.isna(value)}
        if required.issubset(values):
            return idx
    raise StableConfigError(f"未能识别表头行，需要字段：{required_cols}")


def read_excel_table(source: object, sheet_name: str, required_cols: List[str], catalog: bool = False) -> pd.DataFrame:
    canonical = canonical_catalog_col if catalog else canonical_col
    reset_source(source)
    raw = pd.read_excel(source, sheet_name=sheet_name, header=None, dtype=object)
    reset_source(source)
    header_idx = detect_header_row(raw, required_cols, catalog=catalog)
    headers = [canonical(col) for col in raw.iloc[header_idx].tolist()]
    df = raw.iloc[header_idx + 1 :].copy()
    df.columns = headers
    df = df.dropna(axis=0, how="all").dropna(axis=1, how="all")
    df.columns = [canonical(col) for col in df.columns]
    return df


def choose_sheet(source: object, candidates: List[str], purpose: str, required_cols: List[str], catalog: bool = False) -> str:
    names = excel_sheet_names(source)
    for candidate in candidates:
        if candidate in names:
            return candidate
    for name in names:
        try:
            reset_source(source)
            raw = pd.read_excel(source, sheet_name=name, header=None, dtype=object, nrows=30)
            reset_source(source)
            detect_header_row(raw, required_cols, catalog=catalog)
            return name
        except Exception:
            continue
    raise StableConfigError(f"在 {source_name(source)} 中找不到{purpose}工作表。")


def read_orders(source: object) -> pd.DataFrame:
    sheet = choose_sheet(source, ORDER_SHEET_CANDIDATES, "订单", ["商品ID", "订单状态", "上游课程ID"])
    return read_excel_table(source, sheet, ["商品ID", "订单状态", "上游课程ID"])


def read_upstream(source: object) -> pd.DataFrame:
    if source_suffix(source) == ".csv":
        reset_source(source)
        df = pd.read_csv(source, dtype=object, encoding="utf-8-sig")
        reset_source(source)
        df.columns = [canonical_col(col) for col in df.columns]
    else:
        sheet = choose_sheet(source, [], "上游课程ID渠道表", ["渠道", "上游课程ID"])
        df = read_excel_table(source, sheet, ["渠道", "上游课程ID"])

    missing = [col for col in ["渠道", "上游课程ID"] if col not in df.columns]
    if missing:
        raise StableConfigError(f"上游课程ID渠道表缺少字段：{missing}")

    out = df[["渠道", "上游课程ID"]].copy()
    out["渠道"] = out["渠道"].astype(str).str.strip()
    out["上游课程ID_norm"] = out["上游课程ID"].map(norm_id)
    out = out[(out["渠道"] != "") & (out["上游课程ID_norm"] != "")]
    return out.drop_duplicates("上游课程ID_norm", keep="last")


def load_product_catalog() -> tuple[pd.DataFrame, str]:
    if MAPPING_PATH.exists():
        source = MAPPING_PATH
    elif EXPERIMENT_MAPPING_PATH.exists():
        source = EXPERIMENT_MAPPING_PATH
    else:
        raise StableConfigError(f"未找到商品ID映射表，请放到：{MAPPING_PATH}")

    sheet = choose_sheet(source, ["id", "商品ID映射", "商品映射", "Sheet1"], "商品ID映射", ["商品ID", "对应主讲卡型"], catalog=True)
    df = read_excel_table(source, sheet, ["商品ID", "对应主讲卡型"], catalog=True)

    out = df[["商品ID", "对应主讲卡型"]].copy()
    out["商品ID"] = out["商品ID"].map(norm_id)
    out["对应主讲卡型"] = out["对应主讲卡型"].astype(str).str.strip()
    out = out[(out["商品ID"] != "") & (out["对应主讲卡型"] != "")]
    out = out.drop_duplicates("商品ID", keep="last").reset_index(drop=True)
    if out.empty:
        raise StableConfigError("商品ID映射表没有可用记录。")

    out["主讲老师_标准"] = out["对应主讲卡型"].map(parse_teacher)
    out["年级_标准"] = out["对应主讲卡型"].map(parse_grade)
    out["卡型_标准"] = out["对应主讲卡型"].map(parse_card_type)
    out["产品组件_标准"] = out["对应主讲卡型"].map(parse_component)
    out["来源文件"] = str(source)
    out.to_csv(STANDARD_CATALOG_PATH, index=False, encoding="utf-8-sig")
    return out, str(source)


def parse_teacher(label: object) -> str:
    text = str(label).strip()
    if not text:
        return "未识别老师"

    grade_markers = [
        "新初一",
        "新初二",
        "新初三",
        "现初三",
        "初一",
        "初二",
        "初三",
        "半年",
        "春mini",
        "期末核心卡",
        "暑秋",
        "冲刺",
    ]
    positions = [text.find(marker) for marker in grade_markers if text.find(marker) > 0]
    if positions:
        teacher = text[: min(positions)].strip(" -_+·|/，,；;（）()")
        if teacher:
            return teacher

    match = re.search(r"[\u4e00-\u9fff]{2,4}", text)
    if match:
        return match.group(0)
    return text or "未识别老师"


def parse_grade(label: object) -> str:
    text = str(label)
    if "初三冲刺" in text or "冲刺" in text:
        return "现初三"
    if any(key in text for key in ["初三全体系", "初三夏", "初三秋", "初三暑秋", "新初三"]):
        return "新初三"
    if any(key in text for key in ["初二夏", "初二秋", "初一春", "春mini", "期末核心卡", "初二暑秋", "新初二"]):
        return "新初二"
    if any(key in text for key in ["新初一", "半年", "初一上", "初一全体系"]):
        return "新初一"
    return "未识别年级"


def parse_card_type(label: object) -> str:
    text = str(label).strip()
    if not text:
        return "未识别卡型"
    if "冲刺" in text:
        return "冲刺"
    if "暑秋" in text:
        return "暑秋"
    if "春mini" in text or "mini" in text.lower():
        return "春mini"
    if "半年" in text:
        return "半年卡"
    if "全体系" in text:
        return "全体系"
    if "夏" in text:
        return "夏"
    if "秋" in text:
        return "秋"
    if "春" in text:
        return "春"
    return text


def parse_component(label: object) -> str:
    text = str(label).strip()
    if not text:
        return "未识别组件"
    if "冲刺" in text:
        return "冲刺"
    if "暑秋" in text:
        return "暑秋"
    if "春mini" in text or "mini" in text.lower() or "期末核心卡" in text:
        return "春mini"
    if "半年" in text:
        return "半年卡"
    if "全体系" in text:
        return "全体系"
    if "夏" in text:
        return "夏"
    if "秋" in text:
        return "秋"
    if "春" in text:
        return "春"
    return "其他"


def ensure_cols(df: pd.DataFrame, cols: list[str]) -> pd.DataFrame:
    out = df.copy()
    for col in cols:
        if col not in out.columns:
            out[col] = ""
    return out[cols].copy()


def build_detail(product_matched: pd.DataFrame) -> pd.DataFrame:
    detail = product_matched.copy()
    detail["UID/账号ID"] = detail["账号ID"] if "账号ID" in detail.columns else ""
    cols = [
        "渠道",
        "订单ID",
        "UID/账号ID",
        "上游课程ID",
        "商品ID",
        "订单状态",
        "对应主讲卡型",
        "主讲老师_标准",
        "年级_标准",
        "卡型_标准",
        "产品组件_标准",
    ]
    return ensure_cols(detail, cols)


def count_by(df: pd.DataFrame, cols: list[str]) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame(columns=cols + ["张数"])
    return df.groupby(cols, dropna=False).size().reset_index(name="张数").sort_values("张数", ascending=False)


def build_sheets(orders: pd.DataFrame, upstream: pd.DataFrame, catalog: pd.DataFrame, catalog_source: str) -> StableProcessResult:
    orders = orders.copy()
    orders["商品ID_norm"] = orders["商品ID"].map(norm_id)
    orders["上游课程ID_norm"] = orders["上游课程ID"].map(norm_id)
    orders["订单状态_norm"] = orders["订单状态"].astype(str).str.strip()

    catalog = catalog.copy()
    catalog["商品ID_norm"] = catalog["商品ID"].map(norm_id)

    status_valid = orders[orders["订单状态_norm"].isin(VALID_ORDER_STATUSES)].copy()
    with_channel = status_valid.merge(upstream[["渠道", "上游课程ID_norm"]], on="上游课程ID_norm", how="left")
    channel_matched = with_channel[with_channel["渠道"].notna()].copy()
    upstream_unmatched = with_channel[with_channel["渠道"].isna()].copy()

    catalog_for_merge = catalog.drop(columns=["商品ID"], errors="ignore")
    merged = channel_matched.merge(catalog_for_merge, on="商品ID_norm", how="left")
    product_matched = merged[merged["对应主讲卡型"].notna()].copy()
    product_unmatched = merged[merged["对应主讲卡型"].isna()].copy()

    detail = build_detail(product_matched)
    metrics = {
        "原始订单数": len(orders),
        "状态筛选后": len(status_valid),
        "渠道匹配成功": len(channel_matched),
        "商品ID匹配成功": len(product_matched),
        "最终纳入统计": len(detail),
    }

    sheets: Dict[str, pd.DataFrame] = {
        "筛选漏斗": pd.DataFrame([{"指标": key, "数值": value} for key, value in metrics.items()]),
        "有效订单明细": detail,
        "按渠道张数汇总": count_by(detail, ["渠道"]),
        "按老师_年级_卡型汇总": count_by(detail, ["渠道", "主讲老师_标准", "年级_标准", "卡型_标准"]),
        "老师转化简表": count_by(detail, ["年级_标准", "渠道", "主讲老师_标准"]),
        "渠道年级汇总": count_by(detail, ["年级_标准", "渠道"]),
        "商品ID未匹配备查": ensure_cols(product_unmatched, ["渠道", "订单ID", "账号ID", "上游课程ID", "商品ID", "订单状态"]),
        "上游ID未命中备查": ensure_cols(upstream_unmatched, ["订单ID", "账号ID", "上游课程ID", "商品ID", "订单状态"]),
        "商品ID知识库_标准化": ensure_cols(
            catalog,
            ["商品ID", "对应主讲卡型", "主讲老师_标准", "年级_标准", "卡型_标准", "产品组件_标准", "来源文件"],
        ),
    }
    sheets = {name: sheets[name] for name in OUTPUT_SHEETS}
    return StableProcessResult(sheets=sheets, metrics=metrics, excel_bytes=make_excel_bytes(sheets), catalog_source=catalog_source)


def process_uploads_stable(orders_file: object, upstream_file: object) -> StableProcessResult:
    orders = read_orders(orders_file)
    upstream = read_upstream(upstream_file)
    catalog, catalog_source = load_product_catalog()
    return build_sheets(orders, upstream, catalog, catalog_source)


def format_workbook(workbook: object) -> None:
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    thin = Side(style="thin", color="D9E2F3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for ws in workbook.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=ws.max_column):
            for cell in row:
                cell.border = border
                cell.alignment = Alignment(vertical="center")
        for col_idx in range(1, ws.max_column + 1):
            letter = get_column_letter(col_idx)
            values = [ws.cell(row=row_idx, column=col_idx).value for row_idx in range(1, min(ws.max_row, 200) + 1)]
            max_len = max([len(str(value)) if value is not None else 0 for value in values] + [8])
            ws.column_dimensions[letter].width = min(max(max_len + 2, 10), 42)


def make_excel_bytes(sheets: Dict[str, pd.DataFrame]) -> bytes:
    stream = BytesIO()
    with pd.ExcelWriter(stream, engine="openpyxl") as writer:
        for name, df in sheets.items():
            df.to_excel(writer, sheet_name=name[:31], index=False)
    stream.seek(0)
    workbook = load_workbook(stream)
    format_workbook(workbook)
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()
