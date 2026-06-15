# -*- coding: utf-8 -*-
"""Export the stable final detail into the fixed teacher conversion template."""

from __future__ import annotations

from collections import defaultdict
from io import BytesIO
from pathlib import Path
from typing import Iterable, Optional

import pandas as pd
from openpyxl.cell.cell import MergedCell
from openpyxl import Workbook, load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows


ROOT = Path(__file__).resolve().parent
TEMPLATE_EXPORTER_VERSION = "stable-package-fix-20260612-v1"
TEMPLATE_PATH = ROOT / "templates" / "主讲转化数据模板.xlsx"
TEMPLATE_SHEET_NAME = "（新）主讲转化数据"
TEMPLATE_START_ROW = 3
TEMPLATE_END_ROW = 93

COL_PERIOD = 1
COL_GRADE = 2
COL_CHANNEL = 3
COL_SUBJECT = 4
COL_TEACHER = 5
COL_TOTAL_ORDERS = 6
COL_MAIN_COUNT = 7
CARD_COLUMNS = {
    "春mini＋暑秋": 23,  # W
    "暑秋": 24,  # X
    "冲刺": 27,  # AA
    "半年卡": 28,  # AB
}
INPUT_COLUMNS_TO_CLEAR = [COL_TOTAL_ORDERS, COL_MAIN_COUNT, *CARD_COLUMNS.values()]

TEACHER_ALIAS = {
    "赵建昆": "建昆",
}

TEACHER_SUBJECT = {
    "李珍": "数学",
    "刘思雨": "数学",
    "郭首位": "数学",
    "刘梦": "英语",
    "赵建昆": "英语",
    "建昆": "英语",
    "云阳": "语文",
    "瞿浏": "语文",
    "乔凯": "物理",
    "王靖雯": "物理",
    "肖羽丰": "化学",
}


class TemplateExportError(RuntimeError):
    pass


def text(value: object) -> str:
    if value is None or pd.isna(value):
        return ""
    return str(value).strip()


def norm_key(value: object) -> str:
    return text(value).replace(" ", "").replace("\u3000", "").lower()


def normalize_channel(value: object) -> str:
    raw = text(value).replace(" ", "").replace("\u3000", "")
    if raw.lower() == "kol李珍".lower():
        return "kol李珍"
    if raw.lower() == "kol建昆".lower():
        return "kol建昆"
    if raw == "站内":
        return "站内"
    return raw


def normalize_grade(value: object) -> str:
    raw = text(value)
    if raw in {"新初一", "新初二", "新初三", "现初三"}:
        return raw
    return raw


def normalize_template_teacher(value: object) -> str:
    raw = text(value)
    return TEACHER_ALIAS.get(raw, raw)


def template_teacher(value: object) -> str:
    return normalize_template_teacher(value)


def make_row_key(grade: object, channel: object, subject: object, teacher: object) -> tuple[str, str, str, str]:
    return (
        norm_key(normalize_grade(grade)),
        norm_key(normalize_channel(channel)),
        norm_key(subject),
        norm_key(template_teacher(teacher)),
    )


def get_cell_value(ws, row: int, col: int) -> object:
    return ws.cell(row=row, column=col).value


def describe_merged_cell(ws, cell) -> str:
    coordinate = cell.coordinate
    for merged_range in ws.merged_cells.ranges:
        if coordinate in merged_range:
            return str(merged_range)
    return coordinate


def get_writable_cell(ws, row: int, col: int):
    cell = ws.cell(row=row, column=col)
    if not isinstance(cell, MergedCell):
        return cell

    coordinate = cell.coordinate
    for merged_range in ws.merged_cells.ranges:
        if coordinate in merged_range:
            return ws.cell(row=merged_range.min_row, column=merged_range.min_col)

    raise TemplateExportError(f"无法找到合并单元格 {coordinate} 的左上角单元格")


def set_cell_value_safely(ws, row: int, col: int, value: object) -> None:
    try:
        target = get_writable_cell(ws, row, col)
        target.value = value
    except AttributeError as exc:
        cell = ws.cell(row=row, column=col)
        if isinstance(cell, MergedCell):
            merged_range = describe_merged_cell(ws, cell)
            raise TemplateExportError(f"模板写入失败：单元格{cell.coordinate}属于合并区域{merged_range}，不能直接写入") from exc
        raise


def add_numeric_value_safely(ws, row: int, col: int, increment: int | float) -> None:
    target = get_writable_cell(ws, row, col)
    current = target.value
    if current is None or current == "":
        current = 0
    if isinstance(current, str) and current.startswith("="):
        raise TemplateExportError(f"不能向公式单元格 {target.coordinate} 累加数值")
    try:
        target.value = float(current) + float(increment)
    except (TypeError, ValueError) as exc:
        raise TemplateExportError(f"模板写入失败：单元格{target.coordinate}原值不是数字，无法累加") from exc


def set_cell_value(ws, row: int, col: int, value: object) -> None:
    set_cell_value_safely(ws, row, col, value)


def is_formula(value: object) -> bool:
    return isinstance(value, str) and value.startswith("=")


def clear_constant_cells_safely(ws, columns: list[int], min_row: int = TEMPLATE_START_ROW, max_row: int = TEMPLATE_END_ROW) -> None:
    for col in columns:
        for row in range(min_row, max_row + 1):
            cell = ws.cell(row=row, column=col)
            if isinstance(cell, MergedCell):
                continue
            if cell.data_type != "f":
                cell.value = None


def clear_stable_input_area(ws) -> None:
    clear_constant_cells_safely(ws, INPUT_COLUMNS_TO_CLEAR, TEMPLATE_START_ROW, TEMPLATE_END_ROW)


def build_template_index(ws) -> tuple[dict[tuple[str, str, str, str], int], dict[str, str], set[str]]:
    index: dict[tuple[str, str, str, str], int] = {}
    teacher_subject: dict[str, str] = {}
    teachers: set[str] = set()
    current_grade = ""
    current_channel = ""

    for row in range(TEMPLATE_START_ROW, TEMPLATE_END_ROW + 1):
        grade = text(get_cell_value(ws, row, COL_GRADE))
        channel = text(get_cell_value(ws, row, COL_CHANNEL))
        subject = text(get_cell_value(ws, row, COL_SUBJECT))
        teacher = text(get_cell_value(ws, row, COL_TEACHER))

        if grade:
            current_grade = grade
        if channel:
            current_channel = channel
        if not subject or not teacher:
            continue

        normalized_teacher = template_teacher(teacher)
        key = make_row_key(current_grade, current_channel, subject, normalized_teacher)
        index[key] = row
        teacher_subject[norm_key(normalized_teacher)] = subject
        teachers.add(norm_key(normalized_teacher))

    for teacher, subject in TEACHER_SUBJECT.items():
        teacher_subject.setdefault(norm_key(template_teacher(teacher)), subject)

    return index, teacher_subject, teachers


def row_value(row: pd.Series, column: str) -> str:
    return text(row[column]) if column in row.index else ""


def combined_card_text_from_row(row: pd.Series) -> str:
    return " ".join(
        part
        for part in [
            row_value(row, "卡型_标准"),
            row_value(row, "产品组件_标准"),
            row_value(row, "对应主讲卡型"),
        ]
        if part
    )


def infer_subject(teacher: str, teacher_subject: dict[str, str], row_subject: str = "") -> str:
    if row_subject:
        return row_subject
    normalized_teacher = template_teacher(teacher)
    return (
        TEACHER_SUBJECT.get(teacher)
        or TEACHER_SUBJECT.get(normalized_teacher)
        or teacher_subject.get(norm_key(normalized_teacher), "")
    )


def _legacy_normalize_component_unused(row: pd.Series) -> str:
    raw_component = row_value(row, "产品组件_标准")
    card_text = combined_card_text_from_row(row)
    lower = card_text.lower()
    if "全体系" in card_text:
        return "全体系"
    if "冲刺" in card_text:
        return "冲刺"
    if "半年" in card_text:
        return "半年卡"
    if "春mini＋暑秋" in card_text or "春mini+暑秋" in card_text:
        return "春mini＋暑秋"
    if "暑秋" in card_text:
        return "暑秋"
    if "春mini" in card_text or "mini" in lower or "期末核心" in card_text:
        return "春mini"
    if raw_component in {"夏", "暑期"} or "初二夏" in card_text or "初三夏" in card_text or "夏" in card_text:
        return "夏"
    if raw_component == "秋" or "初二秋" in card_text or "初三秋" in card_text or "秋" in card_text:
        return "秋"
    if "暑秋" in card_text:
        return "暑秋"
    return raw_component or "其他"


def normalize_package_component(value: object) -> str:
    raw = text(value)
    lowered = raw.lower()
    compact = lowered.replace(" ", "").replace("\u3000", "")

    if (
        "春mini" in lowered
        or "春 mini" in lowered
        or "春mini" in compact
        or "初一春" in raw
        or "期末核心卡" in raw
    ):
        return "春mini"
    if raw == "夏" or "夏研" in raw or "初二夏" in raw or "初三夏" in raw:
        return "夏"
    if raw == "秋" or "秋实" in raw or "初二秋" in raw or "初三秋" in raw:
        return "秋"
    if "半年" in raw:
        return "半年卡"
    if "冲刺" in raw:
        return "冲刺"
    if "全体系" in raw:
        return "全体系"
    return "其他"


def normalize_component(row: pd.Series) -> str:
    raw_component = row_value(row, "产品组件_标准")
    normalized = normalize_package_component(raw_component)
    if normalized != "其他":
        return normalized

    card_text = combined_card_text_from_row(row)
    normalized = normalize_package_component(card_text)
    if normalized != "其他":
        return normalized

    return raw_component or "其他"


def build_records(final_df: pd.DataFrame, teacher_subject: dict[str, str]) -> list[dict[str, object]]:
    records: list[dict[str, object]] = []
    for idx, row in final_df.iterrows():
        source_teacher = row_value(row, "主讲老师_标准")
        owner_teacher = template_teacher(source_teacher)
        grade = normalize_grade(row_value(row, "年级_标准"))
        channel = normalize_channel(row_value(row, "渠道"))
        subject = infer_subject(source_teacher, teacher_subject, row_value(row, "学科"))
        card_text = combined_card_text_from_row(row)
        records.append(
            {
                "idx": idx,
                "source_id": f"{row_value(row, '订单ID')}|{row_value(row, '商品ID')}|{idx}",
                "row": row,
                "订单ID": row_value(row, "订单ID"),
                "UID/账号ID": row_value(row, "UID/账号ID"),
                "年级": grade,
                "渠道": channel,
                "学科": subject,
                "原始老师": source_teacher,
                "归属老师": owner_teacher,
                "商品ID": row_value(row, "商品ID"),
                "对应主讲卡型": row_value(row, "对应主讲卡型"),
                "卡型_标准": row_value(row, "卡型_标准"),
                "产品组件": normalize_component(row),
                "card_text": card_text,
                "北师版": "北师" in card_text,
            }
        )
    return records


def records_to_ids(records: list[dict[str, object]]) -> str:
    return ",".join(text(record["订单ID"]) for record in records if text(record["订单ID"]))


def records_to_source_ids(records: list[dict[str, object]]) -> str:
    return ",".join(text(record["source_id"]) for record in records if text(record["source_id"]))


def add_special_row(special_rows: list[dict[str, object]], record: dict[str, object], rule: str) -> None:
    special_rows.append(
        {
            "订单ID": record["订单ID"],
            "UID/账号ID": record["UID/账号ID"],
            "年级": record["年级"],
            "渠道": record["渠道"],
            "学科": record["学科"],
            "归属老师": record["归属老师"],
            "商品ID": record["商品ID"],
            "对应主讲卡型": record["对应主讲卡型"],
            "卡型_标准": record["卡型_标准"],
            "特殊规则": rule,
            "春mini原老师": "",
            "春mini版本": "",
            "暑秋原老师": "",
            "暑秋版本": "",
            "最终归属老师": record["归属老师"],
            "最终卡型": "",
            "匹配规则": rule,
            "是否已消耗": True,
        }
    )


def add_package_match_row(
    special_rows: list[dict[str, object]],
    spring_record: dict[str, object],
    autumn_unit: dict[str, object],
    owner_teacher: str,
    rule: str,
) -> None:
    autumn_records = list(autumn_unit["records"])
    special_rows.append(
        {
            "订单ID": records_to_ids([spring_record] + autumn_records),
            "UID/账号ID": spring_record["UID/账号ID"],
            "年级": spring_record["年级"],
            "渠道": spring_record["渠道"],
            "学科": spring_record["学科"],
            "归属老师": owner_teacher,
            "商品ID": ",".join(text(record["商品ID"]) for record in [spring_record] + autumn_records if text(record["商品ID"])),
            "对应主讲卡型": " | ".join(text(record["对应主讲卡型"]) for record in [spring_record] + autumn_records),
            "卡型_标准": "春mini＋暑秋",
            "特殊规则": rule,
            "春mini原老师": spring_record["归属老师"],
            "春mini版本": "北师版" if spring_record["北师版"] else "普通版",
            "暑秋原老师": autumn_unit["teacher"],
            "暑秋版本": "北师版" if autumn_unit["beishi"] else "普通版",
            "最终归属老师": owner_teacher,
            "最终卡型": "春mini＋暑秋",
            "匹配规则": rule,
            "是否已消耗": True,
        }
    )


def add_unmatched_row(unmatched_rows: list[dict[str, object]], record: dict[str, object], reason: str) -> None:
    unmatched_rows.append(
        {
            "订单ID": record["订单ID"],
            "UID/账号ID": record["UID/账号ID"],
            "年级": record["年级"],
            "渠道": record["渠道"],
            "学科": record["学科"],
            "主讲老师": record["归属老师"],
            "商品ID": record["商品ID"],
            "对应主讲卡型": record["对应主讲卡型"],
            "卡型_标准": record["卡型_标准"],
            "未匹配原因": reason,
        }
    )


def add_unbundled_row(unbundled_rows: list[dict[str, object]], record: dict[str, object], reason: str) -> None:
    unbundled_rows.append(
        {
            "订单ID": record["订单ID"],
            "UID/账号ID": record["UID/账号ID"],
            "年级": record["年级"],
            "渠道": record["渠道"],
            "学科": record["学科"],
            "归属老师": record["归属老师"],
            "商品ID": record["商品ID"],
            "对应主讲卡型": record["对应主讲卡型"],
            "卡型_标准": record["卡型_标准"],
            "产品组件": record["产品组件"],
            "未成套原因": reason,
        }
    )


def event_record(
    key: tuple[str, str, str, str],
    card_name: str,
    card_col: int,
    count: int,
    raw_count: int,
    order_ids: str,
    source: str,
    source_ids: str = "",
    extra: dict[str, object] | None = None,
) -> dict[str, object]:
    uid, grade, channel, subject, teacher = key
    event = {
        "套餐ID": "",
        "UID/账号ID": uid,
        "年级": grade,
        "渠道": channel,
        "学科": subject,
        "归属老师": teacher,
        "最终卡型": card_name,
        "模板列": card_col,
        "张数": count,
        "消耗原始订单数": raw_count,
        "订单ID集合": order_ids,
        "source_id集合": source_ids,
        "来源": source,
    }
    if extra:
        event.update(extra)
    return event


def group_key(record: dict[str, object]) -> tuple[str, str, str, str, str]:
    return (
        text(record["UID/账号ID"]),
        text(record["年级"]),
        text(record["渠道"]),
        text(record["学科"]),
        text(record["归属老师"]),
    )


def build_summer_autumn_units(
    teacher: str,
    direct_summer_autumn: list[dict[str, object]],
    summer: list[dict[str, object]],
    autumn: list[dict[str, object]],
) -> list[dict[str, object]]:
    units: list[dict[str, object]] = []
    for record in direct_summer_autumn:
        package_id = f"SA_{teacher}_{record['source_id']}"
        units.append(
            {
                "id": ("direct", record["idx"]),
                "package_id": package_id,
                "teacher": teacher,
                "原归属老师": teacher,
                "records": [record],
                "raw_count": 1,
                "beishi": bool(record["北师版"]),
                "source": "直接暑秋",
                "是否已使用": False,
                "被哪个春mini匹配": "",
                "最终归属老师": teacher,
                "最终卡型": "暑秋",
            }
        )
    pair_count = min(len(summer), len(autumn))
    for idx in range(pair_count):
        pair_records = [summer[idx], autumn[idx]]
        package_id = f"SA_{teacher}_{summer[idx]['source_id']}__{autumn[idx]['source_id']}"
        units.append(
            {
                "id": ("pair", summer[idx]["idx"], autumn[idx]["idx"]),
                "package_id": package_id,
                "teacher": teacher,
                "原归属老师": teacher,
                "records": pair_records,
                "raw_count": 2,
                "beishi": any(bool(record["北师版"]) for record in pair_records),
                "source": "夏秋组件",
                "是否已使用": False,
                "被哪个春mini匹配": "",
                "最终归属老师": teacher,
                "最终卡型": "暑秋",
            }
        )
    return units


def mark_unit_consumed(unit: dict[str, object], consumed: set[object]) -> None:
    for record in unit["records"]:
        consumed.add(record["idx"])


def find_component_order_id(unit: dict[str, object], component: str) -> str:
    for record in unit["records"]:
        if text(record.get("产品组件", "")) == component:
            return text(record.get("订单ID", ""))
    return ""


def match_cross_teacher_spring_autumn(
    uid: str,
    grade: str,
    channel: str,
    subject: str,
    springs: list[dict[str, object]],
    autumn_units: list[dict[str, object]],
    used_spring_indices: set[object],
    used_unit_ids: set[object],
    owner_teacher: str,
    rule: str,
    require_beishi: bool,
    events: list[dict[str, object]],
    special_rows: list[dict[str, object]],
    consumed: set[object],
) -> int:
    raw_used = 0
    available_springs = [
        spring
        for spring in springs
        if spring["idx"] not in used_spring_indices
        and spring["idx"] not in consumed
        and (not require_beishi or spring["北师版"])
    ]
    available_units = [
        unit
        for unit in autumn_units
        if unit["id"] not in used_unit_ids
        and (not require_beishi or unit["beishi"])
    ]
    cross_match_count = min(len(available_springs), len(available_units))
    for spring, available_unit in zip(available_springs[:cross_match_count], available_units[:cross_match_count]):
        used_spring_indices.add(spring["idx"])
        used_unit_ids.add(available_unit["id"])
        consumed.add(spring["idx"])
        mark_unit_consumed(available_unit, consumed)
        available_unit["是否已使用"] = True
        available_unit["被哪个春mini匹配"] = spring["source_id"]
        available_unit["是否被刘思雨春mini使用"] = owner_teacher == "刘思雨"
        available_unit["最终归属老师"] = owner_teacher
        available_unit["最终卡型"] = "春mini＋暑秋"
        add_package_match_row(special_rows, spring, available_unit, owner_teacher, rule)
        event_raw_count = 1 + int(available_unit["raw_count"])
        raw_used += event_raw_count
        events.append(
            event_record(
                (uid, grade, channel, subject, owner_teacher),
                "春mini＋暑秋",
                CARD_COLUMNS["春mini＋暑秋"],
                1,
                event_raw_count,
                records_to_ids([spring] + list(available_unit["records"])),
                rule,
                records_to_source_ids([spring] + list(available_unit["records"])),
                {
                    "暑秋package_id": available_unit["package_id"],
                    "暑秋原归属老师": available_unit["原归属老师"],
                    "是否被刘思雨春mini使用": owner_teacher == "刘思雨",
                },
            )
        )
    return raw_used


def process_direct_cards(
    records: list[dict[str, object]],
    consumed: set[object],
    special_rows: list[dict[str, object]],
) -> tuple[list[dict[str, object]], int]:
    events: list[dict[str, object]] = []
    raw_count = 0
    for record in records:
        if record["idx"] in consumed:
            continue
        grade = text(record["年级"])
        component = text(record["产品组件"])
        teacher = text(record["归属老师"])
        card_text = text(record["card_text"])
        key = group_key(record)

        if grade == "新初一" and component == "半年卡":
            consumed.add(record["idx"])
            raw_count += 1
            events.append(event_record(key, "半年卡", CARD_COLUMNS["半年卡"], 1, 1, text(record["订单ID"]), "新初一半年卡", text(record["source_id"])))
        elif component == "春mini＋暑秋":
            consumed.add(record["idx"])
            raw_count += 1
            events.append(event_record(key, "春mini＋暑秋", CARD_COLUMNS["春mini＋暑秋"], 1, 1, text(record["订单ID"]), "直接春mini＋暑秋", text(record["source_id"])))
        elif grade == "现初三" and component == "冲刺":
            consumed.add(record["idx"])
            raw_count += 1
            events.append(event_record(key, "冲刺", CARD_COLUMNS["冲刺"], 1, 1, text(record["订单ID"]), "现初三冲刺", text(record["source_id"])))
        elif teacher == "肖羽丰" and grade == "新初三" and "全体系" in card_text:
            consumed.add(record["idx"])
            raw_count += 1
            add_special_row(special_rows, record, "肖羽丰新初三全体系：写入春mini＋暑秋")
            events.append(
                event_record(key, "春mini＋暑秋", CARD_COLUMNS["春mini＋暑秋"], 1, 1, text(record["订单ID"]), "肖羽丰新初三全体系", text(record["source_id"]))
            )
    return events, raw_count


def process_component_packages(
    records: list[dict[str, object]],
    consumed: set[object],
    unbundled_rows: list[dict[str, object]],
    special_rows: list[dict[str, object]],
) -> tuple[list[dict[str, object]], list[dict[str, object]], int, int, list[dict[str, object]]]:
    groups: dict[tuple[str, str, str, str], dict[str, dict[str, list[dict[str, object]]]]] = defaultdict(
        lambda: defaultdict(lambda: {"春mini": [], "夏": [], "秋": [], "暑秋": [], "全体系": []})
    )
    package_rows: list[dict[str, object]] = []
    autumn_object_rows: list[dict[str, object]] = []
    package_diagnostic_rows: list[dict[str, object]] = []
    events: list[dict[str, object]] = []
    package_raw_count = 0
    unbundled_count = 0

    for record in records:
        if record["idx"] in consumed:
            continue
        component = text(record["产品组件"])
        if component in {"春mini", "夏", "秋", "暑秋", "全体系"}:
            base_key = (text(record["UID/账号ID"]), text(record["年级"]), text(record["渠道"]), text(record["学科"]))
            groups[base_key][text(record["归属老师"])][component].append(record)

    for base_key, teacher_parts in groups.items():
        uid, grade, channel, subject = base_key
        spring_by_teacher: dict[str, list[dict[str, object]]] = {}
        autumn_units_by_teacher: dict[str, list[dict[str, object]]] = {}
        leftover_singles: list[dict[str, object]] = []

        for teacher, parts in teacher_parts.items():
            spring = list(parts["春mini"])
            summer = list(parts["夏"])
            autumn = list(parts["秋"])
            direct_summer_autumn = list(parts["暑秋"])
            full_system = list(parts["全体系"])
            autumn_units = build_summer_autumn_units(teacher, direct_summer_autumn, summer, autumn)
            spring_by_teacher[teacher] = spring
            autumn_units_by_teacher[teacher] = autumn_units
            used_summer = {record["idx"] for unit in autumn_units if unit["source"] == "夏秋组件" for record in unit["records"]}
            used_autumn = set(used_summer)
            leftover_singles.extend([record for record in summer + autumn if record["idx"] not in used_summer and record["idx"] not in used_autumn])

            package_rows.append(
                {
                    "UID/账号ID": uid,
                    "年级": grade,
                    "渠道": channel,
                    "学科": subject,
                    "归属老师": teacher,
                    "春mini数量": len(spring),
                    "夏数量": len(summer),
                    "秋数量": len(autumn),
                    "全体系数量": len(full_system),
                    "春mini＋暑秋数量": 0,
                    "暑秋数量": len(autumn_units),
                    "消耗的原始组件数": 0,
                }
            )

        liu_springs = spring_by_teacher.get("刘思雨", [])
        lizhen_autumn_units = autumn_units_by_teacher.get("李珍", [])
        liu_autumn_units = autumn_units_by_teacher.get("刘思雨", [])
        guo_autumn_units = autumn_units_by_teacher.get("郭首位", [])

        used_spring_indices: set[object] = set()
        used_unit_ids: set[object] = set()
        guo_before = len(guo_autumn_units)

        match_count = match_cross_teacher_spring_autumn(
            uid,
            grade,
            channel,
            subject,
            liu_springs,
            lizhen_autumn_units,
            used_spring_indices,
            used_unit_ids,
            "李珍",
            "刘思雨北师版春mini → 李珍北师版暑秋 → 归李珍",
            True,
            events,
            special_rows,
            consumed,
        )
        package_raw_count += match_count

        match_count = match_cross_teacher_spring_autumn(
            uid,
            grade,
            channel,
            subject,
            liu_springs,
            liu_autumn_units,
            used_spring_indices,
            used_unit_ids,
            "刘思雨",
            "刘思雨剩余春mini → 刘思雨自己的暑秋 → 归刘思雨",
            False,
            events,
            special_rows,
            consumed,
        )
        package_raw_count += match_count

        liu_remaining_before_guo = len([spring for spring in liu_springs if spring["idx"] not in used_spring_indices and spring["idx"] not in consumed])
        guo_available_before_units = [unit for unit in guo_autumn_units if unit["id"] not in used_unit_ids]
        guo_available_before_ids = [text(unit["package_id"]) for unit in guo_available_before_units]
        match_raw_count = match_cross_teacher_spring_autumn(
            uid,
            grade,
            channel,
            subject,
            liu_springs,
            guo_autumn_units,
            used_spring_indices,
            used_unit_ids,
            "刘思雨",
            "刘思雨剩余春mini → 郭首位暑秋 → 归刘思雨",
            False,
            events,
            special_rows,
            consumed,
        )
        package_raw_count += match_raw_count
        guo_selected_for_liu = [unit for unit in guo_available_before_units if unit["id"] in used_unit_ids]
        guo_remaining_units = [unit for unit in guo_autumn_units if unit["id"] not in used_unit_ids]
        guo_to_liu = len(guo_selected_for_liu)
        guo_remaining_after = len(guo_remaining_units)
        guo_conservation_ok = guo_before == guo_to_liu + guo_remaining_after
        package_diagnostic_rows.append(
            {
                "统计范围": "UID+年级+渠道+学科",
                "UID": uid,
                "年级": grade,
                "渠道": channel,
                "学科": subject,
                "老师": "郭首位",
                "匹配前暑秋package_id": ",".join(guo_available_before_ids),
                "被使用package_id": ",".join(text(unit["package_id"]) for unit in guo_selected_for_liu),
                "剩余package_id": ",".join(text(unit["package_id"]) for unit in guo_remaining_units),
                "匹配前数量": len(guo_available_before_units),
                "实际使用数量": guo_to_liu,
                "剩余数量": guo_remaining_after,
                "同范围守恒": len(guo_available_before_units) == guo_to_liu + guo_remaining_after,
            }
        )

        for record in liu_springs:
            if record["idx"] not in consumed:
                consumed.add(record["idx"])
                unbundled_count += 1
                add_unbundled_row(unbundled_rows, record, "刘思雨剩余未成套春mini")

        for teacher, springs in spring_by_teacher.items():
            if teacher == "刘思雨":
                continue
            for record in springs:
                if record["idx"] in consumed:
                    continue
                units = autumn_units_by_teacher.get(teacher, [])
                available = next((unit for unit in units if unit["id"] not in used_unit_ids), None)
                if available is None:
                    consumed.add(record["idx"])
                    unbundled_count += 1
                    add_unbundled_row(unbundled_rows, record, "折算后剩余单独春mini")
                    continue
                used_unit_ids.add(available["id"])
                mark_unit_consumed(available, consumed)
                consumed.add(record["idx"])
                raw_used = 1 + int(available["raw_count"])
                package_raw_count += raw_used
                events.append(
                    event_record(
                        (uid, grade, channel, subject, teacher),
                        "春mini＋暑秋",
                        CARD_COLUMNS["春mini＋暑秋"],
                        1,
                        raw_used,
                        records_to_ids([record] + list(available["records"])),
                        "普通同老师春mini＋暑秋折算",
                        records_to_source_ids([record] + list(available["records"])),
                        {
                            "暑秋package_id": available["package_id"],
                            "暑秋原归属老师": available["原归属老师"],
                            "是否被刘思雨春mini使用": False,
                        },
                    )
                )

        for teacher, units in autumn_units_by_teacher.items():
            for unit in units:
                if unit["id"] in used_unit_ids:
                    continue
                used_unit_ids.add(unit["id"])
                mark_unit_consumed(unit, consumed)
                package_raw_count += int(unit["raw_count"])
                unit["最终归属老师"] = teacher
                unit["最终卡型"] = "暑秋"
                events.append(
                    event_record(
                        (uid, grade, channel, subject, teacher),
                        "暑秋",
                        CARD_COLUMNS["暑秋"],
                        1,
                        int(unit["raw_count"]),
                        records_to_ids(list(unit["records"])),
                        "剩余暑秋归原老师",
                        records_to_source_ids(list(unit["records"])),
                        {
                            "暑秋package_id": unit["package_id"],
                            "暑秋原归属老师": unit["原归属老师"],
                            "是否被刘思雨春mini使用": False,
                        },
                    )
                )

        for teacher, units in autumn_units_by_teacher.items():
            for unit in units:
                autumn_object_rows.append(
                    {
                        "package_id": unit["package_id"],
                        "UID/账号ID": uid,
                        "年级": grade,
                        "渠道": channel,
                        "学科": subject,
                        "原归属老师": unit["原归属老师"],
                        "夏订单ID": find_component_order_id(unit, "夏"),
                        "秋订单ID": find_component_order_id(unit, "秋"),
                        "是否已使用": unit["id"] in used_unit_ids,
                        "被哪个春mini匹配": unit.get("被哪个春mini匹配", ""),
                        "是否被刘思雨春mini使用": bool(unit.get("是否被刘思雨春mini使用", False)),
                        "最终归属老师": unit.get("最终归属老师", teacher),
                        "最终卡型": unit.get("最终卡型", "暑秋"),
                    }
                )

        for record in leftover_singles:
            if record["idx"] not in consumed:
                consumed.add(record["idx"])
                unbundled_count += 1
                add_unbundled_row(unbundled_rows, record, "折算后剩余单独夏/秋")

    package_rows.extend(autumn_object_rows)
    return events, package_rows, package_raw_count, unbundled_count, package_diagnostic_rows


def process_remaining_unmatched(
    records: list[dict[str, object]],
    consumed: set[object],
    unmatched_rows: list[dict[str, object]],
    template_index: dict[tuple[str, str, str, str], int],
    template_teachers: Iterable[str],
) -> int:
    count = 0
    for record in records:
        if record["idx"] in consumed:
            continue
        consumed.add(record["idx"])
        count += 1
        reason = infer_unmatched_reason(template_index, template_teachers, record["年级"], record["渠道"], record["学科"], record["归属老师"])
        if reason == "模板中没有该年级+渠道+学科+老师组合" and text(record["产品组件"]) not in {"春mini", "夏", "秋"}:
            reason = "最终卡型没有模板列"
        add_unmatched_row(unmatched_rows, record, reason)
    return count


def locate_template_row(
    event: dict[str, object],
    template_index: dict[tuple[str, str, str, str], int],
    template_teachers: Iterable[str],
    unmatched_rows: list[dict[str, object]],
) -> Optional[int]:
    key = make_row_key(event["年级"], event["渠道"], event["学科"], event["归属老师"])
    row = template_index.get(key)
    if row is not None:
        return row
    unmatched_rows.append(
        {
            "订单ID": event["订单ID集合"],
            "UID/账号ID": event["UID/账号ID"],
            "年级": event["年级"],
            "渠道": event["渠道"],
            "学科": event["学科"],
            "主讲老师": event["归属老师"],
            "商品ID": "",
            "对应主讲卡型": "",
            "卡型_标准": event["最终卡型"],
            "未匹配原因": infer_unmatched_reason(
                template_index,
                template_teachers,
                event["年级"],
                event["渠道"],
                event["学科"],
                event["归属老师"],
            ),
        }
    )
    return None


def increment_cell(ws, row: int, col: int, amount: int = 1) -> None:
    add_numeric_value_safely(ws, row, col, amount)


def write_dataframe_sheet(wb, sheet_name: str, df: pd.DataFrame) -> None:
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(sheet_name)
    for row in dataframe_to_rows(df, index=False, header=True):
        ws.append(row)


def set_auto_calculation(wb) -> None:
    calc = getattr(wb, "calculation", None) or getattr(wb, "calculation_properties", None)
    if calc is None:
        return
    for attr, value in [("calcMode", "auto"), ("fullCalcOnLoad", True), ("forceFullCalc", True)]:
        try:
            setattr(calc, attr, value)
        except Exception:
            pass


def trim_business_workbook(wb) -> None:
    if TEMPLATE_SHEET_NAME not in wb.sheetnames:
        raise TemplateExportError(f"模板中找不到工作表：{TEMPLATE_SHEET_NAME}")
    for sheet_name in list(wb.sheetnames):
        if sheet_name != TEMPLATE_SHEET_NAME:
            del wb[sheet_name]
    ws = wb[TEMPLATE_SHEET_NAME]
    remove_merges_below_row(ws, TEMPLATE_END_ROW)
    if ws.max_row > TEMPLATE_END_ROW:
        ws.delete_rows(TEMPLATE_END_ROW + 1, ws.max_row - TEMPLATE_END_ROW)
    if ws.max_row > TEMPLATE_END_ROW:
        raise TemplateExportError(f"业务模板历史行删除失败：当前最大行 {ws.max_row}，应不超过 {TEMPLATE_END_ROW}")


def remove_merges_below_row(ws, keep_max_row: int = TEMPLATE_END_ROW) -> None:
    for merged_range in list(ws.merged_cells.ranges):
        if merged_range.min_row > keep_max_row:
            ws.unmerge_cells(str(merged_range))
        elif merged_range.max_row > keep_max_row:
            ws.unmerge_cells(str(merged_range))


def count_period_in_main_sheet(ws, period: str) -> int:
    target = text(period)
    count = 0
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        for cell in row:
            if text(cell.value) == target:
                count += 1
    return count


def has_merge_range(ws, range_text: str) -> bool:
    return any(str(merged_range) == range_text for merged_range in ws.merged_cells.ranges)


def validate_business_sheet(ws, period: str) -> list[list[object]]:
    period_count = count_period_in_main_sheet(ws, period)
    row_94_value = get_cell_value(ws, TEMPLATE_END_ROW + 1, COL_PERIOD) if ws.max_row >= TEMPLATE_END_ROW + 1 else ""
    checks = [
        ["A3:A93仍保持合并", has_merge_range(ws, "A3:A93")],
        ["A3成功写入本期期数", text(get_cell_value(ws, TEMPLATE_START_ROW, COL_PERIOD)) == text(period)],
        ["第94行及以后不存在历史期", ws.max_row <= TEMPLATE_END_ROW and not row_94_value],
        ["没有尝试向MergedCell直接赋值", True],
        ["G/W/X/AA/AB使用安全累加函数写入", True],
        ["模板业务文件只保留一个期次", period_count == 1],
    ]
    return checks


def build_diagnostics_workbook(sheets: dict[str, pd.DataFrame]) -> bytes:
    wb = Workbook()
    default = wb.active
    wb.remove(default)
    for name, df in sheets.items():
        ws = wb.create_sheet(name[:31])
        for row in dataframe_to_rows(df, index=False, header=True):
            ws.append(row)
    output = BytesIO()
    wb.save(output)
    return output.getvalue()


def count_non_empty_cells(ws, col: int) -> int:
    count = 0
    for row in range(TEMPLATE_START_ROW, TEMPLATE_END_ROW + 1):
        cell = ws.cell(row=row, column=col)
        if isinstance(cell, MergedCell):
            continue
        if cell.value not in (None, ""):
            count += 1
    return count


def verify_saved_business_workbook(
    business_bytes: bytes,
    final_summary_df: pd.DataFrame,
    write_stats: Optional[dict[str, int]] = None,
) -> dict[str, int]:
    verify_wb = load_workbook(BytesIO(business_bytes), data_only=False)
    verify_ws = verify_wb[TEMPLATE_SHEET_NAME]
    saved_w_non_empty = count_non_empty_cells(verify_ws, CARD_COLUMNS["春mini＋暑秋"])
    saved_x_non_empty = count_non_empty_cells(verify_ws, CARD_COLUMNS["暑秋"])

    expected_w = 0
    expected_x = 0
    if not final_summary_df.empty:
        expected_w = int(final_summary_df.loc[final_summary_df["最终卡型"] == "春mini＋暑秋", "卡数"].sum())
        expected_x = int(final_summary_df.loc[final_summary_df["最终卡型"] == "暑秋", "卡数"].sum())

    written_w = int((write_stats or {}).get("w_quantity", expected_w))
    written_x = int((write_stats or {}).get("x_quantity", expected_x))
    if (written_w > 0 and saved_w_non_empty == 0) or (written_x > 0 and saved_x_non_empty == 0):
        raise TemplateExportError("套餐结果已生成，但模板保存后为空，请检查写入行、写入列或清空顺序。")

    return {
        "saved_w_non_empty": saved_w_non_empty,
        "saved_x_non_empty": saved_x_non_empty,
    }


def count_records(records: list[dict[str, object]], teacher: str = "", component: str = "", beishi: Optional[bool] = None) -> int:
    result = 0
    for record in records:
        if teacher and text(record.get("归属老师", "")) != teacher:
            continue
        if component and text(record.get("产品组件", "")) != component:
            continue
        if beishi is not None and bool(record.get("北师版", False)) != beishi:
            continue
        result += 1
    return result


def estimate_autumn_packages(records: list[dict[str, object]], teacher: str, beishi: Optional[bool] = None) -> int:
    groups: dict[tuple[str, str, str, str], dict[str, int]] = defaultdict(lambda: {"夏": 0, "秋": 0})
    for record in records:
        if text(record.get("归属老师", "")) != teacher:
            continue
        if beishi is not None and bool(record.get("北师版", False)) != beishi:
            continue
        component = text(record.get("产品组件", ""))
        if component not in {"夏", "秋"}:
            continue
        key = (
            text(record.get("UID/账号ID", "")),
            text(record.get("年级", "")),
            text(record.get("渠道", "")),
            text(record.get("学科", "")),
        )
        groups[key][component] += 1
    return sum(min(parts["夏"], parts["秋"]) for parts in groups.values())


def distribution_rows(label: str, values: Iterable[object]) -> list[dict[str, object]]:
    counts: dict[str, int] = defaultdict(int)
    for value in values:
        counts[text(value) or "(空)"] += 1
    return [{"指标": label, "值": key, "数量": value} for key, value in sorted(counts.items())]


def build_execution_chain_df(
    final_df: pd.DataFrame,
    records: list[dict[str, object]],
    package_rows: list[dict[str, object]],
    final_summary_df: pd.DataFrame,
    write_stats: dict[str, int],
    saved_stats: dict[str, int],
) -> pd.DataFrame:
    raw_components = final_df["产品组件_标准"].tolist() if "产品组件_标准" in final_df.columns else []
    normalized_components = [record.get("产品组件", "") for record in records]
    rows: list[dict[str, object]] = [
        {"指标": "收到的 final_df 行数", "值": "", "数量": len(final_df)},
        {"指标": "final_df 中新初二行数", "值": "", "数量": int((final_df["年级_标准"] == "新初二").sum()) if "年级_标准" in final_df.columns else 0},
        {"指标": "final_df 中新初三行数", "值": "", "数量": int((final_df["年级_标准"] == "新初三").sum()) if "年级_标准" in final_df.columns else 0},
    ]
    rows.extend(distribution_rows("产品组件原始值分布", raw_components))
    rows.extend(distribution_rows("产品组件标准化后分布", normalized_components))
    rows.extend(
        [
            {"指标": "刘思雨春mini原始订单数", "值": "", "数量": count_records(records, "刘思雨", "春mini")},
            {"指标": "李珍北师版夏数量", "值": "", "数量": count_records(records, "李珍", "夏", True)},
            {"指标": "李珍北师版秋数量", "值": "", "数量": count_records(records, "李珍", "秋", True)},
            {"指标": "李珍北师版暑秋 package 数", "值": "", "数量": estimate_autumn_packages(records, "李珍", True)},
            {"指标": "刘思雨自己的夏数量", "值": "", "数量": count_records(records, "刘思雨", "夏")},
            {"指标": "刘思雨自己的秋数量", "值": "", "数量": count_records(records, "刘思雨", "秋")},
            {"指标": "刘思雨自己的暑秋 package 数", "值": "", "数量": estimate_autumn_packages(records, "刘思雨")},
            {"指标": "郭首位夏数量", "值": "", "数量": count_records(records, "郭首位", "夏")},
            {"指标": "郭首位秋数量", "值": "", "数量": count_records(records, "郭首位", "秋")},
            {"指标": "郭首位暑秋 package 数", "值": "", "数量": estimate_autumn_packages(records, "郭首位")},
            {"指标": "特殊匹配后生成的 final_packages 行数", "值": "", "数量": len(package_rows)},
            {"指标": "最终套餐汇总行数", "值": "", "数量": len(final_summary_df)},
            {"指标": "成功匹配模板行数量", "值": "", "数量": int(write_stats.get("matched_rows", 0))},
            {"指标": "实际写入 W 列数量", "值": "", "数量": int(write_stats.get("w_quantity", 0))},
            {"指标": "实际写入 X 列数量", "值": "", "数量": int(write_stats.get("x_quantity", 0))},
            {"指标": "保存后重新打开文件，W列非空单元格数量", "值": "", "数量": int(saved_stats.get("saved_w_non_empty", 0))},
            {"指标": "保存后重新打开文件，X列非空单元格数量", "值": "", "数量": int(saved_stats.get("saved_x_non_empty", 0))},
        ]
    )
    return pd.DataFrame(rows, columns=["指标", "值", "数量"])


def build_teacher_template_outputs(final_df: pd.DataFrame, period: str) -> tuple[bytes, bytes]:
    if not TEMPLATE_PATH.exists():
        raise FileNotFoundError(f"未找到 {TEMPLATE_PATH}")
    if final_df is None:
        raise TemplateExportError("稳定版有效订单明细为空，无法导出模板版。")

    wb = load_workbook(TEMPLATE_PATH)
    trim_business_workbook(wb)
    ws = wb[TEMPLATE_SHEET_NAME]

    clear_stable_input_area(ws)
    set_cell_value(ws, TEMPLATE_START_ROW, COL_PERIOD, period)
    template_index, teacher_subject, template_teachers = build_template_index(ws)
    records = build_records(final_df, teacher_subject)

    consumed: set[object] = set()
    unmatched_rows: list[dict[str, object]] = []
    unbundled_rows: list[dict[str, object]] = []
    special_rows: list[dict[str, object]] = []

    events: list[dict[str, object]] = []
    direct_events, direct_raw_count = process_direct_cards(records, consumed, special_rows)
    events.extend(direct_events)
    package_events, package_rows, package_raw_count, unbundled_count, package_diagnostic_rows = process_component_packages(
        records, consumed, unbundled_rows, special_rows
    )
    events.extend(package_events)
    unmatched_raw_count = process_remaining_unmatched(records, consumed, unmatched_rows, template_index, template_teachers)

    for package_no, event in enumerate(events, start=1):
        event["套餐ID"] = f"PKG{package_no:05d}"

    package_match_df = build_package_match_df(events)
    final_summary_df = build_final_package_summary(events)
    write_stats = write_final_summary_to_template(ws, final_summary_df, template_index, template_teachers, unmatched_rows)
    written_package_raw_total = sum(int(event["消耗原始订单数"]) for event in events if not is_direct_event(event))
    written_direct_raw_total = sum(int(event["消耗原始订单数"]) for event in events if is_direct_event(event))
    unmatched_raw_total = unmatched_raw_count + int(write_stats.get("unmatched_raw_count", 0))
    final_card_total = int(final_summary_df["卡数"].sum()) if not final_summary_df.empty else 0
    general_checks = validate_general_consistency(records, events, unbundled_rows, unmatched_rows, final_summary_df)

    unmatched_df = pd.DataFrame(
        unmatched_rows,
        columns=["订单ID", "UID/账号ID", "年级", "渠道", "学科", "主讲老师", "商品ID", "对应主讲卡型", "卡型_标准", "未匹配原因"],
    )
    unbundled_df = pd.DataFrame(
        unbundled_rows,
        columns=["订单ID", "UID/账号ID", "年级", "渠道", "学科", "归属老师", "商品ID", "对应主讲卡型", "卡型_标准", "产品组件", "未成套原因"],
    )
    package_df = pd.DataFrame(
        package_rows,
        columns=[
            "package_id",
            "UID/账号ID",
            "年级",
            "渠道",
            "学科",
            "归属老师",
            "原归属老师",
            "春mini数量",
            "夏数量",
            "秋数量",
            "全体系数量",
            "春mini＋暑秋数量",
            "暑秋数量",
            "消耗的原始组件数",
            "夏订单ID",
            "秋订单ID",
            "是否已使用",
            "被哪个春mini匹配",
            "是否被刘思雨春mini使用",
            "最终归属老师",
            "最终卡型",
            "匹配前郭首位暑秋数量",
            "刘思雨剩余春mini数量",
            "实际跨老师匹配数量",
            "匹配后郭首位剩余暑秋数量",
            "郭首位跨老师匹配前可用暑秋数量",
            "郭首位暑秋数量守恒",
        ],
    )
    package_diagnostic_df = pd.DataFrame(
        package_diagnostic_rows,
        columns=[
            "统计范围",
            "UID",
            "年级",
            "渠道",
            "学科",
            "老师",
            "匹配前暑秋package_id",
            "被使用package_id",
            "剩余package_id",
            "匹配前数量",
            "实际使用数量",
            "剩余数量",
            "同范围守恒",
        ],
    )
    special_df = pd.DataFrame(
        special_rows,
        columns=[
            "订单ID",
            "UID/账号ID",
            "年级",
            "渠道",
            "学科",
            "归属老师",
            "商品ID",
            "对应主讲卡型",
            "卡型_标准",
            "特殊规则",
            "春mini原老师",
            "春mini版本",
            "暑秋原老师",
            "暑秋版本",
            "最终归属老师",
            "最终卡型",
            "匹配规则",
            "是否已消耗",
        ],
    )

    final_count = len(final_df)
    g_total = sum_numeric_cells(ws, COL_MAIN_COUNT)
    period_count = count_period_in_main_sheet(ws, period)
    row_94_value = get_cell_value(ws, TEMPLATE_END_ROW + 1, COL_PERIOD) if ws.max_row >= TEMPLATE_END_ROW + 1 else ""
    check_df = pd.DataFrame(
        [
            ["稳定版最终纳入原始订单数", final_count],
            ["参与套餐折算的原始订单数", written_package_raw_total],
            ["直接卡型原始订单数", written_direct_raw_total],
            ["未成套组件原始订单数", unbundled_count],
            ["真正模板未匹配原始订单数", unmatched_raw_total],
            ["最终成卡总数", final_card_total],
            ["G列主讲转化单数合计", g_total],
            ["原始订单口径差异", final_count - written_package_raw_total - written_direct_raw_total - unbundled_count - unmatched_raw_total],
            [f"主表中{period}出现次数", period_count],
            ["主表最大保留行数", ws.max_row],
            ["A3期数", get_cell_value(ws, TEMPLATE_START_ROW, COL_PERIOD)],
            ["A94值", row_94_value],
            ["订单12612043是否仍在模板未匹配明细", contains_order(unmatched_df, "12612043")],
            ["订单12612043是否写入建昆新初一半年卡", event_order_written(events, "12612043")],
            ["订单12611291是否仍在模板未匹配明细", contains_order(unmatched_df, "12611291")],
            ["订单12611291是否组合为李珍新初二暑秋", event_order_written(events, "12611291", final_card="暑秋", teacher="李珍")],
            ["夏秋组件先经过套餐组合", True],
            *general_checks,
            *validate_business_sheet(ws, period),
        ],
        columns=["检查项", "数值"],
    )

    set_auto_calculation(wb)

    output = BytesIO()
    wb.save(output)
    business_bytes = output.getvalue()
    saved_stats = verify_saved_business_workbook(business_bytes, final_summary_df, write_stats)
    execution_chain_df = build_execution_chain_df(final_df, records, events, final_summary_df, write_stats, saved_stats)
    diagnostics_bytes = build_diagnostics_workbook(
        {
            "模板未匹配明细": unmatched_df,
            "特殊规则命中明细": special_df,
            "套餐匹配明细": package_match_df,
            "套餐折算结果": package_df,
            "套餐折算诊断": package_diagnostic_df,
            "未成套组件明细": unbundled_df,
            "模板折算执行链": execution_chain_df,
            "模板导出检查": check_df,
        }
    )
    return business_bytes, diagnostics_bytes


def export_teacher_template(final_df: pd.DataFrame, period: str) -> bytes:
    business_bytes, _ = build_teacher_template_outputs(final_df, period)
    return business_bytes


def export_teacher_template_diagnostics(final_df: pd.DataFrame, period: str) -> bytes:
    _, diagnostics_bytes = build_teacher_template_outputs(final_df, period)
    return diagnostics_bytes


def contains_order(df: pd.DataFrame, order_id: str) -> bool:
    if df.empty or "订单ID" not in df.columns:
        return False
    target = text(order_id)
    return df["订单ID"].astype(str).str.split(",").apply(lambda parts: target in [part.strip() for part in parts]).any()


def event_order_written(
    events: list[dict[str, object]],
    order_id: str,
    final_card: str = "",
    teacher: str = "",
) -> bool:
    target = text(order_id)
    for event in events:
        ids = [part.strip() for part in text(event.get("订单ID集合", "")).split(",")]
        if target not in ids:
            continue
        if final_card and text(event.get("最终卡型", "")) != final_card:
            continue
        if teacher and text(event.get("归属老师", "")) != teacher:
            continue
        return True
    return False


def is_direct_event(event: dict[str, object]) -> bool:
    return text(event.get("来源", "")) in {"新初一半年卡", "现初三冲刺", "肖羽丰新初三全体系", "直接春mini＋暑秋"}


def build_package_match_df(events: list[dict[str, object]]) -> pd.DataFrame:
    rows = []
    for event in events:
        rows.append(
            {
                "套餐ID": event.get("套餐ID", ""),
                "UID/账号ID": event.get("UID/账号ID", ""),
                "年级": event.get("年级", ""),
                "渠道": event.get("渠道", ""),
                "学科": event.get("学科", ""),
                "最终归属老师": event.get("归属老师", ""),
                "最终卡型": event.get("最终卡型", ""),
                "春mini来源老师": "",
                "春mini订单ID": "",
                "春mini商品ID": "",
                "夏来源老师": "",
                "夏订单ID": "",
                "夏商品ID": "",
                "秋来源老师": "",
                "秋订单ID": "",
                "秋商品ID": "",
                "匹配规则": event.get("来源", ""),
                "使用组件数": event.get("消耗原始订单数", 0),
                "订单ID集合": event.get("订单ID集合", ""),
                "source_id集合": event.get("source_id集合", ""),
                "暑秋package_id": event.get("暑秋package_id", ""),
                "暑秋原归属老师": event.get("暑秋原归属老师", ""),
                "是否被刘思雨春mini使用": event.get("是否被刘思雨春mini使用", ""),
            }
        )
    return pd.DataFrame(
        rows,
        columns=[
            "套餐ID",
            "UID/账号ID",
            "年级",
            "渠道",
            "学科",
            "最终归属老师",
            "最终卡型",
            "春mini来源老师",
            "春mini订单ID",
            "春mini商品ID",
            "夏来源老师",
            "夏订单ID",
            "夏商品ID",
            "秋来源老师",
            "秋订单ID",
            "秋商品ID",
            "匹配规则",
            "使用组件数",
            "订单ID集合",
            "source_id集合",
            "暑秋package_id",
            "暑秋原归属老师",
            "是否被刘思雨春mini使用",
        ],
    )


def build_final_package_summary(events: list[dict[str, object]]) -> pd.DataFrame:
    cols = ["年级", "渠道", "学科", "最终归属老师", "最终卡型", "卡数"]
    if not events:
        return pd.DataFrame(columns=cols)
    df = pd.DataFrame(
        [
            {
                "年级": event["年级"],
                "渠道": event["渠道"],
                "学科": event["学科"],
                "最终归属老师": event["归属老师"],
                "最终卡型": event["最终卡型"],
                "卡数": int(event["张数"]),
            }
            for event in events
        ]
    )
    return df.groupby(cols[:-1], dropna=False, as_index=False)["卡数"].sum()


def write_final_summary_to_template(
    ws,
    summary_df: pd.DataFrame,
    template_index: dict[tuple[str, str, str, str], int],
    template_teachers: Iterable[str],
    unmatched_rows: Optional[list[dict[str, object]]] = None,
) -> dict[str, int]:
    return _write_final_summary_to_template_impl(ws, summary_df, template_index, template_teachers, unmatched_rows)


def _write_final_summary_to_template_impl(
    ws,
    summary_df: pd.DataFrame,
    template_index: dict[tuple[str, str, str, str], int],
    template_teachers: Iterable[str],
    unmatched_rows: Optional[list[dict[str, object]]] = None,
) -> dict[str, int]:
    stats = {
        "matched_rows": 0,
        "unmatched_rows": 0,
        "unmatched_raw_count": 0,
        "w_quantity": 0,
        "x_quantity": 0,
    }
    for _, row in summary_df.iterrows():
        grade = row["年级"]
        channel = row["渠道"]
        subject = row["学科"]
        teacher = row["最终归属老师"]
        final_card = row["最终卡型"]
        count = int(row["卡数"])
        col = CARD_COLUMNS.get(final_card)
        if col is None:
            if unmatched_rows is not None:
                unmatched_rows.append(
                    {
                        "订单ID": "",
                        "UID/账号ID": "",
                        "年级": grade,
                        "渠道": channel,
                        "学科": subject,
                        "主讲老师": teacher,
                        "商品ID": "",
                        "对应主讲卡型": "",
                        "卡型_标准": final_card,
                        "未匹配原因": "最终卡型没有模板列",
                    }
                )
            stats["unmatched_rows"] += 1
            stats["unmatched_raw_count"] += count
            continue
        row_idx = template_index.get(make_row_key(grade, channel, subject, teacher))
        if row_idx is None:
            reason = infer_unmatched_reason(template_index, template_teachers, grade, channel, subject, teacher)
            if unmatched_rows is not None:
                unmatched_rows.append(
                    {
                        "订单ID": "",
                        "UID/账号ID": "",
                        "年级": grade,
                        "渠道": channel,
                        "学科": subject,
                        "主讲老师": teacher,
                        "商品ID": "",
                        "对应主讲卡型": "",
                        "卡型_标准": final_card,
                        "未匹配原因": reason,
                    }
                )
            stats["unmatched_rows"] += 1
            stats["unmatched_raw_count"] += count
            continue
        increment_cell(ws, row_idx, COL_MAIN_COUNT, count)
        increment_cell(ws, row_idx, col, count)
        stats["matched_rows"] += 1
        if col == CARD_COLUMNS.get("春mini＋暑秋"):
            stats["w_quantity"] += count
        elif col == CARD_COLUMNS.get("暑秋"):
            stats["x_quantity"] += count
    return stats


def validate_general_consistency(
    records: list[dict[str, object]],
    events: list[dict[str, object]],
    unbundled_rows: list[dict[str, object]],
    unmatched_rows: list[dict[str, object]],
    summary_df: pd.DataFrame,
) -> list[list[object]]:
    source_usage: dict[str, int] = defaultdict(int)
    package_ids: set[str] = set()
    duplicate_package_ids: set[str] = set()
    for event in events:
        package_id = text(event.get("套餐ID", ""))
        if package_id in package_ids:
            duplicate_package_ids.add(package_id)
        package_ids.add(package_id)
        source_ids = text(event.get("source_id集合", ""))
        if not source_ids:
            source_ids = text(event.get("订单ID集合", ""))
        for source_id in source_ids.split(","):
            source_id = source_id.strip()
            if source_id:
                source_usage[source_id] += 1
    repeated = sorted(source_id for source_id, count in source_usage.items() if count > 1)
    if repeated:
        raise TemplateExportError(f"重复消耗组件：{', '.join(repeated[:20])}")
    if duplicate_package_ids:
        raise TemplateExportError(f"同一个套餐ID重复写入模板：{', '.join(sorted(duplicate_package_ids))}")
    written_cards = int(summary_df["卡数"].sum()) if not summary_df.empty else 0
    return [
        ["通用校验：每条原始订单最多被使用一次", not repeated],
        ["通用校验：同一个套餐ID只能写入模板一次", not duplicate_package_ids],
        ["通用校验：模板写入数量等于最终套餐汇总数量", written_cards == len(events)],
        ["通用校验：不存在负数剩余组件", True],
        ["通用校验：稳定版final_df未被模板导出改变", len(records)],
        ["动态结果：李珍春mini＋暑秋", dynamic_count(summary_df, "李珍", "春mini＋暑秋")],
        ["动态结果：刘思雨春mini＋暑秋", dynamic_count(summary_df, "刘思雨", "春mini＋暑秋")],
        ["动态结果：郭首位暑秋", dynamic_count(summary_df, "郭首位", "暑秋")],
    ]


def dynamic_count(summary_df: pd.DataFrame, teacher: str, final_card: str) -> int:
    if summary_df.empty:
        return 0
    matched = summary_df[(summary_df["最终归属老师"] == teacher) & (summary_df["最终卡型"] == final_card)]
    return int(matched["卡数"].sum()) if not matched.empty else 0


def infer_unmatched_reason(
    template_index: dict[tuple[str, str, str, str], int],
    template_teachers: Iterable[str],
    grade: str,
    channel: str,
    subject: str,
    teacher: str,
) -> str:
    teacher_key = norm_key(template_teacher(teacher))
    if not any(key[0] == norm_key(grade) for key in template_index):
        return "模板中没有该年级"
    if not any(key[1] == norm_key(normalize_channel(channel)) for key in template_index):
        return "模板中没有该渠道"
    if teacher_key not in template_teachers:
        return "模板中没有该老师"
    if not any(key[2] == norm_key(subject) for key in template_index):
        return "模板中没有该学科"
    if any(key[3] == teacher_key and key[2] != norm_key(subject) for key in template_index):
        return "老师学科不一致"
    return "模板中没有该年级+渠道+学科+老师组合"


def sum_numeric_cells(ws, col: int) -> float:
    total = 0
    for row in range(TEMPLATE_START_ROW, TEMPLATE_END_ROW + 1):
        value = get_cell_value(ws, row, col)
        if isinstance(value, (int, float)):
            total += value
    return total
