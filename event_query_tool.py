#!/usr/bin/env python3
"""埋点事件查询工具：支持 Excel 索引查询与截图 OCR 查询。"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from typing import Dict, List

import pandas as pd
import pytesseract
from PIL import Image

# 约定的 Excel 列名
EVENT_NAME_COL = "事件名称"
FIELD_NAME_COL = "字段名称"
FIELD_DESC_COL = "字段描述"


EventIndex = Dict[str, List[dict]]


def normalize_text(text: str) -> str:
    """标准化文本用于匹配：去掉空白、转小写。"""
    return re.sub(r"\s+", "", str(text or "")).lower()


def load_event_index(excel_path: str) -> EventIndex:
    """读取并解析 Excel，返回按事件名称聚合的字段列表。"""
    path = Path(excel_path)
    if not path.exists():
        raise FileNotFoundError(f"Excel 文件不存在: {excel_path}")

    try:
        df = pd.read_excel(path)
    except Exception as exc:
        raise ValueError(f"读取 Excel 失败: {exc}") from exc

    required_columns = {EVENT_NAME_COL, FIELD_NAME_COL, FIELD_DESC_COL}
    missing = required_columns - set(df.columns)
    if missing:
        raise ValueError(f"Excel 缺少必要列: {', '.join(sorted(missing))}")

    df = df[[EVENT_NAME_COL, FIELD_NAME_COL, FIELD_DESC_COL]].fillna("")

    event_index: EventIndex = {}
    for _, row in df.iterrows():
        event_name = str(row[EVENT_NAME_COL]).strip()
        field_name = str(row[FIELD_NAME_COL]).strip()
        field_desc = str(row[FIELD_DESC_COL]).strip()

        if not event_name:
            continue

        event_index.setdefault(event_name, []).append(
            {"field_name": field_name, "field_desc": field_desc}
        )

    if not event_index:
        raise ValueError("未从 Excel 中解析到有效事件")

    return event_index


def query_by_name(event_index: EventIndex, event_name: str):
    """按事件名查询字段，找不到时返回 None。"""
    if not event_name or not event_name.strip():
        return None

    event_name = event_name.strip()
    if event_name in event_index:
        return {"event_name": event_name, "fields": event_index[event_name]}

    target = normalize_text(event_name)
    for name, fields in event_index.items():
        if normalize_text(name) == target:
            return {"event_name": name, "fields": fields}

    return None


def ocr_query(event_index: EventIndex, image_path: str):
    """OCR 识别截图文字并匹配事件，找不到时返回 None。"""
    path = Path(image_path)
    if not path.exists():
        raise FileNotFoundError(f"截图文件不存在: {image_path}")

    try:
        image = Image.open(path)
        recognized_text = pytesseract.image_to_string(image, lang="chi_sim+eng")
    except Exception as exc:
        raise ValueError(f"OCR 识别失败: {exc}") from exc

    normalized_text = normalize_text(recognized_text)
    if not normalized_text:
        return None

    # 先尝试完整匹配，再尝试包含匹配
    for event_name, fields in event_index.items():
        key = normalize_text(event_name)
        if key and key == normalized_text:
            return {
                "event_name": event_name,
                "fields": fields,
                "recognized_text": recognized_text.strip(),
            }

    for event_name, fields in event_index.items():
        key = normalize_text(event_name)
        if key and key in normalized_text:
            return {
                "event_name": event_name,
                "fields": fields,
                "recognized_text": recognized_text.strip(),
            }

    return None


def print_result(result: dict):
    """打印统一查询结果。"""
    print(f"匹配事件: {result['event_name']}")
    print("字段列表:")
    for idx, field in enumerate(result["fields"], start=1):
        print(
            f"  {idx}. 字段名称={field.get('field_name', '')} | "
            f"字段描述={field.get('field_desc', '')}"
        )


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="埋点事件查询工具")
    parser.add_argument("excel", help="埋点事件 Excel 文件路径")
    parser.add_argument("--name", help="按事件名称查询")
    parser.add_argument("--image", help="按截图 OCR 查询")
    return parser.parse_args()


def main() -> int:
    args = parse_args()

    try:
        event_index = load_event_index(args.excel)
    except Exception as exc:
        print(f"初始化失败: {exc}", file=sys.stderr)
        return 1

    if args.name:
        result = query_by_name(event_index, args.name)
        if not result:
            print("没有找到匹配的事件")
            return 0
        print_result(result)
        return 0

    if args.image:
        try:
            result = ocr_query(event_index, args.image)
        except Exception as exc:
            print(f"OCR 查询失败: {exc}", file=sys.stderr)
            return 1

        if not result:
            print("未识别事件")
            return 0

        print(f"OCR 识别文本: {result.get('recognized_text', '')}")
        print_result(result)
        return 0

    # 交互式输入（命令行输入事件名称）
    event_name = input("请输入事件名称: ").strip()
    result = query_by_name(event_index, event_name)
    if not result:
        print("没有找到匹配的事件")
        return 0

    print_result(result)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
