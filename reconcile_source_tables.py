from __future__ import annotations

import csv
import json
from collections import OrderedDict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill


ROOT = Path(__file__).resolve().parent.parent
TOOL_DIR = ROOT / "metric_lineage_tool"
DATA_DIR = TOOL_DIR / "data"
OUTPUT_DIR = ROOT / "outputs"

CATALOG_JSON_PATH = DATA_DIR / "catalog.json"
CATALOG_JS_PATH = DATA_DIR / "catalog.js"
REGISTRY_PATH = DATA_DIR / "source_table_registry.json"
AUDIT_CSV_PATH = OUTPUT_DIR / "来源表标准化核对_20260618.csv"
AUDIT_XLSX_PATH = OUTPUT_DIR / "来源表标准化核对_20260618.xlsx"

HEADER_FILL = "17324D"
ALT_FILL = "F4F6F8"


def load_json(path: Path) -> dict:
    return json.loads(path.read_text(encoding="utf-8"))


def dump_json(path: Path, payload: dict) -> None:
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def normalize_alias(alias: str, registry: dict[str, dict]) -> str:
    alias = alias.strip()
    if not alias:
        return alias
    entry = registry.get(alias)
    return entry["display_name"] if entry else alias


def normalize_joined(value: str, registry: dict[str, dict], delimiter: str) -> str:
    parts = [part.strip() for part in str(value or "").split(delimiter)]
    normalized = [normalize_alias(part, registry) for part in parts if part.strip()]
    return f" {delimiter} ".join(normalized)


def collect_aliases(catalog: dict) -> list[str]:
    aliases: list[str] = []
    seen = set()

    for field in catalog["fields"]:
        for alias in str(field.get("source_table", "")).split("/"):
            alias = alias.strip()
            if alias and alias not in seen:
                seen.add(alias)
                aliases.append(alias)

    for metric in catalog["metrics"]:
        for alias in str(metric.get("source_tables", "")).split(";"):
            alias = alias.strip()
            if alias and alias not in seen:
                seen.add(alias)
                aliases.append(alias)

    return aliases


def build_alias_usage(catalog: dict) -> dict[str, list[str]]:
    usage: dict[str, list[str]] = {}
    for field in catalog["fields"]:
        field_label = f"{field['field_id']}|{field['cn_name']}|{field['source_column']}"
        for alias in str(field.get("source_table", "")).split("/"):
            alias = alias.strip()
            if alias:
                usage.setdefault(alias, []).append(field_label)
    return usage


def build_audit_rows(
    aliases: list[str],
    usage: dict[str, list[str]],
    registry: dict[str, dict],
) -> list[OrderedDict]:
    rows: list[OrderedDict] = []
    for alias in aliases:
        entry = registry.get(alias, {})
        samples = "；".join(usage.get(alias, [])[:5])
        rows.append(
            OrderedDict(
                [
                    ("原始来源表", alias),
                    ("标准来源表", entry.get("display_name", alias)),
                    ("标准英文表名", entry.get("table_name", "")),
                    ("中文注释", entry.get("comment", "")),
                    ("分类", entry.get("category", "unmapped")),
                    ("匹配置信度", entry.get("confidence", "unmapped")),
                    ("说明", entry.get("note", "未在标准化注册表中登记")),
                    ("样例字段", samples),
                ]
            )
        )
    return rows


def write_audit_csv(rows: list[OrderedDict]) -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    with AUDIT_CSV_PATH.open("w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.DictWriter(fh, fieldnames=list(rows[0].keys()))
        writer.writeheader()
        writer.writerows(rows)


def style_header(row) -> None:
    fill = PatternFill("solid", fgColor=HEADER_FILL)
    for cell in row:
        cell.fill = fill
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def style_body(ws) -> None:
    for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
        fill = PatternFill("solid", fgColor=ALT_FILL if row_idx % 2 == 0 else "FFFFFF")
        for cell in row:
            cell.fill = fill
            cell.alignment = Alignment(vertical="top", wrap_text=True)


def autofit(ws, widths: dict[str, int]) -> None:
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"


def write_audit_workbook(
    rows: list[OrderedDict],
    normalized_fields: list[dict],
) -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    ws = wb.active
    ws.title = "来源表标准化核对"
    ws.append(list(rows[0].keys()))
    for row in rows:
        ws.append(list(row.values()))
    style_header(ws[1])
    style_body(ws)
    autofit(
        ws,
        {
            "A": 22,
            "B": 48,
            "C": 30,
            "D": 34,
            "E": 12,
            "F": 12,
            "G": 48,
            "H": 52,
        },
    )

    ws_detail = wb.create_sheet("字段来源明细")
    detail_headers = [
        "field_id",
        "字段中文名",
        "原始来源表",
        "标准来源表",
        "来源字段",
    ]
    ws_detail.append(detail_headers)
    for item in normalized_fields:
        ws_detail.append(
            [
                item["field_id"],
                item["cn_name"],
                item["source_table_original"],
                item["source_table"],
                item["source_column"],
            ]
        )
    style_header(ws_detail[1])
    style_body(ws_detail)
    autofit(
        ws_detail,
        {
            "A": 24,
            "B": 20,
            "C": 26,
            "D": 56,
            "E": 32,
        },
    )

    wb.save(AUDIT_XLSX_PATH)


def main() -> None:
    catalog = load_json(CATALOG_JSON_PATH)
    registry = load_json(REGISTRY_PATH)

    aliases = collect_aliases(catalog)
    usage = build_alias_usage(catalog)
    audit_rows = build_audit_rows(aliases, usage, registry)

    original_field_tables = {}
    for field in catalog["fields"]:
        original_field_tables[field["field_id"]] = field.get("source_table", "")
        field["source_table"] = normalize_joined(field.get("source_table", ""), registry, "/")

    for metric in catalog["metrics"]:
        metric["source_tables"] = normalize_joined(metric.get("source_tables", ""), registry, ";")

    for mapping in catalog["mappings"]:
        mapping["source_table"] = normalize_joined(mapping.get("source_table", ""), registry, "/")

    for edge in catalog["edges"]:
        edge["source_table"] = normalize_joined(edge.get("source_table", ""), registry, "/")

    dump_json(CATALOG_JSON_PATH, catalog)
    CATALOG_JS_PATH.write_text(
        f"window.CATALOG = {json.dumps(catalog, ensure_ascii=False, indent=2)};",
        encoding="utf-8",
    )

    normalized_fields = []
    for field in catalog["fields"]:
        normalized_fields.append(
            {
                "field_id": field["field_id"],
                "cn_name": field["cn_name"],
                "source_table_original": original_field_tables[field["field_id"]],
                "source_table": field["source_table"],
                "source_column": field["source_column"],
            }
        )

    write_audit_csv(audit_rows)
    write_audit_workbook(audit_rows, normalized_fields)

    print(
        json.dumps(
            {
                "catalog_json": str(CATALOG_JSON_PATH),
                "catalog_js": str(CATALOG_JS_PATH),
                "audit_csv": str(AUDIT_CSV_PATH),
                "audit_xlsx": str(AUDIT_XLSX_PATH),
                "alias_count": len(audit_rows),
            },
            ensure_ascii=False,
        )
    )


if __name__ == "__main__":
    main()
