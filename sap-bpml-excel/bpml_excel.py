from __future__ import annotations

import hashlib
import json
import re
from pathlib import Path
from xml.etree import ElementTree as ET

from mistralai import agents
from openpyxl import Workbook, load_workbook

PROJECT_DIR = Path(__file__).resolve().parent
REFERENCE_DIR = PROJECT_DIR / "references"
EXCLUDED_DIRS = {".git", ".venv", "__pycache__", "output", "references", "tests"}
ROW_KEYS = [
    "classification_id",
    "l1_id",
    "l1_category",
    "l2_id",
    "l2_process_area",
    "l3_id",
    "l3_process_group",
    "l4_id",
    "l4_business_process",
    "l5_id",
    "l5_subprocess",
    "l6_id",
    "l6_variant",
    "l7_id",
    "l7_process_step",
    "l8_activity",
    "process_step_description",
    "notes",
]
WORKBOOK_HEADERS = [
    "Classification ID",
    "ID",
    "L1 - Category",
    "ID",
    "L2 - Process Area",
    "ID",
    "L3 - Process Group",
    "ID",
    "L4 - Business Process",
    "ID",
    "L5 - subprocess",
    "ID",
    "L6 - variants / exceptions / non-happy",
    "ID",
    "L7 - process steps",
    "L8 - activity",
    "Process Step Description",
    "Notes",
]
PCF_ATTRIBUTION = (
    "©2026 APQC. ALL RIGHTS RESERVED. This Process Classification Framework® (“PCF”) is the "
    "copyrighted intellectual property of APQC. APQC encourages the wide distribution, discussion, "
    "and use of the PCF for classifying and defining organizational processes. Accordingly, APQC "
    "hereby grants you a perpetual, worldwide, royalty-free license to use, copy, publish, modify, "
    "and create derivative works of the PCF, provided that all copies of the PCF and any derivative "
    "works contain a copy of this notice."
)


def reference_path(fragment: str) -> Path:
    matches = [path for path in REFERENCE_DIR.glob("*.xlsx") if fragment in path.name]
    if len(matches) != 1:
        raise FileNotFoundError(f"Expected one reference workbook containing {fragment!r}")
    return matches[0]


def read_pcf_index() -> dict[str, dict[str, str]]:
    workbook = load_workbook(reference_path("APQC Process Classification Framework"), read_only=True, data_only=True)
    try:
        sheet = workbook["Combined"]
        index: dict[str, dict[str, str]] = {}
        for row in sheet.iter_rows(min_row=2, values_only=True):
            pcf_id, hierarchy_id, name, _, _, _, description = (list(row) + [None] * 7)[:7]
            if hierarchy_id is None or name is None:
                continue
            index[str(hierarchy_id)] = {
                "pcf_id": "" if pcf_id is None else str(pcf_id),
                "name": str(name),
                "description": "" if description is None else str(description),
            }
        return index
    finally:
        workbook.close()


def normalize_activity(value: object) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip().upper()


def activity_aliases(value: object) -> set[str]:
    text = str(value or "")
    aliases = {normalize_activity(text)}
    aliases.update(normalize_activity(part) for part in text.splitlines())
    return {alias for alias in aliases if alias}


def read_example_mappings() -> list[dict[str, str]]:
    workbook = load_workbook(reference_path("BPML_variant1"), read_only=True, data_only=True)
    try:
        sheet = workbook.active
        mappings: list[dict[str, str]] = []
        for row in sheet.iter_rows(min_row=2, values_only=True):
            values = list(row) + [None] * 18
            if values[0] is None:
                continue
            mappings.append(
                {
                    key: "" if value is None else str(value)
                    for key, value in zip(ROW_KEYS, values)
                }
            )
        return mappings
    finally:
        workbook.close()


def empty_row() -> dict[str, str]:
    return {key: "" for key in ROW_KEYS}


def local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def parse_xml_metadata(path: Path) -> dict[str, str]:
    root = ET.parse(path).getroot()
    metadata: dict[str, str] = {}
    for element in root.iter():
        if local_name(element.tag) != "item":
            continue
        key = next((child.text for child in element if local_name(child.tag) == "KEY"), None)
        value = next((child.text for child in element if local_name(child.tag) == "VALUE"), None)
        if key:
            metadata[key] = value or ""
    return metadata


def parse_system_files(input_dir: str) -> dict[str, object]:
    root = Path(input_dir)
    if not root.exists():
        raise agents.ToolError(f"Input directory does not exist: {input_dir}")
    files = [
        path
        for path in root.rglob("*")
        if path.is_file()
        and path.suffix.lower() in {".json", ".xml"}
        and not EXCLUDED_DIRS.intersection(path.relative_to(root).parts)
    ]
    if not files:
        raise agents.ToolError(f"No JSON or XML system files found in {input_dir}")

    seen_hashes: dict[str, str] = {}
    json_records: dict[str, dict[str, object]] = {}
    xml_records: list[dict[str, object]] = []
    duplicates_ignored = 0
    conflicting_extracts: list[str] = []

    for path in sorted(files):
        digest = hashlib.sha256(path.read_bytes()).hexdigest()
        if digest in seen_hashes:
            duplicates_ignored += 1
            continue
        seen_hashes[digest] = str(path)

        if path.suffix.lower() == ".xml":
            xml_records.append({"metadata": parse_xml_metadata(path), "source_file": path.name})
            continue

        payload = json.loads(path.read_text(encoding="utf-8"))
        dataset = payload.get("dataSet")
        if not isinstance(dataset, dict) or not dataset.get("keyFigureId"):
            raise agents.ToolError(f"Invalid SAP JSON extract: {path.name}")
        key_figure = str(dataset["keyFigureId"])
        if key_figure in json_records:
            conflicting_extracts.append(key_figure)
            continue
        json_records[key_figure] = {
            "key_figure_id": key_figure,
            "timestamp": str(dataset.get("timestamp", "")).strip(),
            "service_name": str(dataset.get("serviceName", "")),
            "headers": [str(value) for value in dataset.get("header", [])],
            "rows": dataset.get("data", []),
            "source_file": path.name,
        }

    empty_datasets = sorted(key for key, record in json_records.items() if not record["rows"])
    return {
        "json_records": list(json_records.values()),
        "xml_records": xml_records,
        "duplicates_ignored": duplicates_ignored,
        "empty_datasets": empty_datasets,
        "conflicting_extracts": sorted(set(conflicting_extracts)),
    }


def key_figure_hierarchy(key_figure: str, headers: list[str]) -> str | None:
    header_set = set(headers)
    if key_figure.startswith("KPSD"):
        return "3.5.4.1"
    if key_figure.startswith("KPPURCH"):
        if "BELNR" in header_set:
            return "9.6.1.3"
        if "BANFN" in header_set:
            return "4.2.4.1"
        return "4.2.4.4"
    if key_figure.startswith("KPPP"):
        return "4.3.1.7"
    if key_figure.startswith("KPMRP"):
        return "4.3.1.4"
    if key_figure.startswith("KPIM"):
        return "4.4.3.3"
    if key_figure.startswith("KPLE"):
        return "4.4.3.4"
    if key_figure.startswith("KPCONF"):
        return "4.3.2"
    if key_figure.startswith("KFFI"):
        return "9.6.1" if "BELNR" in header_set else "9.0"
    if key_figure.startswith("KWPM"):
        return "13.3.3" if "QMNUM" in header_set else "4.3.3"
    if key_figure.startswith("KWMD"):
        return "4.2.5.1"
    return None


def pcf_levels(hierarchy_id: str, pcf_index: dict[str, dict[str, str]]) -> tuple[list[str], list[str]]:
    parts = hierarchy_id.split(".")
    if len(parts) == 2 and parts[1] == "0":
        level_keys = [hierarchy_id]
        level_ids = [parts[0]]
    else:
        level_keys = [f"{parts[0]}.0"] + [".".join(parts[:index]) for index in range(2, len(parts) + 1)]
        level_ids = parts
    level_keys = level_keys[:4]
    level_ids = (level_ids + [""] * 4)[:4]
    names = [pcf_index.get(key, {}).get("name", "") for key in level_keys]
    names += [""] * (4 - len(names))
    return level_ids, names


def high_level_row(record: dict[str, object], pcf_index: dict[str, dict[str, str]]) -> dict[str, str] | None:
    key_figure = str(record["key_figure_id"])
    headers = [str(value) for value in record["headers"]]
    hierarchy_id = key_figure_hierarchy(key_figure, headers)
    if hierarchy_id is None:
        return None
    level_ids, names = pcf_levels(hierarchy_id, pcf_index)
    row = empty_row()
    row["classification_id"] = hierarchy_id
    for key, value in zip(("l1_id", "l2_id", "l3_id", "l4_id"), level_ids):
        row[key] = value
    for key, value in zip(("l1_category", "l2_process_area", "l3_process_group", "l4_business_process"), names):
        row[key] = value
    row["notes"] = (
        f"Source key figure: {key_figure}; rows: {len(record['rows'])}; "
        "detailed L5-L8 mapping required"
    )
    return row


def example_row_with_source(example: dict[str, str], source_note: str) -> dict[str, str]:
    row = {key: example[key] for key in ROW_KEYS}
    row["notes"] = "; ".join(part for part in (example["notes"], source_note) if part)
    return row


def map_petst_record(
    record: dict[str, object], example_mappings: list[dict[str, str]]
) -> tuple[list[dict[str, str]], list[str]]:
    headers = [str(value) for value in record["headers"]]
    rows = record["rows"]
    if "ENTRY" not in headers:
        return [], ["PETST03N01 has no ENTRY column"]
    entry_index = headers.index("ENTRY")
    period_index = headers.index("PERIOD") if "PERIOD" in headers else None
    groups: dict[str, list[list[object]]] = {}
    for row in rows:
        entry = normalize_activity(row[entry_index] if entry_index < len(row) else "")
        if entry:
            groups.setdefault(entry, []).append(row)

    activity_map: dict[str, list[dict[str, str]]] = {}
    for example in example_mappings:
        for alias in activity_aliases(example["l8_activity"]):
            activity_map.setdefault(alias, []).append(example)

    mapped_rows: list[dict[str, str]] = []
    unmapped: list[str] = []
    for entry, group in sorted(groups.items()):
        candidates = activity_map.get(entry, [])
        if len(candidates) != 1:
            unmapped.append(entry)
            continue
        periods = sorted(
            {
                str(row[period_index]).strip()
                for row in group
                if period_index is not None and period_index < len(row) and str(row[period_index]).strip()
            }
        )
        source_note = f"Source: PETST03N01; rows: {len(group)}; periods: {', '.join(periods)}"
        mapped_rows.append(example_row_with_source(candidates[0], source_note))
    if unmapped:
        preview = ", ".join(unmapped[:20])
        suffix = "..." if len(unmapped) > 20 else ""
        return mapped_rows, [f"No unambiguous example mapping for {len(unmapped)} activities: {preview}{suffix}"]
    return mapped_rows, []


def map_records(
    parsed: dict[str, object],
    pcf_index: dict[str, dict[str, str]],
    example_mappings: list[dict[str, str]],
) -> tuple[list[dict[str, str]], list[dict[str, str]]]:
    rows: list[dict[str, str]] = []
    review_issues: list[dict[str, str]] = []
    for record in parsed["json_records"]:
        key_figure = str(record["key_figure_id"])
        if not record["rows"]:
            continue
        if key_figure == "PETST03N01":
            mapped, issues = map_petst_record(record, example_mappings)
            rows.extend(mapped)
            review_issues.extend({"Issue": "Unmapped activity", "Source": key_figure, "Details": issue} for issue in issues)
            continue
        row = high_level_row(record, pcf_index)
        if row is None:
            review_issues.append(
                {"Issue": "No PCF mapping rule", "Source": key_figure, "Details": "Detailed L5-L8 mapping required"}
            )
            continue
        rows.append(row)
        review_issues.append(
            {
                "Issue": "Detailed mapping required",
                "Source": key_figure,
                "Details": "L5-L8 values were not inferred from the extract",
            }
        )
    if parsed["empty_datasets"]:
        review_issues.append(
            {"Issue": "Empty datasets", "Source": "SAP JSON", "Details": ", ".join(parsed["empty_datasets"])}
        )
    if parsed["duplicates_ignored"]:
        review_issues.append(
            {"Issue": "Duplicate uploads ignored", "Source": "SAP JSON/XML", "Details": str(parsed["duplicates_ignored"])}
        )
    if parsed["conflicting_extracts"]:
        review_issues.append(
            {
                "Issue": "Conflicting extracts ignored",
                "Source": "SAP JSON",
                "Details": ", ".join(parsed["conflicting_extracts"]),
            }
        )
    return rows, review_issues


def write_workbook(
    rows: list[dict[str, str]],
    review_issues: list[dict[str, str]],
    xml_records: list[dict[str, object]],
    json_records: list[dict[str, object]],
    output_path: str,
) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "BPML"
    sheet.append(WORKBOOK_HEADERS)
    for row in rows:
        sheet.append([row[key] for key in ROW_KEYS])

    review_sheet = workbook.create_sheet("Review")
    review_sheet.append(["Issue", "Source", "Details"])
    for issue in review_issues:
        review_sheet.append([issue["Issue"], issue["Source"], issue["Details"]])

    system_sheet = workbook.create_sheet("System Info")
    system_sheet.append(["Key", "Value"])
    for record in xml_records:
        for key, value in record["metadata"].items():
            system_sheet.append([key, value])
    for record in json_records:
        system_sheet.append([f"Key figure: {record['key_figure_id']}", f"rows={len(record['rows'])}; timestamp={record['timestamp']}"])

    attribution_sheet = workbook.create_sheet("Attribution")
    attribution_sheet.append(["Notice"])
    attribution_sheet.append([PCF_ATTRIBUTION])

    destination = Path(output_path)
    destination.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(destination)


@agents.tool
def generate_bpml_excel(input_dir: str = "/workspace", output_path: str = "/workspace/output/BPML.xlsx") -> dict[str, object]:
    """Generate an Excel BPML workbook from uploaded SAP JSON/XML system files."""
    parsed = parse_system_files(input_dir)
    pcf_index = read_pcf_index()
    example_mappings = read_example_mappings()
    rows, review_issues = map_records(parsed, pcf_index, example_mappings)
    write_workbook(rows, review_issues, parsed["xml_records"], parsed["json_records"], output_path)
    return {
        "output_path": output_path,
        "mapped_rows": len(rows),
        "review_issue_count": len(review_issues),
        "duplicates_ignored": parsed["duplicates_ignored"],
        "empty_dataset_count": len(parsed["empty_datasets"]),
    }
