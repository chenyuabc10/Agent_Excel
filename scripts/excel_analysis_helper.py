#!/usr/bin/env python3
"""Inspect and summarize Excel workbooks for analysis workflows."""

from __future__ import annotations

import argparse
import importlib.util
import json
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pandas as pd

SUPPORTED_EXTENSIONS = {
    ".xlsx": "openpyxl",
    ".xlsm": "openpyxl",
    ".xltx": "openpyxl",
    ".xltm": "openpyxl",
    ".xls": "xlrd",
    ".xlsb": "pyxlsb",
    ".ods": "odf",
}

DATE_NAME_HINTS = (
    "date",
    "time",
    "day",
    "week",
    "month",
    "year",
    "hour",
    "minute",
    "second",
    "riqi",
    "shijian",
    "rq",
    "sj",
    "datekey",
    "datetime",
    "timestamp",
    "日期",
    "时间",
    "天",
    "周",
    "月",
    "年",
)


@dataclass
class MetricSpec:
    kind: str
    name: str
    column: str | None = None
    numerator: str | None = None
    denominator: str | None = None


def normalize_key(value: str) -> str:
    return re.sub(r"\s+", " ", str(value).strip()).casefold()


def safe_text(value: Any) -> str:
    if value is None:
        return ""
    if pd.isna(value):
        return ""
    if isinstance(value, pd.Timestamp):
        return value.isoformat()
    return str(value).strip()


def json_safe(value: Any) -> Any:
    if value is None:
        return None
    if hasattr(value, "item") and callable(value.item):
        try:
            return json_safe(value.item())
        except Exception:
            pass
    if isinstance(value, (str, int, bool)):
        return value
    if isinstance(value, float):
        if pd.isna(value):
            return None
        return value
    if isinstance(value, pd.Timestamp):
        return value.isoformat()
    if isinstance(value, list):
        return [json_safe(item) for item in value]
    if isinstance(value, dict):
        return {str(key): json_safe(item) for key, item in value.items()}
    try:
        if pd.isna(value):
            return None
    except TypeError:
        pass
    return str(value)


def workbook_engine(path: Path) -> str | None:
    suffix = path.suffix.lower()
    if suffix not in SUPPORTED_EXTENSIONS:
        supported = ", ".join(sorted(SUPPORTED_EXTENSIONS))
        raise SystemExit(f"Unsupported workbook type: {suffix or '[no extension]'}. Supported: {supported}")
    engine = SUPPORTED_EXTENSIONS[suffix]
    if engine == "openpyxl":
        return engine
    if importlib.util.find_spec(engine) is None:
        raise SystemExit(
            f"The workbook type {suffix} requires the optional Python package '{engine}', "
            "which is not available in this environment. Ask the user to resave/export the file "
            "as .xlsx in Excel, or install the missing package before retrying."
        )
    return engine


def open_excel_file(path: Path) -> pd.ExcelFile:
    engine = workbook_engine(path)
    try:
        return pd.ExcelFile(path, engine=engine)
    except Exception as exc:  # pragma: no cover - error path
        raise SystemExit(f"Failed to open workbook '{path}': {exc}") from exc


def excel_col_name(index: int) -> str:
    result = []
    current = index + 1
    while current:
        current, remainder = divmod(current - 1, 26)
        result.append(chr(65 + remainder))
    return "".join(reversed(result))


def drop_empty_edges(raw_df: pd.DataFrame) -> pd.DataFrame:
    if raw_df.empty:
        return raw_df
    row_mask = ~raw_df.apply(lambda row: row.isna().all(), axis=1)
    trimmed = raw_df.loc[row_mask]
    if trimmed.empty:
        return trimmed
    col_mask = ~trimmed.apply(lambda col: col.isna().all(), axis=0)
    trimmed = trimmed.loc[:, col_mask]
    return trimmed.reset_index(drop=True)


def row_candidate_score(values: list[str], row_index: int) -> float:
    non_empty = [value for value in values if value]
    if not non_empty:
        return -1.0
    unique = len({normalize_key(value) for value in non_empty})
    numeric_like = sum(bool(re.fullmatch(r"[-+]?\d+(?:\.\d+)?%?", value.replace(",", ""))) for value in non_empty)
    short_text = sum(1 for value in non_empty if len(value) <= 40)
    score = (len(non_empty) * 3.0) + (unique * 1.5) + (short_text * 0.3) - (numeric_like * 1.5)
    score -= row_index * 0.15
    return score


def detect_header_candidates(raw_df: pd.DataFrame, search_rows: int = 10) -> list[dict[str, Any]]:
    candidates: list[dict[str, Any]] = []
    limit = min(search_rows, len(raw_df.index))
    for row_index in range(limit):
        row = raw_df.iloc[row_index].tolist()
        values = [safe_text(item) for item in row]
        non_empty = [value for value in values if value]
        score = row_candidate_score(values, row_index)
        candidates.append(
            {
                "row_1_based": row_index + 1,
                "score": round(score, 3),
                "non_empty_cells": len(non_empty),
                "preview": non_empty[:8],
            }
        )
    candidates.sort(key=lambda item: item["score"], reverse=True)
    return candidates[:3]


def unique_column_names(header_values: list[Any]) -> list[str]:
    used: dict[str, int] = {}
    columns: list[str] = []
    for position, raw_value in enumerate(header_values, start=1):
        name = safe_text(raw_value) or f"column_{position}"
        base = name
        count = used.get(base, 0) + 1
        used[base] = count
        if count > 1:
            name = f"{base}_{count}"
        columns.append(name)
    return columns


def build_typed_dataframe(raw_df: pd.DataFrame, header_row_index: int) -> pd.DataFrame:
    header_values = raw_df.iloc[header_row_index].tolist()
    data = raw_df.iloc[header_row_index + 1 :].copy().reset_index(drop=True)
    data.columns = unique_column_names(header_values)
    data = data.dropna(how="all").reset_index(drop=True)
    return data


def coerce_numeric(series: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce")
    text = series.astype(str).str.strip()
    percent_mask = text.str.endswith("%")
    text = text.str.replace(",", "", regex=False)
    text = text.str.replace("%", "", regex=False)
    numeric = pd.to_numeric(text, errors="coerce")
    numeric.loc[percent_mask & numeric.notna()] = numeric.loc[percent_mask & numeric.notna()] / 100.0
    return numeric


def looks_like_date_name(column_name: str) -> bool:
    lowered = normalize_key(column_name)
    return any(hint in lowered for hint in DATE_NAME_HINTS)


def is_date_only_token(value: str) -> bool:
    text = value.strip()
    return bool(
        re.fullmatch(r"\d{4}[-/]\d{1,2}[-/]\d{1,2}", text)
        or re.fullmatch(r"\d{4}年\d{1,2}月\d{1,2}日?", text)
    )


def coerce_datetime(series: pd.Series) -> pd.Series:
    if pd.api.types.is_datetime64_any_dtype(series):
        return pd.to_datetime(series, errors="coerce")
    text = series.astype(str).str.strip()
    date_marker_ratio = text.str.contains(r"[-/:年月日]", regex=True, na=False).mean()
    if date_marker_ratio < 0.3:
        return pd.Series([pd.NaT] * len(series))
    return pd.to_datetime(text, errors="coerce")


def series_kind(column_name: str, series: pd.Series) -> str:
    non_null = series.dropna()
    if non_null.empty:
        return "empty"

    numeric_ratio = coerce_numeric(non_null).notna().mean()
    if numeric_ratio >= 0.85:
        return "numeric"

    date_ratio = 0.0
    if looks_like_date_name(column_name) or non_null.astype(str).str.contains(r"[-/:年月日]", regex=True, na=False).mean() >= 0.5:
        date_ratio = coerce_datetime(non_null).notna().mean()
    if date_ratio >= 0.85:
        return "date"

    unique_count = non_null.astype(str).nunique(dropna=True)
    if unique_count <= min(50, max(2, len(non_null) // 2)):
        return "category"
    if numeric_ratio >= 0.4:
        return "mixed"
    return "text"


def sample_values(series: pd.Series, limit: int) -> list[str]:
    values = []
    seen = set()
    for item in series.dropna():
        text = safe_text(item)
        if not text:
            continue
        key = normalize_key(text)
        if key in seen:
            continue
        seen.add(key)
        values.append(text)
        if len(values) >= limit:
            break
    return values


def top_value_counts(series: pd.Series, limit: int) -> list[dict[str, Any]]:
    text = series.dropna().astype(str).str.strip()
    if text.empty:
        return []
    counts = text.value_counts(dropna=True).head(limit)
    return [{"value": value, "count": int(count)} for value, count in counts.items()]


def profile_column(column_name: str, series: pd.Series, max_values: int) -> dict[str, Any]:
    kind = series_kind(column_name, series)
    profile: dict[str, Any] = {
        "name": column_name,
        "inferred_type": kind,
        "non_null_count": int(series.notna().sum()),
        "null_count": int(series.isna().sum()),
        "unique_count": int(series.dropna().astype(str).nunique(dropna=True)),
        "sample_values": sample_values(series, max_values),
    }
    if kind == "numeric":
        numeric = coerce_numeric(series).dropna()
        profile["numeric_stats"] = {
            "min": json_safe(numeric.min()) if not numeric.empty else None,
            "max": json_safe(numeric.max()) if not numeric.empty else None,
            "mean": json_safe(round(float(numeric.mean()), 6)) if not numeric.empty else None,
        }
    elif kind == "date":
        dates = coerce_datetime(series).dropna()
        profile["date_range"] = {
            "min": json_safe(dates.min()) if not dates.empty else None,
            "max": json_safe(dates.max()) if not dates.empty else None,
        }
    else:
        profile["top_values"] = top_value_counts(series, min(max_values, 10))
    return profile


def parsed_preview_rows(df: pd.DataFrame, rows: int) -> list[dict[str, Any]]:
    preview = df.head(rows)
    output = []
    for row_index, (_, row) in enumerate(preview.iterrows(), start=1):
        output.append(
            {
                "data_row_1_based": row_index,
                "values": {column: json_safe(row[column]) for column in preview.columns},
            }
        )
    return output


def raw_preview_rows(raw_df: pd.DataFrame, rows: int) -> list[dict[str, Any]]:
    preview = raw_df.head(rows)
    output = []
    for row_index, (_, row) in enumerate(preview.iterrows(), start=1):
        output.append(
            {
                "sheet_row_1_based": row_index,
                "values": {
                    excel_col_name(col_index): json_safe(value)
                    for col_index, value in enumerate(row.tolist())
                },
            }
        )
    return output


def inspect_sheet(sheet_name: str, raw_df: pd.DataFrame, preview_rows: int, max_values: int) -> dict[str, Any]:
    trimmed = drop_empty_edges(raw_df)
    if trimmed.empty:
        return {
            "sheet_name": sheet_name,
            "status": "empty",
            "raw_rows": 0,
            "raw_columns": 0,
            "header_row_guess_1_based": None,
            "header_row_candidates": [],
            "data_rows": 0,
            "data_columns": 0,
            "candidate_dimensions": [],
            "candidate_metrics": [],
            "date_columns": [],
            "column_profiles": [],
            "raw_preview_rows": [],
            "parsed_preview_rows": [],
        }

    candidates = detect_header_candidates(trimmed)
    header_row = max(candidates, key=lambda item: item["score"])["row_1_based"] - 1 if candidates else 0
    typed_df = build_typed_dataframe(trimmed, header_row)
    profiles = [profile_column(column, typed_df[column], max_values) for column in typed_df.columns]
    candidate_dimensions = [item["name"] for item in profiles if item["inferred_type"] in {"category", "text", "date"}]
    candidate_metrics = [item["name"] for item in profiles if item["inferred_type"] == "numeric"]
    date_columns = [item["name"] for item in profiles if item["inferred_type"] == "date"]

    return {
        "sheet_name": sheet_name,
        "status": "ok",
        "raw_rows": int(trimmed.shape[0]),
        "raw_columns": int(trimmed.shape[1]),
        "header_row_guess_1_based": header_row + 1,
        "header_row_candidates": candidates,
        "data_rows": int(typed_df.shape[0]),
        "data_columns": int(typed_df.shape[1]),
        "candidate_dimensions": candidate_dimensions[:12],
        "candidate_metrics": candidate_metrics[:20],
        "date_columns": date_columns[:8],
        "column_profiles": profiles,
        "raw_preview_rows": raw_preview_rows(trimmed, preview_rows),
        "parsed_preview_rows": parsed_preview_rows(typed_df, preview_rows),
    }


def render_inspect_text(profile: dict[str, Any]) -> str:
    lines = [
        f"Workbook: {profile['workbook']}",
        f"Engine: {profile['engine']}",
        f"Sheets: {', '.join(profile['sheet_names']) if profile['sheet_names'] else '[none]'}",
        "",
    ]
    if profile["recommended_questions"]:
        lines.append("Recommended clarifications:")
        for item in profile["recommended_questions"]:
            lines.append(f"- {item['topic']}: {item['reason']}")
        lines.append("")

    for sheet in profile["sheet_profiles"]:
        lines.append(f"[Sheet] {sheet['sheet_name']}")
        lines.append(f"- Status: {sheet['status']}")
        if sheet["status"] != "ok":
            lines.append("")
            continue
        lines.append(
            f"- Trimmed shape: {sheet['raw_rows']} rows x {sheet['raw_columns']} columns"
        )
        lines.append(f"- Header row guess: {sheet['header_row_guess_1_based']}")
        if sheet["header_row_candidates"]:
            candidate_text = ", ".join(
                f"row {item['row_1_based']} (score={item['score']})" for item in sheet["header_row_candidates"]
            )
            lines.append(f"- Header candidates: {candidate_text}")
        if sheet["candidate_dimensions"]:
            lines.append(f"- Candidate dimensions: {', '.join(sheet['candidate_dimensions'])}")
        if sheet["candidate_metrics"]:
            lines.append(f"- Candidate metrics: {', '.join(sheet['candidate_metrics'])}")
        if sheet["date_columns"]:
            lines.append(f"- Date columns: {', '.join(sheet['date_columns'])}")
        lines.append("- Parsed preview:")
        for preview in sheet["parsed_preview_rows"][:5]:
            row_text = ", ".join(
                f"{key}={value}" for key, value in preview["values"].items()
            )
            lines.append(f"  - row {preview['data_row_1_based']}: {row_text}")
        lines.append("")
    return "\n".join(lines).rstrip() + "\n"


def build_column_lookup(df: pd.DataFrame) -> dict[str, str]:
    lookup: dict[str, str] = {}
    for column in df.columns:
        lookup.setdefault(normalize_key(column), column)
    return lookup


def resolve_column(df: pd.DataFrame, raw_name: str) -> str:
    lookup = build_column_lookup(df)
    key = normalize_key(raw_name)
    if key in lookup:
        return lookup[key]
    available = ", ".join(df.columns[:30])
    raise SystemExit(f"Column not found: '{raw_name}'. Available columns include: {available}")


def parse_metric(df: pd.DataFrame, raw_metric: str) -> MetricSpec:
    text = raw_metric.strip()
    if text == "count":
        return MetricSpec(kind="count", name="row_count")
    count_match = re.fullmatch(r"count:(.+)", text, flags=re.IGNORECASE)
    if count_match:
        return MetricSpec(kind="count", name=count_match.group(1).strip())

    simple_match = re.fullmatch(r"(sum|mean|min|max|nunique):(.+)", text, flags=re.IGNORECASE)
    if simple_match:
        kind = simple_match.group(1).lower()
        column = resolve_column(df, simple_match.group(2).strip())
        name = f"{kind}_{column}"
        return MetricSpec(kind=kind, name=name, column=column)

    ratio_match = re.fullmatch(r"(ratio|share):(.+?)=(.+?)/(.+)", text, flags=re.IGNORECASE)
    if ratio_match:
        name = ratio_match.group(2).strip()
        numerator = resolve_column(df, ratio_match.group(3).strip())
        denominator = resolve_column(df, ratio_match.group(4).strip())
        return MetricSpec(kind="ratio", name=name, numerator=numerator, denominator=denominator)

    raise SystemExit(
        "Unsupported metric syntax. Use one of: "
        "'count', 'count:sample_count', 'sum:Requests', 'mean:MOS', "
        "'nunique:CellName', 'ratio:ConnectRate=Answers/Requests'."
    )


def parse_filter(df: pd.DataFrame, raw_filter: str) -> tuple[str, str, list[str]]:
    text = raw_filter.strip()

    between_match = re.fullmatch(r"(.+?)\s+between\s+(.+?)\|(.+)", text, flags=re.IGNORECASE)
    if between_match:
        column = resolve_column(df, between_match.group(1).strip())
        return column, "between", [between_match.group(2).strip(), between_match.group(3).strip()]

    named_match = re.fullmatch(r"(.+?)\s+(not in|in|contains)\s+(.+)", text, flags=re.IGNORECASE)
    if named_match:
        column = resolve_column(df, named_match.group(1).strip())
        operator = named_match.group(2).lower()
        values = [item.strip() for item in named_match.group(3).split("|") if item.strip()]
        if not values:
            raise SystemExit(f"Filter has no values: '{raw_filter}'")
        return column, operator, values

    compare_match = re.fullmatch(r"(.+?)\s*(==|!=|>=|<=|>|<)\s*(.+)", text)
    if compare_match:
        column = resolve_column(df, compare_match.group(1).strip())
        return column, compare_match.group(2), [compare_match.group(3).strip()]

    raise SystemExit(
        "Unsupported filter syntax. Use one of: "
        "'Brand in HUAWEI|XIAOMI', 'Date == 2025-08-26', "
        "'Region contains east', 'MOS >= 3.5', 'Date between 2025-08-01|2025-08-31'."
    )


def comparison_series(series: pd.Series, column_name: str) -> tuple[str, pd.Series]:
    kind = series_kind(column_name, series)
    if kind == "numeric":
        return kind, coerce_numeric(series)
    if kind == "date":
        return kind, coerce_datetime(series)
    text = series.astype(str).str.strip()
    return kind, text.str.casefold()


def cast_value_for_kind(value: str, kind: str) -> Any:
    if kind == "numeric":
        series = coerce_numeric(pd.Series([value]))
        numeric = series.iloc[0]
        if pd.isna(numeric):
            raise SystemExit(f"Could not parse numeric value: '{value}'")
        return numeric
    if kind == "date":
        parsed = pd.to_datetime(pd.Series([value]), errors="coerce").iloc[0]
        if pd.isna(parsed):
            raise SystemExit(f"Could not parse date value: '{value}'")
        return parsed
    return value.casefold()


def apply_filter(df: pd.DataFrame, raw_filter: str) -> tuple[pd.DataFrame, dict[str, Any]]:
    column, operator, values = parse_filter(df, raw_filter)
    kind, lhs = comparison_series(df[column], column)
    if kind == "date" and values and all(is_date_only_token(value) for value in values):
        lhs = pd.to_datetime(lhs, errors="coerce").dt.normalize()
    before_rows = len(df.index)

    if operator == "contains":
        pattern = values[0].casefold()
        mask = lhs.astype(str).str.contains(pattern, regex=False, na=False)
    elif operator in {"in", "not in"}:
        rhs = {cast_value_for_kind(value, kind) for value in values}
        mask = lhs.isin(rhs)
        if operator == "not in":
            mask = ~mask
    elif operator == "between":
        left = cast_value_for_kind(values[0], kind)
        right = cast_value_for_kind(values[1], kind)
        if left > right:
            left, right = right, left
        mask = lhs.between(left, right)
    else:
        rhs = cast_value_for_kind(values[0], kind)
        if operator == "==":
            mask = lhs == rhs
        elif operator == "!=":
            mask = lhs != rhs
        elif operator == ">=":
            mask = lhs >= rhs
        elif operator == "<=":
            mask = lhs <= rhs
        elif operator == ">":
            mask = lhs > rhs
        elif operator == "<":
            mask = lhs < rhs
        else:  # pragma: no cover - defensive
            raise SystemExit(f"Unsupported filter operator: {operator}")

    filtered = df.loc[mask.fillna(False)].copy().reset_index(drop=True)
    return filtered, {
        "expression": raw_filter,
        "column": column,
        "operator": operator,
        "values": values,
        "before_rows": before_rows,
        "after_rows": int(len(filtered.index)),
    }


def compute_metric(frame: pd.DataFrame, metric: MetricSpec) -> dict[str, Any]:
    if metric.kind == "count":
        return {metric.name: int(len(frame.index))}
    if metric.kind == "nunique":
        assert metric.column is not None
        return {metric.name: int(frame[metric.column].dropna().astype(str).nunique(dropna=True))}
    if metric.kind in {"sum", "mean", "min", "max"}:
        assert metric.column is not None
        numeric = coerce_numeric(frame[metric.column]).dropna()
        if numeric.empty:
            value = None
        elif metric.kind == "sum":
            value = round(float(numeric.sum()), 6)
        elif metric.kind == "mean":
            value = round(float(numeric.mean()), 6)
        elif metric.kind == "min":
            value = round(float(numeric.min()), 6)
        else:
            value = round(float(numeric.max()), 6)
        return {metric.name: value}

    assert metric.numerator is not None
    assert metric.denominator is not None
    numerator = coerce_numeric(frame[metric.numerator]).dropna()
    denominator = coerce_numeric(frame[metric.denominator]).dropna()
    numerator_sum = round(float(numerator.sum()), 6) if not numerator.empty else 0.0
    denominator_sum = round(float(denominator.sum()), 6) if not denominator.empty else 0.0
    ratio = None
    if denominator_sum != 0:
        ratio = round(numerator_sum / denominator_sum, 6)
    return {
        metric.name: ratio,
        f"{metric.name}__numerator_sum": numerator_sum,
        f"{metric.name}__denominator_sum": denominator_sum,
    }


def summarize_dataframe(
    df: pd.DataFrame,
    group_by: list[str],
    metrics: list[MetricSpec],
) -> pd.DataFrame:
    rows: list[dict[str, Any]] = []
    if group_by:
        actual_group_by = [resolve_column(df, column) for column in group_by]
        if len(actual_group_by) == 1:
            grouped = df.groupby(actual_group_by[0], dropna=False, sort=False)
        else:
            grouped = df.groupby(actual_group_by, dropna=False, sort=False)
        for keys, frame in grouped:
            row: dict[str, Any] = {}
            if len(actual_group_by) == 1:
                keys = (keys,)
            for column_name, key in zip(actual_group_by, keys):
                row[column_name] = json_safe(key)
            for metric in metrics:
                row.update(compute_metric(frame, metric))
            rows.append(row)
    else:
        row = {}
        for metric in metrics:
            row.update(compute_metric(df, metric))
        rows.append(row)

    result = pd.DataFrame(rows)
    return result


def render_summary_text(summary: dict[str, Any], grouped_df: pd.DataFrame) -> str:
    lines = [
        f"Workbook: {summary['workbook']}",
        f"Sheet: {summary['sheet']}",
        f"Header row: {summary['header_row_1_based']}",
        f"Rows before filters: {summary['rows_before_filters']}",
        f"Rows after filters: {summary['rows_after_filters']}",
        "",
        "Filters:",
    ]
    if summary["filters"]:
        for item in summary["filters"]:
            lines.append(f"- {item['expression']} ({item['before_rows']} -> {item['after_rows']})")
    else:
        lines.append("- [none]")

    lines.append("")
    lines.append(f"Group by: {', '.join(summary['group_by']) if summary['group_by'] else '[none]'}")
    lines.append("Metrics:")
    for metric in summary["metrics"]:
        if metric["kind"] == "ratio":
            lines.append(
                f"- {metric['name']} = sum({metric['numerator']}) / sum({metric['denominator']})"
            )
        elif metric["kind"] == "count":
            lines.append(f"- {metric['name']} = row count")
        else:
            lines.append(f"- {metric['name']} ({metric['kind']} of {metric['column']})")

    lines.append("")
    lines.append("Result preview:")
    if grouped_df.empty:
        lines.append("- [no rows]")
    else:
        preview = grouped_df.head(10).fillna("")
        lines.append(preview.to_csv(index=False).strip())

    if summary["notes"]:
        lines.append("")
        lines.append("Notes:")
        for note in summary["notes"]:
            lines.append(f"- {note}")
    return "\n".join(lines).rstrip() + "\n"


def write_json(path: Path, payload: dict[str, Any]) -> None:
    path.write_text(json.dumps(json_safe(payload), ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def inspect_command(args: argparse.Namespace) -> int:
    workbook = Path(args.workbook).expanduser().resolve()
    if not workbook.exists():
        raise SystemExit(f"Workbook not found: {workbook}")

    excel_file = open_excel_file(workbook)
    sheet_profiles = []
    for sheet_name in excel_file.sheet_names:
        raw_df = excel_file.parse(sheet_name=sheet_name, header=None, dtype=object)
        sheet_profiles.append(inspect_sheet(sheet_name, raw_df, args.preview_rows, args.max_values))

    recommended_questions = []
    non_empty_sheets = [sheet for sheet in sheet_profiles if sheet["status"] == "ok"]
    if len(non_empty_sheets) > 1:
        recommended_questions.append(
            {
                "topic": "sheet",
                "reason": "The workbook has multiple non-empty sheets. Confirm which sheet is the source of truth.",
            }
        )
    for sheet in non_empty_sheets:
        candidates = sheet["header_row_candidates"]
        if len(candidates) >= 2 and abs(candidates[0]["score"] - candidates[1]["score"]) <= 1.0:
            recommended_questions.append(
                {
                    "topic": "header_row",
                    "reason": f"Sheet '{sheet['sheet_name']}' has multiple plausible header rows.",
                }
            )
            break

    profile = {
        "workbook": str(workbook),
        "engine": workbook_engine(workbook),
        "sheet_names": excel_file.sheet_names,
        "sheet_profiles": sheet_profiles,
        "recommended_questions": recommended_questions,
    }

    text = render_inspect_text(profile)
    if args.output_dir:
        output_dir = Path(args.output_dir).expanduser().resolve()
        output_dir.mkdir(parents=True, exist_ok=True)
        write_json(output_dir / "workbook_profile.json", profile)
        (output_dir / "workbook_profile.txt").write_text(text, encoding="utf-8")
    sys.stdout.write(text)
    return 0


def select_sheet(excel_file: pd.ExcelFile, raw_sheet: str | None) -> str:
    if raw_sheet is None:
        if len(excel_file.sheet_names) == 1:
            return excel_file.sheet_names[0]
        names = ", ".join(excel_file.sheet_names)
        raise SystemExit(f"Multiple sheets detected. Specify --sheet. Available sheets: {names}")
    if raw_sheet.isdigit():
        index = int(raw_sheet)
        if not (1 <= index <= len(excel_file.sheet_names)):
            raise SystemExit(f"Sheet index out of range: {index}")
        return excel_file.sheet_names[index - 1]
    if raw_sheet not in excel_file.sheet_names:
        names = ", ".join(excel_file.sheet_names)
        raise SystemExit(f"Sheet '{raw_sheet}' not found. Available sheets: {names}")
    return raw_sheet


def summarize_command(args: argparse.Namespace) -> int:
    workbook = Path(args.workbook).expanduser().resolve()
    if not workbook.exists():
        raise SystemExit(f"Workbook not found: {workbook}")

    excel_file = open_excel_file(workbook)
    sheet_name = select_sheet(excel_file, args.sheet)
    raw_df = excel_file.parse(sheet_name=sheet_name, header=None, dtype=object)
    trimmed = drop_empty_edges(raw_df)
    if trimmed.empty:
        raise SystemExit(f"Sheet '{sheet_name}' is empty after trimming blank rows and columns.")

    if args.header_row is None:
        header_candidates = detect_header_candidates(trimmed)
        header_row_index = max(header_candidates, key=lambda item: item["score"])["row_1_based"] - 1 if header_candidates else 0
    else:
        header_row_index = args.header_row - 1
        if header_row_index < 0 or header_row_index >= len(trimmed.index):
            raise SystemExit(f"Header row is out of range: {args.header_row}")

    df = build_typed_dataframe(trimmed, header_row_index)
    rows_before = int(len(df.index))

    filter_audit = []
    working_df = df
    for raw_filter in args.filter:
        working_df, audit = apply_filter(working_df, raw_filter)
        filter_audit.append(audit)

    metric_specs = [parse_metric(working_df if not working_df.empty else df, raw_metric) for raw_metric in args.metric]
    if not metric_specs:
        metric_specs = [MetricSpec(kind="count", name="row_count")]

    grouped_df = summarize_dataframe(working_df, args.group_by, metric_specs)
    if args.sort_by:
        sort_column = resolve_column(grouped_df, args.sort_by) if args.sort_by in grouped_df.columns else args.sort_by
        if sort_column not in grouped_df.columns:
            available = ", ".join(grouped_df.columns)
            raise SystemExit(f"Sort column not found: '{args.sort_by}'. Available: {available}")
        grouped_df = grouped_df.sort_values(by=sort_column, ascending=args.ascending, na_position="last")
    if args.limit:
        grouped_df = grouped_df.head(args.limit).reset_index(drop=True)

    notes = []
    if len(working_df.index) > 50000:
        notes.append("Filtered data is larger than 50,000 rows. The script will only write a preview CSV.")
    if working_df.empty:
        notes.append("All rows were filtered out. Re-check the filters or header row.")

    summary = {
        "workbook": str(workbook),
        "sheet": sheet_name,
        "header_row_1_based": header_row_index + 1,
        "rows_before_filters": rows_before,
        "rows_after_filters": int(len(working_df.index)),
        "filters": filter_audit,
        "group_by": [resolve_column(df, column) for column in args.group_by],
        "metrics": [metric.__dict__ for metric in metric_specs],
        "notes": notes,
    }

    text = render_summary_text(summary, grouped_df)
    if args.output_dir:
        output_dir = Path(args.output_dir).expanduser().resolve()
        output_dir.mkdir(parents=True, exist_ok=True)
        grouped_path = output_dir / "grouped_metrics.csv"
        grouped_df.to_csv(grouped_path, index=False, encoding="utf-8")
        write_json(output_dir / "summary.json", summary)
        (output_dir / "summary.txt").write_text(text, encoding="utf-8")
        working_df.head(args.preview_rows).to_csv(output_dir / "filtered_preview.csv", index=False, encoding="utf-8")
        if len(working_df.index) <= 50000:
            working_df.to_csv(output_dir / "filtered_data.csv", index=False, encoding="utf-8")

    sys.stdout.write(text)
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Inspect and summarize Excel workbooks for analysis tasks.",
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    inspect_parser = subparsers.add_parser("inspect", help="Profile workbook structure and columns.")
    inspect_parser.add_argument("workbook", help="Path to the Excel workbook.")
    inspect_parser.add_argument("--output-dir", help="Directory for JSON/TXT outputs.")
    inspect_parser.add_argument("--preview-rows", type=int, default=6, help="Number of preview rows to include.")
    inspect_parser.add_argument("--max-values", type=int, default=8, help="Max sample/top values per column.")
    inspect_parser.set_defaults(func=inspect_command)

    summarize_parser = subparsers.add_parser("summarize", help="Filter, group, and aggregate one sheet.")
    summarize_parser.add_argument("workbook", help="Path to the Excel workbook.")
    summarize_parser.add_argument("--sheet", help="Sheet name or 1-based sheet index.")
    summarize_parser.add_argument(
        "--header-row",
        type=int,
        help="1-based header row number. If omitted, the helper guesses from the first rows.",
    )
    summarize_parser.add_argument("--filter", action="append", default=[], help="Repeatable filter expression.")
    summarize_parser.add_argument("--group-by", action="append", default=[], help="Repeatable group-by column.")
    summarize_parser.add_argument("--metric", action="append", default=[], help="Repeatable metric definition.")
    summarize_parser.add_argument("--sort-by", help="Column to sort the result table by.")
    summarize_parser.add_argument("--ascending", action="store_true", help="Sort ascending instead of descending.")
    summarize_parser.add_argument("--limit", type=int, help="Keep only the top N result rows after sorting.")
    summarize_parser.add_argument("--output-dir", help="Directory for CSV/JSON/TXT outputs.")
    summarize_parser.add_argument("--preview-rows", type=int, default=10, help="Rows to keep in filtered_preview.csv.")
    summarize_parser.set_defaults(func=summarize_command)

    return parser


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
