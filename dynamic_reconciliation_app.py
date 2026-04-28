from __future__ import annotations

from io import BytesIO
from pathlib import Path
import re

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import PatternFill


SUPPORTED_FILE_TYPES = ["csv", "xlsx", "xls"]
COMPARE_OPTIONS = [
    "Exact Text",
    "Case-Insensitive Text",
    "Number",
    "Date",
    "Phone",
    "Alphanumeric",
]
KEY_PREFERENCES = [
    "employeeid",
    "personid",
    "userid",
    "staffid",
    "memberid",
    "id",
    "email",
]
RED_FILL = PatternFill(fill_type="solid", start_color="FFC7CE", end_color="FFC7CE")
RED_STYLE = "background-color: #f8d7da; color: #c62828; font-weight: 700;"
RED_CELL_STYLE = "background-color: #f8d7da; color: #c62828; font-weight: 600;"


def normalize_text(value: object) -> str:
    if pd.isna(value):
        return ""
    return str(value).strip()


def normalize_case_insensitive(value: object) -> str:
    return normalize_text(value).casefold()


def normalize_number(value: object) -> str:
    text = normalize_text(value)
    if not text:
        return ""

    number = pd.to_numeric(text.replace(",", ""), errors="coerce")
    if pd.isna(number):
        return text
    return f"{float(number):.6f}"


def normalize_date(value: object) -> str:
    text = normalize_text(value)
    if not text:
        return ""

    parsed = pd.to_datetime(text, errors="coerce")
    if pd.isna(parsed):
        return text
    return parsed.strftime("%Y-%m-%d")


def normalize_phone(value: object) -> str:
    return re.sub(r"\D", "", normalize_text(value))


def normalize_alphanumeric(value: object) -> str:
    return re.sub(r"[^A-Za-z0-9]", "", normalize_text(value)).casefold()


def normalize_compare_value(compare_as: str, value: object) -> str:
    if compare_as == "Case-Insensitive Text":
        return normalize_case_insensitive(value)
    if compare_as == "Number":
        return normalize_number(value)
    if compare_as == "Date":
        return normalize_date(value)
    if compare_as == "Phone":
        return normalize_phone(value)
    if compare_as == "Alphanumeric":
        return normalize_alphanumeric(value)
    return normalize_text(value)


def canonicalize_column_name(column_name: str) -> str:
    return re.sub(r"[^a-z0-9]", "", normalize_text(column_name).casefold())


def unique_file_entries(uploaded_files) -> list[dict[str, object]]:
    entries = []
    used_labels: set[str] = set()

    for index, uploaded_file in enumerate(uploaded_files):
        label = Path(uploaded_file.name).stem or f"File {index + 1}"
        candidate = label
        suffix = 2
        while candidate in used_labels:
            candidate = f"{label} ({suffix})"
            suffix += 1
        used_labels.add(candidate)
        entries.append(
            {
                "id": f"file_{index}_{uploaded_file.name}",
                "label": candidate,
                "filename": uploaded_file.name,
                "uploaded_file": uploaded_file,
            }
        )

    return entries


@st.cache_data(show_spinner=False)
def load_tabular_file(file_bytes: bytes, file_name: str) -> pd.DataFrame:
    suffix = Path(file_name).suffix.lower()

    if suffix == ".csv":
        dataframe = pd.read_csv(BytesIO(file_bytes), dtype=str).fillna("")
    elif suffix in {".xlsx", ".xls"}:
        dataframe = pd.read_excel(BytesIO(file_bytes), dtype=str).fillna("")
    else:
        raise ValueError(f"Unsupported file type: {suffix}")

    dataframe = dataframe.copy()
    dataframe.columns = [normalize_text(column) for column in dataframe.columns]
    return dataframe.fillna("")


def suggest_key_column(columns: list[str]) -> str:
    if not columns:
        return ""

    canonical_lookup = {canonicalize_column_name(column): column for column in columns}
    for preferred in KEY_PREFERENCES:
        if preferred in canonical_lookup:
            return canonical_lookup[preferred]
    return columns[0]


def suggest_compare_type(column_name: str) -> str:
    canonical = canonicalize_column_name(column_name)

    if any(token in canonical for token in ["date", "dob", "birth", "joined", "joining"]):
        return "Date"
    if any(token in canonical for token in ["phone", "mobile", "contact", "telephone"]):
        return "Phone"
    if any(token in canonical for token in ["salary", "amount", "price", "cost", "total", "pay"]):
        return "Number"
    if any(token in canonical for token in ["id", "code", "zip", "postcode"]):
        return "Alphanumeric"
    return "Exact Text"


def build_default_mapping(
    base_columns: list[str],
    compare_columns: list[str],
    base_key: str,
    compare_key: str,
) -> pd.DataFrame:
    canonical_compare = {}
    for column in compare_columns:
        canonical_compare.setdefault(canonicalize_column_name(column), column)

    rows = []
    for base_column in base_columns:
        if base_column == base_key:
            continue
        compare_column = canonical_compare.get(canonicalize_column_name(base_column))
        if not compare_column or compare_column == compare_key:
            continue

        rows.append(
            {
                "Field Name": base_column,
                "Base File Column": base_column,
                "Comparison File Column": compare_column,
                "Compare As": suggest_compare_type(base_column),
            }
        )

    if not rows:
        rows.append(
            {
                "Field Name": "",
                "Base File Column": "",
                "Comparison File Column": "",
                "Compare As": "Exact Text",
            }
        )

    return pd.DataFrame(rows)


def ensure_unique_label(label: str, used_labels: set[str]) -> str:
    candidate = label or "Field"
    suffix = 2
    while candidate in used_labels:
        candidate = f"{label or 'Field'} ({suffix})"
        suffix += 1
    used_labels.add(candidate)
    return candidate


def sanitize_mapping(mapping_df: pd.DataFrame) -> list[dict[str, str]]:
    cleaned_rows = []
    used_labels: set[str] = set()

    for _, row in mapping_df.fillna("").iterrows():
        field_name = normalize_text(row.get("Field Name", ""))
        base_column = normalize_text(row.get("Base File Column", ""))
        compare_column = normalize_text(row.get("Comparison File Column", ""))
        compare_as = normalize_text(row.get("Compare As", "Exact Text")) or "Exact Text"

        if not base_column or not compare_column:
            continue

        field_name = ensure_unique_label(field_name or base_column or compare_column, used_labels)
        cleaned_rows.append(
            {
                "Field Name": field_name,
                "Base File Column": base_column,
                "Comparison File Column": compare_column,
                "Compare As": compare_as,
            }
        )

    return cleaned_rows


def normalize_key(value: object) -> str:
    return normalize_case_insensitive(value)


def prepare_lookup(
    dataframe: pd.DataFrame,
    key_column: str,
    source_label: str,
) -> tuple[dict[str, dict[str, object]], int, int]:
    working_df = dataframe.copy()
    normalized_key = working_df[key_column].map(normalize_key)

    blank_mask = normalized_key.eq("")
    blank_count = int(blank_mask.sum())
    if blank_count:
        normalized_key.loc[blank_mask] = [
            f"__{canonicalize_column_name(source_label)}_blank_{index}"
            for index in range(blank_count)
        ]

    working_df["_reconciliation_key"] = normalized_key
    duplicate_count = int(
        working_df.loc[~blank_mask, "_reconciliation_key"].duplicated(keep="first").sum()
    )
    deduplicated = working_df.drop_duplicates(subset=["_reconciliation_key"], keep="first")
    lookup = deduplicated.set_index("_reconciliation_key").to_dict("index")
    return lookup, blank_count, duplicate_count


def build_issue_details(
    result: str,
    mismatched_fields: list[str],
    base_row: dict[str, object] | None,
    compare_row: dict[str, object] | None,
    mapping_rows: list[dict[str, str]],
    base_label: str,
    compare_label: str,
) -> str:
    if result == f"Missing in {base_label}":
        return f"Record exists in {compare_label} but is missing in {base_label}."
    if result == f"Missing in {compare_label}":
        return f"Record exists in {base_label} but is missing in {compare_label}."

    issues = []
    mapping_by_field = {row["Field Name"]: row for row in mapping_rows}
    for field_name in mismatched_fields:
        mapping = mapping_by_field[field_name]
        base_value = "" if base_row is None else normalize_text(base_row.get(mapping["Base File Column"], ""))
        compare_value = "" if compare_row is None else normalize_text(compare_row.get(mapping["Comparison File Column"], ""))
        issues.append(f"{field_name}: {base_label}='{base_value}' | {compare_label}='{compare_value}'")

    return " ; ".join(issues)


def build_pair_reconciliation_results(
    base_df: pd.DataFrame,
    compare_df: pd.DataFrame,
    base_key: str,
    compare_key: str,
    base_label: str,
    compare_label: str,
    mapping_rows: list[dict[str, str]],
) -> tuple[pd.DataFrame, pd.DataFrame, dict[str, int]]:
    base_lookup, blank_keys_base, duplicate_keys_base = prepare_lookup(base_df, base_key, base_label)
    compare_lookup, blank_keys_compare, duplicate_keys_compare = prepare_lookup(compare_df, compare_key, compare_label)
    all_keys = sorted(set(base_lookup).union(set(compare_lookup)))

    summary_rows = []
    detail_rows = []

    for reconciliation_key in all_keys:
        base_row = base_lookup.get(reconciliation_key)
        compare_row = compare_lookup.get(reconciliation_key)
        mismatched_fields: list[str] = []
        result = "Match"

        if base_row is None:
            result = f"Missing in {base_label}"
        elif compare_row is None:
            result = f"Missing in {compare_label}"
        else:
            for mapping in mapping_rows:
                base_value = base_row.get(mapping["Base File Column"], "")
                compare_value = compare_row.get(mapping["Comparison File Column"], "")
                normalized_base = normalize_compare_value(mapping["Compare As"], base_value)
                normalized_compare = normalize_compare_value(mapping["Compare As"], compare_value)
                if normalized_base != normalized_compare:
                    mismatched_fields.append(mapping["Field Name"])

            if mismatched_fields:
                result = "Mismatch"

        issue_details = build_issue_details(
            result,
            mismatched_fields,
            base_row,
            compare_row,
            mapping_rows,
            base_label,
            compare_label,
        )

        summary_rows.append(
            {
                "Reconciliation_Key": reconciliation_key,
                f"{base_label} Key": "" if base_row is None else normalize_text(base_row.get(base_key, "")),
                f"{compare_label} Key": "" if compare_row is None else normalize_text(compare_row.get(compare_key, "")),
                "Result": result,
                "Mismatch_Count": len(mismatched_fields),
                "Mismatched_Fields": ", ".join(mismatched_fields),
                "Issue_Details": issue_details,
            }
        )

        detail_row = {
            "Reconciliation_Key": reconciliation_key,
            f"{base_label} Key": "" if base_row is None else normalize_text(base_row.get(base_key, "")),
            f"{compare_label} Key": "" if compare_row is None else normalize_text(compare_row.get(compare_key, "")),
            "Result": result,
            "Mismatched_Fields": ", ".join(mismatched_fields),
            "Issue_Details": issue_details,
        }

        for mapping in mapping_rows:
            field_name = mapping["Field Name"]
            base_column_name = f"{base_label} | {field_name}"
            compare_column_name = f"{compare_label} | {field_name}"
            status_column_name = f"Status | {field_name}"

            base_value = "" if base_row is None else normalize_text(base_row.get(mapping["Base File Column"], ""))
            compare_value = "" if compare_row is None else normalize_text(compare_row.get(mapping["Comparison File Column"], ""))

            detail_row[base_column_name] = base_value
            detail_row[compare_column_name] = compare_value
            detail_row[status_column_name] = (
                "Missing Record"
                if base_row is None or compare_row is None
                else "Yes"
                if normalize_compare_value(mapping["Compare As"], base_value)
                == normalize_compare_value(mapping["Compare As"], compare_value)
                else "No"
            )

        detail_rows.append(detail_row)

    metadata = {
        f"{base_label}_blank_keys": blank_keys_base,
        f"{compare_label}_blank_keys": blank_keys_compare,
        f"{base_label}_duplicate_keys": duplicate_keys_base,
        f"{compare_label}_duplicate_keys": duplicate_keys_compare,
    }
    return pd.DataFrame(summary_rows), pd.DataFrame(detail_rows), metadata


def build_overview_row(
    summary_df: pd.DataFrame,
    base_label: str,
    compare_label: str,
    mapping_rows: list[dict[str, str]],
) -> dict[str, object]:
    counts = summary_df["Result"].value_counts().to_dict()
    return {
        "Comparison File": compare_label,
        "Mapped Fields": len(mapping_rows),
        "Compared Records": int(len(summary_df)),
        "Matches": int(counts.get("Match", 0)),
        "Mismatches": int(counts.get("Mismatch", 0)),
        f"Missing in {base_label}": int(counts.get(f"Missing in {base_label}", 0)),
        f"Missing in {compare_label}": int(counts.get(f"Missing in {compare_label}", 0)),
    }


def style_summary_dataframe(summary_df: pd.DataFrame) -> pd.io.formats.style.Styler:
    def highlight_row(row: pd.Series) -> list[str]:
        styles = [""] * len(row)
        row_map = {column: index for index, column in enumerate(summary_df.columns)}
        if row.get("Result", "Match") != "Match":
            for column in ["Result", "Mismatch_Count", "Mismatched_Fields", "Issue_Details"]:
                if column in row_map:
                    styles[row_map[column]] = RED_STYLE
        return styles

    return summary_df.style.apply(highlight_row, axis=1)


def style_overview_dataframe(overview_df: pd.DataFrame) -> pd.io.formats.style.Styler:
    def highlight_row(row: pd.Series) -> list[str]:
        styles = [""] * len(row)
        row_map = {column: index for index, column in enumerate(overview_df.columns)}
        highlight = any(
            column in row_map and str(row[column]).strip() not in {"0", "0.0"}
            for column in overview_df.columns
            if "Mismatch" in column or "Missing" in column
        )
        if highlight:
            for column in overview_df.columns:
                if "Mismatch" in column or "Missing" in column:
                    styles[row_map[column]] = RED_STYLE
        return styles

    return overview_df.style.apply(highlight_row, axis=1)


def style_detail_dataframe(detail_df: pd.DataFrame, base_label: str, compare_label: str) -> pd.io.formats.style.Styler:
    def highlight_row(row: pd.Series) -> list[str]:
        styles = [""] * len(row)
        row_map = {column: index for index, column in enumerate(detail_df.columns)}
        mismatched_fields = {
            field.strip()
            for field in normalize_text(row["Mismatched_Fields"]).split(",")
            if field.strip()
        }

        if row["Result"] in {f"Missing in {base_label}", f"Missing in {compare_label}"}:
            for column, index in row_map.items():
                if column.startswith(f"{base_label} | ") or column.startswith(f"{compare_label} | "):
                    styles[index] = RED_CELL_STYLE
            for column in ["Result", "Mismatched_Fields", "Issue_Details"]:
                if column in row_map:
                    styles[row_map[column]] = "color: #c62828; font-weight: 700;"
            return styles

        for field_name in mismatched_fields:
            for column in [
                f"{base_label} | {field_name}",
                f"{compare_label} | {field_name}",
                f"Status | {field_name}",
            ]:
                if column in row_map:
                    styles[row_map[column]] = RED_CELL_STYLE

        if row["Result"] != "Match":
            for column in ["Result", "Mismatched_Fields", "Issue_Details"]:
                if column in row_map:
                    styles[row_map[column]] = "color: #c62828; font-weight: 700;"

        return styles

    return detail_df.style.apply(highlight_row, axis=1)


def autosize_worksheet(worksheet) -> None:
    for column_cells in worksheet.columns:
        max_length = 0
        column_letter = column_cells[0].column_letter
        for cell in column_cells:
            value = "" if cell.value is None else str(cell.value)
            max_length = max(max_length, len(value))
        worksheet.column_dimensions[column_letter].width = min(max(max_length + 2, 12), 32)


def write_dataframe_to_sheet(worksheet, dataframe: pd.DataFrame) -> None:
    worksheet.append(list(dataframe.columns))
    for row in dataframe.itertuples(index=False, name=None):
        worksheet.append(list(row))
    autosize_worksheet(worksheet)


def highlight_detail_sheet(worksheet, detail_df: pd.DataFrame, base_label: str, compare_label: str) -> None:
    headers = {cell.value: cell.column for cell in worksheet[1]}

    for row_idx, (_, row_dict) in enumerate(detail_df.iterrows(), start=2):
        mismatched_fields = {
            field.strip()
            for field in normalize_text(row_dict["Mismatched_Fields"]).split(",")
            if field.strip()
        }
        result = row_dict["Result"]

        if result in {f"Missing in {base_label}", f"Missing in {compare_label}"}:
            for header, column_index in headers.items():
                if str(header).startswith(f"{base_label} | ") or str(header).startswith(f"{compare_label} | "):
                    worksheet.cell(row=row_idx, column=column_index).fill = RED_FILL
            continue

        for field_name in mismatched_fields:
            for header in [
                f"{base_label} | {field_name}",
                f"{compare_label} | {field_name}",
                f"Status | {field_name}",
            ]:
                column_index = headers.get(header)
                if column_index:
                    worksheet.cell(row=row_idx, column=column_index).fill = RED_FILL


def safe_sheet_name(name: str) -> str:
    cleaned = re.sub(r"[:\\/*?\[\]]", "_", name)
    return cleaned[:31] or "Sheet"


def create_excel_report(overview_df: pd.DataFrame, results_by_file: list[dict[str, object]], base_label: str) -> bytes:
    workbook = Workbook()
    overview_sheet = workbook.active
    overview_sheet.title = "Overview"
    write_dataframe_to_sheet(overview_sheet, overview_df)

    for result in results_by_file:
        compare_label = result["compare_label"]
        summary_df = result["summary_df"]
        detail_df = result["detail_df"]

        summary_sheet = workbook.create_sheet(safe_sheet_name(f"{compare_label} Summary"))
        write_dataframe_to_sheet(summary_sheet, summary_df)

        detail_sheet = workbook.create_sheet(safe_sheet_name(f"{compare_label} Details"))
        write_dataframe_to_sheet(detail_sheet, detail_df)
        highlight_detail_sheet(detail_sheet, detail_df, base_label, compare_label)

    buffer = BytesIO()
    workbook.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


def display_quality_warnings(metadata: dict[str, int], base_label: str, compare_label: str) -> None:
    messages = []
    if metadata.get(f"{base_label}_blank_keys"):
        messages.append(
            f"{base_label}: {metadata[f'{base_label}_blank_keys']} blank key value(s) were treated as separate unmatched records."
        )
    if metadata.get(f"{compare_label}_blank_keys"):
        messages.append(
            f"{compare_label}: {metadata[f'{compare_label}_blank_keys']} blank key value(s) were treated as separate unmatched records."
        )
    if metadata.get(f"{base_label}_duplicate_keys"):
        messages.append(
            f"{base_label}: {metadata[f'{base_label}_duplicate_keys']} duplicate key row(s) were ignored after the first occurrence."
        )
    if metadata.get(f"{compare_label}_duplicate_keys"):
        messages.append(
            f"{compare_label}: {metadata[f'{compare_label}_duplicate_keys']} duplicate key row(s) were ignored after the first occurrence."
        )

    for message in messages:
        st.warning(message)


def load_uploaded_files(uploaded_files) -> list[dict[str, object]]:
    entries = unique_file_entries(uploaded_files)
    loaded_entries = []
    for entry in entries:
        dataframe = load_tabular_file(entry["uploaded_file"].getvalue(), entry["filename"])
        loaded_entry = dict(entry)
        loaded_entry["dataframe"] = dataframe
        loaded_entries.append(loaded_entry)
    return loaded_entries


def comparison_config_editor(base_entry: dict[str, object], compare_entry: dict[str, object]) -> dict[str, object]:
    base_label = base_entry["label"]
    compare_label = compare_entry["label"]
    base_df = base_entry["dataframe"]
    compare_df = compare_entry["dataframe"]

    st.markdown(f"### {base_label} vs {compare_label}")
    cols = st.columns(2)
    with cols[0]:
        base_key = st.selectbox(
            f"Base key for {base_label}",
            options=base_df.columns.tolist(),
            index=base_df.columns.tolist().index(suggest_key_column(base_df.columns.tolist())),
            key=f"base_key_{base_entry['id']}_{compare_entry['id']}",
        )
    with cols[1]:
        compare_key = st.selectbox(
            f"Comparison key for {compare_label}",
            options=compare_df.columns.tolist(),
            index=compare_df.columns.tolist().index(suggest_key_column(compare_df.columns.tolist())),
            key=f"compare_key_{base_entry['id']}_{compare_entry['id']}",
        )

    mapping_df = build_default_mapping(
        base_df.columns.tolist(),
        compare_df.columns.tolist(),
        base_key,
        compare_key,
    )
    edited_mapping_df = st.data_editor(
        mapping_df,
        key=f"mapping_{base_entry['id']}_{compare_entry['id']}_{base_key}_{compare_key}",
        num_rows="dynamic",
        use_container_width=True,
        hide_index=True,
        column_config={
            "Field Name": st.column_config.TextColumn("Field Name"),
            "Base File Column": st.column_config.SelectboxColumn(
                "Base File Column",
                options=[""] + base_df.columns.tolist(),
                required=False,
            ),
            "Comparison File Column": st.column_config.SelectboxColumn(
                "Comparison File Column",
                options=[""] + compare_df.columns.tolist(),
                required=False,
            ),
            "Compare As": st.column_config.SelectboxColumn(
                "Compare As",
                options=COMPARE_OPTIONS,
                required=True,
            ),
        },
    )

    return {
        "base_key": base_key,
        "compare_key": compare_key,
        "mapping_rows": sanitize_mapping(edited_mapping_df),
    }


def render_results(base_label: str, overview_df: pd.DataFrame, results_by_file: list[dict[str, object]], excel_report: bytes) -> None:
    st.subheader("Overview")
    st.dataframe(style_overview_dataframe(overview_df), use_container_width=True, hide_index=True)

    tab_labels = ["Overview"] + [result["compare_label"] for result in results_by_file]
    tabs = st.tabs(tab_labels)

    with tabs[0]:
        st.dataframe(style_overview_dataframe(overview_df), use_container_width=True, hide_index=True)

    for tab, result in zip(tabs[1:], results_by_file):
        compare_label = result["compare_label"]
        summary_df = result["summary_df"]
        detail_df = result["detail_df"]
        metadata = result["metadata"]

        with tab:
            display_quality_warnings(metadata, base_label, compare_label)
            st.markdown("#### Summary")
            st.dataframe(style_summary_dataframe(summary_df), use_container_width=True, hide_index=True)

            mismatch_summary = summary_df[summary_df["Result"] != "Match"][
                ["Reconciliation_Key", "Result", "Issue_Details"]
            ].copy()
            st.markdown("#### Mismatch Summary")
            if mismatch_summary.empty:
                st.success("No discrepancies found.")
            else:
                st.dataframe(style_summary_dataframe(mismatch_summary), use_container_width=True, hide_index=True)

            st.markdown("#### Detailed Comparison")
            st.dataframe(
                style_detail_dataframe(detail_df, base_label, compare_label),
                use_container_width=True,
                hide_index=True,
            )

    st.download_button(
        label="Download Multi-File Excel Report",
        data=excel_report,
        file_name="multi_file_reconciliation_report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


def main() -> None:
    st.set_page_config(page_title="Multi-File Dynamic Reconciliation", layout="wide")
    st.title("Multi-File Dynamic Reconciliation")
    st.write(
        "Upload multiple CSV or Excel files, select one base file, then map and reconcile every other file "
        "against it with exact mismatch highlighting in red."
    )

    uploaded_files = st.file_uploader(
        "Upload two or more files",
        type=SUPPORTED_FILE_TYPES,
        accept_multiple_files=True,
        key="multi_files",
    )

    if not uploaded_files or len(uploaded_files) < 2:
        st.info("Upload at least two files to start the multi-file reconciliation.")
        return

    try:
        file_entries = load_uploaded_files(uploaded_files)
    except Exception as exc:
        st.error(f"Unable to load one or more files: {exc}")
        return

    file_labels = [entry["label"] for entry in file_entries]
    base_label = st.selectbox("Select the base file", options=file_labels, index=0)
    base_entry = next(entry for entry in file_entries if entry["label"] == base_label)
    comparison_entries = [entry for entry in file_entries if entry["label"] != base_label]

    preview_cols = st.columns(2)
    with preview_cols[0]:
        st.subheader(f"Base File: {base_entry['label']}")
        st.caption(f"{base_entry['dataframe'].shape[0]} rows x {base_entry['dataframe'].shape[1]} columns")
        st.dataframe(base_entry["dataframe"].head(10), use_container_width=True, hide_index=True)
    with preview_cols[1]:
        st.subheader("Comparison Files")
        preview_df = pd.DataFrame(
            {
                "File": [entry["label"] for entry in comparison_entries],
                "Rows": [entry["dataframe"].shape[0] for entry in comparison_entries],
                "Columns": [entry["dataframe"].shape[1] for entry in comparison_entries],
            }
        )
        st.dataframe(preview_df, use_container_width=True, hide_index=True)

    st.subheader("Configure Each Comparison")
    comparison_configs = []
    for compare_entry in comparison_entries:
        with st.expander(f"Configure {base_entry['label']} vs {compare_entry['label']}", expanded=False):
            comparison_config = comparison_config_editor(base_entry, compare_entry)
            comparison_configs.append(
                {
                    "compare_entry": compare_entry,
                    "base_key": comparison_config["base_key"],
                    "compare_key": comparison_config["compare_key"],
                    "mapping_rows": comparison_config["mapping_rows"],
                }
            )

    invalid_configs = [
        config["compare_entry"]["label"]
        for config in comparison_configs
        if not config["mapping_rows"]
    ]
    if invalid_configs:
        st.error(
            "Add at least one valid field mapping for each comparison file before running the reconciliation. "
            f"Missing mappings: {', '.join(invalid_configs)}"
        )
        return

    if st.button("Run Multi-File Reconciliation", type="primary", use_container_width=True):
        results_by_file = []
        overview_rows = []

        for config in comparison_configs:
            compare_entry = config["compare_entry"]
            summary_df, detail_df, metadata = build_pair_reconciliation_results(
                base_df=base_entry["dataframe"],
                compare_df=compare_entry["dataframe"],
                base_key=config["base_key"],
                compare_key=config["compare_key"],
                base_label=base_entry["label"],
                compare_label=compare_entry["label"],
                mapping_rows=config["mapping_rows"],
            )
            results_by_file.append(
                {
                    "compare_label": compare_entry["label"],
                    "summary_df": summary_df,
                    "detail_df": detail_df,
                    "metadata": metadata,
                    "mapping_rows": config["mapping_rows"],
                }
            )
            overview_rows.append(
                build_overview_row(
                    summary_df,
                    base_entry["label"],
                    compare_entry["label"],
                    config["mapping_rows"],
                )
            )

        overview_df = pd.DataFrame(overview_rows)
        excel_report = create_excel_report(overview_df, results_by_file, base_entry["label"])

        st.session_state["multi_results"] = {
            "base_label": base_entry["label"],
            "overview_df": overview_df,
            "results_by_file": results_by_file,
            "excel_report": excel_report,
        }

    if "multi_results" not in st.session_state:
        return

    saved_results = st.session_state["multi_results"]
    render_results(
        base_label=saved_results["base_label"],
        overview_df=saved_results["overview_df"],
        results_by_file=saved_results["results_by_file"],
        excel_report=saved_results["excel_report"],
    )


if __name__ == "__main__":
    main()
