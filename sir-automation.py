from collections import defaultdict
from copy import copy
from datetime import date, datetime, time, timedelta
from hashlib import sha256
import io
import math
import re
from typing import NamedTuple
import zipfile

import openpyxl
from openpyxl.styles import PatternFill
from openpyxl.styles.numbers import is_datetime
from openpyxl.utils import get_column_letter
import streamlit as st


PLACEHOLDER = re.compile(r"\{\{(.*?)\}\}")
DATE_FIELD = re.compile(r"(?<![A-Z0-9])(?:DATE|TIMESTAMP)(?![A-Z0-9])", re.IGNORECASE)
REPORT_DATE_FORMAT = "[$-409]mmmm d, yyyy"
DATE_TEXT_FORMATS = ("%Y-%m-%d", "%m/%d/%Y", "%B %d, %Y", "%b %d, %Y")
ENCODING_REPAIRS = {
    "â€“": "–",
    "â€”": "—",
    "â€˜": "‘",
    "â€™": "’",
    "â€œ": "“",
    "â€\x9d": "”",
    "â€¦": "…",
    "Ã©": "é",
}
BROKEN_TEXT = re.compile("|".join(re.escape(text) for text in ENCODING_REPAIRS))
ADDRESS_FIELDS = {"STREET", "BARANGAY", "CITY", "REGION", "POSTAL"}
WHITE_FILL = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
CUSTOM_TEXT = "custom_text"


class SourceValue(NamedTuple):
    value: object
    number_format: str = "General"


def normalize_header(value):
    return str(value).strip().upper()


def read_source(file_name, content):
    """Read the first sheet without converting Excel text to numbers or dates."""
    if file_name.lower().endswith(".xls"):
        import pandas as pd

        table = pd.read_excel(io.BytesIO(content), header=None, dtype=object, keep_default_na=False)
        rows = (
            tuple(SourceValue(value) for value in row)
            for row in table.itertuples(index=False, name=None)
        )
        return source_table(rows)

    workbook = openpyxl.load_workbook(io.BytesIO(content), read_only=True, data_only=True)
    try:
        rows = (
            tuple(
                SourceValue(None) if cell.value is None or cell.data_type == "e"
                else SourceValue(cell.value, cell.number_format or "General")
                for cell in row
            )
            for row in workbook.worksheets[0].iter_rows()
        )
        return source_table(rows)
    finally:
        workbook.close()


def source_table(rows):
    headers = {
        index: normalize_header(cell.value)
        for index, cell in enumerate(next(rows, ()))
        if cell.value is not None and str(cell.value).strip()
    }
    columns_by_name = defaultdict(list)
    for index, name in headers.items():
        columns_by_name[name].append(index)

    records = []
    types_by_column = defaultdict(set)
    for row in rows:
        record = {}
        for index, cell in enumerate(row):
            if index not in headers or cell.value is None:
                continue
            if isinstance(cell.value, str):
                if not cell.value.strip():
                    continue
                # These sequences are UTF-8 characters misread as Windows text.
                clean_text = BROKEN_TEXT.sub(lambda match: ENCODING_REPAIRS[match[0]], cell.value)
                cell = SourceValue(clean_text, cell.number_format)
            record[index] = cell
            types_by_column[index].add(source_type(cell))
        if record:
            records.append(record)

    column_types = {}
    for index in headers:
        types = types_by_column[index]
        if types == {"Whole number", "Decimal number"}:
            types = {"Decimal number"}
        label = ", ".join(sorted(types))
        column_types[index] = (
            f"Mixed ({label})" if len(types) > 1 else label or "No source values"
        )
    return headers, columns_by_name, records, column_types


def source_type(cell):
    value = cell.value
    if isinstance(value, str):
        return "Plain text"
    if isinstance(value, bool):
        return "Boolean"
    if isinstance(value, datetime):
        format_type = is_datetime(cell.number_format)
        if format_type == "date" or (format_type is None and value.time() == time()):
            return "Date"
        if format_type == "time":
            return "Time"
        return "Date and time"
    if isinstance(value, date):
        return "Date"
    if isinstance(value, time):
        return "Time"
    if isinstance(value, timedelta):
        return "Duration"
    if isinstance(value, int) or (isinstance(value, float) and value.is_integer()):
        return "Whole number"
    if isinstance(value, float):
        return "Decimal number"
    return "Plain text"


def get_placeholders(sheet):
    return sorted({
        name
        for row in sheet.iter_rows()
        for cell in row
        if isinstance(cell.value, str) and cell.data_type != "f"
        for name in PLACEHOLDER.findall(cell.value)
    })


def display_date(value):
    return f"{value:%B} {value.day}, {value.year:04d}"


def format_report_date(cell, date_field):
    value = cell.value
    if isinstance(value, date):
        value_type = source_type(cell)
        if value_type == "Date" or (date_field and value_type == "Date and time"):
            return SourceValue(value, REPORT_DATE_FORMAT)
    if date_field and isinstance(value, str):
        for pattern in DATE_TEXT_FORMATS:
            try:
                parsed = datetime.strptime(value.strip(), pattern)
            except ValueError:
                continue
            return SourceValue(display_date(parsed), "@")
    return cell


def sanitize_tab_name(name, existing_names):
    clean_name = re.sub(r'[\\/*?:\[\]]', '', str(name)).strip("' ") or "Site"
    candidate = clean_name[:31].rstrip("'")
    counter = 2
    while candidate.casefold() in existing_names:
        suffix = f" ({counter})"
        candidate = f"{clean_name[:31 - len(suffix)]}{suffix}"
        counter += 1
    existing_names.add(candidate.casefold())
    return candidate


def mapped_value(placeholder, record, mapping, headers):
    selection = mapping[placeholder]
    date_field = DATE_FIELD.search(placeholder) is not None
    # Column selections are integer indices. Strings are literal custom values.
    if isinstance(selection, str):
        return format_report_date(SourceValue(selection or None, "@"), date_field)

    cell = record.get(selection, SourceValue(None))
    header = headers.get(selection, "")
    if (
        header != "LOCATION/ADDRESS"
        or placeholder not in ADDRESS_FIELDS
        or not isinstance(cell.value, str)
    ):
        return format_report_date(cell, date_field or DATE_FIELD.search(header) is not None)

    # Preserve address splitting when LOCATION/ADDRESS is selected manually.
    parts = [part.strip() for part in cell.value.split(",")]
    if placeholder == "STREET":
        return SourceValue(", ".join(parts[:-6]) if len(parts) >= 6 else cell.value)
    offset = {"BARANGAY": 6, "CITY": 5, "REGION": 3, "POSTAL": 2}[placeholder]
    return SourceValue(parts[-offset] if len(parts) >= offset else None)


def fill_report(sheet, record, mapping, headers):
    for row in sheet.iter_rows():
        for cell in row:
            text = cell.value
            if not isinstance(text, str) or cell.data_type == "f" or "{{" not in text:
                continue

            whole_cell = PLACEHOLDER.fullmatch(text.strip())
            if whole_cell:
                source = mapped_value(whole_cell[1], record, mapping, headers)
                result = source.value
                if result is not None and (
                    not isinstance(result, str) or source.number_format == "@"
                ):
                    cell.number_format = source.number_format
            elif PLACEHOLDER.search(text):
                def replace(match):
                    source = mapped_value(match[1], record, mapping, headers)
                    if source.number_format == REPORT_DATE_FORMAT:
                        return display_date(source.value)
                    return "" if source.value is None else str(source.value)

                result = PLACEHOLDER.sub(replace, text)
            else:
                continue

            cell.value = result
            if isinstance(result, str):
                # Keep text such as "=A1" or "#N/A" as literal text.
                cell.data_type = "s"
            if result is not None and str(result).strip():
                cell.fill = WHITE_FILL

            alignment = copy(cell.alignment)
            alignment.wrap_text = True
            if DATE_FIELD.search(text):
                alignment.horizontal = "left"
            cell.alignment = alignment

            if isinstance(result, str) and len(result) > 60:
                height = math.ceil(len(result) / 85) * 15
                dimension = sheet.row_dimensions[cell.row]
                if dimension.height is None or height > dimension.height:
                    dimension.height = height


def generate_reports(template, selected_areas, groups, mapping, headers, site_name_column):
    progress = st.progress(0)
    status = st.empty()
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
        for index, area in enumerate(selected_areas, start=1):
            status.text(f"Processing Trade Area: {area}...")
            workbook = openpyxl.load_workbook(io.BytesIO(template))
            base_sheet = workbook.active
            base_sheet.title = "TEMPLATE_TO_DELETE"
            existing_names = {name.casefold() for name in workbook.sheetnames}
            for record in groups[area]:
                site_name = record.get(site_name_column, SourceValue("Site")).value
                sheet = workbook.copy_worksheet(base_sheet)
                sheet.title = sanitize_tab_name(site_name, existing_names)
                fill_report(sheet, record, mapping, headers)

            workbook.remove(base_sheet)
            report = io.BytesIO()
            workbook.save(report)
            safe_name = area.replace("/", "-").replace("\\", "-")
            archive.writestr(f"{safe_name}.xlsx", report.getvalue())
            progress.progress(index / len(selected_areas))
    status.empty()
    progress.empty()
    return buffer.getvalue()


def main():
    st.set_page_config(page_title="Report Generator", layout="centered")
    st.title("Site Information Report")
    raw_file = st.file_uploader("Upload Raw Data (Excel)", type=["xlsx", "xls"])
    template_file = st.file_uploader("Upload Excel Template", type=["xlsx"])
    if raw_file is None or template_file is None:
        st.session_state.pop("source_data", None)
        st.session_state.pop("reports", None)
        return

    raw_content = raw_file.getvalue()
    template_content = template_file.getvalue()
    source_key = (raw_file.name, sha256(raw_content).hexdigest())
    upload_key = f"{source_key[1]}_{sha256(template_content).hexdigest()}"

    source = st.session_state.get("source_data")
    if source is None or source[0] != source_key:
        source = source_key, read_source(raw_file.name, raw_content)
        st.session_state["source_data"] = source
    headers, columns_by_name, records, column_types = source[1]
    if any(len(columns_by_name[name]) != 1 for name in ("TRADE AREA", "SITE NAME")):
        st.error("The source sheet must have one TRADE AREA column and one SITE NAME column.")
        return

    template = openpyxl.load_workbook(io.BytesIO(template_content))
    placeholders = get_placeholders(template.active)
    if not placeholders:
        st.warning("No {{placeholders}} found in the uploaded template.")
        return

    st.markdown("### Data Mapping")
    st.caption("Choose a source column, enter custom text, or select None to leave a field blank.")
    field_label, source_label, type_label = st.columns([2, 3, 2])
    field_label.markdown("**Placeholder**")
    source_label.markdown("**Map to**")
    type_label.markdown("**Data type**")

    options = [None, CUSTOM_TEXT, *headers]
    option_labels = {None: "None", CUSTOM_TEXT: "Custom text"}
    for index, name in headers.items():
        if len(columns_by_name[name]) > 1:
            option_labels[index] = f"{name} (column {get_column_letter(index + 1)})"
        else:
            option_labels[index] = name

    mapping = {}
    for placeholder in placeholders:
        matches = columns_by_name.get(normalize_header(placeholder), ())
        default = matches[0] if len(matches) == 1 else None
        field_column, source_column, type_column = st.columns([2, 3, 2])
        field_column.markdown(f"**{{{{{placeholder}}}}}**")
        selected = source_column.selectbox(
            f"Mapping for {placeholder}",
            options,
            index=options.index(default),
            key=f"map_{upload_key}_{placeholder}",
            format_func=option_labels.__getitem__,
            label_visibility="collapsed",
        )
        if selected == CUSTOM_TEXT:
            hint = "e.g. December 11, 2026" if DATE_FIELD.search(placeholder) else "Enter the text to print"
            mapping[placeholder] = source_column.text_input(
                f"Custom text for {placeholder}",
                placeholder=hint,
                key=f"custom_{upload_key}_{placeholder}",
                label_visibility="collapsed",
            )
            type_column.text("Plain text")
        elif selected is None:
            mapping[placeholder] = None
            type_column.markdown(":red[**Unmapped**]")
        else:
            mapping[placeholder] = selected
            type_column.text(column_types[selected])

    area_column = columns_by_name["TRADE AREA"][0]
    groups = defaultdict(list)
    for record in records:
        if area_column in record:
            groups[str(record[area_column].value)].append(record)

    st.divider()
    st.markdown("### Select Trade Areas")
    areas = sorted(groups)
    if not areas:
        st.warning("The source sheet has no trade areas.")
        return

    def area_key(area):
        return f"area_{upload_key}_{area}"

    select_all, clear_all, _ = st.columns([1, 1, 3])
    if select_all.button("Select All", use_container_width=True):
        for area in areas:
            st.session_state[area_key(area)] = True
    if clear_all.button("Clear All", use_container_width=True):
        for area in areas:
            st.session_state[area_key(area)] = False

    selected_areas = []
    with st.container(height=250, border=True):
        for area in areas:
            key = area_key(area)
            st.session_state.setdefault(key, True)
            if st.checkbox(area, key=key):
                selected_areas.append(area)

    st.divider()
    report_key = upload_key, tuple(mapping.items()), tuple(selected_areas)
    reports = st.session_state.get("reports")
    if reports is None or reports[0] != report_key:
        st.session_state.pop("reports", None)
        if st.button("Generate Reports", use_container_width=True):
            if not selected_areas:
                st.warning("Select at least one trade area to generate reports.")
                return
            data = generate_reports(
                template_content, selected_areas, groups, mapping, headers,
                columns_by_name["SITE NAME"][0],
            )
            st.session_state["reports"] = report_key, data
            st.rerun()
    else:
        st.success("Reports generated successfully!")
        st.download_button(
            label="Download All Reports (.zip)",
            data=reports[1],
            file_name="Trade_Area_Reports.zip",
            mime="application/zip",
            use_container_width=True,
        )
        if st.button("Start Over"):
            st.session_state.pop("reports", None)
            st.rerun()


if __name__ == "__main__":
    main()
