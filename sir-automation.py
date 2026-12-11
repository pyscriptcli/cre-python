from base64 import b64decode
from collections import defaultdict
from copy import copy
from datetime import date, datetime, time, timedelta
from hashlib import sha256
import io
import math
import re
from textwrap import wrap
from typing import NamedTuple
import zipfile

import openpyxl
from openpyxl.styles import Alignment, Border, PatternFill, Side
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
SITE_LIST_TITLE = "Summary"
SITE_LIST_STAGES = ("Site sourcing", "Due Diligence", "Under Negotiation")
SITE_LIST_HEADERS = (
    "Site Number", "Site name", "P/S Sites", "Status",
    "Date", "Remarks", "Date", "Remarks", "Date", "Remarks",
)
SITE_LIST_WIDTHS = (15, 43, 15, 32, 22, 26, 22, 26, 22, 26)
SITE_LIST_DATE_COLUMNS = (5, 7, 9)
SITE_LIST_BLANK_ROWS = 4
SITE_LIST_EDGE = Side(style="thin", color="000000")
SITE_LIST_GRID = Border(
    left=SITE_LIST_EDGE, right=SITE_LIST_EDGE, top=SITE_LIST_EDGE, bottom=SITE_LIST_EDGE,
)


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


def create_site_list(workbook):
    tracker = workbook.create_sheet(SITE_LIST_TITLE, index=0)
    tracker.freeze_panes = "E3"
    for column, width in enumerate(SITE_LIST_WIDTHS, start=1):
        tracker.column_dimensions[get_column_letter(column)].width = width
        tracker.cell(1, column).border = SITE_LIST_GRID
    for column, label in enumerate(SITE_LIST_HEADERS, start=1):
        cell = tracker.cell(2, column, label)
        cell.border = SITE_LIST_GRID
        cell.alignment = Alignment(vertical="center")
    for column, stage in zip(SITE_LIST_DATE_COLUMNS, SITE_LIST_STAGES):
        tracker.merge_cells(start_row=1, start_column=column, end_row=1, end_column=column + 1)
        cell = tracker.cell(1, column, stage)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    tracker.row_dimensions[1].height = 19
    tracker.row_dimensions[2].height = 19
    return tracker


def is_site_list(sheet):
    return sheet.title == SITE_LIST_TITLE and tuple(
        sheet.cell(2, column).value for column in range(1, len(SITE_LIST_HEADERS) + 1)
    ) == SITE_LIST_HEADERS


def report_template_sheet(workbook):
    active = workbook.active
    if active is not None and is_site_list(active):
        return next((sheet for sheet in workbook.worksheets if sheet is not active), None)
    return active


def add_site_list_row(tracker, row, source_values):
    line_count = 1
    for column, source in enumerate(source_values, start=1):
        cell = tracker.cell(row, column, source.value)
        cell.number_format = source.number_format
        if isinstance(cell.value, str):
            cell.data_type = "s"
            width = SITE_LIST_WIDTHS[column - 1] - 5
            lines = sum(max(1, len(wrap(line, width=width))) for line in cell.value.split("\n"))
            line_count = max(line_count, lines)
    for column in range(1, len(SITE_LIST_HEADERS) + 1):
        cell = tracker.cell(row, column)
        cell.border = SITE_LIST_GRID
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        if column in SITE_LIST_DATE_COLUMNS:
            cell.number_format = REPORT_DATE_FORMAT
    tracker.row_dimensions[row].height = min(400, 19 * line_count)


def generate_reports(template, selected_areas, groups, mapping, headers, site_name_column):
    columns_by_name = defaultdict(list)
    for column, header in headers.items():
        # The snapshot has two spaces in P/S  SITES.
        columns_by_name[" ".join(header.split())].append(column)

    def unique_column(header):
        matches = columns_by_name[header]
        return matches[0] if len(matches) == 1 else None

    tracker_columns = (
        unique_column("SITE NO"), site_name_column,
        unique_column("P/S SITES"), unique_column("SITE AVAILABILITY CLASS"),
    )
    progress = st.progress(0)
    status = st.empty()
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
        for index, area in enumerate(selected_areas, start=1):
            status.text(f"Processing Trade Area: {area}...")
            workbook = openpyxl.load_workbook(io.BytesIO(template))
            base_sheet = report_template_sheet(workbook)
            tracker = workbook.worksheets[0]
            if tracker is base_sheet or not is_site_list(tracker) or tracker.max_row != 2:
                tracker = create_site_list(workbook)
            base_sheet.title = "TEMPLATE_TO_DELETE"
            existing_names = {name.casefold() for name in workbook.sheetnames}
            for row, record in enumerate(groups[area], start=3):
                source_values = tuple(record.get(column, SourceValue(None)) for column in tracker_columns)
                add_site_list_row(tracker, row, source_values)
                site_name = source_values[1].value
                sheet = workbook.copy_worksheet(base_sheet)
                sheet.title = sanitize_tab_name(site_name if site_name is not None else "Site", existing_names)
                fill_report(sheet, record, mapping, headers)

            first_blank_row = len(groups[area]) + 3
            for row in range(first_blank_row, first_blank_row + SITE_LIST_BLANK_ROWS):
                add_site_list_row(tracker, row, ())

            workbook.remove(base_sheet)
            workbook.active = tracker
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
    with st.expander("Use a different Excel template"):
        template_file = st.file_uploader("Upload a replacement template", type=["xlsx"])
    if raw_file is None:
        st.session_state.pop("source_data", None)
        st.session_state.pop("reports", None)
        return

    raw_content = raw_file.getvalue()
    template_content = BUILT_IN_TEMPLATE if template_file is None else template_file.getvalue()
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
    detail_sheet = report_template_sheet(template)
    placeholders = get_placeholders(detail_sheet) if detail_sheet is not None else []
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


# TRS-Site-Information-Report-Template.xlsx with the Summary tab added.
BUILT_IN_TEMPLATE = b64decode(
    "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"
    "tx64vTTCnQfuLo1w74H7SyO0W4fKtWwHuZLbfplQTUdDKfZEWnvbF/cHP8dOwd9dYixsN+K74b2j2MyHMPGqx3rVuF41qVdN"
    "vapnVYyb6bPSEk0YZq9HK6aBKFHKhPF0GGpEjeLIzzzf/9f1U4PrSQlkwjKWAk+gwvW83vWiwfUb34AkL5AKzagZABXunyvd"
    "h1ilY6mi5lJFzsnt/67vpczXICtSeLyE5jSvup1xA7sMV8TwqoKdNMXFwV1WgdMGEBu9KtdZA/aKGxO3aQX5dF3A+dUBF9cF"
    "fL4moOu18GRE5CBTu5IUSUTJtRnSJ1K3zp/ag7ndDmfyaXswq5IvcP27pfbl3n07fKcyZVyRDFcp7v0b83uSrsPdARe0HVhu"
    "cbrZhZ8wII0B6rdC6MPBBDh+FI3+AlBLAwQUAAAACABvi4tdfvUTA5kXAAAlnAAAGAAAAHhsL3dvcmtzaGVldHMvc2hlZXQy"
    "LnhtbK2de2/bSLLFvwrhiwvMAjexKZKyLSQBKD6aFB+tleQMsv8pNm0LI4keiko2u9jvvtV6JGFSfZoZ3AFmxvbPJLurDqub"
    "p1v0m89188fuuapa65+b9Xb39uK5bV9Gl5e7++dqs9y9rl+qLZHHutksW/q2ebrcvTTV8uFw0GZ9Obi6Gl5ulqvtxbs3h59N"
    "m3dv2uXHoF7XjdU8fXx7EcfX/hX9c3H57k29b9erbTVtrN1+s1k2X8bVuv789sK+OP9gtnp6btUP6Ldflk/VvGrvXqYNfXf5"
    "9fwPq0213a3qrdVUj28vfHskh4464PAb71fV5913X1u75/qzaFYPOV2Zunh1Yaluf6zrPxROH9SP1MW2lfVl/rJeHS5vtfVL"
    "Xj22QbVe0yUGF9byvl19qqb0a28vPtZtW28Up4a3y5Z+9NjU/6q2h1ZU64p+l5p3POR0CtXHP08NvvjaH9WE778+tzw+hJwC"
    "9XG5qyiav68e2ue3FzcX1kP1uNyv21n9OalOwfLU+e7r9e7wX+vz8Xdt98K63++ooaeDqQWb1fb4/+U/T0Huc8DgdMDgxwMG"
    "mgOc0wFO3wPc0wFu3wO80wFe3wOGpwOGfQ+4Ph1w/cMBg9ee5oib0xE3feN6ezrgtu8B9tU5dVd9u2F/zfZP6dYecs633Tvh"
    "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"
)


if __name__ == "__main__":
    main()
