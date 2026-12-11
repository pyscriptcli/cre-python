from base64 import b64decode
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


# TRS-Site-Information-Report-Template.xlsx, embedded as its original workbook bytes.
BUILT_IN_TEMPLATE = b64decode(
    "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"
    "ZH12a08oMc9gjJq8xpSSqWbruvAMRVakeP5hJUEwIaTcqksUWR/bAaH9mbYr+b3m7v7LLDaMiwfIswonL7XnK1VoAsP5Ahqr"
    "3JnL0ejDPURJgiIxsdJNH7mosxy8/Fl0OSm2ArGnLN5pa7Jlf2AcAsczHQNoMeaiKYAWY9a1z/j9oluHZJPB2sl7D22Fl+OW"
    "UxEr5Qyl9+e14nW6Ostx9X7UwLWm7NabfhIvcD4Gyrmk+Efgf9RTK6s897Gp6lDlTRqtPSHPvpDRdl35dYY6bNnSY5vXMTkb"
    "/IFqVm7+AVBLAwQUAAAACAAaTXhdDR656GUAAABzAAAAFAAAAHhsL3NoYXJlZFN0cmluZ3MueG1sBcFRCsMgDADQq0j+Z9w+"
    "xpDankXatAomFpMNj7/3lm1ycz8aWrskePoAjmTvR5UrwdfOxwe2dZlR1dzkJhpngmJ2R0TdC3FW32+Sye3sg7Op7+NCvQfl"
    "QwuRccNXCG/kXAUcrn9QSwMEFAAAAAgAGk14XVerW04DGQAA+5UAABgAAAB4bC93b3Jrc2hlZXRzL3NoZWV0MS54bWytnWtv"
    "4ziyhv8K4YMDzAKnO77JF2J7Foqtm3WhV3Z60PtNnSiJMbaVleW+7GL/+wHLckJZLxWNZz91+rHIIlmvZalIFv/6tx+7LfuW"
    "5odNtv/U6X3sdli6v88eNvunT51j8fhh0vnbr3/9wb9n+e+H5zQt2I/ddn/gPz51novihd/cHO6f011y+Ji9pPsfu+1jlu+S"
    "4vAxy59uDi95mjxQsd32pt/tjm52yWbfkRUSXebyzyL5Osu2Wc7yp6+fOrY9NrvdbrfDbn79603lQvrz8yb9fqj8jx2es+9O"
    "vnkINvv08KnT7TDZ3K9Z9rv82HuQSJZ4SfYp+7l62W6KT51ehxXZS5A+FrN0u/3UMfsdltwXm2/pMtmnnzpfs6LIdvLzDjsU"
    "SZF+6jzm2b/SfaVh0kD1f29ts2koljl7SB+T47aIs+9uunl6lsYNquUHv8+2VOA+27LdRrqgw3bJD/r3++aheP7U6Q077Hnz"
    "8JDuqWv3x0OR7X4rP3ur5lS8XxbvX1d8WhafXle81z23vntdBYOy/OCteP8PFB+WxYfXFTfK4sZ1xUdl8dF1xcdl8fF1xXuv"
    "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"
    "VWmMWkij1TyOUpOqDhg1g9SB1C3ppTpG183jwFHw3x+FVnM5sAMhpBGkokrrGmkVL5NXXT+Xo5RWdTJuoZO28zlKZapUYNQM"
    "UgdSt6SXUhlfO58Dh8J/fyjazunAXoSQRpCKKq3rpVX0TV511ZyOUlCVyqTVr8278zpKPapKYKQNUgdSt6SXKvmjIUisGBiR"
    "e39E/sTcDuxkCGkEqajSuohaBfTkVX9ybkepQpXTtIWc/tD8jlKjKiwYsoPUgdQt6aWwpn9ifgcOif/+kLSf44FdCSGNIBVV"
    "Ws8+3Cr+J6+6dpRulcKKcM60UTgt53mUuhTJQGpD6kDqlvQyP3FjCBD21q/3Vn33hdZDSCNIRZXWvdwqBCiv+tM32VulFtXd"
    "vRbuvvImO1cqV/0Pw4SQOpC6Jb30f2OYEHbfr3e/4n8YJoQ0glRUad3/rZYkyqv+a7M+SmWqDPotZPBfmflRLKmagMsZIXUg"
    "dUt6qYl+oybgusX6WFQ0AVclQhpBKqq0romB6noU/ruFdAbpHFILUhtSB1IXUg/SBaQ+pAGkIaQRpKJK6+M7bBM6llehCGuc"
    "Ph23SZHlMGn1rVJM9Qyic0gtSG1IHUhdSD1IF5D6kAaQhpBGkIoqrXvmHOQzGj1Txr1qx/6kxdfk/ncWp/88bnLtLq7bsjy6"
    "1VnrW3Pms9j6+50XN2zXmil1qA7FRzFo2ruU2xXXefL4uLlncfohzo7FZv+E7NlKHar7tT1ZWnHI1rFp296MxdaHWNytvUiz"
    "5deF7fYgXeh6Yx/ldkJWvrfoBt+HHQn0HbHvaD9h+aKi90gIWxtBKqq0LsNRKxmO8EDEWfLAfpM/xBpn3pYlQW9jYc7Zb/I3"
    "VuusmVJalR4MI+raSNKjhs622UGzDdRWSquiGzWKjrowC8TqLtY8AbiwrR6kC10P/pHJ4WWzbSqTa+IFTT7sQKDvwD+EHHc2"
    "CyyZVVO3limELY0gFVVal9q4ldTGOjc+pPJkjWTPxLc0f0l0j3za0NvSmlvyHA0zYuKzFS9N3avcTKlDlR0MSera6+0f8+Rw"
    "3nos95M+5QlO+mkrdaji0/bEi+zYfNuAvIyFE5u6BKAubLcH6ULXGyc5yITHukkVH/Yg0PfAMVcy27F+MiWE7YsgFVVaF95E"
    "1RcK7d1COoN0DqkFqQ2pA6kLqQfpAlIf0gDSENIIUlGl9fGdtnrInGqm8Wkv+r18jikzsOPv9Vtx1UOIziG1ILUhdSB1IfUg"
    "XUDqQxpAGkIaQSqqtH6UU6sAm7xKM2H2WL5sB/KRB/pHKaz4Z9S0rM4uX7AD+cCjO9kJRtUgtSF1IHVLevFl041A7ZAAGImF"
    "Q+Drh6B+PsAs0P4oBbAfIaQRpKJK6yI5x+eGjSLp4V8IUTynOYvTXZL/jn+ZlZKqQkqKzsgJzdjXhVvP5cZVYSBqQ+qc6aQq"
    "DBhu0/W6fnpEwwgs4Aj4+hGoC6RxTALYzxDSCFJRHZO6RPqtJAKXAEI6O9Np5QZeUilY1bmI2pA6Z1r5LrqwDR6kC0h92N4A"
    "tiGENIJUVNtbH/hBq4GHATRIZyWVdtWBhzttIbUhdc71Vn85YRs8SBeQ+rC9AWxDCGkEqai29zzwNxcHNe/S/CmVp8AfKv9j"
    "efooEwlzea7wDfpowOXBsegjb8DlYayw1JDLk1LRR7Mhl8eWwgqHfKH5yB9yeQAotGVweUIntGVweWImtGVwebwltGVwebAk"
    "tDXi8uBHaGvE5TGM0NaIy4MToa0RlycXQltjLg8UhLbGXJ7sB22NuTyLD9oac3kiHrQ14fIwO2hrwuWxc9DWhMtT46CtCZfH"
    "uEFbUy5PYIO2plyelQZtTbk85QzamnJ54hi01etxOkkKVtmTstfpvtfndF4SbGevz+m0Ilxtn9PBQrCtvT6nk32wzQGnY3ew"
    "zQGnw2+wzQGnE2uwzQGnY2OwzSGnU12wzSGn01WwzSGno1CwzSGnc0iwTYPTOSHYpsHpwA5s0+B0tAa2aXA65ALbHHE6ngLb"
    "HHE6RQLbHHE69QHbHHE6ewHbHHM6NQHbHHM63ADbHHM6gwDbHHM6BwDbnHDK4I9tTjgl2sc2J5xy5GObE04567HNKads89jm"
    "lFNSeGxzyil7O7Y55ZQ4Hdrs9zglwIbV9nuckknjkn1OGZ5ha/t9TjmWcbV9TkmRYWv7fU5ZibHNAaekwdjmgFMCX2xzwCn1"
    "LrY54JQEF9scckpTi20OOaWLxTaHnLK8YptDTslWsU2DU/5TbNPglG4U2zQ45QfFNg1OCTqxzRGn7JnY5ohTykpsc8QpvyS2"
    "OeKU3hHbHHNKvIhtjjmlOsQ2x5xSE2KbY06pAbHNCafMfdjmhFMGPWxzwikpHrY54ZS7Dj/9dTmlIsPPf11OKb1wyR6nfFuw"
    "tYMep+xXuNoep5xVsLWDHqfMUdhmn1NmJ2yzzym3ErbZ55QXCdvsc0pOhG0OOKUOwjbl07P28XnAKeUOtikfrnXf7MGQUzoa"
    "bHPIKRUMtjnklMEF2xxySqCCbRqc8ptgmwanBCPYpsEpFwi2aXDKu4Ftjjglw8A2R5xyUGCbI055I7DNEaekDdjmmFM+BWxz"
    "zCmZAbY55pSfANscc0ojgG1OOO3nxzYnnLbTY5sTTjvksc0Jp43s2OaU055ybHPKacs2tjnltAsb25xy2iyN3wq7nHYv4/fC"
    "Lqc9xPjNsMtpWzB+N+xy2r2LbfY4barFNnuc9rZimz1O21WxzR6nXaXY5oDTBkFc7YDTJjtcUr44a9+c5auz9t1Zvjxr357l"
    "67Pumz00OO2pwjYNTjuasE2D024kbNPgtB0I2xxx2qyDbY447ZPBNkecNrhgmyNO20uwzTGnjR/Y5pjThgtsc8xpnwS2Oea0"
    "RQHbnHDaQYBtTjgt38c2J5xW2mObE04r2rHNKadl5tjmlNPKbmxzymk1NrY55bQMGto0upxWKEObRpfT0mBo0+hyWu0LbRpd"
    "Totysc0ep2Wy2GaP03JUbLPHaYUpttnjtBAU2+xzWpOJbfY5LXfENvucVjBim31OCw2xzSGntVjow1vD4LSSCX1oGQa3dR86"
    "hsE93YcLw+C+7sPAkAEyzYe3xojT+hbcoBGnhSq4QSNO60pwg0acVojgBo04rd3ADRpzWvmAGzTmtHgBN2jMaZUBbtCY06IB"
    "3KAxpzl97M8pp+lO+OGoy2kmEgps1OU0GwgFNupymsCDAht1Oc2eYZs9TnNb2GaPU0gc2+xxmhPCNnucgtOnqPTrpxSAfkme"
    "0jDJnzb7A9umj8WnTvfjuMPy05QA/V1kL/SX0WFfs6LIduf/PafJQ5rL/w067DHLitf/nCx9z/LfKfb96/8DUEsDBBQAAAAA"
    "ABpNeF3rjZFcKAEAACgBAAALAAAAX3JlbHMvLnJlbHPvu788P3htbCB2ZXJzaW9uPSIxLjAiIGVuY29kaW5nPSJ1dGYtOCI/"
    "PjxSZWxhdGlvbnNoaXBzIHhtbG5zPSJodHRwOi8vc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvcGFja2FnZS8yMDA2L3Jl"
    "bGF0aW9uc2hpcHMiPjxSZWxhdGlvbnNoaXAgVHlwZT0iaHR0cDovL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL29mZmlj"
    "ZURvY3VtZW50LzIwMDYvcmVsYXRpb25zaGlwcy9vZmZpY2VEb2N1bWVudCIgVGFyZ2V0PSIveGwvd29ya2Jvb2sueG1sIiBJ"
    "ZD0iUmY3YzM3NzI4NTVlMTRkN2QiIC8+PC9SZWxhdGlvbnNoaXBzPlBLAwQUAAAACAAaTXhddBeJRBEBAADyAgAAGgAAAHhs"
    "L19yZWxzL3dvcmtib29rLnhtbC5yZWxztZJNTsMwEEavYnlP7CSum6Km3bBhW3oB1x4nVv0T2S6kZ2PBkbgCoiCUIBZsspnF"
    "N9LTm0/z/vq23Y/OomeIyQTf4rKgGIGXQRnftfiS9V2D97vtAazIJvjUmyGh0VmfWtznPNwTkmQPTqQiDOBHZ3WITuRUhNiR"
    "Qciz6IBUlHISpww8Z6LjdYD/EIPWRsJDkBcHPv8BJilfLSSMjiJ2kFtMRvudFaOzGD2qFh/qppZ1pXQlNzVjJWBEFhPKPTiY"
    "+9yir1lOrCinTNBGcaolU5otaZV6EUE95Wh897ut6Wqid1KnjSxLSitRMWB8Sb2XEM+pB8hztZ/48wCAPG2vVrzkq1WzlhUw"
    "pdY3PTL73N0HUEsDBBQAAAAIABpNeF2NgtmpFgEAAFMDAAATAAAAW0NvbnRlbnRfVHlwZXNdLnhtbK2TQU7DMBBFrxJ5i2qn"
    "LBBCSbsAtoAEF7CcSWLVHlueaUjPxoIjcQVUB0WAkCLUbjyb8Xv/L+bj7b3ajt4VAySyAWuxlqUoAE1oLHa12HO7uhbbTfVy"
    "iEDF6B1SLXrmeKMUmR68Jhki4OhdG5LXTDKkTkVtdroDdVmWV8oEZEBe8ZEhNtUdtHrvuLgfGXDSjt6J4nbaO6pqoWN01mi2"
    "AdWAzS/JKrStNdAEs/eALCkm0A31AOydzFN6bfEig9WfzgSO/if9aiUTuLxDvY00Kx4HSMk2UDzpxA/aQy3U6BTxwQHJMzfM"
    "0CU19+BhetcnB8iYxbK9TtA8c7LYnb3zd/ZSkNeQdvkjqTxO7/8zzMyfg6h8IptPUEsBAhQDFAAAAAgAGk14XfqWCFDDAAAA"
    "KQEAAA8AAAAAAAAAAAAAAKSBAAAAAHhsL3dvcmtib29rLnhtbFBLAQIUAxQAAAAIABpNeF3MVqdUUAMAAAo2AAANAAAAAAAA"
    "AAAAAACkgfAAAAB4bC9zdHlsZXMueG1sUEsBAhQDFAAAAAgAGk14XfpcAVkDAwAA2g0AABMAAAAAAAAAAAAAAKSBawQAAHhs"
    "L3RoZW1lL3RoZW1lMS54bWxQSwECFAMUAAAACAAaTXhdDR656GUAAABzAAAAFAAAAAAAAAAAAAAApIGfBwAAeGwvc2hhcmVk"
    "U3RyaW5ncy54bWxQSwECFAMUAAAACAAaTXhdV6tbTgMZAAD7lQAAGAAAAAAAAAAAAAAApIE2CAAAeGwvd29ya3NoZWV0cy9z"
    "aGVldDEueG1sUEsBAhQDFAAAAAAAGk14XeuNkVwoAQAAKAEAAAsAAAAAAAAAAAAAAKSBbyEAAF9yZWxzLy5yZWxzUEsBAhQD"
    "FAAAAAgAGk14XXQXiUQRAQAA8gIAABoAAAAAAAAAAAAAAKSBwCIAAHhsL19yZWxzL3dvcmtib29rLnhtbC5yZWxzUEsBAhQD"
    "FAAAAAgAGk14XY2C2akWAQAAUwMAABMAAAAAAAAAAAAAAKSBCSQAAFtDb250ZW50X1R5cGVzXS54bWxQSwUGAAAAAAgACAAD"
    "AgAAUCUAAAAA"
)


if __name__ == "__main__":
    main()
