from __future__ import annotations

import argparse
import os
import re
import traceback
from dataclasses import dataclass, field
from datetime import datetime
from difflib import SequenceMatcher
from pathlib import Path
from tkinter import BOTH, END, LEFT, RIGHT, W, X, filedialog, messagebox, scrolledtext, ttk
import tkinter as tk

import openpyxl


CONTAINER_COLUMNS = {
    "20dc": 23,
    "40dc": 24,
    "40hc": 25,
}

TRANSIT_CODE_TO_PORT_CODE = {
    "PUS": "KRPUS",
    "SIN": "SGSIN",
    "YTN": "CNYTN",
}

MANUAL_POD_CODES = {
    "BUSAN": "KRPUS",
    "PUSAN": "KRPUS",
    "INCHEON": "KRINC",
    "SHANGHAI": "CNSHA",
    "NINGBO": "CNNBO",
    "BANGKOK": "THBKK",
    "LAEM CHABANG": "THLCH",
    "PORT KLANG": "MYPKG",
    "SINGAPORE": "SGSIN",
    "NHAVA SHEVA": "INNSA",
    "MUNDRA": "INMUN",
    "PIPAVAV": "INPAV",
    "MANZANILLO": "MXZLO",
    "LAZARO CARDENAS": "MXLZC",
    "ENSENADA": "MXESE",
    "CALLAO": "PECLL",
    "PUERTO QUETZAL": "GTPRQ",
    "BUENAVENTURA": "COBUN",
    "GUAYAQUIL": "ECGYE",
    "RODMAN": "PAROD",
    "VALPARAISO": "CLVAP",
    "IQUIQUE": "CLIQQ",
    "SAN ANTONIO": "CLSAI",
    "CORONEL": "CLCNL",
    "LIRQUEN": "CLLQN",
    "SANTOS": "BRSSZ",
    "PARANAGUA": "BRPNG",
    "NAVEGANTES": "BRNVT",
    "ITAPOA": "BRIOA",
    "RIO GRANDE": "BRRIG",
    "RIO DE JANEIRO": "BRRIO",
    "BUENOS AIRES": "ARBUE",
    "MONTEVIDEO": "UYMVD",
    "SYDNEY": "AUSYD",
    "MELBOURNE": "AUMEL",
    "BRISBANE": "AUBNE",
}

HEADER_KEYWORDS = {
    "destination_col": ["destination", "pod", "pvy", "outports", "port", "baseport"],
    "rate20_col": ["20'dc", "20 dc", "20dc", "20'", "dry (rd)", "dry"],
    "rate40_col": ["40'dc", "40 dc", "40dc", "40/4h", "40'"],
    "rate40hc_col": ["40'hc", "40 hc", "40hc", "40/4h"],
    "transit_col": ["transit", "via", "baseport"],
    "validity_col": ["validity", "effective", "expiry", "expiration"],
    "remark_col": ["remark", "remarks", "note"],
    "nation_col": ["nation", "country", "trade", "region"],
    "charge_col": ["charge", "surcharge", "item"],
    "currency_col": ["currency", "cur"],
}


@dataclass
class Location:
    code: str
    name: str
    country: str


@dataclass
class ServiceRate:
    destination: str
    nation: str
    rate20: float | int | None
    rate40: float | int | None
    rate40hc: float | int | None
    transit_code: str
    validity: str
    remark: str
    other_charge: str


@dataclass
class SourceMapping:
    sheet_name: str
    header_row: int
    mode: str = "flat"
    destination_col: int | None = None
    rate20_col: int | None = None
    rate40_col: int | None = None
    rate40hc_col: int | None = None
    transit_col: int | None = None
    validity_col: int | None = None
    remark_col: int | None = None
    nation_col: int | None = None
    charge_col: int | None = None
    currency_col: int | None = None
    workbook_validity: str = ""
    header_preview: list[str] = field(default_factory=list)


def clean_text(value: object) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).strip())


def normalize_name(value: object) -> str:
    text = clean_text(value).upper()
    text = re.sub(r"\([^)]*\)", " ", text)
    text = text.replace("PUSAN", "BUSAN")
    text = re.sub(r"[^A-Z0-9]+", " ", text)
    text = re.sub(r"\b(PORT|HARBOUR|HARBOR)\b", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def normalize_header(value: object) -> str:
    return clean_text(value).upper()


def to_number(value: object) -> float | None:
    if isinstance(value, (int, float)):
        return float(value)
    text = clean_text(value).replace(",", "")
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def excel_col_label(index: int) -> str:
    label = ""
    n = index
    while n:
        n, remainder = divmod(n - 1, 26)
        label = chr(65 + remainder) + label
    return label


def parse_col_choice(value: str) -> int | None:
    if not value or value == "(none)":
        return None
    return int(value.split(":", 1)[0])


def format_col_choice(index: int | None, header: str = "") -> str:
    if index is None:
        return "(none)"
    label = excel_col_label(index)
    text = clean_text(header)
    return f"{index}:{label} - {text}" if text else f"{index}:{label}"


def parse_validity_range(value: object, default_year: int | None = None) -> tuple[object, object]:
    text = clean_text(value)
    if not text:
        return "", ""

    match = re.search(r"(\d{1,2})[.\-/ ]*(?:[A-Za-z]{3,})?\s*-\s*(\d{1,2})[.\-/ ]*([A-Za-z]{3,})", text)
    if not match:
        match = re.search(r"(\d{1,2})\s*-\s*(\d{1,2})\s*([A-Za-z]{3,})", text)
    if not match:
        return text, text

    months = {
        "JAN": 1, "FEB": 2, "MAR": 3, "APR": 4, "MAY": 5, "JUN": 6,
        "JUL": 7, "AUG": 8, "SEP": 9, "OCT": 10, "NOV": 11, "DEC": 12,
    }
    month = months.get(match.group(3)[:3].upper())
    if month is None:
        return text, text

    year = default_year or datetime.now().year
    return datetime(year, month, int(match.group(1))), datetime(year, month, int(match.group(2)))


def pick_detention(remark: object) -> str:
    text = clean_text(remark)
    match = re.search(r"(\d+)\s*days?\s*(?:free\s*)?(?:DET|F/T)", text, re.IGNORECASE)
    return f"{match.group(1)} days" if match else ""


def join_parts(parts: list[str]) -> str:
    return "; ".join(part for part in (clean_text(x) for x in parts) if part)


def best_similarity(a: str, b: str) -> float:
    a_norm = normalize_name(a)
    b_norm = normalize_name(b)
    if not a_norm or not b_norm:
        return 0.0
    if a_norm == b_norm:
        return 1.25
    score = SequenceMatcher(None, a_norm, b_norm).ratio()
    if a_norm in b_norm or b_norm in a_norm:
        score += 0.25
    return score


def load_locations(location_sheet) -> tuple[list[Location], dict[str, Location]]:
    locations: list[Location] = []
    for _, code, name, country in location_sheet.iter_rows(min_row=12, values_only=True):
        if code and name:
            locations.append(Location(clean_text(code), clean_text(name), clean_text(country)))
    return locations, {location.code: location for location in locations}


def find_location_code(destination: str, locations: list[Location]) -> str:
    destination_norm = normalize_name(destination)
    for key, code in MANUAL_POD_CODES.items():
        if normalize_name(key) in destination_norm:
            return code

    best_code = ""
    best_score = 0.0
    for location in locations:
        score = best_similarity(destination, location.name)
        if score > best_score:
            best_score = score
            best_code = location.code
    return best_code if best_score >= 0.75 else ""


def resolve_port_name(code_or_text: str, location_by_code: dict[str, Location]) -> str:
    text = clean_text(code_or_text)
    if not text:
        return ""
    if text in location_by_code:
        return location_by_code[text].name
    return text


def get_sheet_preview_headers(sheet, row_number: int) -> list[str]:
    return [clean_text(cell.value) for cell in sheet[row_number]]


def is_header_like_row(values: list[str]) -> bool:
    non_empty = [value for value in values if value]
    if not non_empty:
        return False
    text_hits = sum(
        score_header_cell(value, keywords)
        for value in non_empty
        for keywords in HEADER_KEYWORDS.values()
    )
    numeric_hits = sum(1 for value in non_empty if to_number(value) is not None)
    return text_hits > 0 and numeric_hits == 0


def build_detection_headers(sheet, row_number: int) -> list[str]:
    headers = get_sheet_preview_headers(sheet, row_number)
    if row_number >= sheet.max_row:
        return headers

    next_headers = get_sheet_preview_headers(sheet, row_number + 1)
    if not is_header_like_row(next_headers):
        return headers

    combined = []
    for left, right in zip(headers, next_headers):
        combined.append(join_parts([left, right]))
    return combined


def score_header_cell(text: str, keywords: list[str]) -> int:
    normalized = normalize_header(text)
    return sum(1 for keyword in keywords if keyword.upper() in normalized)


def detect_header_row(sheet) -> int:
    best_row = 1
    best_score = -1
    max_scan_row = min(25, sheet.max_row)

    for row_number in range(1, max_scan_row + 1):
        values = [clean_text(cell.value) for cell in sheet[row_number]]
        non_empty = [value for value in values if value]
        if not non_empty:
            continue

        score = 0
        for keywords in HEADER_KEYWORDS.values():
            for value in non_empty:
                score += score_header_cell(value, keywords)

        next_numeric = 0
        if row_number < sheet.max_row:
            for cell in sheet[row_number + 1]:
                if to_number(cell.value) is not None:
                    next_numeric += 1
        score += min(next_numeric, 3)

        if score > best_score:
            best_score = score
            best_row = row_number

    return best_row


def detect_column_from_headers(headers: list[str], field_name: str) -> int | None:
    keywords = HEADER_KEYWORDS[field_name]
    best_index = None
    best_score = 0
    for idx, header in enumerate(headers, start=1):
        score = score_header_cell(header, keywords)
        if score > best_score:
            best_score = score
            best_index = idx
    return best_index


def find_workbook_validity(sheet) -> str:
    for row in sheet.iter_rows(min_row=1, max_row=min(10, sheet.max_row), values_only=True):
        for value in row:
            text = clean_text(value)
            if "VALIDITY" in text.upper():
                return text
    return ""


def detect_mode(sheet, mapping: SourceMapping) -> str:
    if not mapping.destination_col:
        return "flat"
    max_row = min(sheet.max_row, mapping.header_row + 12)
    blanks_under_destination = 0
    charge_hits = 0
    for row_idx in range(mapping.header_row + 1, max_row + 1):
        destination = clean_text(sheet.cell(row_idx, mapping.destination_col).value)
        numeric_present = any(
            to_number(sheet.cell(row_idx, col).value) is not None
            for col in [mapping.rate20_col, mapping.rate40_col, mapping.rate40hc_col]
            if col
        )
        charge_text = clean_text(sheet.cell(row_idx, mapping.charge_col).value) if mapping.charge_col else ""
        if not destination and numeric_present:
            blanks_under_destination += 1
        if charge_text:
            charge_hits += 1
    return "grouped" if blanks_under_destination >= 2 and charge_hits >= 1 else "flat"


def detect_sheet_mapping(sheet) -> tuple[SourceMapping, int]:
    header_row = detect_header_row(sheet)
    headers = build_detection_headers(sheet, header_row)
    mapping = SourceMapping(
        sheet_name=sheet.title,
        header_row=header_row,
        destination_col=detect_column_from_headers(headers, "destination_col"),
        rate20_col=detect_column_from_headers(headers, "rate20_col"),
        rate40_col=detect_column_from_headers(headers, "rate40_col"),
        rate40hc_col=detect_column_from_headers(headers, "rate40hc_col"),
        transit_col=detect_column_from_headers(headers, "transit_col"),
        validity_col=detect_column_from_headers(headers, "validity_col"),
        remark_col=detect_column_from_headers(headers, "remark_col"),
        nation_col=detect_column_from_headers(headers, "nation_col"),
        charge_col=detect_column_from_headers(headers, "charge_col"),
        currency_col=detect_column_from_headers(headers, "currency_col"),
        workbook_validity=find_workbook_validity(sheet),
        header_preview=headers,
    )
    if mapping.rate40hc_col is None:
        mapping.rate40hc_col = mapping.rate40_col
    mapping.mode = detect_mode(sheet, mapping)

    score = 0
    for field in ["destination_col", "rate20_col", "rate40_col"]:
        if getattr(mapping, field):
            score += 3
    if mapping.destination_col is None:
        score -= 6
    title_score = 0
    title_upper = sheet.title.upper()
    if "SERVICE" in title_upper:
        title_score += 3
    if "RATE" in title_upper or "FREIGHT" in title_upper:
        title_score += 1
    if "LOCAL" in title_upper:
        title_score -= 2
    score += title_score

    populated_dest_rows = 0
    if mapping.destination_col:
        for row_idx in range(mapping.header_row + 1, min(sheet.max_row, mapping.header_row + 8) + 1):
            destination = clean_text(sheet.cell(row_idx, mapping.destination_col).value)
            numeric_present = any(
                to_number(sheet.cell(row_idx, col).value) is not None
                for col in [mapping.rate20_col, mapping.rate40_col, mapping.rate40hc_col]
                if col
            )
            if destination and numeric_present:
                populated_dest_rows += 1
    score += populated_dest_rows * 2

    if mapping.charge_col:
        score += 1
    if mapping.transit_col:
        score += 1
    if mapping.validity_col or mapping.workbook_validity:
        score += 1
    if mapping.mode == "grouped":
        score += 1
    return mapping, score


def auto_detect_source_mapping(source_path: str | Path) -> tuple[openpyxl.Workbook, SourceMapping]:
    workbook = openpyxl.load_workbook(source_path, data_only=True)
    best_mapping = None
    best_score = -1

    for sheet in workbook.worksheets:
        mapping, score = detect_sheet_mapping(sheet)
        if score > best_score:
            best_mapping = mapping
            best_score = score

    if best_mapping is None:
        raise ValueError("Could not inspect the source workbook.")
    return workbook, best_mapping


def extract_flat_rates(sheet, mapping: SourceMapping) -> list[ServiceRate]:
    services: list[ServiceRate] = []
    current_nation = ""

    for row_idx in range(mapping.header_row + 1, sheet.max_row + 1):
        destination = clean_text(sheet.cell(row_idx, mapping.destination_col).value) if mapping.destination_col else ""
        if not destination:
            continue

        rate20 = to_number(sheet.cell(row_idx, mapping.rate20_col).value) if mapping.rate20_col else None
        rate40 = to_number(sheet.cell(row_idx, mapping.rate40_col).value) if mapping.rate40_col else None
        rate40hc = to_number(sheet.cell(row_idx, mapping.rate40hc_col).value) if mapping.rate40hc_col else None
        if rate20 is None and rate40 is None and rate40hc is None:
            continue

        nation = clean_text(sheet.cell(row_idx, mapping.nation_col).value) if mapping.nation_col else ""
        if nation:
            current_nation = nation

        validity = clean_text(sheet.cell(row_idx, mapping.validity_col).value) if mapping.validity_col else mapping.workbook_validity
        remark = clean_text(sheet.cell(row_idx, mapping.remark_col).value) if mapping.remark_col else ""
        transit = clean_text(sheet.cell(row_idx, mapping.transit_col).value) if mapping.transit_col else ""
        charge = clean_text(sheet.cell(row_idx, mapping.charge_col).value) if mapping.charge_col else ""

        services.append(
            ServiceRate(
                destination=destination,
                nation=current_nation,
                rate20=rate20,
                rate40=rate40,
                rate40hc=rate40hc if rate40hc is not None else rate40,
                transit_code=transit,
                validity=validity,
                remark=remark,
                other_charge=charge,
            )
        )
    return services


def extract_grouped_rates(sheet, mapping: SourceMapping) -> list[ServiceRate]:
    services: list[ServiceRate] = []
    current: ServiceRate | None = None
    current_notes: list[str] = []
    current_charge_parts: list[str] = []

    def finish_current() -> None:
        nonlocal current, current_notes, current_charge_parts
        if current and current.destination:
            current.remark = join_parts(current_notes)
            current.other_charge = join_parts(current_charge_parts)
            services.append(current)
        current = None
        current_notes = []
        current_charge_parts = []

    for row_idx in range(mapping.header_row + 1, sheet.max_row + 1):
        destination = clean_text(sheet.cell(row_idx, mapping.destination_col).value) if mapping.destination_col else ""
        rate20 = to_number(sheet.cell(row_idx, mapping.rate20_col).value) if mapping.rate20_col else None
        rate40 = to_number(sheet.cell(row_idx, mapping.rate40_col).value) if mapping.rate40_col else None
        rate40hc = to_number(sheet.cell(row_idx, mapping.rate40hc_col).value) if mapping.rate40hc_col else None
        has_numeric = rate20 is not None or rate40 is not None or rate40hc is not None
        charge = clean_text(sheet.cell(row_idx, mapping.charge_col).value) if mapping.charge_col else ""
        remark = clean_text(sheet.cell(row_idx, mapping.remark_col).value) if mapping.remark_col else ""
        transit = clean_text(sheet.cell(row_idx, mapping.transit_col).value) if mapping.transit_col else ""
        nation = clean_text(sheet.cell(row_idx, mapping.nation_col).value) if mapping.nation_col else ""
        validity = clean_text(sheet.cell(row_idx, mapping.validity_col).value) if mapping.validity_col else mapping.workbook_validity

        if destination and current is not None:
            finish_current()

        if destination:
            current = ServiceRate(
                destination=destination,
                nation=nation,
                rate20=0.0,
                rate40=0.0,
                rate40hc=0.0,
                transit_code=transit,
                validity=validity,
                remark="",
                other_charge="",
            )
            current_notes = []
            current_charge_parts = []

        if current is None:
            continue

        if nation and not current.nation:
            current.nation = nation
        if transit and not current.transit_code:
            current.transit_code = transit
        if validity and not current.validity:
            current.validity = validity

        if has_numeric:
            current.rate20 = (current.rate20 or 0) + (rate20 or 0)
            current.rate40 = (current.rate40 or 0) + (rate40 or 0)
            current.rate40hc = (current.rate40hc or 0) + (rate40hc if rate40hc is not None else rate40 or 0)
            if charge:
                current_charge_parts.append(
                    join_parts(
                        [
                            charge,
                            f"20:{int(rate20) if rate20 is not None and rate20.is_integer() else rate20}" if rate20 is not None else "",
                            f"40:{int(rate40) if rate40 is not None and rate40.is_integer() else rate40}" if rate40 is not None else "",
                            f"40HC:{int(rate40hc) if rate40hc is not None and rate40hc.is_integer() else rate40hc}" if rate40hc is not None else "",
                        ]
                    )
                )
        if remark:
            current_notes.append(remark)

    finish_current()
    return [service for service in services if (service.rate20 or service.rate40 or service.rate40hc)]


def extract_service_rates(sheet, mapping: SourceMapping) -> list[ServiceRate]:
    if not mapping.destination_col or not mapping.rate20_col or not mapping.rate40_col:
        raise ValueError("Please confirm at least the destination, 20DC, and 40DC columns.")
    if mapping.mode == "grouped":
        return extract_grouped_rates(sheet, mapping)
    return extract_flat_rates(sheet, mapping)


def clear_pricing_rows(sheet, start_row: int = 13, end_col: int = 31) -> None:
    last_row = max(sheet.max_row, start_row)
    for row in sheet.iter_rows(min_row=start_row, max_row=last_row, min_col=1, max_col=end_col):
        for cell in row:
            cell.value = None


def apply_basic_formatting(sheet, start_row: int, end_row: int) -> None:
    for row in range(start_row, end_row + 1):
        sheet.cell(row, 7).number_format = "DD-MMM-YYYY"
        sheet.cell(row, 8).number_format = "DD-MMM-YYYY"
        for col in (23, 24, 25):
            sheet.cell(row, col).number_format = "#,##0"


def fill_rate_sheet(
    source_path: str | Path,
    template_path: str | Path,
    output_path: str | Path,
    source_mapping: SourceMapping | None = None,
) -> dict[str, object]:
    source_path = Path(source_path)
    template_path = Path(template_path)
    output_path = Path(output_path)

    source_wb = openpyxl.load_workbook(source_path, data_only=True)
    sea_wb = openpyxl.load_workbook(template_path)

    if source_mapping is None:
        _, source_mapping = auto_detect_source_mapping(source_path)

    source_sheet = source_wb[source_mapping.sheet_name]
    sea_pricing_sheet = sea_wb["Sea Pricing"]
    location_sheet = sea_wb["Location"]

    locations, location_by_code = load_locations(location_sheet)
    service_rates = extract_service_rates(source_sheet, source_mapping)

    clear_pricing_rows(sea_pricing_sheet)

    write_row = 13
    for index, service in enumerate(service_rates, start=1):
        pod_code = find_location_code(service.destination, locations)
        pod_name = resolve_port_name(pod_code, location_by_code)

        transit_code = clean_text(service.transit_code).upper()
        if transit_code == "DIRECT":
            transit_name = ""
        else:
            transit_port_code = TRANSIT_CODE_TO_PORT_CODE.get(transit_code, service.transit_code)
            transit_name = resolve_port_name(transit_port_code, location_by_code)

        effective_date, valid_to_date = parse_validity_range(service.validity)
        note = join_parts(
            [
                service.remark,
                f"Source destination: {service.destination}",
                f"Nation: {service.nation}" if service.nation else "",
            ]
        )

        row_values = {
            1: index,
            2: "HOCHIMINH PORT",
            3: pod_name or service.destination,
            4: transit_name,
            5: "FAK",
            6: "",
            7: effective_date,
            8: valid_to_date,
            9: "",
            10: "",
            11: "",
            12: pick_detention(service.remark),
            13: "",
            14: "USD",
            15: Path(source_path).stem[:30],
            16: "",
            17: service.other_charge,
            18: "",
            19: "",
            20: note,
            21: "",
            22: service.transit_code,
            CONTAINER_COLUMNS["20dc"]: service.rate20,
            CONTAINER_COLUMNS["40dc"]: service.rate40,
            CONTAINER_COLUMNS["40hc"]: service.rate40hc if service.rate40hc is not None else service.rate40,
        }

        for col_idx, value in row_values.items():
            sea_pricing_sheet.cell(write_row, col_idx).value = value
        write_row += 1

    apply_basic_formatting(sea_pricing_sheet, 13, write_row - 1)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    sea_wb.save(output_path)

    return {
        "rows_filled": len(service_rates),
        "output_path": str(output_path),
        "first_pod": sea_pricing_sheet.cell(13, 3).value if service_rates else "",
        "last_pod": sea_pricing_sheet.cell(write_row - 1, 3).value if service_rates else "",
        "sheet_name": source_mapping.sheet_name,
        "mode": source_mapping.mode,
        "header_row": source_mapping.header_row,
    }


def open_output_file(path: str | Path) -> None:
    os.startfile(str(path))


class RateSheetApp:
    def __init__(self) -> None:
        self.root = tk.Tk()
        self.root.title("Sea Pricing Rate Filler")
        self.root.geometry("920x860")

        self.source_var = tk.StringVar()
        self.template_var = tk.StringVar()
        self.output_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Choose a source rate sheet, detect the layout, confirm it, then fill.")

        self.source_workbook = None
        self.current_headers: list[str] = []

        self.sheet_var = tk.StringVar()
        self.header_row_var = tk.StringVar()
        self.mode_var = tk.StringVar(value="flat")
        self.header_preview_var = tk.StringVar(value="Detect a source layout to preview the header row.")

        self.field_vars = {
            "destination_col": tk.StringVar(),
            "rate20_col": tk.StringVar(),
            "rate40_col": tk.StringVar(),
            "rate40hc_col": tk.StringVar(),
            "transit_col": tk.StringVar(value="(none)"),
            "validity_col": tk.StringVar(value="(none)"),
            "remark_col": tk.StringVar(value="(none)"),
            "nation_col": tk.StringVar(value="(none)"),
            "charge_col": tk.StringVar(value="(none)"),
        }
        self.mapping_combos: dict[str, ttk.Combobox] = {}

        self._build_ui()

    def _build_ui(self) -> None:
        main = ttk.Frame(self.root, padding=16)
        main.pack(fill=BOTH, expand=True)

        ttk.Label(main, text="Sea Pricing Rate Filler", font=("Segoe UI", 16, "bold")).pack(anchor=W)
        ttk.Label(
            main,
            text="Auto-detects a source sheet layout, then lets you confirm or fix the mapping before filling SeaPricing.",
            wraplength=860,
        ).pack(anchor=W, pady=(4, 16))

        self._path_row(main, "Source rate sheet", self.source_var, self._pick_source)
        self._path_row(main, "SeaPricing file", self.template_var, self._pick_template)
        self._path_row(main, "Save filled file as", self.output_var, self._pick_output)

        action_row = ttk.Frame(main)
        action_row.pack(fill=X, pady=(8, 12))
        ttk.Button(action_row, text="Detect Source Layout", command=self._detect_source_layout).pack(side=LEFT)
        ttk.Button(action_row, text="Use Example Output Name", command=self._suggest_output).pack(side=LEFT, padx=(8, 0))
        ttk.Button(action_row, text="Fill Rates", command=self._run_fill).pack(side=LEFT, padx=(8, 0))

        mapping_frame = ttk.LabelFrame(main, text="Source Layout Confirmation", padding=10)
        mapping_frame.pack(fill=X, pady=(0, 12))

        top_grid = ttk.Frame(mapping_frame)
        top_grid.pack(fill=X)
        self._grid_field(top_grid, 0, "Sheet", self.sheet_var)
        self._grid_field(top_grid, 1, "Header row", self.header_row_var)
        self._grid_field(top_grid, 2, "Mode", self.mode_var, values=["flat", "grouped"])

        mapping_grid = ttk.Frame(mapping_frame)
        mapping_grid.pack(fill=X, pady=(10, 0))
        fields = [
            ("destination_col", "Destination/POD column"),
            ("rate20_col", "20DC column"),
            ("rate40_col", "40DC column"),
            ("rate40hc_col", "40HC column"),
            ("transit_col", "Transit column"),
            ("validity_col", "Validity column"),
            ("remark_col", "Remark column"),
            ("nation_col", "Nation/Country column"),
            ("charge_col", "Charge column"),
        ]
        for idx, (field_name, label) in enumerate(fields):
            self._grid_field(mapping_grid, idx, label, self.field_vars[field_name], field_name=field_name)

        ttk.Label(mapping_frame, textvariable=self.header_preview_var, wraplength=840).pack(anchor=W, pady=(10, 0))

        status_frame = ttk.LabelFrame(main, text="Status", padding=10)
        status_frame.pack(fill=X, pady=(0, 12))
        ttk.Label(status_frame, textvariable=self.status_var, wraplength=860).pack(anchor=W)

        log_frame = ttk.LabelFrame(main, text="Run Log", padding=10)
        log_frame.pack(fill=BOTH, expand=True)
        self.log_box = scrolledtext.ScrolledText(log_frame, height=16, wrap="word")
        self.log_box.pack(fill=BOTH, expand=True)
        self.log_box.insert(END, "Ready.\n")
        self.log_box.configure(state="disabled")

        self.sheet_combo.bind("<<ComboboxSelected>>", lambda _event: self._refresh_header_choices())
        self.header_row_combo.bind("<<ComboboxSelected>>", lambda _event: self._refresh_header_choices())

    def _grid_field(
        self,
        parent,
        row: int,
        label: str,
        variable: tk.StringVar,
        values: list[str] | None = None,
        field_name: str | None = None,
    ) -> None:
        ttk.Label(parent, text=label, width=24).grid(row=row, column=0, sticky=W, pady=3)
        combo = ttk.Combobox(parent, textvariable=variable, values=values or [], state="readonly", width=62)
        combo.grid(row=row, column=1, sticky="ew", pady=3)
        parent.columnconfigure(1, weight=1)

        if label == "Sheet":
            self.sheet_combo = combo
        elif label == "Header row":
            self.header_row_combo = combo
        elif label == "Mode":
            self.mode_combo = combo
        elif field_name:
            self.mapping_combos[field_name] = combo

    def _path_row(self, parent, label: str, variable: tk.StringVar, command) -> None:
        row = ttk.Frame(parent)
        row.pack(fill=X, pady=6)
        ttk.Label(row, text=label, width=18).pack(side=LEFT)
        ttk.Entry(row, textvariable=variable).pack(side=LEFT, fill=X, expand=True, padx=(0, 8))
        ttk.Button(row, text="Browse", command=command).pack(side=RIGHT)

    def _pick_source(self) -> None:
        path = filedialog.askopenfilename(
            title="Choose source rate sheet",
            filetypes=[("Excel files", "*.xlsx *.xlsm *.xls"), ("All files", "*.*")],
        )
        if path:
            self.source_var.set(path)
            self._suggest_output()

    def _pick_template(self) -> None:
        path = filedialog.askopenfilename(
            title="Choose SeaPricing file to fill",
            filetypes=[("Excel files", "*.xlsx *.xlsm *.xls"), ("All files", "*.*")],
        )
        if path:
            self.template_var.set(path)
            self._suggest_output()

    def _pick_output(self) -> None:
        path = filedialog.asksaveasfilename(
            title="Save filled workbook as",
            defaultextension=".xlsx",
            filetypes=[("Excel workbook", "*.xlsx")],
        )
        if path:
            self.output_var.set(path)

    def _suggest_output(self) -> None:
        source = Path(self.source_var.get()) if self.source_var.get() else None
        template = Path(self.template_var.get()) if self.template_var.get() else None
        if not source or not template:
            return
        self.output_var.set(str(template.with_name(f"{template.stem}_filled_from_{source.stem}.xlsx")))

    def _append_log(self, text: str) -> None:
        self.log_box.configure(state="normal")
        self.log_box.insert(END, text + "\n")
        self.log_box.see(END)
        self.log_box.configure(state="disabled")

    def _detect_source_layout(self) -> None:
        source = self.source_var.get().strip()
        if not source:
            messagebox.showerror("Missing file", "Choose a source rate sheet first.")
            return

        try:
            self.status_var.set("Inspecting source workbook...")
            self.root.update_idletasks()
            workbook, mapping = auto_detect_source_mapping(source)
            self.source_workbook = workbook
            self.sheet_combo["values"] = workbook.sheetnames
            self.sheet_var.set(mapping.sheet_name)
            self.header_row_combo["values"] = [str(i) for i in range(1, min(30, workbook[mapping.sheet_name].max_row) + 1)]
            self.header_row_var.set(str(mapping.header_row))
            self.mode_var.set(mapping.mode)
            self._refresh_header_choices(mapping)
            self.status_var.set("Source layout detected. Please confirm the mapping before filling.")
            self._append_log(
                f"Detected sheet '{mapping.sheet_name}', header row {mapping.header_row}, mode '{mapping.mode}'."
            )
        except Exception as exc:
            self.status_var.set("Detection failed.")
            self._append_log(f"Detection error: {exc}")
            self._append_log(traceback.format_exc())
            messagebox.showerror("Error", f"{exc}")

    def _refresh_header_choices(self, mapping: SourceMapping | None = None) -> None:
        if self.source_workbook is None:
            return
        sheet_name = self.sheet_var.get().strip()
        if not sheet_name:
            return
        sheet = self.source_workbook[sheet_name]

        if mapping is None:
            header_row_text = self.header_row_var.get().strip() or "1"
            header_row = int(header_row_text)
            headers = get_sheet_preview_headers(sheet, header_row)
        else:
            header_row = mapping.header_row
            headers = mapping.header_preview
            self.header_row_var.set(str(header_row))

        self.current_headers = headers
        choices = ["(none)"] + [format_col_choice(idx, header) for idx, header in enumerate(headers, start=1) if header]

        for combo in self.mapping_combos.values():
            combo["values"] = choices

        if mapping is not None:
            for field_name in self.mapping_combos:
                index = getattr(mapping, field_name)
                header = headers[index - 1] if index else ""
                self.field_vars[field_name].set(format_col_choice(index, header) if index else "(none)")

        preview_pairs = [f"{excel_col_label(idx)}={header}" for idx, header in enumerate(headers, start=1) if header]
        self.header_preview_var.set("Header preview: " + " | ".join(preview_pairs[:10]))

    def _build_mapping(self) -> SourceMapping:
        if self.source_workbook is None:
            raise ValueError("Run 'Detect Source Layout' first.")
        sheet_name = self.sheet_var.get().strip()
        if not sheet_name:
            raise ValueError("Please choose a source sheet.")
        header_row = int(self.header_row_var.get().strip())
        sheet = self.source_workbook[sheet_name]
        headers = get_sheet_preview_headers(sheet, header_row)

        mapping = SourceMapping(
            sheet_name=sheet_name,
            header_row=header_row,
            mode=self.mode_var.get().strip() or "flat",
            destination_col=parse_col_choice(self.field_vars["destination_col"].get()),
            rate20_col=parse_col_choice(self.field_vars["rate20_col"].get()),
            rate40_col=parse_col_choice(self.field_vars["rate40_col"].get()),
            rate40hc_col=parse_col_choice(self.field_vars["rate40hc_col"].get()),
            transit_col=parse_col_choice(self.field_vars["transit_col"].get()),
            validity_col=parse_col_choice(self.field_vars["validity_col"].get()),
            remark_col=parse_col_choice(self.field_vars["remark_col"].get()),
            nation_col=parse_col_choice(self.field_vars["nation_col"].get()),
            charge_col=parse_col_choice(self.field_vars["charge_col"].get()),
            workbook_validity=find_workbook_validity(sheet),
            header_preview=headers,
        )
        if mapping.rate40hc_col is None:
            mapping.rate40hc_col = mapping.rate40_col
        return mapping

    def _run_fill(self) -> None:
        source = self.source_var.get().strip()
        template = self.template_var.get().strip()
        output = self.output_var.get().strip()

        if not source or not template or not output:
            messagebox.showerror("Missing file", "Please choose a source rate sheet, the SeaPricing file to fill, and an output file.")
            return

        try:
            mapping = self._build_mapping()
            self.status_var.set("Filling workbook...")
            self.root.update_idletasks()
            result = fill_rate_sheet(source, template, output, mapping)
            self._append_log(
                f"Filled {result['rows_filled']} rows using sheet '{result['sheet_name']}', "
                f"header row {result['header_row']}, mode '{result['mode']}'."
            )
            self._append_log(f"First POD: {result['first_pod'] or '-'} | Last POD: {result['last_pod'] or '-'}")
            self._append_log(f"Saved to: {result['output_path']}")
            open_output_file(result["output_path"])
            self._append_log("Opened the completed workbook.")
            self.status_var.set("Done.")
            messagebox.showinfo(
                "Completed",
                f"Filled {result['rows_filled']} rows.\n\nSaved to:\n{result['output_path']}\n\nThe completed workbook has been opened.",
            )
        except Exception as exc:
            self.status_var.set("Failed.")
            self._append_log(f"Error: {exc}")
            self._append_log(traceback.format_exc())
            messagebox.showerror("Error", f"{exc}")

    def run(self) -> None:
        self.root.mainloop()


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Fill a SeaPricing workbook from a source rate sheet.")
    parser.add_argument("--source", help="Path to source rate workbook")
    parser.add_argument("--template", help="Path to SeaPricing workbook to fill")
    parser.add_argument("--output", help="Path to save the filled workbook")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    if args.source and args.template and args.output:
        result = fill_rate_sheet(args.source, args.template, args.output)
        print(f"Filled {result['rows_filled']} rows")
        print(f"Saved to {result['output_path']}")
        return

    app = RateSheetApp()
    app.run()


if __name__ == "__main__":
    main()
