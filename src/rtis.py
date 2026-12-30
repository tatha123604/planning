"""Division-wise RTIS imports and event browsing."""
from __future__ import annotations

from collections import Counter
import csv
from datetime import date, datetime, timedelta, timezone, time as clock_time
from zoneinfo import ZoneInfo
from hashlib import sha256
from io import BytesIO
import json
import math
from pathlib import Path
import posixpath
import re
from urllib.parse import urlencode
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile
from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from fastapi import APIRouter, Depends, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import RedirectResponse, Response
from fastapi.templating import Jinja2Templates
from sqlalchemy import Column, LargeBinary, UniqueConstraint, delete, func
from sqlalchemy.exc import IntegrityError
from sqlalchemy.orm import load_only
from sqlmodel import Field, SQLModel, Session, select

from .db import compact_database, get_session
from .rtis_exports import build_rtis_excel, build_rtis_pdf
from .table_pdf import _build_table_pdf_bytes
from .rtis_train_models import (
    RtisTrainModel,
    ensure_required_train_entries,
    save_train_model,
    selected_train_model,
)
from .rtis_homes import (
    RtisHomeModel, _remove_known_bad_home_series, _remove_nearby_duplicate_homes,
    enrich_home_model, event_home_details, parse_home_model, save_home_model, selected_home_model,
)

DIVISIONS = ("SDAH", "HWH", "ASN", "MLDT")
FOCUS_EVENTS = ("H", "J", "K")
ANALYSIS_TYPES = {"passenger": "Passenger Train Analysis", "goods": "Goods Train Analysis"}
MAX_UPLOAD_MB = 25
MAX_BYTES = MAX_UPLOAD_MB * 1024 * 1024
RTIS_RETENTION_DAYS = 3
RTIS_ANALYSIS_RETENTION_COUNT = 10
RTIS_REPORT_RETENTION_DAYS = 2
MAX_SPM_PDF_PAGES = 1000
NS = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
HEADERS = ("Sr.No.", "Device Id", "Loco No.", "Latitude", "Longitude", "Station",
           "Event Time", "Event Type", "Speed", "Division Code", "Reporting Time",
           "Train Number", "Train Start Date")
router = APIRouter()
templates = Jinja2Templates(directory=str(Path(__file__).resolve().parent.parent / "templates"))
IST = ZoneInfo("Asia/Kolkata")


def _parse_map_coordinate(value: str, label: str, maximum: float) -> float:
    """Parse decimal degrees or railway DDMM.mmm coordinates from the map form."""
    try:
        raw = float(str(value).strip())
    except (TypeError, ValueError):
        raise HTTPException(400, f"{label} must be a number.") from None
    if not math.isfinite(raw):
        raise HTTPException(400, f"{label} must be a finite number.")
    if abs(raw) <= maximum:
        return raw
    sign = -1.0 if raw < 0 else 1.0
    absolute = abs(raw)
    degrees = math.floor(absolute / 100)
    minutes = absolute - degrees * 100
    if minutes >= 60 or degrees > maximum:
        raise HTTPException(400, f"{label} must be decimal degrees or DDMM.mmm format.")
    converted = sign * (degrees + minutes / 60)
    if abs(converted) > maximum:
        raise HTTPException(400, f"{label} is out of range.")
    return converted


def format_ist(value):
    if not value:
        return ""
    if value.tzinfo is None:
        value = value.replace(tzinfo=timezone.utc)
    return value.astimezone(IST).strftime("%d-%m-%Y %H:%M")
templates.env.filters["ist"] = format_ist
templates.env.globals["is_rtis_user"] = lambda request: request.cookies.get("session") == "rtis"


class RtisUpload(SQLModel, table=True):
    __table_args__ = (UniqueConstraint("division", "digest"),)
    id: int | None = Field(default=None, primary_key=True)
    division: str = Field(index=True)
    filename: str
    digest: str
    uploaded_at: datetime = Field(default_factory=datetime.utcnow)
    first_day: date
    last_day: date
    row_count: int
    added_count: int
    event_counts: str
    content: bytes = Field(sa_column=Column(LargeBinary, nullable=False))


class RtisEvent(SQLModel, table=True):
    id: int | None = Field(default=None, primary_key=True)
    upload_id: int = Field(foreign_key="rtisupload.id", index=True)
    fingerprint: str = Field(unique=True, index=True)
    division: str = Field(index=True)
    event_type: str = Field(index=True)
    event_time: datetime = Field(index=True)
    station: str = Field(index=True)
    loco: str
    train: str
    speed: float | None = None
    latitude: float | None = None
    longitude: float | None = None
    source: str


class RtisAnalysisUpload(SQLModel, table=True):
    """Uploaded secondary GPS data and the filters used for its analysis."""
    id: int | None = Field(default=None, primary_key=True)
    filename: str
    uploaded_at: datetime = Field(default_factory=datetime.utcnow)
    analysis_date: str
    train_type: str
    train_no: str
    loco_no: str
    time_from: str
    time_to: str
    content: bytes = Field(sa_column=Column(LargeBinary, nullable=False))
    station_from: str = ""
    station_to: str = ""


class RtisAnalysisPrimaryUpload(SQLModel, table=True):
    id: int | None = Field(default=None, primary_key=True)
    analysis_upload_id: int = Field(index=True)
    filename: str
    content: bytes = Field(sa_column=Column(LargeBinary, nullable=False))


class RtisReport(SQLModel, table=True):
    """Four source PDFs uploaded for a single two-day RTIS report bundle."""
    id: int | None = Field(default=None, primary_key=True)
    report_date: date = Field(index=True)
    uploaded_at: datetime = Field(default_factory=datetime.utcnow)
    passenger_pdf: bytes = Field(sa_column=Column(LargeBinary, nullable=False))
    goods_pdf: bytes = Field(sa_column=Column(LargeBinary, nullable=False))
    bft_bpt_pdf: bytes = Field(sa_column=Column(LargeBinary, nullable=False))
    pf_pdf: bytes = Field(sa_column=Column(LargeBinary, nullable=False))
    filenames: str = "{}"


def _filter_spm_period(
    points: list[dict[str, object]], time_from: str, time_to: str,
    date_from: str, date_to: str,
) -> list[dict[str, object]]:
    if date_from or date_to:
        if not date_from or not date_to:
            raise ValueError("Provide both From date and To date, or leave both blank.")
        try:
            start_date = date.fromisoformat(date_from)
            end_date = date.fromisoformat(date_to)
            start_time = clock_time.fromisoformat(time_from) if time_from else clock_time.min
            end_time = clock_time.fromisoformat(time_to) if time_to else clock_time.max
        except ValueError:
            raise ValueError("Use valid dates and times.") from None
        start = datetime.combine(start_date, start_time)
        end = datetime.combine(end_date, end_time)
        if start > end:
            raise ValueError("From date and time must be before To date and time.")
        return [point for point in points if start <= datetime.strptime(str(point["time"]), "%d-%m-%Y %H:%M:%S") <= end]
    if time_from or time_to:
        if not time_from or not time_to:
            raise ValueError("Provide both From time and To time, or leave both blank.")
        try:
            start_time = clock_time.fromisoformat(time_from)
            end_time = clock_time.fromisoformat(time_to)
        except ValueError:
            raise ValueError("Use valid From time and To time values.") from None
        if start_time <= end_time:
            return [point for point in points if start_time <= datetime.strptime(str(point["time"]), "%d-%m-%Y %H:%M:%S").time() <= end_time]
        return [point for point in points if (point_time := datetime.strptime(str(point["time"]), "%d-%m-%Y %H:%M:%S").time()) >= start_time or point_time <= end_time]
    return points


def _parse_spm_text(content: bytes, time_from: str = "", time_to: str = "", date_from: str = "", date_to: str = "") -> tuple[dict[str, str], list[dict[str, object]]]:
    """Parse Medha SPM short-term digital report rows into chart-ready points."""
    text = content.decode("utf-8-sig", errors="replace")
    metadata: dict[str, str] = {}
    for key, pattern in {
        "filename": r"Filename\s*:\s*([^\s]+)",
        "loco_no": r"Locono\s*:\s*([^\s]+)",
        "train_no": r"Train No:\s*([^\s]+)",
        "start": r"Start Date\s*,\s*Time\s*:\s*([^\n]+?)\s+End Date",
        "end": r"End Date\s*,\s*Time\s*:\s*([^\r\n]+)",
    }.items():
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            metadata[key] = match.group(1).strip()
    row_pattern = re.compile(
        r"^(\d{2}/\d{2}/\d{2})\s*\|\s*(\d{2}:\d{2}:\d{2})\s*\|\s*"
        r"(\d+)\s*\|\s*(\d+)\s*\|\s*([\d.]+)\s*\|"
    )
    points: list[dict[str, object]] = []
    for line in text.splitlines():
        match = row_pattern.match(line.strip())
        if not match:
            continue
        date_value, time_value, speed_value, inst_distance, cumulative = match.groups()
        try:
            speed = int(speed_value)
            distance = int(inst_distance)
            cumulative_distance = float(cumulative)
            timestamp = datetime.strptime(f"{date_value} {time_value}", "%d/%m/%y %H:%M:%S")
        except (TypeError, ValueError):
            continue
        points.append({
            "time": timestamp.strftime("%d-%m-%Y %H:%M:%S"),
            "speed": speed,
            "distance": distance,
            "cumulative_distance": cumulative_distance,
            "stop": speed == 0,
        })
    points = _filter_spm_period(points, time_from, time_to, date_from, date_to)
    if not points:
        raise ValueError("No SPM data rows found. Upload the Medha SPM text report format.")
    metadata.setdefault("filename", "SPM report")
    metadata["report_date"] = str(points[0]["time"])[:10]
    metadata["row_count"] = str(len(points))
    metadata["stop_count"] = str(sum(1 for point in points if point["stop"]))
    metadata["date_from"] = date_from
    metadata["date_to"] = date_to
    return metadata, points


def _parse_spm_laxven_xls(content: bytes, filename: str, time_from: str = "", time_to: str = "", date_from: str = "", date_to: str = "") -> tuple[dict[str, str], list[dict[str, object]]]:
    """Parse LAXVEN's tab-delimited speed-recorder export saved with .xls extension."""
    text = content.decode("utf-8-sig", errors="replace")
    if "LAXVEN speed Recorder File:" not in text[:1000]:
        raise ValueError("This .xls file is not a supported LAXVEN speed-recorder export.")
    lines = text.splitlines()
    header_index = next((i for i, line in enumerate(lines[:20])
                         if all(label.lower() in line.lower() for label in ("Time", "Distance", "Speed", "EventGn"))), None)
    if header_index is None:
        raise ValueError("LAXVEN column headers were not found in this file.")
    points: list[dict[str, object]] = []
    previous_distance: float | None = None
    for line in lines[header_index + 1:]:
        cells = [cell.strip() for cell in line.split("\t")]
        if not cells or not re.match(r"^\d{2}/\d{2}/\d{2}\s+\d{2}:\d{2}:\d{2}$", cells[0]):
            continue
        try:
            timestamp = datetime.strptime(cells[0], "%d/%m/%y %H:%M:%S")
        except ValueError:
            continue

        def number(index: int) -> float | None:
            if index >= len(cells) or cells[index] in {"", "----", "-----", "--------", "---------"}:
                return None
            try:
                value = float(cells[index].replace(",", ""))
            except ValueError:
                return None
            return value if math.isfinite(value) else None

        cumulative_distance = number(1)
        speed = number(2)
        if cumulative_distance is None or speed is None:
            continue
        distance_meters = 0.0 if previous_distance is None else max(0.0, cumulative_distance - previous_distance) * 1000
        previous_distance = cumulative_distance
        event = cells[7] if len(cells) > 7 and cells[7] not in {"", "---------"} else ""
        points.append({
            "time": timestamp.strftime("%d-%m-%Y %H:%M:%S"),
            "date": timestamp.strftime("%d/%m/%Y"),
            "speed": speed,
            "distance": distance_meters,
            "cumulative_distance": cumulative_distance,
            "db_distance": number(3),
            "db_duration": number(4),
            "coasting_distance": number(5) * 1000 if number(5) is not None else None,
            "coasting_time": number(6),
            "events": event,
            "run_energy": number(8),
            "halt_energy": number(9),
            "total_energy": number(10),
            "cumulative_energy": number(11),
            "ohe_current": number(12),
            "ohe_voltage": number(13),
            "power_factor": number(14),
            "stop": speed == 0,
        })
        if len(points) > 100_000:
            raise ValueError("Upload at most 100,000 SPM readings in one file.")
    points = _filter_spm_period(points, time_from, time_to, date_from, date_to)
    if not points:
        raise ValueError("No LAXVEN SPM readings match this date/time range.")
    metadata = {
        "filename": filename,
        "report_date": str(points[0]["time"])[:10],
        "row_count": str(len(points)),
        "stop_count": str(sum(bool(point["stop"]) for point in points)),
        "time_from": time_from,
        "time_to": time_to,
        "date_from": date_from,
        "date_to": date_to,
    }
    return metadata, points


SPM_COLUMNS = [
    "Date Time", "Date", "Time", "Distance (Meters)", "Cumulative Distance (Km)", "Speed (kmph)",
    "DB Distance (Km)",
    "Coasting Distance (Meters)", "Coasting Time (Sec.)", "DB App. Duration (Sec.)",
    "OHE Voltage (KV)", "OHE Current (Amp)", "Run Energy (kWh)",
    "Halt Energy (kWh)", "Total Energy (kWh)", "Cumulative Energy (kWh)", "Power Factor", "Events/Remarks",
]


def _parse_spm_pdf(content: bytes, filename: str, time_from: str = "", time_to: str = "", date_from: str = "", date_to: str = "") -> tuple[dict[str, str], list[dict[str, object]]]:
    """Parse selectable text rows from an Autometers short-term SPM PDF."""
    reader = _rtis_pdf_reader(content)
    if reader.is_encrypted:
        raise ValueError("Password-protected PDFs are not supported.")
    if len(reader.pages) > MAX_SPM_PDF_PAGES:
        raise ValueError(f"PDF exceeds the {MAX_SPM_PDF_PAGES}-page SPM report limit.")
    metadata: dict[str, str] = {}
    points: list[dict[str, object]] = []
    event_rows: dict[str, list[str]] = {}
    laxven_style = False
    row_pattern = re.compile(r"^(\d{2}/\d{2}/\d{4})\s+(\d{2}:\d{2}:\d{2})\s+(.+)$")
    for page_index, page in enumerate(reader.pages):
        page_text = page.extract_text() or ""
        if page_index == 0:
            laxven_style = "SPEED CUM ENERGY MONITORING SYSTEM" in page_text.upper()
            identifiers = re.findall(r"\b\d{6,}\b", page_text)
            if len(identifiers) > 1:
                metadata["equipment_no"], metadata["loco_no"] = identifiers[:2]
        for line in page_text.splitlines():
            train_match = re.search(r"Train No\s*:-?\s*([^\s]+)", line, re.IGNORECASE)
            if train_match:
                metadata.setdefault("train_no", train_match.group(1))
            match = row_pattern.match(line.strip())
            if not match:
                continue
            date_value, time_value, remainder = match.groups()
            timestamp = datetime.strptime(f"{date_value} {time_value}", "%d/%m/%Y %H:%M:%S")
            key = timestamp.strftime("%d-%m-%Y %H:%M:%S")
            if laxven_style:
                # This Autometers layout starts each reading with speed and
                # distance, followed by RUN/HALT and energy readings.
                tokens = remainder.split()
                if re.search(r"\b(?:DB|COASTING|ON|OFF)\b", remainder, re.IGNORECASE) and not re.match(r"^[+-]?(?:\d+\.?\d*|\.\d+)", remainder):
                    event_rows.setdefault(key, []).append(remainder.strip())
                    continue
                if len(tokens) < 3:
                    continue
                try:
                    speed, distance = float(tokens[0]), float(tokens[1])
                except ValueError:
                    continue
                state = next((token.upper() for token in tokens[2:] if token.upper() in {"RUN", "STOP", "HALT"}), "")
                if state == "STOP":
                    speed = 0.0
                numeric_values = []
                for token in tokens[2:]:
                    numeric_values.extend(float(value) for value in re.findall(r"[-+]?(?:\d+\.\d+|\d+|\.\d+)", token))
                # The final numeric cell in this PDF layout is instant
                # Distance (Meters); the value immediately after speed is a
                # different recorder field and can stay nonzero during STOP.
                if numeric_values:
                    distance = numeric_values[-1]
                # Remaining readings follow DB duration, OHE voltage/current,
                # then consumed run/halt/total energy in the printed layout.
                readings = numeric_values
                points.append({
                    "time": key, "date": timestamp.strftime("%d/%m/%Y"),
                    "speed": speed, "distance": distance, "cumulative_distance": None,
                    "coasting_distance": None, "coasting_time": None,
                    "db_duration": readings[0] if readings else None,
                    "ohe_voltage": None, "ohe_current": None,
                    "run_energy": readings[1] if len(readings) > 1 else None,
                    "halt_energy": readings[2] if len(readings) > 2 else None,
                    "total_energy": readings[3] if len(readings) > 3 else None,
                    "events": state, "stop": speed == 0,
                })
                continue
            if re.search(r"\b(?:DB|COASTING|ON|OFF)\b", remainder, re.IGNORECASE):
                event_rows.setdefault(key, []).append(remainder.strip())
                continue
            tokens = remainder.split()
            numeric_values = []
            for token in tokens:
                # Adjacent PDF cells can be extracted together, e.g. "5162.89-1".
                numeric_values.extend(float(value) for value in re.findall(r"[-+]?(?:\d+\.\d+|\d+|\.\d+)", token))
            if len(numeric_values) < 4:
                continue
            voltage, current = numeric_values[:2]
            speed, distance = numeric_values[-2:]
            middle = numeric_values[2:-2]
            remarks = " ".join(token for token in tokens if not re.search(r"\d", token)).strip()
            points.append({
                "time": key, "date": timestamp.strftime("%d/%m/%Y"),
                "speed": speed, "distance": distance, "cumulative_distance": None,
                "coasting_distance": middle[5] if len(middle) > 5 else None,
                "coasting_time": middle[2] if len(middle) > 2 else None,
                "db_duration": middle[4] if len(middle) > 4 else None,
                "ohe_voltage": voltage, "ohe_current": current,
                "run_energy": middle[1] if len(middle) > 1 else None,
                "halt_energy": middle[0] if middle else None,
                "total_energy": middle[3] if len(middle) > 3 else None,
                "events": remarks, "stop": speed == 0,
            })
    for point in points:
        if event_rows.get(str(point["time"])):
            point["events"] = "; ".join(filter(None, [str(point.get("events") or ""), *event_rows[str(point["time"])] ]))
    points = _filter_spm_period(points, time_from, time_to, date_from, date_to)
    if not points:
        raise ValueError("No readable SPM readings found. The PDF must contain selectable text, not scanned page images.")
    metadata.update(filename=filename, report_date=str(points[0]["time"])[:10],
                    row_count=str(len(points)), stop_count=str(sum(bool(p["stop"]) for p in points)),
                    time_from=time_from, time_to=time_to, date_from=date_from, date_to=date_to)
    return metadata, points


def _spm_excel_bytes(filename: str, points: list[dict[str, object]]) -> bytes:
    workbook = Workbook(write_only=True)
    sheet = workbook.create_sheet("SPM Data")
    title_cell = WriteOnlyCell(sheet, value=f"SPM Data - {filename}")
    title_cell.font = Font(bold=True, size=14, color="16314C")
    sheet.append([title_cell])
    header_cells = []
    for value in SPM_COLUMNS:
        cell = WriteOnlyCell(sheet, value=value)
        cell.fill = PatternFill("solid", fgColor="16314C")
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        header_cells.append(cell)
    sheet.append(header_cells)
    sheet.freeze_panes = "A3"
    widths = [22, 14, 12, 18, 24, 14, 18, 24, 20, 22, 18, 19, 18, 18, 18, 24, 16, 36]
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    for point in points:
        timestamp = datetime.strptime(str(point.get("time") or ""), "%d-%m-%Y %H:%M:%S")
        values = [timestamp, timestamp.date(), timestamp.time(), point.get("distance"), point.get("cumulative_distance"), point.get("speed"),
                  point.get("db_distance"), point.get("coasting_distance"), point.get("coasting_time"), point.get("db_duration"),
                  point.get("ohe_voltage"), point.get("ohe_current"), point.get("run_energy"), point.get("halt_energy"),
                  point.get("total_energy"), point.get("cumulative_energy"), point.get("power_factor"), point.get("events")]
        cells = [WriteOnlyCell(sheet, value=value) for value in values]
        cells[0].number_format = "dd/mm/yyyy hh:mm:ss"
        cells[1].number_format = "dd/mm/yyyy"
        cells[2].number_format = "hh:mm:ss"
        cells[-1].data_type = "s"
        sheet.append(cells)
    sheet.auto_filter.ref = f"A2:{get_column_letter(len(SPM_COLUMNS))}{len(points) + 2}"
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def train_type_filters():
    """Digits-only train numbers are Passenger; other non-empty values are Goods."""
    train = func.trim(RtisEvent.train)
    passenger = (train != "") & ~train.op("GLOB")("*[^0-9]*")
    goods = (train != "") & train.op("GLOB")("*[^0-9]*")
    return passenger, goods


def _xml(archive: ZipFile, name: str):
    data = archive.read(name)
    if b"<!DOCTYPE" in data.upper() or b"<!ENTITY" in data.upper():
        raise ValueError("Unsupported XML declarations in workbook.")
    return ET.fromstring(data)


def _timestamp(value: str, epoch: datetime) -> datetime:
    try:
        result = datetime.fromisoformat(value.strip())
        if result.tzinfo is not None:
            raise ValueError("Use local event times without timezone offsets.")
        return result
    except ValueError:
        try:
            serial = float(value)
            # Excel's Windows date system contains a fictitious 1900 leap day.
            adjustment = 1 if epoch.year == 1899 and 0 < serial < 60 else 0
            return epoch + timedelta(days=serial + adjustment)
        except (ValueError, OverflowError):
            raise ValueError("Expected an ISO date/time or Excel date value.") from None


def parse_rtis(content: bytes, division: str) -> list[dict]:
    """Read cell values directly: RTIS exports may contain invalid Excel fills.

    Formula cells are rejected, not evaluated. Original bytes are kept unchanged.
    """
    if division not in DIVISIONS:
        raise ValueError("Choose SDAH, HWH, ASN or MLDT.")
    try:
        with ZipFile(BytesIO(content)) as archive:
            if sum(item.file_size for item in archive.infolist()) > 150 * 1024 * 1024:
                raise ValueError("Workbook expands beyond the 150 MB limit.")
            shared = []
            if "xl/sharedStrings.xml" in archive.namelist():
                shared = ["".join(node.itertext()) for node in _xml(archive, "xl/sharedStrings.xml")]
            workbook = _xml(archive, "xl/workbook.xml")
            properties = workbook.find("s:workbookPr", NS)
            epoch = datetime(1904, 1, 1) if properties is not None and properties.get("date1904") in ("1", "true") else datetime(1899, 12, 30)
            links = {node.get("Id"): node for node in _xml(archive, "xl/_rels/workbook.xml.rels")}
            records = []
            for sheet in workbook.findall("s:sheets/s:sheet", NS):
                link = links[sheet.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")]
                if link.get("TargetMode") == "External":
                    raise ValueError("External worksheet links are unsupported.")
                target = link.get("Target", "")
                target = target.lstrip("/") if target.startswith("/") else posixpath.normpath("xl/" + target)
                if not target.startswith("xl/worksheets/"):
                    continue
                header = None
                for row in _xml(archive, target).findall("s:sheetData/s:row", NS):
                    cells = {}
                    for cell in row:
                        column = "".join(c for c in cell.get("r", "") if c.isalpha())
                        if cell.find("s:f", NS) is not None:
                            raise ValueError(f"{sheet.get('name')} row {row.get('r')}: formulas are not accepted in RTIS data.")
                        value = cell.find("s:v", NS)
                        raw = value.text or "" if value is not None else ""
                        if cell.get("t") == "s":
                            raw = shared[int(raw)]
                        elif cell.get("t") == "inlineStr":
                            raw = "".join(cell.find("s:is", NS).itertext())
                        cells[column] = raw.strip()
                    if not any(cells.values()):
                        continue
                    if header is None:
                        header = cells
                        missing = set(HEADERS) - set(header.values())
                        if missing:
                            raise ValueError(f"{sheet.get('name')}: missing columns: {', '.join(sorted(missing))}.")
                        if len(set(header.values())) != len(header.values()):
                            raise ValueError("Duplicate column names in workbook.")
                        continue
                    source = {name: cells.get(col, "") for col, name in header.items() if name in HEADERS}
                    label = f"{sheet.get('name')} row {row.get('r')}"
                    if source["Division Code"].upper() != division:
                        raise ValueError(f"{label}: Division Code is '{source['Division Code']}', expected {division}.")
                    try:
                        event_time = _timestamp(source["Event Time"], epoch)
                        if source["Reporting Time"]:
                            _timestamp(source["Reporting Time"], epoch)
                        speed = float(source["Speed"]) if source["Speed"] else None
                        latitude = float(source["Latitude"]) if source["Latitude"] else None
                        longitude = float(source["Longitude"]) if source["Longitude"] else None
                        if latitude is not None and not -90 <= latitude <= 90:
                            raise ValueError("Latitude is outside the valid range.")
                        if longitude is not None and not -180 <= longitude <= 180:
                            raise ValueError("Longitude is outside the valid range.")
                        if speed is not None and (not math.isfinite(speed) or speed < 0):
                            raise ValueError("Speed must be a non-negative number.")
                    except ValueError as exc:
                        raise ValueError(f"{label}: {exc}") from None
                    event_type = source["Event Type"].upper()
                    if not event_type or not source["Loco No."]:
                        raise ValueError(f"{label}: Event Type and Loco No. are required.")
                    # Ignore export serial/report-delivery time when identifying the same event.
                    identity = [division, source["Device Id"], source["Loco No."], source["Station"],
                                event_time.isoformat(), event_type, source["Latitude"], source["Longitude"]]
                    records.append(dict(division=division, event_type=event_type, event_time=event_time,
                                        station=source["Station"], loco=source["Loco No."],
                                        train=source["Train Number"], speed=speed, latitude=latitude, longitude=longitude,
                                        source=json.dumps(source),
                                        fingerprint=sha256(json.dumps(identity).encode()).hexdigest()))
                    if len(records) > 100_000:
                        raise ValueError("Upload at most 100,000 events per file.")
            if not records:
                raise ValueError("No RTIS event rows found in the workbook.")
            return records
    except (BadZipFile, ET.ParseError, KeyError, IndexError, TypeError, AttributeError, RuntimeError, NotImplementedError):
        raise ValueError("Cannot read this workbook. Upload a valid RTIS .xlsx export.") from None


def import_rtis(session: Session, filename: str, content: bytes, division: str) -> str:
    if not filename.lower().endswith(".xlsx"):
        raise ValueError("Upload an .xlsx file.")
    if len(content) > MAX_BYTES:
        raise ValueError(f"Each file must be {MAX_UPLOAD_MB} MB or smaller.")
    if division not in DIVISIONS:
        raise ValueError("Choose SDAH, HWH, ASN or MLDT.")
    digest = sha256(content).hexdigest()
    previous_upload = session.exec(select(RtisUpload).where(RtisUpload.division == division,
                                                              RtisUpload.digest == digest)).first()
    if previous_upload:
        # A previous upload can be left behind without events after an undo,
        # retention cleanup, or an interrupted duplicate import. In that case
        # allow the same workbook to restore its missing events.
        previous_event = session.exec(select(RtisEvent.id).where(RtisEvent.upload_id == previous_upload.id).limit(1)).first()
        if previous_event is not None:
            return "Already uploaded; no duplicate events added."
        session.delete(previous_upload)
        session.flush()
    records = parse_rtis(content, division)
    unique = {row["fingerprint"]: row for row in records}
    existing = set()
    keys = list(unique)
    for offset in range(0, len(keys), 500):
        existing.update(session.exec(select(RtisEvent.fingerprint).where(RtisEvent.fingerprint.in_(keys[offset:offset + 500]))).all())
    new = [row for key, row in unique.items() if key not in existing]
    upload = RtisUpload(division=division, filename=filename.replace("\\", "/").split("/")[-1], digest=digest,
                        first_day=min(row["event_time"].date() for row in records),
                        last_day=max(row["event_time"].date() for row in records),
                        row_count=len(records), added_count=len(new),
                        event_counts=json.dumps(Counter(row["event_type"] for row in records)), content=content)
    try:
        session.add(upload)
        session.flush()
        # Insert in bounded batches so a large workbook does not create a second
        # full list of ORM objects in memory before the commit.
        for offset in range(0, len(new), 1000):
            session.add_all([RtisEvent(upload_id=upload.id, **row) for row in new[offset:offset + 1000]])
            session.flush()
        session.commit()
    except IntegrityError:
        session.rollback()
        raise ValueError("An overlapping upload was saved at the same time. Retry this file.") from None
    prune_rtis_history(session)
    return f"Saved {len(new):,} new events; {len(records) - len(new):,} duplicate rows skipped."


def prune_rtis_history(session: Session) -> None:
    """Keep RTIS events for the latest three event dates in the database."""
    latest = session.exec(select(func.max(RtisEvent.event_time))).one()
    if latest is None:
        return
    cutoff = latest.date() - timedelta(days=RTIS_RETENTION_DAYS - 1)
    cutoff_time = datetime.combine(cutoff, clock_time.min)
    old_upload_ids = set(session.exec(
        select(RtisEvent.upload_id).where(RtisEvent.event_time < cutoff_time).distinct()
    ).all())
    if not old_upload_ids:
        return
    session.exec(delete(RtisEvent).where(RtisEvent.event_time < cutoff_time))
    for upload_id in old_upload_ids:
        if session.exec(select(RtisEvent.id).where(RtisEvent.upload_id == upload_id)).first() is None:
            upload = session.get(RtisUpload, upload_id)
            if upload:
                session.delete(upload)
    session.commit()
    compact_database()


def analysis_filters(division, day, event, analysis, view, speed, time_from="", time_to="", train_no="", station="", model_trains=None, train_name="", loco_no=""):
    """Keep on-screen results and full Excel downloads on the same filter rules."""
    if speed not in ("", "30", "40", "50"):
        raise HTTPException(400, "Choose All speeds, 30+, 40+ or 50+.")
    if analysis not in ANALYSIS_TYPES or view not in ("classified", "unclassified"):
        raise HTTPException(400, "Invalid analysis selection.")
    if division not in (*DIVISIONS, "ALL") or event not in (*FOCUS_EVENTS, "HJK", "JK"):
        raise HTTPException(400, "Invalid division or event filter.")
    try:
        selected_day = date.fromisoformat(day) if day else None
    except ValueError:
        raise HTTPException(400, "Invalid date.") from None
    if (time_from or time_to) and not selected_day:
        raise HTTPException(400, "Select an event date when filtering by time.")
    parsed_times = []
    for value in (time_from, time_to):
        try:
            if value and (len(value) not in (5, 8) or value[2] != ':' or
                          (len(value) == 8 and value[5] != ':')):
                raise ValueError
            parsed_times.append(clock_time.fromisoformat(value) if value else None)
        except ValueError:
            raise HTTPException(400, "Enter times as HH:MM or HH:MM:SS.") from None
    start_time, end_time = parsed_times
    if start_time and end_time and start_time > end_time:
        raise HTTPException(400, "To time must be on or after From time within the selected date.")
    filters = [RtisEvent.event_type.in_(FOCUS_EVENTS)]
    if model_trains is not None:
        filters.append(RtisEvent.train.in_(list(model_trains)))
    train_name = train_name.strip()
    if train_name:
        if analysis != "passenger" or model_trains is None:
            raise HTTPException(400, "Select a Passenger train no. model before filtering by Train Name.")
        matching_trains = [train for train, value in model_trains.items()
                           if str(value.get("name", "")).casefold() == train_name.casefold()]
        filters.append(RtisEvent.train.in_(matching_trains or ["__no_train_name_match__"]))
    filters.append(RtisEvent.division.in_(DIVISIONS) if division == "ALL" else RtisEvent.division == division)
    train_no = train_no.strip()
    if len(train_no) > 100:
        raise HTTPException(400, "Train no. search must be 100 characters or fewer.")
    if train_no:
        filters.append(func.lower(RtisEvent.train).contains(train_no.lower(), autoescape=True))
    station = station.strip()
    if len(station) > 100:
        raise HTTPException(400, "Station search must be 100 characters or fewer.")
    if station:
        filters.append(func.lower(RtisEvent.station).contains(station.lower(), autoescape=True))
    loco_no = loco_no.strip()
    if len(loco_no) > 100:
        raise HTTPException(400, "Loco no. search must be 100 characters or fewer.")
    if loco_no:
        filters.append(func.lower(RtisEvent.loco).contains(loco_no.lower(), autoescape=True))
    if speed:
        filters.append(RtisEvent.speed >= int(speed))
    if selected_day:
        try:
            start = datetime.combine(selected_day, start_time or clock_time.min)
            # Include the entire selected end second; blank end covers the full day.
            end = (datetime.combine(selected_day, end_time) + timedelta(seconds=1)
                   if end_time else datetime.combine(selected_day + timedelta(days=1), clock_time.min))
        except OverflowError:
            raise HTTPException(400, "Event date is out of range.") from None
        filters.extend([RtisEvent.event_time >= start, RtisEvent.event_time < end])
    passenger, goods = train_type_filters()
    unknown = ~(passenger | goods)
    unknown_filters = [*filters, unknown]
    if view == "unclassified":
        filters.append(unknown)
    else:
        filters.append(passenger if analysis == "passenger" else goods)
    summary_filters = list(filters)
    if event == "JK":
        filters.append(RtisEvent.event_type.in_(("J", "K")))
    elif event != "HJK":
        filters.append(RtisEvent.event_type == event)
    return filters, summary_filters, unknown_filters


def rtis_ordering(sort_by="event_time", sort_order="desc"):
    fields = {
        "event_time": RtisEvent.event_time,
        "division": RtisEvent.division,
        "station": RtisEvent.station,
        "event_type": RtisEvent.event_type,
        "train": RtisEvent.train,
        "loco": RtisEvent.loco,
        "speed": RtisEvent.speed,
    }
    if sort_by not in fields or sort_order not in ("asc", "desc"):
        raise HTTPException(400, "Invalid table sort selection.")
    field = fields[sort_by]
    ordered = field.asc() if sort_order == "asc" else field.desc()
    return [ordered.nulls_last(), RtisEvent.id.desc()]


@router.get("/rtis/home-model/map")
def rtis_home_model_map(request: Request, home_model_id: int = 0, notice: str = "", session: Session = Depends(get_session)):
    home_model, mapping = selected_home_model(session, home_model_id)
    if not home_model:
        raise HTTPException(400, "Upload an FSD home signal model first.")
    signals = []
    for group_key, value in mapping.items():
        for home_index, home in enumerate(value.get("homes", [])):
            if home.get("latitude") is None or home.get("longitude") is None:
                continue
            signals.append({"key": group_key, "home_index": home_index, "station": value.get("station", ""), "direction": "UP" if value.get("event") == "J" else "DOWN", "event": value.get("event", ""), "type": home.get("type", ""), "line": home.get("line", ""), "lat": home["latitude"], "lon": home["longitude"]})
    home_models = session.exec(select(RtisHomeModel).order_by(RtisHomeModel.id.desc())).all()
    return templates.TemplateResponse(request=request, name="rtis_home_map.html", context={"request": request, "active_page": "rtis", "home_model": home_model, "home_models": home_models, "home_model_id": home_model.id, "signals": signals, "notice": notice})


def _persist_home_model_mapping(session: Session, model: RtisHomeModel, mapping: dict) -> None:
    mapping, _ = _remove_known_bad_home_series(mapping)
    mapping, _ = _remove_nearby_duplicate_homes(mapping)
    model.mapping_json = json.dumps(mapping)
    model.signal_count = sum(len(value.get("homes", [])) for value in mapping.values())
    model.station_count = len({value.get("station") for value in mapping.values() if value.get("station")})
    model.mapped_station_count = sum(1 for value in mapping.values() if value.get("station_latitude") is not None)
    session.add(model)
    session.commit()


@router.post("/rtis/home-model/{model_id}/signal/save")
def rtis_home_signal_save(model_id: int, station: str = Form(""), dirn: str = Form(""), signal_type: str = Form("Home"),
                          latitude: str = Form(""), longitude: str = Form(""), group_key: str = Form(""),
                          home_index: str = Form(""), session: Session = Depends(get_session)):
    model = session.get(RtisHomeModel, model_id)
    if model is None:
        raise HTTPException(404, "FSD home signal model was not found.")
    station = station.strip().upper()
    dirn = " ".join(dirn.strip().upper().split())
    if dirn.startswith("DOWN"):
        dirn = "DN" + dirn[4:]
    signal_type = " ".join(signal_type.strip().split())
    if not station or not dirn.startswith(("UP", "DN")) or not signal_type:
        raise HTTPException(400, "Station, DIRN and signal type are required.")
    lat = _parse_map_coordinate(latitude, "Latitude", 90)
    lon = _parse_map_coordinate(longitude, "Longitude", 180)
    mapping = json.loads(model.mapping_json)
    old_key = group_key.strip()
    old_index = int(home_index) if home_index.strip().isdigit() else None
    was_edit = bool(old_key and old_index is not None)
    if old_key and old_key in mapping and old_index is not None and old_index < len(mapping[old_key].get("homes", [])):
        old_group = mapping[old_key]
        home = old_group["homes"].pop(old_index)
        if not old_group["homes"]:
            mapping.pop(old_key, None)
    event = "J" if dirn.startswith("UP") else "K"
    new_key = f"{station}|{event}"
    group = mapping.setdefault(new_key, {"station": station, "event": event, "label": "UP HOME" if event == "J" else "DOWN HOME", "homes": []})
    group["station"] = station
    group["event"] = event
    before_count = sum(len(value.get("homes", [])) for value in mapping.values())
    group["homes"].append({"line": dirn, "type": signal_type, "latitude": lat, "longitude": lon, "distance_m": None})
    enrich_home_model(mapping, _rtis_ssts_geofences())
    _persist_home_model_mapping(session, model, mapping)
    action = "updated" if was_edit else "added"
    if not was_edit and model.signal_count == before_count:
        message = f"Signal was not added because a nearby duplicate already exists. Total signals: {model.signal_count}"
    else:
        message = f"Signal {action}. Total signals: {model.signal_count}"
    notice_values = {"home_model_id": model_id, "notice": message}
    if model.signal_count > before_count or was_edit:
        notice_values.update({"focus_lat": f"{lat:.8f}", "focus_lon": f"{lon:.8f}"})
    notice = urlencode(notice_values)
    return RedirectResponse(f"/rtis/home-model/map?{notice}", status_code=303)


@router.post("/rtis/home-model/{model_id}/signal/delete")
def rtis_home_signal_delete(model_id: int, group_key: str = Form(""), home_index: str = Form(""), session: Session = Depends(get_session)):
    model = session.get(RtisHomeModel, model_id)
    if model is None:
        raise HTTPException(404, "FSD home signal model was not found.")
    if not group_key or not home_index.strip().isdigit():
        raise HTTPException(400, "Select a Home signal first.")
    mapping = json.loads(model.mapping_json)
    index = int(home_index)
    group = mapping.get(group_key)
    if not group or index >= len(group.get("homes", [])):
        raise HTTPException(404, "Home signal was not found.")
    group["homes"].pop(index)
    if not group["homes"]:
        mapping.pop(group_key, None)
    _persist_home_model_mapping(session, model, mapping)
    notice = urlencode({"home_model_id": model_id, "notice": f"Signal deleted. Total signals: {model.signal_count}"})
    return RedirectResponse(f"/rtis/home-model/map?{notice}", status_code=303)


@router.get("/rtis")
def rtis_page(request: Request, division: str = "ALL", day: str = "", event: str = "HJK",
              page: int = 1, analysis: str = "passenger", view: str = "classified",
              speed: str = "", time_from: str = "", time_to: str = "", train_no: str = "", station: str = "", home_station: str = "", train_name: str = "", loco_no: str = "", sort_by: str = "event_time", sort_order: str = "desc",
              model_id: int = 0, home_model_id: int = 0,
              session: Session = Depends(get_session)):
    train_no = train_no.strip()
    station = station.strip()
    home_station = home_station.strip().upper()
    train_name = train_name.strip()
    loco_no = loco_no.strip()
    if len(home_station) > 100:
        raise HTTPException(400, "FSD station search must be 100 characters or fewer.")
    ordering = rtis_ordering(sort_by, sort_order)
    ensure_required_train_entries(session)
    selected_model, train_names = selected_train_model(session, model_id, analysis)
    home_model, home_mapping = selected_home_model(session, home_model_id)
    home_signal_rows = []
    for value in home_mapping.values():
        for home in value.get("homes", []):
            home_signal_rows.append({
                "station": value["station"],
                "direction": "UP" if value["event"] == "J" else "DOWN",
                "event": value["event"],
                "type": home.get("type", ""),
                "station_latitude": value.get("station_latitude"),
                "station_longitude": value.get("station_longitude"),
                "latitude": home.get("latitude"),
                "longitude": home.get("longitude"),
                "station_dirn": home.get("line", ""),
                "distance_m": home.get("distance_m"),
            })
    home_signal_rows.sort(key=lambda row: (row["station"], row["direction"], row["station_dirn"], row["type"], row["latitude"], row["longitude"]))
    home_signal_match_count = sum(not home_station or home_station in row["station"] for row in home_signal_rows)
    filters, summary_filters, unknown_filters = analysis_filters(division, day, event, analysis, view, speed, time_from, time_to, train_no, station, train_names if selected_model else None, train_name, loco_no)
    unclassified = session.exec(select(func.count()).select_from(RtisEvent).where(*unknown_filters)).one()
    counts = dict(session.exec(select(RtisEvent.event_type, func.count()).where(*summary_filters)
                              .group_by(RtisEvent.event_type)).all())
    total = session.exec(select(func.count()).select_from(RtisEvent).where(*filters)).one()
    pages = max(1, (total + 99) // 100)
    page = min(max(1, page), pages)
    rows = session.exec(select(RtisEvent).options(load_only(
        RtisEvent.id, RtisEvent.event_time, RtisEvent.division, RtisEvent.station,
        RtisEvent.event_type, RtisEvent.train, RtisEvent.loco, RtisEvent.speed,
        RtisEvent.latitude, RtisEvent.longitude, RtisEvent.upload_id
    )).where(*filters).order_by(*ordering).offset((page - 1) * 100).limit(100)).all()
    # Select metadata only, never all the stored workbooks while rendering the page.
    history_filter = RtisUpload.division.in_(DIVISIONS) if division == "ALL" else RtisUpload.division == division
    history = session.exec(select(RtisUpload.id, RtisUpload.filename, RtisUpload.uploaded_at, RtisUpload.division,
                                  RtisUpload.first_day, RtisUpload.last_day, RtisUpload.row_count,
                                  RtisUpload.added_count).where(history_filter)
                           .order_by(RtisUpload.id.desc()).limit(50)).all()
    return templates.TemplateResponse(request=request, name="rtis.html", context={
        "active_page": "rtis", "divisions": DIVISIONS, "division": division, "day": day,
        "division_label": "All divisions" if division == "ALL" else division,
        "max_upload_mb": MAX_UPLOAD_MB,
        "event": event, "counts": counts, "rows": rows, "total": total, "history": history,
        "page": page, "pages": pages,
        "model_id": model_id, "selected_model": selected_model, "train_names": train_names,
        "home_model_id": home_model.id if home_model else 0,
        "home_models": session.exec(select(RtisHomeModel).order_by(RtisHomeModel.id.desc())).all(),
        "home_model": home_model, "home_details": {row.id: event_home_details(row.station, row.event_type, home_mapping) for row in rows},
        "home_signal_rows": home_signal_rows,
        "home_signal_match_count": home_signal_match_count,
        "train_models": session.exec(select(RtisTrainModel.id, RtisTrainModel.filename, RtisTrainModel.train_count,
                                            RtisTrainModel.eligible_rows).order_by(RtisTrainModel.id.desc())).all(),
        "analysis": analysis, "analysis_types": ANALYSIS_TYPES, "view": view,
        "unclassified": unclassified, "speed": speed, "time_from": time_from, "time_to": time_to, "train_no": train_no, "station": station,
        "home_station": home_station,
        "train_name": train_name, "loco_no": loco_no,
        "sort_by": sort_by, "sort_order": sort_order,
        "train_name_options": sorted({str(value.get("name", "")).strip() for value in train_names.values() if value.get("name")}),
        "division_query": urlencode({"day": day, "event": event, "analysis": analysis, "view": view, "speed": speed, "time_from": time_from, "time_to": time_to, "train_no": train_no, "station": station, "train_name": train_name, "loco_no": loco_no, "sort_by": sort_by, "sort_order": sort_order, "model_id": model_id, "home_model_id": home_model.id if home_model else 0}),
        "switch_query": urlencode({"division": division, "day": day, "event": event, "speed": speed, "time_from": time_from, "time_to": time_to, "train_no": train_no, "station": station, "sort_by": sort_by, "sort_order": sort_order, "home_model_id": home_model.id if home_model else 0}),
        "query": urlencode({"division": division, "day": day, "event": event, "analysis": analysis, "view": view, "speed": speed, "time_from": time_from, "time_to": time_to, "train_no": train_no, "station": station, "train_name": train_name, "loco_no": loco_no, "sort_by": sort_by, "sort_order": sort_order, "model_id": model_id, "home_model_id": home_model.id if home_model else 0}),
        "notice": request.query_params.get("notice", ""),
    })


@router.get("/rtis/analysis.xlsx")
def rtis_analysis_excel(division: str = "ALL", day: str = "", event: str = "HJK",
                        analysis: str = "passenger", view: str = "classified", speed: str = "",
                        time_from: str = "", time_to: str = "", train_no: str = "", station: str = "", train_name: str = "", loco_no: str = "", sort_by: str = "event_time", sort_order: str = "desc",
                        model_id: int = 0, home_model_id: int = 0,
                        session: Session = Depends(get_session)):
    selected_model, train_names = selected_train_model(session, model_id, analysis)
    home_model, home_mapping = selected_home_model(session, home_model_id)
    ordering = rtis_ordering(sort_by, sort_order)
    filters, _, _ = analysis_filters(division, day, event, analysis, view, speed, time_from, time_to, train_no, station, train_names if selected_model else None, train_name, loco_no)
    events = session.exec(select(RtisEvent).where(*filters)
                          .order_by(*ordering)
                          .execution_options(yield_per=1000))
    headers = ("Event date_time", "Division Code", "Station", "Event Type", "Train Number", "Loco No.", "Speed")
    if selected_model:
        headers = (*headers, "Train Name", "HQ OF CREW")
    if home_model:
        headers = (*headers, "Home Signal", "Estimated Home Distance (m)")
    rows = ([row.event_time.isoformat(sep=" "), row.division, row.station, row.event_type,
             row.train, row.loco, str(row.speed) if row.speed is not None else ""] +
            ([train_names[row.train]['name'], train_names[row.train]['hq']] if selected_model else []) +
            ([*event_home_details(row.station, row.event_type, home_mapping)] if home_model else []) for row in events)
    period = f"_{time_from.replace(':', '') or '000000'}-{time_to.replace(':', '') or '235959'}" if time_from or time_to else ""
    filename = f"RTIS_{division}_{analysis}_{view}_{day or 'all-dates'}{period}_{event}_{speed or 'all'}-speed.xlsx"
    if selected_model:
        filename = filename.replace('.xlsx', f'_model-{model_id}.xlsx')
    return Response(content=build_rtis_excel(headers, rows),
                    media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f'attachment; filename="{filename}"'})


def _rtis_ssts_geofences():
    try:
        from .app import _fetch_ssts_geofence_polygons, fetch_ssts_token
        return _fetch_ssts_geofence_polygons(fetch_ssts_token())
    except Exception:
        return {}


@router.get("/rtis/event-analysis/{event_id}")
def rtis_event_analysis(event_id: int, request: Request, home_model_id: int = 0, session: Session = Depends(get_session)):
    def error_page(message: str, status_code: int = 400):
        response = templates.TemplateResponse(request=request, name="rtis_analysis_error.html", context={"request": request, "active_page": "rtis", "message": message})
        response.status_code = status_code
        return response
    event = session.get(RtisEvent, event_id)
    if event is None:
        return error_page("RTIS event not found.", 404)
    if event.latitude is None or event.longitude is None:
        return error_page("This RTIS event has no latitude/longitude in the uploaded file.")
    home_model, mapping = selected_home_model(session, home_model_id)
    if not home_model:
        return error_page("Upload an FSD signal model before running analysis.")
    candidates = []
    station_code = str(event.station or "").strip().upper()
    for value in mapping.values():
        if str(value.get("station") or "").strip().upper() != station_code:
            continue
        for home in value.get("homes", []):
            if home.get("latitude") is not None and home.get("longitude") is not None:
                distance = (float(home["latitude"]) - event.latitude) ** 2 + (float(home["longitude"]) - event.longitude) ** 2
                candidates.append((distance, value, home))
    if not candidates:
        return error_page("No matching FSD home signal was found for this RTIS event. Check that the FSD model contains the same station and event direction.", 404)
    _, signal_group, home = min(candidates, key=lambda item: item[0])
    day_start = datetime.combine(event.event_time.date(), clock_time.min)
    day_end = day_start + timedelta(days=1)
    same_route_query = select(RtisEvent).where(
        RtisEvent.division == event.division,
        RtisEvent.event_time >= day_start,
        RtisEvent.event_time < day_end,
    )
    if event.train.strip():
        same_route_query = same_route_query.where(RtisEvent.train == event.train)
    else:
        same_route_query = same_route_query.where(RtisEvent.loco == event.loco)
    route_events = session.exec(same_route_query.options(load_only(
        RtisEvent.id, RtisEvent.event_time, RtisEvent.division, RtisEvent.station,
        RtisEvent.event_type, RtisEvent.train, RtisEvent.loco, RtisEvent.speed,
        RtisEvent.latitude, RtisEvent.longitude
    )).order_by(RtisEvent.event_time)).all()
    route_points = [
        {"lat": row.latitude, "lon": row.longitude, "speed": row.speed or 0, "time": row.event_time.isoformat(), "station": row.station}
        for row in route_events if row.latitude is not None and row.longitude is not None
    ]
    event_down = None
    previous_direction_found = False
    for index, row in enumerate(route_events):
        if row.id != event.id or row.latitude is None or row.longitude is None:
            continue
        previous_point = next((candidate for candidate in reversed(route_events[:index]) if candidate.latitude is not None and candidate.longitude is not None and candidate.latitude != row.latitude), None)
        next_point = next((candidate for candidate in route_events[index + 1:] if candidate.latitude is not None and candidate.longitude is not None and candidate.latitude != row.latitude), None)
        if previous_point is not None:
            event_down = row.latitude < previous_point.latitude
            previous_direction_found = True
        break
    event_point = {"lat": event.latitude, "lon": event.longitude, "speed": event.speed or 0, "time": event.event_time.isoformat(), "station": event.station}
    event_code = str(event.event_type or "").strip().upper()
    train_digits = "".join(character for character in str(event.train or "") if character.isdigit())
    if event_code == "J":
        # RTIS J is the Up home event; the GPS latitude change can point the
        # other way on a curved route, so it must not override the event code.
        event_down = False
    elif event_code == "K":
        # RTIS K is the Down home event.
        event_down = True
    elif event_code == "H":
        # H has no inherent direction. Only a preceding timestamped GPS point
        # can establish whether latitude is increasing or decreasing.
        event_down = event_down if previous_direction_found else None
    elif train_digits:
        event_down = int(train_digits) % 2 == 0
    elif event_down is None and route_points:
        event_down = route_points[0]["lat"] > route_points[-1]["lat"]
    if event_code != "H" and event_down is None:
        event_down = False
    if route_points:
        # Event analysis is station-specific: keep only the GPS points from
        # the station whose H/J/K event was selected, rather than plotting the
        # complete same-train route on the map.
        event_station = str(event.station or "").strip().upper()
        station_points = [
            point for point in route_points
            if str(point.get("station") or "").strip().upper() == event_station
        ]
        route_points = station_points or [event_point]
    else:
        route_points = [event_point]
    if event.event_type == "H":
        expected_signal_event = "K" if event_down is True else ("J" if event_down is False else None)
        signals_for_result = []
        seen_signal_keys = set()
        for _, group, home_item in candidates:
            key = (group.get("event"), home_item.get("line", ""), home_item.get("type", ""), home_item.get("latitude"), home_item.get("longitude"))
            if key in seen_signal_keys:
                continue
            seen_signal_keys.add(key)
            signal_type = str(home_item.get("type") or "").strip()
            signal_direction = "UP" if group.get("event") == "J" else "DOWN"
            signal_label = " ".join(part for part in (signal_direction, str(group.get("station") or "").strip(), signal_type) if part) or group.get("label", "FSD Signal")
            signals_for_result.append({"station": group.get("station", ""), "event": group.get("event", ""), "label": signal_label, "type": signal_type, "line": home_item.get("line", ""), "lat": home_item["latitude"], "lon": home_item["longitude"], "speed": event.speed or 0, "time": event.event_time.isoformat(), "active": True})
    else:
        signals_for_result = []
        seen_signal_keys = set()
        for _, group, home_item in candidates:
            key = (group.get("event"), home_item.get("line", ""), home_item.get("type", ""), home_item.get("latitude"), home_item.get("longitude"))
            if key in seen_signal_keys:
                continue
            seen_signal_keys.add(key)
            signal_type = str(home_item.get("type") or "").strip()
            signal_direction = "UP" if group.get("event") == "J" else "DOWN"
            signal_label = " ".join(part for part in (signal_direction, str(group.get("station") or "").strip(), signal_type) if part) or group.get("label", "FSD Signal")
            signals_for_result.append({"station": group.get("station", ""), "event": group.get("event", ""), "label": signal_label, "type": signal_type, "line": home_item.get("line", ""), "lat": home_item["latitude"], "lon": home_item["longitude"], "speed": event.speed or 0, "time": event.event_time.isoformat(), "active": group.get("event") == event_code})
    upload = {"filename": f"RTIS event {event.id}", "analysis_date": event.event_time.strftime("%Y-%m-%d"), "train_type": "RTIS event", "train_no": event.train or "", "loco_no": event.loco or ""}
    home_models = session.exec(select(RtisHomeModel).order_by(RtisHomeModel.id.desc())).all()
    return templates.TemplateResponse(request=request, name="rtis_analysis_result.html", context={"request": request, "active_page": "rtis_analysis", "upload": upload, "points": route_points, "event_down": event_down, "signals": signals_for_result, "event_analysis": True, "event_id": event.id, "event_direction": event_code, "event_direction_known": event_code != "H" or previous_direction_found, "event_markers": [{"lat": event.latitude, "lon": event.longitude, "event": event_code, "label": f"RTIS {event_code} event", "station": event.station, "speed": event.speed or 0, "time": event.event_time.isoformat()}], "home_model": home_model, "home_models": home_models, "home_model_id": home_model.id})


RTIS_REPORT_SOURCES = (
    ("Passenger RTIS", "passenger_pdf"),
    ("Goods RTIS", "goods_pdf"),
    ("BFT/BPT", "bft_bpt_pdf"),
    ("SSTS PF entering", "pf_pdf"),
)


def _read_rtis_report_pdf(content: bytes, filename: str) -> tuple[int, str]:
    try:
        reader = _rtis_pdf_reader(content)
        pages = len(reader.pages)
        extracted = "\n".join((page.extract_text() or "") for page in reader.pages)
    except Exception as exc:
        raise HTTPException(400, f"{filename} is not a readable PDF ({type(exc).__name__}).") from exc
    if not pages:
        raise HTTPException(400, f"{filename} is empty.")
    summary = re.sub(r"\s+", " ", extracted).strip()
    return pages, summary


def _rtis_pdf_reader(content: bytes):
    """Read uploaded PDFs with a tolerant parser and a compatibility fallback."""
    try:
        from pypdf import PdfReader
    except ImportError:
        from PyPDF2 import PdfReader
    return PdfReader(BytesIO(content), strict=False)


def _rtis_report_metadata(report: RtisReport) -> list[dict[str, object]]:
    try:
        names = json.loads(report.filenames or "{}")
    except (TypeError, ValueError):
        names = {}
    rows: list[dict[str, object]] = []
    for label, field in RTIS_REPORT_SOURCES:
        content = getattr(report, field) or b""
        filename = str(names.get(field) or f"{label}.pdf")
        pages, summary = _read_rtis_report_pdf(content, filename)
        rows.append({
            "label": label,
            "field": field,
            "filename": filename,
            "pages": pages,
            "summary": summary,
        })
    return rows


def _build_rtis_report_excel(report: RtisReport) -> bytes:
    headers = ("Report Date", "Report", "Source File", "Pages", "Extracted Summary")
    rows = [
        [report.report_date.isoformat(), str(row["label"]), str(row["filename"]), str(row["pages"]), str(row["summary"])]
        for row in _rtis_report_metadata(report)
    ]
    return build_rtis_excel(headers, rows)


def _build_rtis_report_pdf(report: RtisReport) -> bytes:
    try:
        from pypdf import PageObject, PdfWriter, Transformation
        from pypdf.generic import DecodedStreamObject, NameObject
    except ImportError:
        from PyPDF2 import PageObject, PdfWriter, Transformation
        from PyPDF2.generic import DecodedStreamObject, NameObject
    try:
        writer = PdfWriter()
        page_width, page_height = 1100.0, 595.0
        output_page = writer.add_blank_page(width=page_width, height=page_height * len(RTIS_REPORT_SOURCES))
        for report_index, (_, field) in enumerate(RTIS_REPORT_SOURCES):
            source_reader = _rtis_pdf_reader(getattr(report, field))
            source_pages = [
                page for page in source_reader.pages
                if (page.extract_text() or "").strip()
                or bool((page.get("/Resources") or {}).get("/XObject"))
            ]
            if not source_pages:
                source_pages = list(source_reader.pages[:1])
            columns = 1 if len(source_pages) == 1 else 2
            rows = max(1, math.ceil(len(source_pages) / columns))
            cell_width, cell_height = page_width / columns, page_height / rows
            section_bottom = (len(RTIS_REPORT_SOURCES) - report_index - 1) * page_height
            for index, source_page in enumerate(source_pages):
                source_width = float(source_page.mediabox.width)
                source_height = float(source_page.mediabox.height)
                scale = min((cell_width - 16) / source_width, (cell_height - 16) / source_height)
                drawn_width, drawn_height = source_width * scale, source_height * scale
                column, row = index % columns, index // columns
                x = column * cell_width + (cell_width - drawn_width) / 2
                y = section_bottom + (rows - row - 1) * cell_height + (cell_height - drawn_height) / 2
                output_page.merge_transformed_page(
                    source_page,
                    Transformation().scale(scale, scale).translate(x, y),
                )
        # Keep the PF section clean and visually separate the four stacked reports.
        overlay = PageObject.create_blank_page(width=page_width, height=page_height * len(RTIS_REPORT_SOURCES))
        commands = ["q", "1 1 1 rg", f"0 0 {page_width:.2f} 40 re", "f", "Q", "0.72 0.78 0.86 RG", "0.8 w"]
        for boundary in range(1, len(RTIS_REPORT_SOURCES)):
            y = boundary * page_height
            commands.extend([f"0 {y:.2f} m", f"{page_width:.2f} {y:.2f} l", "S"])
        stream = DecodedStreamObject()
        stream.set_data(("\n".join(commands) + "\n").encode("ascii"))
        overlay[NameObject("/Contents")] = stream
        output_page.merge_page(overlay)
        output = BytesIO()
        writer.write(output)
        return output.getvalue()
    except Exception as exc:
        raise HTTPException(500, "Could not build the combined RTIS PDF report.") from exc


def _prune_rtis_reports(session: Session) -> None:
    reports = session.exec(select(RtisReport).order_by(RtisReport.report_date.desc(), RtisReport.id.desc())).all()
    keep_dates = {report.report_date for report in reports[:RTIS_REPORT_RETENTION_DAYS]}
    for report in reports:
        if report.report_date not in keep_dates:
            session.delete(report)
    session.commit()


@router.get("/rtis/report")
def rtis_report_page(request: Request, session: Session = Depends(get_session)):
    _prune_rtis_reports(session)
    reports = session.exec(select(RtisReport).order_by(RtisReport.report_date.desc(), RtisReport.id.desc())).all()
    return templates.TemplateResponse(request=request, name="rtis_report.html", context={
        "active_page": "rtis_report",
        "reports": reports,
        "today": date.today().isoformat(),
        "notice": request.query_params.get("notice", ""),
    })


@router.post("/rtis/report/upload")
def rtis_report_upload(
    report_date: str = Form(...),
    passenger_pdf: UploadFile = File(...),
    goods_pdf: UploadFile = File(...),
    bft_bpt_pdf: UploadFile = File(...),
    pf_pdf: UploadFile = File(...),
    session: Session = Depends(get_session),
):
    try:
        report_day = date.fromisoformat(report_date)
    except ValueError as exc:
        raise HTTPException(400, "Choose a valid report date.") from exc
    uploads = (("passenger_pdf", passenger_pdf), ("goods_pdf", goods_pdf), ("bft_bpt_pdf", bft_bpt_pdf), ("pf_pdf", pf_pdf))
    contents: dict[str, bytes] = {}
    filenames: dict[str, str] = {}
    for field, upload in uploads:
        filename = upload.filename or f"{field}.pdf"
        if not filename.lower().endswith(".pdf"):
            raise HTTPException(400, f"{filename} must be a PDF file.")
        content = upload.file.read(MAX_BYTES + 1)
        if not content or len(content) > MAX_BYTES:
            raise HTTPException(400, f"{filename} must be between 1 byte and {MAX_UPLOAD_MB} MB.")
        _read_rtis_report_pdf(content, filename)
        contents[field] = content
        filenames[field] = filename
    report = session.exec(select(RtisReport).where(RtisReport.report_date == report_day)).first()
    if report is None:
        report = RtisReport(report_date=report_day, **contents, filenames=json.dumps(filenames))
        session.add(report)
    else:
        for field, content in contents.items():
            setattr(report, field, content)
        report.filenames = json.dumps(filenames)
        report.uploaded_at = datetime.utcnow()
    session.commit()
    _prune_rtis_reports(session)
    return RedirectResponse(f"/rtis/report?notice=Report uploaded for {report_day.strftime('%d-%m-%Y')}", status_code=303)


@router.get("/rtis/report/{report_id}.pdf")
def rtis_report_pdf(report_id: int, session: Session = Depends(get_session)):
    report = session.get(RtisReport, report_id)
    if report is None:
        raise HTTPException(404, "RTIS report not found.")
    return Response(content=_build_rtis_report_pdf(report), media_type="application/pdf", headers={
        "Content-Disposition": f'attachment; filename="RTIS_Report_{report.report_date.strftime("%d-%m-%Y")}.pdf"'
    })


@router.get("/rtis/report/{report_id}.xlsx")
def rtis_report_excel(report_id: int, session: Session = Depends(get_session)):
    report = session.get(RtisReport, report_id)
    if report is None:
        raise HTTPException(404, "RTIS report not found.")
    return Response(content=_build_rtis_report_excel(report), media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", headers={
        "Content-Disposition": f'attachment; filename="RTIS_Report_{report.report_date.strftime("%d-%m-%Y")}.xlsx"'
    })


@router.get("/rtis/analysis")
def rtis_analysis_page(request: Request, notice: str = "", session: Session = Depends(get_session)):
    uploads = session.exec(
        select(RtisAnalysisUpload).order_by(RtisAnalysisUpload.id.desc()).limit(20)
    ).all()
    home_model, _ = selected_home_model(session)
    home_models = session.exec(select(RtisHomeModel).order_by(RtisHomeModel.id.desc())).all()
    return templates.TemplateResponse(
        request=request,
        name="rtis_analysis.html",
        context={
            "active_page": "rtis_analysis",
            "notice": notice,
            "uploads": uploads,
            "home_model": home_model,
            "home_models": home_models,
            "home_model_id": home_model.id if home_model else 0,
        },
    )


@router.get("/rtis/spm-analysis")
def spm_analysis_page(request: Request):
    return templates.TemplateResponse(
        request=request,
        name="spm_analysis.html",
        context={"active_page": "spm_analysis", "metadata": {}, "points": [], "error": ""},
    )


@router.post("/rtis/spm-analysis/upload")
def spm_analysis_upload(
    request: Request, spm_file: UploadFile = File(...),
    time_from: str = Form(""), time_to: str = Form(""),
    date_from: str = Form(""), date_to: str = Form(""),
):
    filename = (spm_file.filename or "spm-report.txt").replace("\\", "/").split("/")[-1]
    try:
        suffix = Path(filename).suffix.lower()
        if suffix not in {".txt", ".log", ".xls", ".pdf"}:
            raise ValueError("Upload an SPM .txt, .log, LAXVEN .xls or PDF report.")
        content = spm_file.file.read(MAX_BYTES + 1)
        if len(content) > MAX_BYTES:
            raise ValueError(f"File exceeds the {MAX_UPLOAD_MB} MB limit.")
        if suffix == ".pdf":
            metadata, points = _parse_spm_pdf(content, filename, time_from, time_to, date_from, date_to)
        elif suffix == ".xls":
            metadata, points = _parse_spm_laxven_xls(content, filename, time_from, time_to, date_from, date_to)
        else:
            metadata, points = _parse_spm_text(content, time_from, time_to, date_from, date_to)
        metadata["time_from"] = time_from
        metadata["time_to"] = time_to
        metadata["filename"] = filename
        return templates.TemplateResponse(
            request=request,
            name="spm_analysis.html",
            context={"active_page": "spm_analysis", "metadata": metadata, "points": points, "error": ""},
        )
    except Exception as exc:
        return templates.TemplateResponse(
            request=request,
            name="spm_analysis.html",
            context={"active_page": "spm_analysis", "metadata": {}, "points": [],
                     "error": str(exc) if isinstance(exc, ValueError) else "Could not read this SPM report. Check that it is a valid, text-based PDF or SPM text file."},
            status_code=400,
        )
    finally:
        spm_file.file.close()


@router.post("/rtis/spm-analysis/export.xlsx")
async def spm_analysis_export(request: Request):
    try:
        payload = await request.json()
    except Exception as exc:
        raise HTTPException(400, "Invalid SPM export request.") from exc
    if not isinstance(payload, dict) or not isinstance(payload.get("points"), list):
        raise HTTPException(400, "SPM export data is missing.")
    rows = payload["points"]
    if not rows or len(rows) > 100_000:
        raise HTTPException(400, "SPM export must contain between 1 and 100,000 data rows.")
    points = []
    numeric_columns = ("distance", "cumulative_distance", "speed", "db_distance", "coasting_distance",
                       "coasting_time", "db_duration", "ohe_voltage", "ohe_current", "run_energy",
                       "halt_energy", "total_energy", "cumulative_energy", "power_factor")
    for row in rows:
        if not isinstance(row, dict):
            continue
        timestamp = str(row.get("time") or "")
        try:
            datetime.strptime(timestamp, "%d-%m-%Y %H:%M:%S")
            point = {key: row.get(key) for key in (*numeric_columns, "events", "time")}
            for key in numeric_columns:
                if point.get(key) is not None:
                    number = float(point[key])
                    if not math.isfinite(number):
                        raise ValueError
                    point[key] = number
            point["events"] = str(point.get("events") or "")[:500]
            points.append(point)
        except (ValueError, TypeError):
            raise HTTPException(400, "SPM export contains an invalid row.") from None
    filename = re.sub(r"[^A-Za-z0-9_-]+", "_", Path(str(payload.get("filename") or "SPM_Report")).stem)[:80] or "SPM_Report"
    content = _spm_excel_bytes(filename, points)
    return Response(content=content,
                    media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f'attachment; filename="{filename}_SPM_Data.xlsx"'})


def prune_rtis_analysis_history(session: Session, keep: int = RTIS_ANALYSIS_RETENTION_COUNT) -> None:
    """Keep only the newest analysis uploads and their optional primary files."""
    uploads = session.exec(
        select(RtisAnalysisUpload).order_by(RtisAnalysisUpload.id.desc())
    ).all()
    stale_uploads = uploads[max(0, keep):]
    if not stale_uploads:
        return
    stale_ids = [upload.id for upload in stale_uploads if upload.id is not None]
    if stale_ids:
        primary_uploads = session.exec(
            select(RtisAnalysisPrimaryUpload).where(
                RtisAnalysisPrimaryUpload.analysis_upload_id.in_(stale_ids)
            )
        ).all()
        for primary_upload in primary_uploads:
            session.delete(primary_upload)
    for upload in stale_uploads:
        session.delete(upload)
    session.commit()
    compact_database()


@router.post("/rtis/analysis/upload")
def rtis_analysis_upload(
    analysis_date: str = Form(""),
    train_type: str = Form("All"),
    train_no: str = Form(""),
    loco_no: str = Form(""),
    filter_mode: str = Form("route"),
    time_from: str = Form(""),
    time_to: str = Form(""),
    station_from: str = Form(""),
    station_to: str = Form(""),
    gps_file: UploadFile | None = File(None),
    primary_file: UploadFile | None = File(None),
    session: Session = Depends(get_session),
):
    main_file = gps_file if gps_file and gps_file.filename else primary_file
    if main_file is None or not main_file.filename:
        raise HTTPException(400, "Upload a secondary or primary GPS file.")
    filename = (main_file.filename or "gps-data.csv").replace("\\", "/").split("/")[-1]
    suffix = Path(filename).suffix.lower()
    if suffix not in {".csv", ".xlsx", ".xls"}:
        raise HTTPException(400, "Upload a CSV or Excel GPS data file.")
    try:
        content = main_file.file.read(MAX_BYTES + 1)
        if len(content) > MAX_BYTES:
            raise ValueError(f"File exceeds the {MAX_UPLOAD_MB} MB limit.")
        inferred = _infer_gps_metadata(filename, content)
        primary_content = b""
        primary_filename = ""
        if gps_file and gps_file.filename and primary_file and primary_file.filename:
            primary_filename = (primary_file.filename or "primary-gps.csv").replace("\\", "/").split("/")[-1]
            primary_content = primary_file.file.read(MAX_BYTES + 1)
            if len(primary_content) > MAX_BYTES:
                raise ValueError(f"Primary file exceeds the {MAX_UPLOAD_MB} MB limit.")
        primary_inferred = _infer_gps_metadata(primary_filename, primary_content) if primary_content else {}
        resolved_date = analysis_date.strip() or inferred.get("analysis_date") or primary_inferred.get("analysis_date", "")
        resolved_loco = loco_no.strip()
        if not resolved_loco:
            raise ValueError("Loco no. must be entered manually; the file device ID is not used as loco no.")
        mode = filter_mode.strip().lower() or "route"
        if mode == "time" and (not time_from.strip() or not time_to.strip()):
            raise ValueError("Time mode requires both Time from and Time to.")
        if mode == "station" and (not station_from.strip() or not station_to.strip()):
            raise ValueError("Station mode requires both Station code from and Station code to.")
        if bool(time_from.strip()) != bool(time_to.strip()):
            raise ValueError("Provide both Time from and Time to, or leave both blank.")
        if bool(station_from.strip()) != bool(station_to.strip()):
            raise ValueError("Provide both Station code from and Station code to, or leave both blank.")
        station_from_value = station_from.strip().upper()
        station_to_value = station_to.strip().upper()
        if mode == "station" or station_from_value or station_to_value:
            raw_meta = RtisAnalysisUpload(
                filename=filename, analysis_date="", train_type=train_type.strip(), train_no="",
                loco_no=resolved_loco, time_from="", time_to="", content=content,
                station_from="", station_to="",
            )
            raw_points, _ = _rtis_analysis_points(content, raw_meta)
            raw_codes = {str(point.get("station") or "").strip().upper() for point in raw_points if point.get("station")}
            if primary_content:
                primary_raw_meta = RtisAnalysisUpload(
                    filename=primary_filename, analysis_date="", train_type=train_type.strip(), train_no="",
                    loco_no=resolved_loco, time_from="", time_to="", content=primary_content,
                    station_from="", station_to="",
                )
                primary_raw_points, _ = _rtis_analysis_points(primary_content, primary_raw_meta)
                raw_codes.update(str(point.get("station") or "").strip().upper() for point in primary_raw_points if point.get("station"))
            if not raw_codes:
                raise ValueError("No station code has been found in the raw GPS file.")
            missing = [code for code in (station_from_value, station_to_value) if code not in raw_codes]
            if missing:
                raise ValueError(f"Station code not found in the raw GPS file: {', '.join(missing)}.")
        upload = RtisAnalysisUpload(
            filename=filename, analysis_date=resolved_date, train_type=train_type.strip(),
            train_no=train_no.strip() or primary_inferred.get("train_no") or inferred.get("train_no", ""),
            loco_no=resolved_loco, time_from=time_from.strip(), time_to=time_to.strip(), content=content,
            station_from=station_from_value, station_to=station_to_value,
        )
        session.add(upload)
        session.commit()
        if primary_content:
            session.add(RtisAnalysisPrimaryUpload(analysis_upload_id=upload.id or 0, filename=primary_filename, content=primary_content))
            session.commit()
        prune_rtis_analysis_history(session)
        notice = f"GPS analysis file saved: {filename}."
    except ValueError as exc:
        session.rollback()
        notice = f"Upload not saved: {exc}"
    finally:
        if gps_file:
            gps_file.file.close()
        if primary_file:
            primary_file.file.close()
    return RedirectResponse("/rtis/analysis?" + urlencode({"notice": notice}), status_code=303)


@router.post("/rtis/analysis/{upload_id}/delete")
def rtis_analysis_delete(upload_id: int, session: Session = Depends(get_session)):
    upload = session.get(RtisAnalysisUpload, upload_id)
    if upload is None:
        return RedirectResponse("/rtis/analysis?" + urlencode({"notice": "Analysis record not found."}), status_code=303)
    primary_uploads = session.exec(
        select(RtisAnalysisPrimaryUpload).where(RtisAnalysisPrimaryUpload.analysis_upload_id == upload_id)
    ).all()
    for primary_upload in primary_uploads:
        session.delete(primary_upload)
    session.delete(upload)
    session.commit()
    return RedirectResponse("/rtis/analysis?" + urlencode({"notice": f"Analysis record deleted: {upload.filename}."}), status_code=303)


def _rtis_analysis_points(content: bytes, upload: RtisAnalysisUpload) -> tuple[list[dict], str]:
    """Read the common SecondaryGPSData CSV columns used by RTIS exports."""
    try:
        if upload.filename.lower().endswith(".xlsx"):
            book = load_workbook(BytesIO(content), read_only=True, data_only=True)
            sheet = book.active
            rows = list(sheet.iter_rows(values_only=True))
            book.close()
            if not rows:
                raise ValueError("The GPS workbook is empty.")
            headers = [str(value or "").strip() for value in rows[0]]
            reader = (dict(zip(headers, row)) for row in rows[1:])
            fieldnames = headers
        else:
            text = content.decode("utf-8-sig", errors="replace")
            csv_reader = csv.DictReader(text.splitlines())
            fieldnames = csv_reader.fieldnames or []
            reader = csv_reader
    except Exception as exc:
        raise ValueError("Cannot read the GPS CSV or Excel file.") from exc
    if not fieldnames:
        raise ValueError("The GPS file has no header row.")
    fields = {str(field).strip().casefold(): field for field in fieldnames if field}
    required = ("logging time", "latitude", "longitude", "speed")
    if any(name not in fields for name in required):
        raise ValueError("GPS file must contain Logging Time, Latitude, Longitude and Speed columns.")
    points: list[dict] = []
    for row in reader:
        try:
            latitude = float(str(row.get(fields["latitude"]) or "").strip())
            longitude = float(str(row.get(fields["longitude"]) or "").strip())
            speed = float(str(row.get(fields["speed"]) or "0").strip() or 0)
        except (TypeError, ValueError):
            continue
        if not (-90 <= latitude <= 90 and -180 <= longitude <= 180):
            continue
        raw_timestamp = row.get(fields["logging time"])
        if isinstance(raw_timestamp, datetime):
            # Excel may display only date + HH:MM while retaining seconds in
            # the underlying serial value. Always serialize the full value.
            timestamp = raw_timestamp.strftime("%d-%m-%Y %H:%M:%S")
        else:
            timestamp = str(raw_timestamp or "").strip()
        parsed_timestamp = _parse_gps_timestamp(timestamp)
        if upload.analysis_date and parsed_timestamp is not None:
            if parsed_timestamp.date().isoformat() != upload.analysis_date:
                continue
        elif upload.analysis_date and not timestamp.startswith(upload.analysis_date):
            continue
        timestamp_time = parsed_timestamp.strftime("%H:%M:%S") if parsed_timestamp is not None else timestamp[11:16]
        if upload.time_from and timestamp_time < upload.time_from:
            continue
        if upload.time_to and timestamp_time > upload.time_to:
            continue
        station_field = fields.get("last/cur stationcode") or fields.get("station code")
        station = str(row.get(station_field) or "").strip().upper() if station_field else ""
        # GPS exports may append D/U to the three-letter station code
        # (for example BWND), while the FSD model stores BWN.
        if len(station) == 4 and station[-1] in {"D", "U"}:
            station = station[:3]
        points.append({"lat": latitude, "lon": longitude, "speed": round(speed, 2), "time": timestamp, "station": station})
    if not points:
        raise ValueError("No GPS points matched the selected filters.")
    return points, ""


def _parse_gps_timestamp(value: str) -> datetime | None:
    """Parse ISO and common railway exports such as DD-MM-YYYY HH:MM."""
    text = str(value or "").strip()
    for pattern in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%d-%m-%Y %H:%M:%S", "%d-%m-%Y %H:%M"):
        try:
            return datetime.strptime(text, pattern)
        except ValueError:
            continue
    return None


def _infer_gps_metadata(filename: str, content: bytes) -> dict[str, str]:
    """Infer date, loco and train number from common GPS export headers/file names."""
    result = {"analysis_date": "", "train_no": "", "loco_no": ""}
    name = Path(filename).stem
    date_match = re.search(r"20\d{2}[-_]\d{2}[-_]\d{2}", name)
    if date_match:
        result["analysis_date"] = date_match.group(0).replace("_", "-")
    try:
        first_line = content.decode("utf-8-sig", errors="replace").splitlines()[0]
        headers = [item.strip().casefold() for item in first_line.split(",")]
        for key, aliases in {
            "analysis_date": ("date", "event date", "train date"),
            "train_no": ("train no", "train number", "trainno"),
        }.items():
            for alias in aliases:
                if alias in headers:
                    index = headers.index(alias)
                    value = content.decode("utf-8-sig", errors="replace").splitlines()[1].split(",")[index].strip()
                    if value:
                        result[key] = value
                    break
    except (IndexError, UnicodeDecodeError):
        pass
    return result


@router.post("/rtis/analysis/run")
def rtis_analysis_run(request: Request, upload_id: int = Form(...), home_model_id: int = Form(0), session: Session = Depends(get_session)):
    upload = session.get(RtisAnalysisUpload, upload_id)
    if upload is None:
        raise HTTPException(404, "Analysis upload not found.")
    try:
        points, _ = _rtis_analysis_points(upload.content, upload)
    except ValueError as exc:
        # When no time/station range is supplied, a filename-inferred date may
        # differ from the timestamp format in the GPS export. Read the file
        # without that inferred date filter and let the FSD route bound it.
        if upload.time_from or upload.time_to:
            raise HTTPException(400, str(exc)) from exc
        relaxed_upload = RtisAnalysisUpload(
            filename=upload.filename,
            analysis_date="",
            train_type=upload.train_type,
            train_no=upload.train_no,
            loco_no=upload.loco_no,
            time_from="",
            time_to="",
            content=upload.content,
            station_from=upload.station_from,
            station_to=upload.station_to,
        )
        try:
            points, _ = _rtis_analysis_points(upload.content, relaxed_upload)
        except ValueError as relaxed_exc:
            raise HTTPException(400, str(relaxed_exc)) from relaxed_exc
    primary_upload = session.exec(
        select(RtisAnalysisPrimaryUpload).where(RtisAnalysisPrimaryUpload.analysis_upload_id == upload.id)
    ).first()
    if primary_upload:
        primary_meta = RtisAnalysisUpload(
            filename=primary_upload.filename,
            analysis_date=upload.analysis_date,
            train_type=upload.train_type,
            train_no=upload.train_no,
            loco_no=upload.loco_no,
            time_from=upload.time_from,
            time_to=upload.time_to,
            content=primary_upload.content,
            station_from=upload.station_from,
            station_to=upload.station_to,
        )
        try:
            points.extend(_rtis_analysis_points(primary_upload.content, primary_meta)[0])
        except ValueError:
            pass
    points.sort(key=lambda point: point.get("time", ""))
    home_model, mapping = selected_home_model(session, home_model_id)
    signals = []
    for value in mapping.values():
        for home in value.get("homes", []):
            signal_type = str(home.get("type") or "").strip()
            signal_direction = "UP" if value.get("event") == "J" else "DOWN"
            signal_label = " ".join(part for part in (signal_direction, str(value.get("station") or "").strip(), signal_type) if part) or value.get("label", "FSD Signal")
            signals.append({
                "station": value.get("station", ""), "event": value.get("event", ""),
                "label": signal_label, "type": signal_type, "line": home.get("line", ""),
                "lat": home.get("latitude"), "lon": home.get("longitude"),
            })
    if not signals:
        raise HTTPException(400, "Upload an FSD signal model before running analysis.")
    if not points:
        raise HTTPException(400, "No GPS points matched the selected date and time period.")

    # Limit the route to the selected FSD station span. With no time or station
    # filters, use the first and last FSD home signal as the default route span.
    signal_indices = []
    for signal in signals:
        if signal.get("lat") is None or signal.get("lon") is None:
            continue
        nearest_index = min(
            range(len(points)),
            key=lambda index: (points[index]["lat"] - signal["lat"]) ** 2
            + (points[index]["lon"] - signal["lon"]) ** 2,
        )
        signal_indices.append((signal, nearest_index))
    station_from = (upload.station_from or "").strip().upper()
    station_to = (upload.station_to or "").strip().upper()
    if station_from and station_to:
        # Prefer FSD signal coordinates for the route bounds. Some valid GPS
        # station codes have no Home/I-Home signal row in the FSD workbook, so
        # fall back to the station code carried by the GPS points for those
        # endpoints instead of rejecting the whole analysis.
        point_from_indices = [index for index, point in enumerate(points) if str(point.get("station") or "").strip().upper() == station_from]
        point_to_indices = [index for index, point in enumerate(points) if str(point.get("station") or "").strip().upper() == station_to]
        # The GPS station-code timestamps are authoritative for repeated
        # visits. FSD nearest-signal positions are only a fallback when the
        # raw GPS row does not carry a station code.
        from_indices = point_from_indices or [index for signal, index in signal_indices if str(signal.get("station") or "").strip().upper() == station_from]
        to_indices = point_to_indices or [index for signal, index in signal_indices if str(signal.get("station") or "").strip().upper() == station_to]
        if not from_indices or not to_indices:
            missing = [code for code, indices in ((station_from, from_indices), (station_to, to_indices)) if not indices]
            raise HTTPException(400, f"Station code not found in FSD model or GPS data: {', '.join(missing)}.")
        # A train may pass the From station more than once in a day. Select
        # the latest From occurrence that still has a following To occurrence
        # so a later requested leg (for example KOAA -> NDAE) is analysed.
        forward_pairs = []
        for from_index in sorted(from_indices):
            following_to = [index for index in to_indices if index > from_index]
            if following_to:
                forward_pairs.append((from_index, min(following_to)))
        if forward_pairs:
            start_index, end_index = forward_pairs[-1]
        else:
            # For a reverse leg, use the earliest From occurrence that has a
            # preceding To occurrence and reverse that selected slice below.
            reverse_pairs = []
            for from_index in sorted(from_indices, reverse=True):
                preceding_to = [index for index in to_indices if index < from_index]
                if preceding_to:
                    reverse_pairs.append((from_index, max(preceding_to)))
            if reverse_pairs:
                start_index, end_index = reverse_pairs[0]
            else:
                start_index, end_index = min(from_indices), min(to_indices)
        if start_index <= end_index:
            # Keep the selected leg through the first timestamp of the next
            # station.  Later GPS timestamps belong to a different leg and
            # should not be plotted for this station-code search.
            next_station_index = next(
                (index for index in range(end_index + 1, len(points))
                 if str(points[index].get('station') or '').strip().upper()
                 and str(points[index].get('station') or '').strip().upper() != station_to),
                None,
            )
            points = points[start_index:(next_station_index + 1 if next_station_index is not None else end_index + 1)]
        else:
            # Preserve the user's requested From → To order when the GPS file
            # is recorded in the opposite direction. Stop at the first
            # station encountered after From in the requested reverse order.
            previous_station_index = next(
                (index for index in range(start_index - 1, -1, -1)
                 if str(points[index].get('station') or '').strip().upper()
                 and str(points[index].get('station') or '').strip().upper() != station_from),
                end_index,
            )
            points = list(reversed(points[previous_station_index:start_index + 1]))
    elif not upload.time_from and not upload.time_to and signal_indices:
        start_index = min(index for _, index in signal_indices)
        end_index = max(index for _, index in signal_indices)
        points = points[start_index:end_index + 1]
    if not points:
        raise HTTPException(400, "No GPS points matched the selected route.")

    # Match each home signal to the nearest GPS point for its hover and chart details.
    matched_signals = []
    point_stations = {str(point.get("station") or "").strip().upper() for point in points if point.get("station")}
    for signal in signals:
        nearest = min(points, key=lambda point: (point["lat"] - signal["lat"]) ** 2 + (point["lon"] - signal["lon"]) ** 2)
        distance_squared = (nearest["lat"] - signal["lat"]) ** 2 + (nearest["lon"] - signal["lon"]) ** 2
        same_station = str(signal.get("station") or "").strip().upper() in point_stations
        if distance_squared <= 0.001 ** 2 or same_station:
            signal.update(speed=nearest["speed"], time=nearest["time"])
            matched_signals.append(signal)
    signals = matched_signals
    home_models = session.exec(select(RtisHomeModel).order_by(RtisHomeModel.id.desc())).all()
    return templates.TemplateResponse(request=request, name="rtis_analysis_result.html", context={
        "request": request,
        # Keep every GPS point for the map route. Downsampling here removes
        # the intermediate geometry between two timestamped readings.
        "active_page": "rtis_analysis", "upload": upload, "points": points,
        "signals": signals, "home_model": home_model, "home_models": home_models,
        "home_model_id": home_model.id if home_model else 0,
    })


@router.post("/rtis/home-model/upload")
def rtis_home_model_upload(home_file: UploadFile = File(...), division: str = Form("ALL"),
                           separate_model: str = Form(""), return_to: str = Form("rtis"),
                           session: Session = Depends(get_session)):
    if division not in (*DIVISIONS, "ALL"):
        raise HTTPException(400, "Invalid division.")
    try:
        content = home_file.file.read(MAX_BYTES + 1)
        model = save_home_model(session, home_file.filename or '', content, _rtis_ssts_geofences(), merge_existing=not bool(separate_model))
        mapped = f"{model.mapped_station_count} station mappings" if model.mapped_station_count else "SSTS station coordinates unavailable; distances will appear after a successful SSTS sync"
        params = {"division": division, "analysis": "passenger",
                  "notice": f"FSD home model saved as {'separate' if separate_model else 'merged'} model: {model.signal_count} signals, {mapped}."}
    except ValueError as exc:
        session.rollback()
        params = {"division": division, "analysis": "passenger", "notice": f"FSD home model not saved: {exc}"}
    finally:
        home_file.file.close()
    if return_to == "analysis":
        return RedirectResponse('/rtis/analysis?' + urlencode({"notice": params["notice"]}), status_code=303)
    return RedirectResponse('/rtis?' + urlencode(params), status_code=303)


@router.post("/rtis/home-model/convert")
def rtis_home_model_convert(home_file: UploadFile = File(...)):
    filename = (home_file.filename or "").replace("\\", "/").split("/")[-1]
    try:
        content = home_file.file.read(MAX_BYTES + 1)
        mapping, _ = parse_home_model(content, filename)
        # Keep the raw converter lossless.  The known bad UP Home cleanup is
        # applied when saving an active model, but must not remove non-Home
        # signals from a user's downloadable full-signal conversion.
        mapping, _ = _remove_nearby_duplicate_homes(mapping)
        enrich_home_model(mapping, _rtis_ssts_geofences())
        rows = []
        for value in mapping.values():
            for home in value.get("homes", []):
                rows.append([value["station"], "UP" if value["event"] == "J" else "DOWN", home.get("type", ""),
                             str(value.get("station_latitude", "")), str(value.get("station_longitude", "")),
                             str(home.get("latitude", "")), str(home.get("longitude", "")), home.get("line", ""),
                             str(home.get("distance_m", "")) if home.get("distance_m") is not None else ""])
        rows.sort(key=lambda row: (row[0], row[1], row[5], row[2], row[3], row[4]))
        headers = ("Station", "Direction", "Type", "Station Latitude", "Station Longitude", "Latitude", "Longitude", "Station DIRN", "Linear distance (m)")
        return Response(content=build_rtis_excel(headers, rows),
                        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        headers={"Content-Disposition": 'attachment; filename="RTIS_FSD_Signals_converted.xlsx"'})
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from None
    finally:
        home_file.file.close()


@router.get("/rtis/home-model.xlsx")
def rtis_home_model_excel(home_station: str = "", home_model_id: int = 0, mapped_only: int = 1, session: Session = Depends(get_session)):
    home_station = home_station.strip().upper()
    if len(home_station) > 100:
        raise HTTPException(400, "FSD station search must be 100 characters or fewer.")
    home_model, mapping = selected_home_model(session, home_model_id)
    if home_model is None:
        raise HTTPException(404, "No FSD home signal model has been uploaded.")
    rows = []
    for value in mapping.values():
        for home in value.get("homes", []):
            if home_station and home_station not in value["station"]:
                continue
            if mapped_only and (home.get("latitude") is None or home.get("longitude") is None):
                continue
            rows.append([value["station"], "UP" if value["event"] == "J" else "DOWN", home.get("type", ""),
                         str(value.get("station_latitude", "")), str(value.get("station_longitude", "")),
                         str(home.get("latitude", "")), str(home.get("longitude", "")), home.get("line", ""),
                         str(home.get("distance_m", "")) if home.get("distance_m") is not None else ""])
    rows.sort(key=lambda row: (row[0], row[1], row[5], row[2], row[3], row[4]))
    headers = ("Station", "Direction", "Type", "Station Latitude", "Station Longitude", "Latitude", "Longitude", "Station DIRN", "Linear distance (m)")
    filename = f"RTIS_FSD_Home_Signals_{home_station or 'all-stations'}.xlsx"
    return Response(content=build_rtis_excel(headers, rows),
                    media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f'attachment; filename="{filename}"'})


@router.post("/rtis/home-model/{model_id}/delete")
def rtis_home_model_delete(model_id: int, division: str = Form("ALL"), analysis: str = Form("passenger"),
                           session: Session = Depends(get_session)):
    if division not in (*DIVISIONS, "ALL") or analysis not in ANALYSIS_TYPES:
        raise HTTPException(400, "Invalid RTIS selection.")
    model = session.get(RtisHomeModel, model_id)
    if model is None:
        raise HTTPException(404, "FSD home signal model was not found.")
    filename = model.filename
    session.delete(model)
    session.commit()
    return RedirectResponse('/rtis?' + urlencode({"division": division, "analysis": analysis,
                                                   "notice": f"FSD home model deleted: {filename}."}), status_code=303)


@router.post("/rtis/train-model/upload")
def rtis_model_upload(model_file: UploadFile = File(...), division: str = Form("ALL"),
                      session: Session = Depends(get_session)):
    if division not in (*DIVISIONS, "ALL"):
        raise HTTPException(400, "Invalid division.")
    try:
        model = save_train_model(session, model_file.filename or '', model_file.file.read(MAX_BYTES + 1))
        params = {"division": division, "analysis": "passenger", "model_id": model.id,
                  "notice": f"Model saved: {model.eligible_rows} SDAH/KOAA rows, {model.train_count} train numbers. Model filter applied."}
    except ValueError as exc:
        session.rollback()
        params = {"division": division, "analysis": "passenger", "notice": f"Model not saved: {exc}"}
    finally:
        model_file.file.close()
    return RedirectResponse('/rtis?' + urlencode(params), status_code=303)


@router.post("/rtis/upload")
def rtis_upload(division: str = Form(...), files: list[UploadFile] = File(...),
                analysis: str = Form("passenger"),
                session: Session = Depends(get_session)):
    if division not in DIVISIONS or analysis not in ANALYSIS_TYPES:
        raise HTTPException(400, "Choose a valid division.")
    if len(files) > 10:
        raise HTTPException(400, "Upload at most 10 files at a time.")
    messages = []
    for file in files:
        filename = (file.filename or "workbook.xlsx").replace("\\", "/").split("/")[-1]
        try:
            message = import_rtis(session, filename, file.file.read(MAX_BYTES + 1), division)
            if message.startswith(("Saved", "Already uploaded")):
                message = f"Success: {filename} uploaded to {division}. {message}"
        except ValueError as exc:
            session.rollback()
            message = f"Not saved: {exc}"
        finally:
            file.file.close()
        messages.append(f"{filename}: {message}")
    return RedirectResponse("/rtis?" + urlencode({"division": "ALL", "analysis": analysis, "notice": " | ".join(messages)}), status_code=303)


@router.get("/rtis/uploads/{upload_id}/download")
def rtis_download(upload_id: int, session: Session = Depends(get_session)):
    upload = session.get(RtisUpload, upload_id)
    if upload is None:
        raise HTTPException(404, "Upload not found.")
    return Response(content=upload.content,
                    media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f'attachment; filename="RTIS_{upload.division}_{upload.id}.xlsx"'})


@router.post("/rtis/uploads/{upload_id}/delete")
def rtis_delete_upload(upload_id: int, division: str = Form("ALL"), analysis: str = Form("passenger"),
                       session: Session = Depends(get_session)):
    upload = session.get(RtisUpload, upload_id)
    if upload is None:
        raise HTTPException(404, "Upload not found.")
    deleted_events = session.exec(select(RtisEvent).where(RtisEvent.upload_id == upload_id)).all()
    for event in deleted_events:
        session.delete(event)
    filename = upload.filename
    upload_division = upload.division
    session.delete(upload)
    session.commit()
    return RedirectResponse("/rtis?" + urlencode({
        "division": division if division in (*DIVISIONS, "ALL") else upload_division,
        "analysis": analysis if analysis in ANALYSIS_TYPES else "passenger",
        "notice": f"Undone {filename}: {len(deleted_events):,} events removed.",
    }), status_code=303)


def _output_values(raw: str) -> list[str]:
    source = json.loads(raw)
    return [source.get(header, "") for header in HEADERS]


def output_rows(session: Session):
    """Read saved source fields in a stable order without loading workbook blobs."""
    sources = session.exec(select(RtisEvent.source).order_by(RtisEvent.id)
                           .execution_options(yield_per=1000))
    for raw in sources:
        yield _output_values(raw)


@router.get("/rtis/output")
def rtis_output(request: Request, page: int = 1, session: Session = Depends(get_session)):
    counts = dict(session.exec(select(RtisEvent.division, func.count())
                              .group_by(RtisEvent.division)).all())
    total = sum(counts.values())
    pages = max(1, (total + 99) // 100)
    page = min(max(1, page), pages)
    sources = session.exec(select(RtisEvent.source).order_by(RtisEvent.id)
                           .offset((page - 1) * 100).limit(100)).all()
    return templates.TemplateResponse(request=request, name="rtis_output.html", context={
        "active_page": "rtis", "headers": HEADERS, "divisions": DIVISIONS,
        "counts": counts, "total": total, "page": page, "pages": pages,
        "first_row": (page - 1) * 100 + 1 if total else 0,
        "last_row": min(page * 100, total),
        "rows": [_output_values(raw) for raw in sources],
    })


@router.get("/rtis/output.xlsx")
def rtis_output_excel(session: Session = Depends(get_session)):
    return Response(
        content=build_rtis_excel(HEADERS, output_rows(session)),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="rtis_merged_output.xlsx"'},
    )


@router.get("/rtis/output.pdf")
def rtis_output_pdf(session: Session = Depends(get_session)):
    return Response(
        content=build_rtis_pdf(HEADERS, output_rows(session)),
        media_type="application/pdf",
        headers={"Content-Disposition": 'attachment; filename="rtis_merged_output.pdf"'},
    )
