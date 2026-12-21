"""Read tabular payroll exports and write a validated, common workbook.

All code in this package is a new implementation. No SGK Panel source, customer
data, proprietary payroll templates, or government reference datasets are copied.
"""

from __future__ import annotations

import csv
import math
import os
import re
import tempfile
import unicodedata
import zipfile
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

# Require protection before openpyxl is imported. Do not silently fall back to
# an XML parser without entity protection.
import defusedxml  # noqa: F401
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

MAX_FILE_BYTES = 10 * 1024 * 1024
MAX_EXPANDED_BYTES = 80 * 1024 * 1024
MAX_ROWS = 50_000
MAX_COLUMNS = 100
MAX_TEXT = 32_000
MAX_AMOUNT = Decimal("9999999999.99")

FIELDS = ("employee_id", "full_name", "period", "gross_pay", "net_pay", "paid_days")
ALIASES = {
    "employee_id": ["employee_id", "personel no", "personel numarası", "sicil", "sicil no", "sicil numarası"],
    "full_name": ["full_name", "ad soyad", "adı soyadı", "personel adı", "çalışan adı"],
    "period": ["period", "dönem", "bordro dönemi", "yıl ay"],
    "gross_pay": ["gross_pay", "brüt", "brüt ücret", "brüt kazanç", "toplam brüt"],
    "net_pay": ["net_pay", "net", "net ücret", "net ödenecek", "ödenecek net"],
    "paid_days": ["paid_days", "gün", "gün sayısı", "çalışma günü", "ücret günü"],
}


class ConversionError(ValueError):
    """A structural input error. Messages deliberately exclude cell values."""


@dataclass(frozen=True)
class ConversionResult:
    input_rows: int
    valid_rows: int
    rejected_rows: int
    issue_count: int
    output_path: Path


def normalize_header(value: Any) -> str:
    text = str(value or "").strip().replace("İ", "i").replace("ı", "i").lower()
    text = unicodedata.normalize("NFKD", text)
    text = "".join(c for c in text if not unicodedata.combining(c))
    return re.sub(r"[^a-z0-9]", "", text)


def parse_money(value: Any, locale: str = "tr") -> Decimal | None:
    """Exact cents, explicit locale, no inferred separators or silent rounding."""
    if locale not in ("tr", "en"):
        raise ValueError("Para biçimi tr veya en olmalı.")
    if value is None or (isinstance(value, str) and not value.strip()):
        return None
    if isinstance(value, bool):
        raise ValueError("Tutar sayısal olmalı.")
    if isinstance(value, (int, float, Decimal)):
        if isinstance(value, float) and not math.isfinite(value):
            raise ValueError("Tutar sonlu olmalı.")
        text = str(value)
    elif isinstance(value, str):
        text = value.strip().replace("\u00a0", " ")
        text = re.sub(r"^(?:₺|TRY|TL)\s*", "", text, flags=re.I)
        text = re.sub(r"\s*(?:₺|TRY|TL)$", "", text, flags=re.I)
        group, decimal = (".", ",") if locale == "tr" else (",", ".")
        pattern = rf"-?(?:[0-9]+|[0-9]{{1,3}}(?:{re.escape(group)}[0-9]{{3}})+)(?:{re.escape(decimal)}[0-9]{{1,2}})?"
        if not re.fullmatch(pattern, text):
            raise ValueError("Tutar seçilen para biçimine uymuyor; en fazla iki ondalık kullanın.")
        text = text.replace(group, "").replace(decimal, ".")
    else:
        raise ValueError("Tutar sayısal olmalı.")
    try:
        amount = Decimal(text)
        if not amount.is_finite() or abs(amount) > MAX_AMOUNT:
            raise ValueError("Tutar desteklenen aralıkta değil.")
        cents = amount.quantize(Decimal("0.01"))
        if cents != amount:
            raise ValueError("Tutar en fazla iki ondalık içermeli; yuvarlama yapılmadı.")
        return cents
    except InvalidOperation:
        raise ValueError("Tutar okunamadı.") from None


def parse_period(value: Any) -> str:
    if isinstance(value, (datetime, date)):
        return value.strftime("%Y-%m")
    text = str(value or "").strip()
    match = re.fullmatch(r"([0-9]{4})[-/]([0-9]{2})", text)
    if match:
        year, month = map(int, match.groups())
    else:
        match = re.fullmatch(r"([0-9]{2})[./]([0-9]{4})", text)
        if not match:
            raise ValueError("Dönem YYYY-AA, YYYY/AA, AA.YYYY veya AA/YYYY olmalı.")
        month, year = map(int, match.groups())
    if not (1900 <= year <= 9999 and 1 <= month <= 12):
        raise ValueError("Dönem geçerli bir yıl ve ay içermeli.")
    return f"{year:04d}-{month:02d}"


def _validate_archive(path: Path) -> None:
    try:
        with zipfile.ZipFile(path) as archive:
            entries = archive.infolist()
            if len(entries) > 2_000 or sum(e.file_size for e in entries) > MAX_EXPANDED_BYTES:
                raise ConversionError("Excel dosyası açılmış boyut sınırını aşıyor.")
            if any(e.flag_bits & 1 for e in entries):
                raise ConversionError("Şifreli Excel dosyası desteklenmiyor.")
    except zipfile.BadZipFile:
        raise ConversionError("Geçerli bir .xlsx dosyası seçin.") from None


def _read(path: Path, sheet: str | None, encoding: str, delimiter: str | None) -> list[list[Any]]:
    if path.stat().st_size > MAX_FILE_BYTES:
        raise ConversionError("Girdi dosyası 10 MiB sınırını aşıyor.")
    if path.suffix.lower() == ".csv":
        with path.open("r", encoding=encoding, newline="") as stream:
            sample = stream.read(16_384)
            stream.seek(0)
            if delimiter is None:
                try:
                    delimiter = csv.Sniffer().sniff(sample, delimiters=",;\t").delimiter
                except csv.Error:
                    raise ConversionError("CSV ayıracı bulunamadı; --delimiter ile belirtin.") from None
            rows = []
            for row in csv.reader(stream, delimiter=delimiter, strict=True):
                if len(row) > MAX_COLUMNS or len(rows) >= MAX_ROWS + 100:
                    raise ConversionError("Girdi satır/sütun sınırını aşıyor.")
                rows.append(row)
            return rows
    if path.suffix.lower() != ".xlsx":
        raise ConversionError("Yalnızca .xlsx ve .csv desteklenir; .xls, .xlsm ve PDF desteklenmez.")
    _validate_archive(path)
    workbook = load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        if sheet is not None and sheet not in workbook.sheetnames:
            raise ConversionError("Seçilen Excel sayfası bulunamadı.")
        ws = workbook[sheet] if sheet is not None else workbook.worksheets[0]
        if (ws.max_row or 0) > MAX_ROWS + 100 or (ws.max_column or 0) > MAX_COLUMNS:
            raise ConversionError("Girdi satır/sütun sınırını aşıyor.")
        rows = []
        for cells in ws.iter_rows():
            if len(rows) >= MAX_ROWS + 100 or len(cells) > MAX_COLUMNS:
                raise ConversionError("Girdi satır/sütun sınırını aşıyor.")
            # Formula expressions stay visible to validation; never use stale caches.
            rows.append([c.value for c in cells])
        return rows
    finally:
        workbook.close()


def _map_columns(headers: list[Any], mapping: dict[str, str] | None, default_period: str | None) -> dict[str, int]:
    normalized = [normalize_header(h) for h in headers]
    mapping = {} if mapping is None else mapping
    if not isinstance(mapping, dict) or any(k not in FIELDS or not isinstance(v, str) for k, v in mapping.items()):
        raise ConversionError("Eşleme, standart alan adlarını kaynak sütun başlıklarına bağlayan bir JSON nesnesi olmalı.")
    found = {}
    for field in FIELDS:
        names = [mapping[field]] if field in mapping else ALIASES[field]
        names = {normalize_header(n) for n in names}
        matches = [i for i, name in enumerate(normalized) if name and name in names]
        if len(matches) > 1:
            raise ConversionError(f"{field}: birden fazla kaynak sütun eşleşti; açık eşleme kullanın.")
        if field in mapping and not matches:
            raise ConversionError(f"{field}: eşlemede belirtilen kaynak sütun bulunamadı.")
        if matches:
            found[field] = matches[0]
    if len(set(found.values())) != len(found):
        raise ConversionError("Bir kaynak sütun birden fazla hedef alana bağlanamaz.")
    required = ["employee_id", "full_name"] + ([] if default_period else ["period"])
    missing = [f for f in required if f not in found]
    if missing:
        raise ConversionError("Zorunlu sütunlar eksik: " + ", ".join(missing))
    if "gross_pay" not in found and "net_pay" not in found:
        raise ConversionError("gross_pay veya net_pay sütunlarından en az biri gerekli.")
    return found


def _identifier(value: Any) -> str:
    if isinstance(value, bool) or value is None:
        raise ValueError("Personel numarası zorunlu.")
    if isinstance(value, (int, float)):
        # Numeric spreadsheet IDs cannot prove that leading zeroes survived.
        raise ValueError("Personel numarası kaynak dosyada metin olmalı; kaybolan sıfırlar tahmin edilmez.")
    text = str(value).strip()
    if not text:
        raise ValueError("Personel numarası zorunlu.")
    return text


def _style(ws, widths: list[int]) -> None:
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for cell in ws[1]:
        cell.fill = PatternFill("solid", fgColor="24364B")
        cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.font = Font(name="Arial", size=10)
            cell.alignment = Alignment(vertical="center", wrap_text=ws.title == "Hatalar")
            if isinstance(cell.value, str):
                # Explicit text prevents formulas, including malicious CSV values.
                cell.data_type = "s"
        ws.row_dimensions[row[0].row].height = 32 if ws.title == "Hatalar" else 22


def _write(path: Path, records: list[dict], issues: list[tuple], counts: list[tuple], overwrite: bool) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Bordro"
    ws.append(list(FIELDS))
    for record in records:
        ws.append([record.get(f) for f in FIELDS])
    for row in ws.iter_rows(min_row=2):
        row[0].number_format = "@"
        for cell in row[3:5]:
            cell.number_format = '#,##0.00;[Red](#,##0.00)'
        row[5].number_format = "0"
    _style(ws, [20, 30, 16, 20, 20, 16])
    errors = wb.create_sheet("Hatalar")
    errors.append(["Kaynak satır", "Alan", "Hata kodu", "Açıklama"])
    for issue in issues:
        errors.append(issue)
    _style(errors, [16, 20, 24, 90])
    summary = wb.create_sheet("Ozet")
    summary.append(["Ölçüm", "Değer"])
    for count in counts:
        summary.append(count)
    _style(summary, [40, 75])
    handle, temporary = tempfile.mkstemp(dir=path.parent, suffix=".xlsx")
    os.close(handle)
    try:
        wb.save(temporary)
        wb.close()
        if overwrite:
            os.replace(temporary, path)
        else:
            # Exclusive creation prevents an accidental overwrite, even if a
            # competing process created the destination during conversion.
            with path.open("xb") as output, open(temporary, "rb") as source:
                while chunk := source.read(1024 * 1024):
                    output.write(chunk)
    finally:
        Path(temporary).unlink(missing_ok=True)


def convert(
    input_path: str | Path,
    output_path: str | Path,
    *,
    sheet: str | None = None,
    header_row: int = 1,
    period: str | None = None,
    money_locale: str = "tr",
    mapping: dict[str, str] | None = None,
    encoding: str = "utf-8-sig",
    delimiter: str | None = None,
    overwrite: bool = False,
) -> ConversionResult:
    """Invalid rows are excluded and reported; missing amounts stay blank.

    Output is a generic interchange schema, not an official SGK upload file.
    All occurrences of a duplicate (employee_id, period) are rejected.
    """
    source, target = Path(input_path).resolve(), Path(output_path).resolve()
    if source == target:
        raise ConversionError("Kaynak dosyanın üstüne yazılamaz.")
    if target.suffix.lower() != ".xlsx":
        raise ConversionError("Çıktı uzantısı .xlsx olmalı.")
    if target.exists() and not overwrite:
        raise ConversionError("Çıktı zaten var; başka ad seçin veya --overwrite kullanın.")
    if not target.parent.is_dir():
        raise ConversionError("Çıktı klasörü bulunamadı.")
    if isinstance(header_row, bool) or not isinstance(header_row, int) or not 1 <= header_row <= 100:
        raise ConversionError("Başlık satırı 1–100 arasında olmalı.")
    if money_locale not in ("tr", "en"):
        raise ConversionError("Para biçimi tr veya en olmalı.")
    if delimiter is not None and delimiter not in (",", ";", "\t"):
        raise ConversionError("CSV ayıracı virgül, noktalı virgül veya sekme olmalı.")
    default_period = parse_period(period) if period is not None else None
    rows = _read(source, sheet, encoding, delimiter)
    if len(rows) < header_row:
        raise ConversionError("Başlık satırı bulunamadı.")
    columns = _map_columns(rows[header_row - 1], mapping, default_period)
    candidates, issues = [], []
    input_rows = 0
    rejected: set[int] = set()
    keys: dict[tuple[str, str], list[int]] = {}
    for row_number, values in enumerate(rows[header_row:], header_row + 1):
        if all(v is None or (isinstance(v, str) and not v.strip()) for v in values):
            continue
        input_rows += 1
        if input_rows > MAX_ROWS:
            raise ConversionError("En fazla 50.000 veri satırı desteklenir.")
        raw = {field: values[i] if i < len(values) else None for field, i in columns.items()}
        record = {}
        def issue(field: str, code: str, message: str) -> None:
            issues.append((row_number, field, code, message))
            rejected.add(row_number)
        for field, value in raw.items():
            if isinstance(value, str) and (len(value) > MAX_TEXT or any(ord(c) < 32 and c not in "\t\n\r" for c in value)):
                issue(field, "INVALID_TEXT", "Metin çok uzun veya desteklenmeyen kontrol karakteri içeriyor.")
            if isinstance(value, str) and value.lstrip().startswith("="):
                issue(field, "FORMULA", "Formül kabul edilmez; kaynaktan hesaplanmış değerleri dışa aktarın.")
        unsafe_fields = {field for field, value in raw.items()
                         if isinstance(value, str) and
                         (len(value) > MAX_TEXT or value.lstrip().startswith("=") or
                          any(ord(c) < 32 and c not in "\t\n\r" for c in value))}
        for field in ("employee_id", "full_name", "period", "gross_pay", "net_pay", "paid_days"):
            if field in unsafe_fields:
                continue
            value = raw.get(field)
            try:
                if field == "employee_id":
                    record[field] = _identifier(value)
                elif field == "full_name":
                    if not isinstance(value, str) or not value.strip():
                        raise ValueError("Ad soyad metin olarak zorunlu.")
                    record[field] = value.strip()
                elif field == "period":
                    record[field] = parse_period(default_period if value is None or str(value).strip() == "" else value)
                elif field in ("gross_pay", "net_pay"):
                    record[field] = parse_money(value, money_locale)
                elif value is None or str(value).strip() == "":
                    record[field] = None
                elif isinstance(value, bool) or not re.fullmatch(r"[0-9]{1,2}(?:\.0)?", str(value).strip()):
                    raise ValueError("Gün tam sayı olmalı.")
                else:
                    days = int(Decimal(str(value)))
                    if not 0 <= days <= 31:
                        raise ValueError("Bu genel şablonda gün 0–31 aralığında olmalı.")
                    record[field] = days
            except ValueError as error:
                issue(field, "INVALID_VALUE", str(error))
        if "gross_pay" in record and "net_pay" in record and record["gross_pay"] is None and record["net_pay"] is None:
            issue("gross_pay/net_pay", "MISSING_AMOUNT", "Brüt veya net tutardan en az biri gerekli.")
        # Track valid keys even when another field is invalid, so a conflicting
        # row cannot slip through as a seemingly unique employee-period record.
        if "employee_id" in record and "period" in record:
            key = (record["employee_id"], record["period"])
            keys.setdefault(key, []).append(row_number)
        candidates.append((row_number, record))
    for occurrences in keys.values():
        if len(occurrences) > 1:
            for number in occurrences:
                issues.append((number, "employee_id/period", "DUPLICATE", "Aynı personel ve dönem birden fazla satırda var; bütün tekrarlar dışlandı."))
                rejected.add(number)
    records = [r for number, r in candidates if number not in rejected]
    issues.sort(key=lambda item: (item[0], item[1], item[2]))
    counts = [
        ("Girdi satırı", input_rows), ("Aktarılan satır", len(records)),
        ("Dışlanan satır", len(rejected)), ("Hata sayısı", len(issues)),
        ("Para biçimi", money_locale),
        ("Şema", "bordro-bridge/v1"),
        ("Kapsam", "Genel bordro aktarım şablonu; resmî SGK yükleme biçimi değildir."),
    ]
    _write(target, records, issues, counts, overwrite)
    return ConversionResult(input_rows, len(records), len(rejected), len(issues), target)
