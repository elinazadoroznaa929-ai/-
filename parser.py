"""Чтение и нормализация выгрузки ERP «АНАЛИЗ ОБЕСПЕЧЕННОСТИ»."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime
from io import BytesIO
import math
import re
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import InvalidFileException
from zipfile import BadZipFile


class WorkbookFormatError(ValueError):
    """Файл не соответствует ожидаемому формату выгрузки."""


@dataclass(slots=True)
class Product:
    name: str
    code: str
    plan: float
    consumption_column: int


@dataclass(slots=True)
class Material:
    name: str
    unit: str
    manufacturer: str
    supplier: str
    stock: float
    total_requirement: float
    to_supply: float
    confirmed: float
    stock_deficit_file: float | None
    safety_stock: float
    lead_time: str
    available_gp_file: float | None
    alert_values: list[str]
    consumption: dict[str, float]
    source_row: int


@dataclass(slots=True)
class AnalysisData:
    period: str
    calculation_date: str
    filename: str
    products: list[Product]
    materials: list[Material]
    headers: list[str] = field(default_factory=list)


def normalize_number(value: Any, default: float | None = None) -> float | None:
    """Преобразует числовую ячейку или текст с разделителями тысяч в float."""
    if value is None or isinstance(value, bool):
        return default
    if isinstance(value, (int, float)):
        number = float(value)
        return number if math.isfinite(number) else default

    text = str(value).strip().replace("\u00a0", "").replace("\u202f", "")
    text = text.replace(" ", "").replace("\u2212", "-")
    if not text:
        return default
    if text.startswith("(") and text.endswith(")"):
        text = f"-{text[1:-1]}"
    text = text.replace(",", "")
    if not re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)", text):
        return default
    try:
        number = float(text)
    except ValueError:
        return default
    return number if math.isfinite(number) else default


def normalize_date(value: Any) -> str:
    """Нормализует поддерживаемые даты к формату ДД.ММ.ГГГГ."""
    if isinstance(value, datetime):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, date):
        return value.strftime("%d.%m.%Y")
    text = str(value or "").strip()
    if not text:
        return ""

    for pattern in ("%m-%d-%y", "%m-%d-%Y", "%d/%m/%y", "%d/%m/%Y",
                    "%d.%m.%Y", "%d.%m.%y", "%Y-%m-%d"):
        try:
            return datetime.strptime(text, pattern).strftime("%d.%m.%Y")
        except ValueError:
            continue
    return ""


def _as_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _normalize_header(text: str) -> str:
    text = text.casefold().replace("ё", "е")
    return re.sub(r"[^a-zа-я0-9]+", "", text)


def _header_columns(sheet: Any) -> tuple[dict[int, str], list[str]]:
    """Объединяет уровни шапки и раскрывает значения объединённых ячеек."""
    merged_values: dict[tuple[int, int], Any] = {}
    for merged_range in sheet.merged_cells.ranges:
        anchor = sheet.cell(merged_range.min_row, merged_range.min_col).value
        for row in range(merged_range.min_row, merged_range.max_row + 1):
            for column in range(merged_range.min_col, merged_range.max_col + 1):
                merged_values[row, column] = anchor

    def value_at(row: int, column: int) -> Any:
        return merged_values.get((row, column), sheet.cell(row, column).value)

    headers: dict[int, str] = {}
    for column in range(1, sheet.max_column + 1):
        parts: list[str] = []
        for row in (3, 4):
            text = _as_text(value_at(row, column))
            if text and (not parts or text.casefold() != parts[-1].casefold()):
                parts.append(text)
        headers[column] = " / ".join(parts)

    found = [f"{get_column_letter(column)}: {header}"
             for column, header in headers.items() if header]
    return headers, found


def _find_column(
    headers: dict[int, str],
    matcher: Any,
    *,
    prefer_quantity: bool = False,
    exclude: Any = None,
) -> int | None:
    candidates: list[tuple[int, int]] = []
    for column, header in headers.items():
        normalized = _normalize_header(header)
        if not normalized or not matcher(normalized):
            continue
        if exclude is not None and exclude(normalized):
            continue
        child = _normalize_header(header.split(" / ")[-1])
        score = 0
        if prefer_quantity and ("колво" in child or "количество" in child):
            score += 10
        if prefer_quantity and any(word in child for word in ("дата", "комментарий")):
            score -= 10
        candidates.append((score, column))
    if not candidates:
        return None
    candidates.sort(key=lambda item: (-item[0], item[1]))
    return candidates[0][1]


def _parse_metadata(sheet: Any) -> tuple[str, str, str]:
    values = []
    for column in range(1, sheet.max_column + 1):
        value = sheet.cell(2, column).value
        if value is not None:
            text = _as_text(value)
            if text and text not in values:
                values.append(text)
    metadata = " ".join(values)

    date_pattern = re.compile(r"\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4}")
    found = date_pattern.findall(metadata)
    normalized = [normalize_date(item) for item in found]
    normalized = [item for item in normalized if item]
    period = ""
    calculation_date = ""
    if len(normalized) >= 2:
        period = f"с {normalized[0]} по {normalized[1]}"
    if len(normalized) >= 3:
        calculation_date = normalized[2]
    if not period and metadata:
        period = metadata
    return period, calculation_date, metadata


def _discover_products(sheet: Any) -> list[Product]:
    products: list[Product] = []
    for column in range(1, sheet.max_column + 1):
        plan = None
        for row in (3, 4):
            candidate = normalize_number(sheet.cell(row, column).value)
            if candidate is not None and candidate > 0:
                plan = candidate
                break
        if plan is None:
            continue

        name = _as_text(sheet.cell(2, column).value)
        code = _as_text(sheet.cell(1, column).value)
        if not name or not code:
            continue
        if re.search(r"\bпериод\b|\bна\s+\d", name, re.IGNORECASE):
            continue
        products.append(Product(name=name, code=code, plan=plan, consumption_column=column))
    return products


def _format_header_error(headers: list[str], missing: list[str]) -> str:
    visible_headers = "\n".join(headers) if headers else "(заголовки в строках 3–4 пусты)"
    return (
        "Не удалось распознать обязательные столбцы: "
        f"{', '.join(missing)}.\nНайденные заголовки:\n{visible_headers}\n"
        "Пришлите исходную выгрузку Excel «АНАЛИЗ ОБЕСПЕЧЕННОСТИ»."
    )


def parse_workbook(file_bytes: bytes, filename: str) -> AnalysisData:
    """Разбирает первый лист книги, не сохраняя исходный файл на диск."""
    try:
        workbook = load_workbook(BytesIO(file_bytes), data_only=True, read_only=False)
    except (BadZipFile, InvalidFileException, OSError, ValueError) as error:
        raise WorkbookFormatError(
            "Файл не является корректной книгой .xlsx или повреждён."
        ) from error

    try:
        if not workbook.worksheets:
            raise WorkbookFormatError("В Excel-файле нет листов.")
        sheet = workbook.worksheets[0]
        headers, found_headers = _header_columns(sheet)

        columns: dict[str, int | None] = {
            "material": _find_column(
                headers, lambda value: "номенклкод" in value
            ),
            "unit": _find_column(headers, lambda value: value == "едизм" or "едизм" in value),
            "manufacturer": _find_column(headers, lambda value: "производитель" in value),
            "supplier": _find_column(headers, lambda value: "поставщик" in value),
            "stock": _find_column(
                headers,
                lambda value: "остаток" in value,
                exclude=lambda value: "впересчете" in value,
            ),
            "requirement": _find_column(headers, lambda value: "потребностьвсего" in value),
            "confirmed": _find_column(
                headers,
                lambda value: "размещено" in value and "подтверждено" in value,
                prefer_quantity=True,
            ),
            "to_supply": _find_column(
                headers, lambda value: "кпоставке" in value, prefer_quantity=True
            ),
            "open_purchase": _find_column(headers, lambda value: "открытыйзаказ" in value),
            "invalid_qty": _find_column(
                headers,
                lambda value: "недействительнаяпартия" in value,
                prefer_quantity=True,
            ),
            "shipped": _find_column(
                headers,
                lambda value: "отгружено" in value and "тамож" in value,
                prefer_quantity=True,
            ),
            "balance": _find_column(headers, lambda value: "запасдефицит" in value),
            "safety": _find_column(headers, lambda value: "нормативныйстраховойзапас" in value),
            "lead_time": _find_column(headers, lambda value: "лидтайм" in value),
            "available_gp": _find_column(
                headers,
                lambda value: "впересчете" in value and "гп" in value and "сырьявналичии" in value,
            ),
        }
        missing = [
            label for key, label in (
                ("material", "Номенкл код"),
                ("stock", "Остаток (+карантин)"),
                ("requirement", "Потребность всего"),
                ("confirmed", "Размещено и подтверждено (Кол-во)"),
            )
            if columns[key] is None
        ]
        products = _discover_products(sheet)
        if not products:
            missing.append("имена и планы продуктов в строках 1–4")
        if missing:
            raise WorkbookFormatError(_format_header_error(found_headers, missing))

        alert_columns = []
        alert_terms = (
            "alert", "датаразмещениязаказа", "запрашиваемаядатапоставки",
            "ожидаемаядатапоступления",
        )
        for column, header in headers.items():
            normalized = _normalize_header(header)
            if any(term in normalized for term in alert_terms):
                alert_columns.append(column)

        period, calculation_date, _ = _parse_metadata(sheet)
        materials: list[Material] = []
        first_data_row = 5
        for row in range(first_data_row, sheet.max_row + 1):
            material_name = _as_text(sheet.cell(row, columns["material"]).value)
            if not material_name:
                continue

            def cell_number(key: str) -> float:
                column = columns[key]
                if column is None:
                    return 0.0
                return normalize_number(sheet.cell(row, column).value, 0.0) or 0.0

            balance_column = columns["balance"]
            balance_value = (
                normalize_number(sheet.cell(row, balance_column).value)
                if balance_column is not None else None
            )
            available_column = columns["available_gp"]
            available_value = (
                normalize_number(sheet.cell(row, available_column).value)
                if available_column is not None else None
            )
            unit_column = columns["unit"]
            manufacturer_column = columns["manufacturer"]
            supplier_column = columns["supplier"]
            lead_column = columns["lead_time"]

            alert_values = []
            for column in alert_columns:
                alert_value = sheet.cell(row, column).value
                alert_text = _as_text(alert_value)
                if not alert_text:
                    continue
                if isinstance(alert_value, (int, float)) and alert_value == 0:
                    continue
                alert_values.append(alert_text)
            consumption = {
                product.name: normalize_number(
                    sheet.cell(row, product.consumption_column).value, 0.0
                ) or 0.0
                for product in products
            }
            materials.append(Material(
                name=material_name,
                unit=_as_text(sheet.cell(row, unit_column).value) if unit_column else "",
                manufacturer=_as_text(sheet.cell(row, manufacturer_column).value)
                if manufacturer_column else "",
                supplier=_as_text(sheet.cell(row, supplier_column).value)
                if supplier_column else "",
                stock=cell_number("stock"),
                total_requirement=cell_number("requirement"),
                to_supply=cell_number("to_supply"),
                confirmed=cell_number("confirmed"),
                stock_deficit_file=balance_value,
                safety_stock=cell_number("safety"),
                lead_time=_as_text(sheet.cell(row, lead_column).value) if lead_column else "",
                available_gp_file=available_value,
                alert_values=alert_values,
                consumption=consumption,
                source_row=row,
            ))
        if not materials:
            raise WorkbookFormatError(
                "В первом листе не найдено ни одной строки с заполненным «Номенкл код»."
            )
        return AnalysisData(
            period=period,
            calculation_date=calculation_date,
            filename=filename,
            products=products,
            materials=materials,
            headers=found_headers,
        )
    finally:
        workbook.close()
