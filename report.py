"""Формирование трёхлистового Excel-отчёта."""

from __future__ import annotations

from datetime import datetime
from io import BytesIO
from typing import Any

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from calc import CalculationResult


_HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
_HEADER_FONT = Font(color="FFFFFF", bold=True)
_FILL_BY_STATUS = {
    "ДЕФИЦИТ": PatternFill("solid", fgColor="F4CCCC"),
    "НИЖЕ СТРАХОВОГО ЗАПАСА": PatternFill("solid", fgColor="FCE4D6"),
    "НОРМА": PatternFill("solid", fgColor="D9EAD3"),
}
_WARNING_FILL = PatternFill("solid", fgColor="FFF2CC")
_NUMBER_FORMAT = '#,##0.00;[Red]-#,##0.00;0.00'


def _detail_rows(result: CalculationResult) -> tuple[list[str], list[list[Any]]]:
    headers = [
        "Номенкл код", "Ед. изм.", "Производитель", "Поставщик",
        "Остаток (+карантин)", "Потребность всего", "К поставке",
        "Размещено и подтверждено", "Запас/Дефицит", "Нормативный страховой запас",
        "Лидтайм", "Статус", "ALERT",
    ]
    for product in result.analysis.products:
        headers.extend((
            f"Норма расхода — {product.name}",
            f"Дефицит в пересчёте на ГП — {product.name} (тыс. шт.)",
            f"Возможный выпуск — {product.name} (тыс. шт.)",
        ))
    headers.append("Ограничение")

    product_outputs = {item.product.name: item.possible_output for item in result.product_results}
    rows: list[list[Any]] = []
    for item in result.material_results:
        material = item.material
        restriction = ""
        if item.shared_shortage:
            restriction = "Дефицит учтён по нескольким продуктам"
        elif item.shortages_gp:
            restriction = "Дефицит учитывается для: " + ", ".join(item.shortages_gp)
        row: list[Any] = [
            material.name, material.unit, material.manufacturer, material.supplier,
            material.stock, material.total_requirement, material.to_supply,
            material.confirmed, item.balance, material.safety_stock, material.lead_time,
            item.status, "ALERT" if item.has_alert else "",
        ]
        for product in result.analysis.products:
            row.extend((
                item.rates.get(product.name),
                item.shortages_gp.get(product.name),
                product_outputs.get(product.name),
            ))
        row.append(restriction)
        rows.append(row)
    return headers, rows


def _style_header(sheet: Any, row_number: int) -> None:
    for cell in sheet[row_number]:
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    sheet.row_dimensions[row_number].height = 32


def _finish_sheet(sheet: Any, header_row: int, *, filter_table: bool = True) -> None:
    sheet.freeze_panes = f"A{header_row + 1}"
    if filter_table and sheet.max_row >= header_row:
        sheet.auto_filter.ref = (
            f"A{header_row}:{get_column_letter(sheet.max_column)}{sheet.max_row}"
        )
    for column in range(1, sheet.max_column + 1):
        width = 10
        for row in range(1, sheet.max_row + 1):
            value = sheet.cell(row, column).value
            if value is not None:
                width = max(width, min(len(str(value)) + 2, 55))
        sheet.column_dimensions[get_column_letter(column)].width = width
    for row in sheet.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)


def _write_summary(sheet: Any, result: CalculationResult) -> None:
    sheet["A1"] = "АНАЛИЗ ОБЕСПЕЧЕННОСТИ"
    sheet["A1"].font = Font(size=16, bold=True, color="1F1F1F")
    sheet["A2"], sheet["B2"] = "Период", result.analysis.period or "Не указан"
    sheet["A3"], sheet["B3"] = "Дата расчёта", result.analysis.calculation_date or "Не указана"
    sheet["A4"], sheet["B4"] = "Исходный файл", result.analysis.filename

    sheet["A6"] = "Выпуск по продуктам"
    sheet["A6"].font = Font(bold=True, size=12)
    product_headers = (
        "Продукт", "План (тыс. шт.)", "Возможный выпуск (тыс. шт.)",
        "Обеспеченность (%)", "Ограничивающие материалы",
    )
    for column, value in enumerate(product_headers, start=1):
        sheet.cell(7, column, value)
    _style_header(sheet, 7)
    for row_number, item in enumerate(result.product_results, start=8):
        sheet.cell(row_number, 1, item.product.name)
        sheet.cell(row_number, 2, item.plan)
        sheet.cell(row_number, 3, item.possible_output)
        sheet.cell(row_number, 5, item.limitations)
        for column in (2, 3):
            sheet.cell(row_number, column).number_format = _NUMBER_FORMAT
        sheet.cell(row_number, 4).number_format = "0.00%"
        sheet.cell(row_number, 4).value = (
            item.possible_output / item.plan if item.plan > 0 else 0
        )

    status_row = 8 + len(result.product_results) + 1
    sheet.cell(status_row, 1, "Материалы по статусам")
    sheet.cell(status_row, 1).font = Font(bold=True, size=12)
    for offset, (status, count) in enumerate(result.status_counts.items(), start=1):
        sheet.cell(status_row + offset, 1, status)
        sheet.cell(status_row + offset, 2, count)
        fill = _FILL_BY_STATUS[status]
        sheet.cell(status_row + offset, 1).fill = fill
        sheet.cell(status_row + offset, 2).fill = fill
    alert_count = sum(item.has_alert for item in result.material_results)
    sheet.cell(status_row + 4, 1, "Материалы с ALERT")
    sheet.cell(status_row + 4, 2, alert_count)

    top_row = status_row + 6
    sheet.cell(top_row, 1, "ТОП-5 дефицитов")
    sheet.cell(top_row, 1).font = Font(bold=True, size=12)
    top_headers = ("Материал", "Запас/Дефицит", "Ед. изм.", "Ограничивает продукты")
    for column, value in enumerate(top_headers, start=1):
        sheet.cell(top_row + 1, column, value)
    _style_header(sheet, top_row + 1)
    for row_number, item in enumerate(result.top_deficits, start=top_row + 2):
        sheet.cell(row_number, 1, item.material.name)
        sheet.cell(row_number, 2, item.balance).number_format = _NUMBER_FORMAT
        sheet.cell(row_number, 3, item.material.unit)
        sheet.cell(row_number, 4, ", ".join(item.shortages_gp))

    _finish_sheet(sheet, 7, filter_table=False)
    sheet.freeze_panes = "A8"


def _write_checks(sheet: Any, result: CalculationResult) -> None:
    headers = (
        "Проверка", "Объект", "Ожидаемое / пересчитанное",
        "Значение в файле / расчёт", "Разница", "Статус", "Комментарий",
    )
    for column, value in enumerate(headers, start=1):
        sheet.cell(1, column, value)
    _style_header(sheet, 1)
    for row_number, check in enumerate(result.checks, start=2):
        values = (
            check.category, check.reference, check.expected, check.actual,
            check.difference, check.status, check.message,
        )
        for column, value in enumerate(values, start=1):
            cell = sheet.cell(row_number, column, value)
            if column in (3, 4, 5) and value is not None:
                cell.number_format = _NUMBER_FORMAT
        if check.status in ("ПРОВЕРКА", "РУЧНАЯ ПРОВЕРКА"):
            for cell in sheet[row_number]:
                cell.fill = _WARNING_FILL
    _finish_sheet(sheet, 1)


def build_report(result: CalculationResult) -> BytesIO:
    """Создаёт Excel-отчёт полностью в памяти."""
    headers, rows = _detail_rows(result)
    detail_frame = pd.DataFrame(rows, columns=headers)
    buffer = BytesIO()
    detail_frame.to_excel(buffer, sheet_name="Детали", index=False, engine="openpyxl")
    buffer.seek(0)
    workbook = load_workbook(buffer)
    details = workbook["Детали"]
    _style_header(details, 1)
    for row_number, item in enumerate(result.material_results, start=2):
        fill = _FILL_BY_STATUS[item.status]
        for cell in details[row_number]:
            cell.fill = fill
            if isinstance(cell.value, (int, float)):
                cell.number_format = _NUMBER_FORMAT
        if item.has_alert:
            details.cell(row_number, 13).font = Font(bold=True, color="C00000")
    _finish_sheet(details, 1)

    summary = workbook.create_sheet("Сводка", 0)
    _write_summary(summary, result)
    checks = workbook.create_sheet("Проверка")
    _write_checks(checks, result)

    report_buffer = BytesIO()
    workbook.save(report_buffer)
    report_buffer.seek(0)
    workbook.close()
    return report_buffer


def report_filename() -> str:
    return f"Отчёт_обеспеченности_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
