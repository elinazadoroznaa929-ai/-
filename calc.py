"""Расчёт обеспеченности материалов и потенциального выпуска продукции."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Mapping

from parser import AnalysisData, Material, Product


BALANCE_TOLERANCE = 0.01
REFERENCE_TOLERANCE = 0.01


@dataclass(slots=True)
class Check:
    category: str
    reference: str
    expected: float | None
    actual: float | None
    difference: float | None
    status: str
    message: str


@dataclass(slots=True)
class MaterialCalculation:
    material: Material
    balance: float
    recalculated_balance: float
    balance_difference: float | None
    status: str
    has_alert: bool
    rates: dict[str, float | None]
    shortages_gp: dict[str, float]
    available_gp_calculated: float | None
    available_gp_difference: float | None
    shared_shortage: bool = False


@dataclass(slots=True)
class Shortage:
    material_name: str
    material_deficit: float
    unit: str
    production_shortage: float


@dataclass(slots=True)
class ProductCalculation:
    product: Product
    plan: float
    possible_output: float
    shortages: list[Shortage]

    @property
    def main_limiter(self) -> Shortage | None:
        return self.shortages[0] if self.shortages else None

    @property
    def limitations(self) -> str:
        if not self.shortages:
            return "Нет дефицитных материалов"
        parts = []
        for shortage in self.shortages:
            unit = f" {shortage.unit}" if shortage.unit else ""
            parts.append(
                f"{shortage.material_name} — дефицит "
                f"{format_number(shortage.material_deficit)}{unit}. "
                f"На выпуск {format_number(shortage.production_shortage * 1000)} шт. ГП"
            )
        return "; ".join(parts)


@dataclass(slots=True)
class CalculationResult:
    analysis: AnalysisData
    material_results: list[MaterialCalculation]
    product_results: list[ProductCalculation]
    checks: list[Check]

    @property
    def status_counts(self) -> dict[str, int]:
        statuses = ("ДЕФИЦИТ", "НИЖЕ СТРАХОВОГО ЗАПАСА", "НОРМА")
        counts = {status: 0 for status in statuses}
        for item in self.material_results:
            counts[item.status] += 1
        return counts

    @property
    def top_deficits(self) -> list[MaterialCalculation]:
        return sorted(
            (item for item in self.material_results if item.balance < 0),
            key=lambda item: item.balance,
        )[:5]


def format_number(value: float, decimals: int = 0) -> str:
    """Форматирует число с пробелами между тысячами для русской сводки."""
    formatted = f"{value:,.{decimals}f}"
    return formatted.replace(",", " ").replace(".", ",")


def _available_gp(material: Material, products: list[Product], plans: Mapping[str, float]) -> float | None:
    consumers = [
        product for product in products
        if material.consumption.get(product.name, 0.0) > 0
        and plans.get(product.name, 0.0) > 0
    ]
    if not consumers:
        return None
    total_consumption = sum(material.consumption.get(product.name, 0.0) for product in consumers)
    total_plan = sum(plans[product.name] for product in consumers)
    if total_consumption <= 0 or total_plan <= 0:
        return None
    return material.stock / (total_consumption / total_plan)


def calculate(
    analysis: AnalysisData,
    plan_overrides: Mapping[str, float] | None = None,
) -> CalculationResult:
    """Пересчитывает баланс, дефициты и возможный выпуск для каждого продукта."""
    overrides = plan_overrides or {}
    plans = {
        product.name: overrides.get(product.name, product.plan)
        for product in analysis.products
    }
    calculations: list[MaterialCalculation] = []
    checks: list[Check] = []

    for material in analysis.materials:
        recalculated = material.stock + material.confirmed - material.total_requirement
        if material.stock_deficit_file is None:
            balance = recalculated
            balance_difference = None
            balance_status = "ПЕРЕСЧИТАНО"
            balance_message = "Значение в файле пусто; использован пересчёт."
        else:
            balance = material.stock_deficit_file
            balance_difference = material.stock_deficit_file - recalculated
            balance_status = (
                "OK" if abs(balance_difference) <= BALANCE_TOLERANCE else "ПРОВЕРКА"
            )
            balance_message = (
                "Значение из файла использовано."
                if balance_status == "OK"
                else "Значение из файла отличается от пересчёта; приоритет оставлен файлу."
            )
        checks.append(Check(
            category="Запас/Дефицит",
            reference=f"{material.name} (строка {material.source_row})",
            expected=recalculated,
            actual=material.stock_deficit_file,
            difference=balance_difference,
            status=balance_status,
            message=balance_message,
        ))

        if balance < 0:
            status = "ДЕФИЦИТ"
        elif balance < material.safety_stock:
            status = "НИЖЕ СТРАХОВОГО ЗАПАСА"
        else:
            status = "НОРМА"

        rates: dict[str, float | None] = {}
        shortages: dict[str, float] = {}
        for product in analysis.products:
            consumption = material.consumption.get(product.name, 0.0)
            plan = plans[product.name]
            rate = consumption / plan if consumption > 0 and plan > 0 else None
            rates[product.name] = rate
            if balance < 0 and rate is not None and rate > 0:
                shortages[product.name] = abs(balance) / rate

        available_gp = _available_gp(material, analysis.products, plans)
        if material.available_gp_file is None:
            available_diff = None
            if available_gp is None:
                available_status = "НЕТ ДАННЫХ"
                available_message = "Нет потребляющих продуктов с положительным планом."
            else:
                available_status = "ПУСТО В ФАЙЛЕ"
                available_message = "Значение рассчитано; исходное значение не заполнено."
        elif available_gp is None:
            available_diff = None
            available_status = "РУЧНАЯ ПРОВЕРКА"
            available_message = "Невозможно рассчитать без положительной нормы расхода."
        else:
            available_diff = material.available_gp_file - available_gp
            available_status = (
                "OK" if abs(available_diff) <= BALANCE_TOLERANCE else "ПРОВЕРКА"
            )
            available_message = (
                "Значение соответствует расчёту."
                if available_status == "OK"
                else "Значение «В пересчёте на ГП сырья в наличии» расходится с расчётом."
            )
        checks.append(Check(
            category="В пересчёте на ГП сырья в наличии",
            reference=f"{material.name} (строка {material.source_row})",
            expected=available_gp,
            actual=material.available_gp_file,
            difference=available_diff,
            status=available_status,
            message=available_message,
        ))

        calculations.append(MaterialCalculation(
            material=material,
            balance=balance,
            recalculated_balance=recalculated,
            balance_difference=balance_difference,
            status=status,
            has_alert=bool(material.alert_values),
            rates=rates,
            shortages_gp=shortages,
            available_gp_calculated=available_gp,
            available_gp_difference=available_diff,
        ))

    for item in calculations:
        item.shared_shortage = len(item.shortages_gp) > 1

    product_results: list[ProductCalculation] = []
    for product in analysis.products:
        product_plan = plans[product.name]
        shortages = [
            Shortage(
                material_name=item.material.name,
                material_deficit=abs(item.balance),
                unit=item.material.unit,
                production_shortage=item.shortages_gp[product.name],
            )
            for item in calculations
            if product.name in item.shortages_gp
        ]
        shortages.sort(key=lambda item: item.production_shortage, reverse=True)
        max_shortage = shortages[0].production_shortage if shortages else 0.0
        product_results.append(ProductCalculation(
            product=product,
            plan=product_plan,
            possible_output=max(0.0, product_plan - max_shortage),
            shortages=shortages,
        ))

    material43 = next(
        (item for item in calculations if item.material.name.casefold() == "материал43"),
        None,
    )
    product01 = next(
        (item for item in product_results if item.product.name.casefold() == "продукт01"),
        None,
    )
    reference_material = material43
    if reference_material is None or product01 is None:
        checks.append(Check(
            category="Контрольная точка",
            reference="Материал43 / Продукт01: норма 1010.133333",
            expected=1010.133333,
            actual=None,
            difference=None,
            status="НЕТ ДАННЫХ",
            message="В исходных данных нет Материал43 или Продукт01.",
        ))
        checks.append(Check(
            category="Контрольная точка",
            reference="Материал43 / Продукт01: дефицит 2.16506 тыс. шт.",
            expected=2.16506,
            actual=None,
            difference=None,
            status="НЕТ ДАННЫХ",
            message="В исходных данных нет Материал43 или Продукт01.",
        ))
    else:
        actual_rate = reference_material.rates.get("Продукт01")
        checks.append(_reference_check(
            "Контрольная точка",
            "Материал43 / Продукт01: норма 1010.133333",
            1010.133333,
            actual_rate,
            "Норма расхода = расход материала / план продукта.",
        ))
        actual_shortage = reference_material.shortages_gp.get("Продукт01")
        checks.append(_reference_check(
            "Контрольная точка",
            "Материал43 / Продукт01: дефицит 2.16506 тыс. шт.",
            2.16506,
            actual_shortage,
            "Дефицит ГП = абсолютный дефицит материала / норма расхода.",
        ))

    actual_output = product01.possible_output if product01 else None
    output_check = _reference_check(
        "Контрольная точка",
        "Продукт01: возможный выпуск 42.83493928 тыс. шт.",
        42.83493928,
        actual_output,
        "Проверено без подгонки результата.",
    )
    if actual_output is not None and abs(actual_output - 42.83493928) > REFERENCE_TOLERANCE:
        breakdown = "; ".join(
            f"{shortage.material_name}: {format_number(shortage.production_shortage, 5)} тыс. шт"
            for shortage in product01.shortages
        ) or "дефицитных материалов не найдено"
        output_check.message = (
            f"Расхождение; требуется ручная проверка. Дефициты по материалам: {breakdown}."
        )
    checks.append(output_check)

    return CalculationResult(
        analysis=analysis,
        material_results=calculations,
        product_results=product_results,
        checks=checks,
    )


def _reference_check(
    category: str,
    reference: str,
    expected: float,
    actual: float | None,
    message: str,
) -> Check:
    if actual is None:
        return Check(
            category, reference, expected, None, None, "НЕТ ДАННЫХ",
            "Не удалось рассчитать контрольную точку.",
        )
    difference = actual - expected
    status = "OK" if abs(difference) <= REFERENCE_TOLERANCE else "РУЧНАЯ ПРОВЕРКА"
    return Check(category, reference, expected, actual, difference, status, message)


def make_chat_summary(result: CalculationResult) -> str:
    """Формирует краткую сводку без HTML/Markdown-разметки."""
    counts = result.status_counts
    lines = [
        f"Период: {result.analysis.period or 'не указан'}",
        f"Всего материалов: {len(result.material_results)}",
        f"В дефиците: {counts['ДЕФИЦИТ']} / "
        f"ниже страхового запаса: {counts['НИЖЕ СТРАХОВОГО ЗАПАСА']} / "
        f"в норме: {counts['НОРМА']}",
    ]
    if result.analysis.calculation_date:
        lines.append(f"Дата расчёта: {result.analysis.calculation_date}")
    for item in result.product_results:
        limiter = item.main_limiter
        limiter_text = limiter.material_name if limiter else "нет"
        lines.append(
            f"{item.product.name}: план {format_number(item.plan, 3)} → "
            f"возможный выпуск {format_number(item.possible_output, 3)} тыс. шт.; "
            f"главный ограничитель: {limiter_text}"
        )
    manual_checks = [
        check for check in result.checks
        if check.status in ("ПРОВЕРКА", "РУЧНАЯ ПРОВЕРКА")
    ]
    if manual_checks:
        lines.append(f"Сверок требуют внимания: {len(manual_checks)} (см. лист «Проверка»).")
    for check in result.checks:
        if (
            check.category == "Контрольная точка"
            and check.status == "РУЧНАЯ ПРОВЕРКА"
            and check.reference.startswith("Продукт01:")
        ):
            lines.append(f"ПРЕДУПРЕЖДЕНИЕ: {check.message}")
    lines.append("Полный отчёт в файле.")
    return "\n".join(lines)
