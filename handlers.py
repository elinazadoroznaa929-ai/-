"""Обработчики Telegram-команд и загрузки Excel-файлов."""

from __future__ import annotations

from io import BytesIO
import os

from aiogram import Bot, F, Router
from aiogram.filters import Command, CommandStart
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import BufferedInputFile, Message

from calc import calculate, make_chat_summary
from config import MAX_FILE_SIZE
from parser import AnalysisData, WorkbookFormatError, normalize_number, parse_workbook
from report import build_report, report_filename


router = Router()


class AnalysisStates(StatesGroup):
    waiting_for_file = State()
    result_ready = State()


_HELP_TEXT = (
    "Отправьте Excel-выгрузку «АНАЛИЗ ОБЕСПЕЧЕННОСТИ».\n"
    "1. Выполните /calc и прикрепите исходный .xlsx (до 20 МБ).\n"
    "2. Бот рассчитает обеспеченность и пришлёт сводку с Excel-отчётом.\n"
    "3. Для изменения плана используйте /plan Продукт01=50.\n"
    "Команда /cancel отменяет текущий расчёт."
)


async def _send_result(
    message: Message,
    result_data: AnalysisData,
    plan_overrides: dict[str, float] | None = None,
) -> None:
    result = calculate(result_data, plan_overrides)
    await message.answer(make_chat_summary(result))
    report = build_report(result)
    await message.answer_document(
        BufferedInputFile(
            report.getvalue(),
            filename=report_filename(),
        ),
        caption="Полный отчёт с расчётами и сверками.",
    )


@router.message(CommandStart())
async def start_command(message: Message) -> None:
    await message.answer(
        "Бот рассчитывает обеспеченность производства по ERP-выгрузке Excel.\n"
        "Используйте /help для инструкции."
    )


@router.message(Command("help"))
async def help_command(message: Message) -> None:
    await message.answer(_HELP_TEXT)


@router.message(Command("calc"))
async def calc_command(message: Message, state: FSMContext) -> None:
    await state.clear()
    await state.set_state(AnalysisStates.waiting_for_file)
    await message.answer(
        "Пришлите исходный файл .xlsx «АНАЛИЗ ОБЕСПЕЧЕННОСТИ» "
        "(размер не более 20 МБ)."
    )


@router.message(Command("cancel"))
async def cancel_command(message: Message, state: FSMContext) -> None:
    await state.clear()
    await message.answer("Текущий расчёт отменён.")


@router.message(Command("plan"))
async def plan_command(message: Message, state: FSMContext) -> None:
    state_data = await state.get_data()
    analysis = state_data.get("analysis")
    if not isinstance(analysis, AnalysisData):
        await message.answer("Сначала выполните /calc и загрузите файл.")
        return

    parts = (message.text or "").split(maxsplit=1)
    if len(parts) != 2 or "=" not in parts[1]:
        await message.answer("Формат команды: /plan Продукт01=50")
        return
    product_name, raw_plan = (part.strip() for part in parts[1].split("=", maxsplit=1))
    product = next(
        (item for item in analysis.products if item.name.casefold() == product_name.casefold()),
        None,
    )
    if product is None:
        known = ", ".join(item.name for item in analysis.products)
        await message.answer(f"Продукт «{product_name}» не найден. Доступны: {known}.")
        return
    plan = normalize_number(raw_plan)
    if plan is None or plan <= 0:
        await message.answer("План должен быть положительным числом, например: /plan Продукт01=50")
        return

    overrides = dict(state_data.get("plan_overrides", {}))
    overrides[product.name] = plan
    await state.update_data(plan_overrides=overrides)
    await message.answer(f"План продукта «{product.name}» изменён на {plan:g} тыс. шт.")
    await _send_result(message, analysis, overrides)


@router.message(AnalysisStates.waiting_for_file, F.document)
async def excel_document(message: Message, state: FSMContext, bot: Bot) -> None:
    document = message.document
    if document is None:
        return
    filename = document.file_name or "upload.xlsx"
    if os.path.splitext(filename)[1].casefold() != ".xlsx":
        await message.answer("Поддерживаются только файлы .xlsx.")
        return
    if document.file_size is not None and document.file_size > MAX_FILE_SIZE:
        await message.answer("Файл превышает ограничение 20 МБ. Пришлите файл меньшего размера.")
        return

    telegram_file = await bot.get_file(document.file_id)
    if not telegram_file.file_path:
        await message.answer("Telegram не вернул путь к файлу. Попробуйте загрузить его повторно.")
        return
    downloaded = await bot.download_file(telegram_file.file_path, destination=BytesIO())
    if downloaded is None:
        await message.answer("Не удалось получить файл от Telegram. Попробуйте загрузить его повторно.")
        return
    downloaded.seek(0, 2)
    size = downloaded.tell()
    if size > MAX_FILE_SIZE:
        await message.answer("Файл превышает ограничение 20 МБ. Пришлите файл меньшего размера.")
        return
    downloaded.seek(0)
    try:
        analysis = parse_workbook(downloaded.read(), filename)
    except WorkbookFormatError as error:
        await message.answer(str(error))
        return

    await state.update_data(analysis=analysis, plan_overrides={})
    await state.set_state(AnalysisStates.result_ready)
    await _send_result(message, analysis)


@router.message(AnalysisStates.waiting_for_file)
async def non_document_while_waiting(message: Message) -> None:
    await message.answer("Ожидаю файл .xlsx. Для выхода используйте /cancel.")


@router.message(F.document)
async def document_without_calc(message: Message) -> None:
    await message.answer("Чтобы начать обработку, сначала выполните /calc.")
