"""Настройки Telegram-бота."""

from dataclasses import dataclass
import os


MAX_FILE_SIZE = 20 * 1024 * 1024


@dataclass(frozen=True, slots=True)
class Settings:
    bot_token: str
    max_file_size: int = MAX_FILE_SIZE


def get_settings() -> Settings:
    """Возвращает настройки приложения и явно сообщает об отсутствии токена."""
    token = os.environ.get("BOT_TOKEN", "").strip()
    if not token:
        raise ValueError(
            "Не задан BOT_TOKEN. Установите переменную окружения с токеном "
            "бота, полученным у BotFather."
        )
    return Settings(bot_token=token)
