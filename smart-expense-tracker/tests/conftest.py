"""
Kalau python-telegram-bot belum terpasang, pakai tiruan (stub) supaya logika
bot tetap bisa diuji. Kalau sudah terpasang, library aslinya yang dipakai.
"""
import sys
import types
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

try:
    import telegram  # noqa: F401
    import telegram.ext  # noqa: F401
except ImportError:

    class _Filter:
        def __and__(self, other):
            return self

        def __invert__(self):
            return self

    class _ChatType:
        PRIVATE = _Filter()

    class _Filters:
        TEXT = _Filter()
        COMMAND = _Filter()
        ChatType = _ChatType

    class _Handler:
        def __init__(self, *args, **kwargs):
            self.args, self.kwargs = args, kwargs

    class _Simple:
        def __init__(self, *args, **kwargs):
            self.args, self.kwargs = args, kwargs

    telegram_mod = types.ModuleType("telegram")
    telegram_mod.Update = type("Update", (), {})
    telegram_mod.BotCommand = _Simple
    telegram_mod.InlineKeyboardButton = _Simple
    telegram_mod.InlineKeyboardMarkup = _Simple

    ext_mod = types.ModuleType("telegram.ext")
    ext_mod.Application = type("Application", (), {})
    ext_mod.CommandHandler = type("CommandHandler", (_Handler,), {})
    ext_mod.MessageHandler = type("MessageHandler", (_Handler,), {})
    ext_mod.CallbackQueryHandler = type("CallbackQueryHandler", (_Handler,), {})
    ext_mod.ContextTypes = type("ContextTypes", (), {"DEFAULT_TYPE": object})
    ext_mod.filters = _Filters

    sys.modules["telegram"] = telegram_mod
    sys.modules["telegram.ext"] = ext_mod
