import os
import sys
import gc
import stat
import time
import signal
import asyncio
import shutil
import secrets
import warnings
import contextlib
from datetime import datetime, timedelta, timezone
from dataclasses import dataclass
from io import BytesIO
import re
from typing import List, Dict, Optional, Tuple
from dotenv import load_dotenv

from aiogram import Bot, Dispatcher, F, Router
from aiogram.types import Message, CallbackQuery, FSInputFile, BufferedInputFile
from aiogram.exceptions import TelegramBadRequest, TelegramRetryAfter
from aiogram.filters import CommandStart, Command, BaseFilter, CommandObject
from aiogram.fsm.state import StatesGroup, State
from aiogram.fsm.context import FSMContext
from aiogram.fsm.storage.memory import MemoryStorage
from aiogram.utils.keyboard import InlineKeyboardBuilder, ReplyKeyboardBuilder
from aiogram.client.session.aiohttp import AiohttpSession
import aiohttp

from rapidfuzz import fuzz, process
from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet

# ---------- ENV ----------
load_dotenv()
BOT_TOKEN = os.getenv("BOT_TOKEN")
ADMIN_IDS = {int(x) for x in os.getenv("ADMIN_IDS", "").split(",") if x.strip()}
EXCEL_PATH = os.getenv("EXCEL_PATH")
MASTER_SHEET = os.getenv("MASTER_SHEET", "Все игры")

# Оптовый кабинет JoyStick Store: под каждым купленным аккаунтом в рабочем
# чате стоит кнопка «📥 Внести в базу» — она открывает этого бота. Адрес
# кабинета и ключ магазина (Права → Магазины → Бот склада) — в .env.
STOCK_API_URL = (os.getenv("STOCK_API_URL") or "").strip().rstrip("/")
STOCK_API_KEY = (os.getenv("STOCK_API_KEY") or "").strip()

AUTOSAVE_SECONDS = 1200  # 20 минут (секунды)

# Книгу на диск пишет копия процесса (fork): бот в это время работает дальше,
# и сотрудники друг друга не ждут. Без fork (не Linux) или когда мало памяти —
# как раньше: на время записи книга занята. BG_SAVE=0 в .env — всегда как раньше.
BG_SAVE = sys.platform.startswith("linux") and hasattr(os, "fork") and os.getenv("BG_SAVE", "1").strip() != "0"
BG_SAVE_TIMEOUT = 300  # секунд: копия, которая пишет дольше, — зависла

# Сумма заказа («2199 ₴», «3 494 ₽», «$10») — не версия игры. Такие «версии»
# в список не попадают, а уже записанные становятся Standard.
_CUR = r"(?:[₴₺₹$€₽]|грн\.?|руб\.?|uah|try|inr|usd|rub|eur)"
AMOUNT_VERSION_RE = re.compile(
    rf"^\s*(?:{_CUR}\s*\d[\d\s.,]*|\d[\d\s.,]*\s*{_CUR})\s*$", re.IGNORECASE)


def is_amount_version(value) -> bool:
    return bool(AMOUNT_VERSION_RE.match(str(value or "")))


def _last_row(ws) -> int:
    """Номер последней строки листа. openpyxl ведёт его сам (_current_row);
    ws.max_row каждый раз перебирает все клетки листа."""
    n = getattr(ws, "_current_row", None)
    return n if isinstance(n, int) and n > 0 else ws.max_row


def _fsync_path(path: str) -> None:
    fd = os.open(path, os.O_RDONLY)
    try:
        os.fsync(fd)
    finally:
        os.close(fd)


def _fsync_dir(folder: str) -> None:
    with contextlib.suppress(Exception):
        fd = os.open(folder or ".", os.O_RDONLY)
        try:
            os.fsync(fd)
        finally:
            os.close(fd)


def _copy_mode(src: str, dst: str) -> None:
    try:
        st = os.stat(src)
    except OSError:
        return
    with contextlib.suppress(Exception):
        os.chmod(dst, stat.S_IMODE(st.st_mode))
    if hasattr(os, "chown"):
        with contextlib.suppress(Exception):
            os.chown(dst, st.st_uid, st.st_gid)

# Кто может скачать и заменить книгу. Копия после сохранения уходит второму из них.
EXCEL_OWNER_IDS = {755358015, 8589820605}
EXCEL_PUSH_ID = 8589820605
AUDIT_USER_ID = 755358015

STAFF_NAMES = {
    7660264338: "Маша",
    899129973: "Егор",
    859306438: "Ксюша",
    1493170042: "Милана",
    836682046: "Сабрина",
    755358015: "Роланд",
    8589820605: "PlayStationArea_Manager",
}

JOURNAL_SHEET = "Журнал действий"
SUMMARY_SHEET = "Сводка"
LEGACY_HISTORY_SHEET = "История выдач"
YEKT = timezone(timedelta(hours=5))

ACT_ISSUED = "✅ Выдан"
ACT_SEARCH = "🔍 Поиск"
ACT_VIEW = "👁 Просмотр"
ACT_CODE = "🔐 Резервный код"
ACT_NEXT_CODE = "🔄 Другой код"
ACT_ADDED = "➕ Добавлен"
ACT_LOGIN = "✏️ Логин"
ACT_PASSWORD = "✏️ Пароль"
ACT_NOTE = "✏️ Пометка"
ACT_SLOT = "✏️ Слот"
ACT_CODES = "✏️ Коды"
ACT_DELETED = "🗑 Удалён"
ACT_EXCEL_DOWN = "📤 Скачан Excel"
ACT_EXCEL_UP = "📥 Заменён Excel"

JOURNAL_HEADERS = ["Дата и время", "Сотрудник", "Действие", "Игра", "Версия", "Логин", "Позиция", "Пометка", "Детали"]
SUMMARY_HEADERS = ["Сотрудник", "Действие", "Количество", "Последний раз"]


def now_yekt_str() -> str:
    return datetime.now(YEKT).strftime("%Y-%m-%d %H:%M:%S")


def staff_name(user_id) -> str:
    """Имя для отчётов. Незнакомый ID остаётся числом, иначе человек пропадёт из журнала."""
    try:
        uid = int(str(user_id).strip().split(".")[0])
    except (TypeError, ValueError):
        return str(user_id or "неизвестно")
    return STAFF_NAMES.get(uid, str(uid))


def can_manage_excel(user_id: int) -> bool:
    try:
        return int(user_id) in EXCEL_OWNER_IDS
    except (TypeError, ValueError):
        return False


def is_audit_user(user_id: int) -> bool:
    try:
        return int(user_id) == AUDIT_USER_ID
    except (TypeError, ValueError):
        return False

# ---------- Domain ----------
@dataclass
class AccountRow:
    row_idx: int
    login: str
    password: str

@dataclass
class GameSheet:
    name: str
    ws: Worksheet
    canonical_positions: Dict[str, List[int]]
    accounts: List[AccountRow]
    codes_col_idx: Optional[int] = None
    version_col_idx: Optional[int] = None
    note_col_idx: Optional[int] = None

class GameRepo:
    def __init__(self, path: str, master_sheet: str):
        self.path = path
        self.master_sheet = master_sheet
        self.wb = None
        self.games: Dict[str, GameSheet] = {}
        self.dirty = False
        self.needs_push = False
        self.stats: Dict[Tuple[str, str], int] = {}
        self.stats_last: Dict[Tuple[str, str], str] = {}

    def load(self):
        if not os.path.exists(self.path):
            raise FileNotFoundError(f"Excel file not found: {self.path}")
        self.dirty = False
        self.needs_push = False
        self.stats = {}
        self.stats_last = {}
        # Недописанные копии от прошлого запуска (запись оборвалась) — мусор:
        # сама книга при этом целая, её подменяют только готовым файлом.
        for kind in ("save", "bg"):
            with contextlib.suppress(Exception):
                os.remove(self.tmp_path(kind))
        self.wb = load_workbook(self.path, data_only=False)
        self.games.clear()
        amount_versions = 0
        for sheet_name in self.wb.sheetnames:
            if sheet_name.strip() in (self.master_sheet.strip(), LEGACY_HISTORY_SHEET, JOURNAL_SHEET, SUMMARY_SHEET):
                continue
            ws = self.wb[sheet_name]
            headers = [cell.value.strip() if isinstance(cell.value, str) else cell.value for cell in ws[2]]
            canonical: Dict[str, List[int]] = {}
            codes_col_idx: Optional[int] = None
            version_col_idx: Optional[int] = None
            note_col_idx: Optional[int] = None
            for idx, h in enumerate(headers, start=1):
                if idx <= 2:
                    continue
                label = str(h).strip() if h is not None else ""
                if not label:
                    continue
                canon = self._canon_label(label)
                if canon:
                    canonical.setdefault(canon, []).append(idx)
                    continue
                llow = label.casefold()
                if "код" in llow:
                    codes_col_idx = idx
                if llow in ("версия", "издание", "edition"):
                    version_col_idx = idx
                if llow in ("пометка", "пометка менеджера", "заметка", "примечание", "note"):
                    note_col_idx = idx

            accounts: List[AccountRow] = []
            for r in range(3, ws.max_row + 1):
                login = ws.cell(r, 1).value
                password = ws.cell(r, 2).value
                if not login and not password:
                    continue
                accounts.append(AccountRow(r, str(login or "").strip(), str(password or "").strip()))

            gs = GameSheet(sheet_name, ws, canonical, accounts, codes_col_idx, version_col_idx, note_col_idx)
            self.games[sheet_name] = gs

            # Add dedicated metadata columns and migrate old annotations automatically.
            self.ensure_metadata_columns(sheet_name)
            for acc in accounts:
                current_version = ws.cell(acc.row_idx, gs.version_col_idx).value
                current_note = ws.cell(acc.row_idx, gs.note_col_idx).value
                inferred_version, inferred_note = self._parse_legacy_metadata(acc.password, sheet_name)
                login_version, login_note = self._parse_legacy_metadata(acc.login, sheet_name)
                # In a few legacy rows the manager annotation was appended to the email
                # instead of the password. Treat that as metadata too, without rewriting
                # the original login cell.
                if inferred_version == "Standard" and login_version != "Standard":
                    inferred_version = login_version
                combined_notes = " | ".join(x for x in (inferred_note, login_note) if x)
                if current_version is None or not str(current_version).strip() or str(current_version).strip().casefold() == "без версии":
                    new_version = inferred_version or "Standard"
                else:
                    if is_amount_version(current_version):
                        amount_versions += 1   # «2199 ₴» из заказа кабинета — не версия
                    new_version = self.canonicalize_version_name(sheet_name, str(current_version))
                if str(current_version or "").strip() != str(new_version):
                    ws.cell(acc.row_idx, gs.version_col_idx).value = new_version
                    self.dirty = True
                if (current_note is None or not str(current_note).strip()) and combined_notes:
                    ws.cell(acc.row_idx, gs.note_col_idx).value = combined_notes[:500]
                    self.dirty = True
        if amount_versions:
            print(f"[versions] сумма заказа вместо версии (например «2199 ₴») → Standard: {amount_versions}")
        self._prepare_reports()

    def _prepare_reports(self):
        created = self._ensure_report_sheets()
        imported = self._import_legacy_history()
        self._recalc_stats()
        self._write_summary()
        self._move_report_sheets_front()
        if created or imported:
            self.dirty = True

    def _ensure_report_sheets(self) -> bool:
        created = False
        if JOURNAL_SHEET not in self.wb.sheetnames:
            ws = self.wb.create_sheet(JOURNAL_SHEET)
            ws.append(JOURNAL_HEADERS)
            created = True
        else:
            ws = self.wb[JOURNAL_SHEET]
            for idx, header in enumerate(JOURNAL_HEADERS, start=1):
                if ws.cell(1, idx).value != header:
                    ws.cell(1, idx).value = header
                    created = True
        self._style_journal(self.wb[JOURNAL_SHEET])
        if SUMMARY_SHEET not in self.wb.sheetnames:
            ws = self.wb.create_sheet(SUMMARY_SHEET)
            ws.append(SUMMARY_HEADERS)
            created = True
        else:
            ws = self.wb[SUMMARY_SHEET]
            for idx, header in enumerate(SUMMARY_HEADERS, start=1):
                if ws.cell(1, idx).value != header:
                    ws.cell(1, idx).value = header
                    created = True
        return created

    @staticmethod
    def _style_journal(ws):
        widths = [20, 28, 22, 42, 18, 36, 18, 40, 40]
        for idx, width in enumerate(widths, start=1):
            ws.column_dimensions[chr(64 + idx)].width = width
        ws.freeze_panes = "A2"
        # Последняя строка — без перебора всех клеток журнала (ws.max_row на
        # большом журнале стоит десятки миллисекунд на каждое действие).
        ws.auto_filter.ref = f"A1:I{max(_last_row(ws), 2)}"

    def _import_legacy_history(self) -> bool:
        if LEGACY_HISTORY_SHEET not in self.wb.sheetnames:
            return False
        journal = self.wb[JOURNAL_SHEET]
        has_rows = False
        for (value,) in journal.iter_rows(min_row=2, max_col=1, values_only=True):
            if value not in (None, ""):
                has_rows = True
                break
        if not has_rows:
            src = self.wb[LEGACY_HISTORY_SHEET]
            for row in src.iter_rows(min_row=2, max_col=7, values_only=True):
                vals = list(row) + [None] * 7
                dt, game, ver, login, position, uid, note = vals[:7]
                if dt is None and game is None and login is None and uid is None:
                    continue
                journal.append([
                    self._format_stamp(dt),
                    staff_name(uid),
                    ACT_ISSUED,
                    game or "",
                    ver or "",
                    login or "",
                    position or "",
                    note or "",
                    "",
                ])
        del self.wb[LEGACY_HISTORY_SHEET]
        self._style_journal(journal)
        return True

    @staticmethod
    def _format_stamp(value) -> str:
        if isinstance(value, datetime):
            return value.strftime("%Y-%m-%d %H:%M:%S")
        return str(value or "").strip()

    def _recalc_stats(self):
        self.stats = {}
        self.stats_last = {}
        ws = self.wb[JOURNAL_SHEET]
        for row in ws.iter_rows(min_row=2, max_col=3, values_only=True):
            stamp, name, action = row
            if not name or not action:
                continue
            key = (str(name), str(action))
            self.stats[key] = self.stats.get(key, 0) + 1
            if stamp:
                self.stats_last[key] = str(stamp)

    def _write_summary(self):
        ws = self.wb[SUMMARY_SHEET]
        if ws.max_row > 1:
            ws.delete_rows(2, ws.max_row - 1)
        order = {name: i for i, name in enumerate(STAFF_NAMES.values())}
        keys = sorted(self.stats, key=lambda key: (order.get(key[0], 100), key[0], key[1]))
        for name, action in keys:
            ws.append([name, action, self.stats[(name, action)], self.stats_last.get((name, action), "")])
        ws.column_dimensions["A"].width = 28
        ws.column_dimensions["B"].width = 22
        ws.column_dimensions["C"].width = 14
        ws.column_dimensions["D"].width = 22
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:D{max(ws.max_row, 2)}"

    def _move_report_sheets_front(self):
        for index, name in enumerate((SUMMARY_SHEET, JOURNAL_SHEET)):
            current = self.wb.sheetnames.index(name)
            if current != index:
                self.wb.move_sheet(name, offset=index - current)

    def log_action(
        self,
        user_id: int,
        action: str,
        *,
        game: str = "",
        version: str = "",
        login: str = "",
        position: str = "",
        note: str = "",
        detail: str = "",
    ) -> None:
        self._ensure_report_sheets()
        name = staff_name(user_id)
        stamp = now_yekt_str()
        ws = self.wb[JOURNAL_SHEET]
        ws.append([
            stamp,
            name,
            action,
            game or "",
            version or "",
            login or "",
            position or "",
            (note or "")[:500],
            (detail or "")[:500],
        ])
        self._style_journal(ws)
        key = (name, action)
        self.stats[key] = self.stats.get(key, 0) + 1
        self.stats_last[key] = stamp
        self._write_summary()
        self.dirty = True

    def log_row(self, user_id: int, action: str, game: str, row_idx: int, position: str = "", detail: str = "") -> None:
        self.log_action(
            user_id,
            action,
            game=game,
            version=self.get_account_version(game, row_idx) or "Standard",
            login=self.get_account_login(game, row_idx),
            position=position,
            note=self.get_account_note(game, row_idx),
            detail=detail,
        )

    def position_label_for_col(self, game: str, col: int) -> str:
        gs = self.games[game]
        for name, cols in gs.canonical_positions.items():
            if col in cols:
                if len(cols) > 1:
                    return f"{name} #{cols.index(col) + 1}"
                return name
        return f"колонка {col}"

    def journal_events_for_login(self, login_query: str) -> List[Tuple]:
        query = self.normalize_login_field(login_query)
        if not query or JOURNAL_SHEET not in self.wb.sheetnames:
            return []
        found = []
        ws = self.wb[JOURNAL_SHEET]
        for row in ws.iter_rows(min_row=2, max_col=9, values_only=True):
            login = row[5] if len(row) > 5 else None
            if self.normalize_login_field(str(login or "")) == query:
                found.append(tuple(row))
        return found

    @staticmethod
    def _canon_label(label: str) -> Optional[str]:
        s = label.replace("  ", " ").strip().upper()
        if "П2" in s and "PS4/PS5" in s:
            return "П2 PS4/PS5"
        if "П3" in s and "PS4" in s and "PS5" not in s:
            return "П3 PS4"
        if "П3" in s and "PS5" in s:
            return "П3 PS5"
        if s.startswith("П2") and "PS4" in s and "PS5" in s:
            return "П2 PS4/PS5"
        if s.startswith("П3") and "PS4" in s and "PS5" not in s:
            return "П3 PS4"
        if s.startswith("П3") and "PS5" in s:
            return "П3 PS5"
        return None

    def list_games(self) -> List[str]:
        return list(self.games.keys())

    def find_games_fuzzy(self, query: str, limit: int, score_cutoff: int) -> List[str]:
        """Case-insensitive fuzzy search."""
        choices = self.list_games()
        results = process.extract(
            query,
            choices,
            scorer=fuzz.WRatio,
            score_cutoff=score_cutoff,
            limit=limit,
            processor=lambda s: s.lower() if isinstance(s, str) else s
        )
        return [name for name, score, _ in results]

    @staticmethod
    def _normalize_edition_token(token: str) -> str:
        """Normalize common Latin/Cyrillic typos and abbreviations in edition labels."""
        raw = re.sub(r"[^a-zа-яё0-9]", "", str(token or "").casefold())
        aliases = {
            "Ultimate": ["ultimate", "ult", "ulti", "ultim", "ultimat", "ultimtae", "ultiamte", "ultiamte", "ultmate", "уьлтим", "уьлтимейт", "уьлт", "уьтим", "ультим", "ультимейт", "ульт", "ултимейт", "ултим", "ультимет"],
            "Deluxe": ["deluxe", "delux", "delixe", "delixe", "delixe", "delixe", "делюкс", "делюкс", "делюкс"],
            "Gold": ["gold", "голд", "гоld"],
            "Premium": ["premium", "prem", "премиум", "прем"],
            "Standard": ["standard", "standart", "standerd", "standartd", "стандарт", "стандард", "станд"],
            "Extra": ["extra", "экстра", "екстра", "экст", "екстр"],
            "Essential": ["essential", "essentia", "essent", "есентиал", "ессентиал", "эссеншл"],
            "Legendary": ["legendary", "легендари", "легендарное"],
            "Complete": ["complete", "полное", "полный", "полноеиздание", "polnoe", "polnoeizdanie"],
            "Definitive": ["definitive", "дефинитив"],
            "Collection": ["collection", "коллекшн", "коллекция"],
            "Anniversary": ["anniversary", "юбилейное"],
            "Champion": ["champion", "чемпион"],
            "Royal": ["royal", "роял"],
            "Devout": ["devout"],
            "Bundle": ["bundle", "бандл"],
            "GOTY": ["goty"],
            "Enhanced": ["enhanced", "enchanced", "улучшенное"],
            "Director's Cut": ["directorscut", "directorcut", "режиссерскаяверсия"],
            "American Wilds": ["americanwilds"],
        }
        # Exact aliases first; fuzzy matching is restricted to sufficiently long tokens.
        for canonical, variants in aliases.items():
            if raw in variants:
                return canonical
        if len(raw) >= 4:
            from rapidfuzz import fuzz
            best_name, best_score = "", 0
            for canonical, variants in aliases.items():
                for alias in variants:
                    if len(alias) >= 4:
                        score = fuzz.ratio(raw, alias)
                        if score > best_score:
                            best_name, best_score = canonical, score
            if best_score >= 82:
                return best_name
        return ""

    @classmethod
    def _parse_legacy_metadata(cls, password: str, game: str = "") -> Tuple[str, str]:
        """Return (edition, manager note) from a legacy password suffix.

        The original password cell is intentionally never rewritten: migration is
        additive and reversible. Any non-edition suffix is copied to the note field.
        """
        value = str(password or "").strip()
        if not value:
            return "Standard", ""
        # Passwords in this workbook are conventionally the first whitespace-delimited
        # token; trailing text, parentheses or separators are legacy annotations.
        match = re.match(r"^(\S+)(.*)$", value)
        if not match:
            return "Standard", ""
        tail = (match.group(2) or "").strip()
        if not tail:
            return "Standard", ""
        # Some subscription rows store several credential fields separated by pipes.
        # These are not edition labels or manager notes; preserve them verbatim.
        if tail.count("|") >= 2:
            return "Standard", ""
        # Remove surrounding punctuation while retaining readable words.
        cleaned = tail.strip(" |—-:;()[]{}")
        tokens = re.findall(r"[A-Za-zА-Яа-яЁё0-9]+", cleaned)
        edition = ""
        matched_tokens = set()
        # Multiword edition labels first.
        low = cleaned.casefold()
        multi = [
            (r"digital\s+deluxe", "Digital Deluxe"),
            (r"legendary\s+edition", "Legendary"),
            (r"anniversary\s+edition", "Anniversary"),
            (r"complete\s+edition", "Complete"),
            (r"definitive\s+edition", "Definitive"),
            (r"american\s+wilds(?:\s+edition)?", "American Wilds"),
            (r"director['’]?s\s+cut", "Director's Cut"),
        ]
        for pattern, label in multi:
            found = re.search(pattern, low)
            # "не American Wilds" is a warning that the account is NOT that edition.
            if found and label == "American Wilds" and re.search(r"не\s+$", low[:found.start()]):
                continue
            if found:
                edition = label
                matched_tokens.update(re.findall(r"[a-zа-яё]+", found.group(0)))
                break
        if not edition:
            for token in tokens:
                normalized = cls._normalize_edition_token(token)
                # Extra and Essential are PlayStation Plus subscription tiers; in ordinary
                # game sheets they are more often notes about a subscription, not game editions.
                game_low = str(game or "").casefold()
                if normalized in ("Extra", "Essential") and not ("подписк" in game_low or "ps plus" in game_low):
                    normalized = ""
                if normalized:
                    edition = normalized
                    matched_tokens.add(token.casefold())
                    break
        # PS platform, DLC, EA PLAY and operational remarks are notes, not editions.
        note_parts = []
        if edition:
            # Remove only the edition marker; preserve any accompanying manager text.
            note_text = cleaned
            for token in sorted(matched_tokens, key=len, reverse=True):
                note_text = re.sub(r"(?<!\w)" + re.escape(token) + r"(?!\w)", " ", note_text, flags=re.IGNORECASE)
            note_text = re.sub(r"\b(?:edition|издание|версия)\b", " ", note_text, flags=re.IGNORECASE)
            note_text = re.sub(r"[()|—,:;\-]+", " ", note_text)
            note_text = re.sub(r"\s+", " ", note_text).strip()
            if note_text:
                note_parts.append(note_text)
        else:
            note_parts.append(cleaned)
        note = " | ".join(x for x in note_parts if x)[:500]
        return edition or "Standard", note

    @staticmethod
    def _infer_legacy_version(password: str) -> str:
        return GameRepo._parse_legacy_metadata(password)[0]

    def ensure_metadata_columns(self, game: str) -> Tuple[int, int]:
        gs = self.games[game]
        if gs.version_col_idx is None:
            col = gs.ws.max_column + 1
            gs.ws.cell(2, col).value = "Версия"
            gs.version_col_idx = col
            self.dirty = True
        if gs.note_col_idx is None:
            col = gs.ws.max_column + 1
            gs.ws.cell(2, col).value = "Пометка менеджера"
            gs.note_col_idx = col
            self.dirty = True
        return gs.version_col_idx, gs.note_col_idx

    def get_account_version(self, game: str, row_idx: int) -> str:
        gs = self.games[game]
        if gs.version_col_idx:
            value = gs.ws.cell(row_idx, gs.version_col_idx).value
            if value is not None and str(value).strip():
                return str(value).strip()
        return "Standard"

    def canonicalize_version_name(self, game: str, value: str) -> str:
        raw = str(value or "").strip()
        if not raw or is_amount_version(raw):
            return "Standard"
        if re.fullmatch(r"(?:standard|standart|standerd|стандарт|стандард|станд)(?:\s+edition)?", raw, flags=re.IGNORECASE):
            return "Standard"
        parsed, _ = self._parse_legacy_metadata("x " + raw, game)
        # Use parsed edition only when it is a recognized alias; otherwise retain the
        # manager-defined custom name (for example, a special regional edition).
        if parsed != "Standard" or self._normalize_edition_token(raw):
            return parsed
        return raw

    def get_account_password(self, game: str, row_idx: int) -> str:
        raw = str(self.games[game].ws.cell(row_idx, 2).value or "").strip()
        match = re.match(r"^(\S+)(.*)$", raw)
        if not match or not (match.group(2) or "").strip():
            return raw
        tail = (match.group(2) or "").strip()
        # One legacy cell contains several pipe-separated credential/code fields.
        # Keep such a value intact rather than treating it as an annotation.
        if tail.count("|") >= 2:
            return raw
        return match.group(1)

    def get_versions(self, game: str) -> List[str]:
        gs = self.games[game]
        versions = []
        seen = set()
        for acc in gs.accounts:
            value = self.get_account_version(game, acc.row_idx) or "Standard"
            key = value.casefold()
            if key not in seen:
                seen.add(key)
                versions.append(value)
        # Standard should always be available for new stock, even if no Standard row exists yet.
        versions = [v for v in versions if v.casefold() != "standard"]
        versions.insert(0, "Standard")
        return versions

    def ensure_version_column(self, game: str) -> int:
        return self.ensure_metadata_columns(game)[0]

    def set_account_version(self, game: str, row_idx: int, version: str):
        col, _ = self.ensure_metadata_columns(game)
        self.games[game].ws.cell(row_idx, col).value = self.canonicalize_version_name(game, version or "Standard")

    def get_account_note(self, game: str, row_idx: int) -> str:
        gs = self.games[game]
        if not gs.note_col_idx:
            return ""
        value = gs.ws.cell(row_idx, gs.note_col_idx).value
        return str(value).strip() if value is not None else ""

    def set_account_note(self, game: str, row_idx: int, note: str):
        _, col = self.ensure_metadata_columns(game)
        self.games[game].ws.cell(row_idx, col).value = (note or "").strip() or None
        self.dirty = True

    def iter_free_accounts(self, game: str, canon_position: str, version: Optional[str] = None):
        gs = self.games[game]
        cols = gs.canonical_positions.get(canon_position, [])
        for acc in gs.accounts:
            if version is not None:
                actual = self.get_account_version(game, acc.row_idx) or "Standard"
                if actual.casefold() != version.casefold():
                    continue
            chosen_col = None
            for c in cols:
                val = gs.ws.cell(acc.row_idx, c).value
                if isinstance(val, str) and val.strip() == "+":
                    chosen_col = c
                    break
            if chosen_col:
                yield acc, chosen_col

    def remove_plus(self, game: str, row_idx: int, col_idx: int):
        gs = self.games[game]
        cell = gs.ws.cell(row_idx, col_idx)
        if isinstance(cell.value, str) and cell.value.strip() == "+":
            cell.value = ""  # НЕ сохраняем сразу
            self.dirty = True

    # ---- Search helpers ----
    @staticmethod
    def normalize_login_field(value: str) -> str:
        """Return the email part when old rows have a manager note appended to login."""
        raw = str(value or "").strip()
        if not raw:
            return ""
        tokens = raw.split()
        candidate = tokens[0].strip("`<>()[]{}.,;:")
        # Repair the rare legacy typo where a space was inserted after @.
        if candidate.endswith("@") and len(tokens) > 1:
            candidate += tokens[1].strip("`<>()[]{}.,;:")
        return candidate.casefold()

    def get_account_login(self, game: str, row_idx: int) -> str:
        raw = str(self.games[game].ws.cell(row_idx, 1).value or "").strip()
        if not raw:
            return ""
        tokens = raw.split()
        candidate = tokens[0].strip("`<>()[]{}.,;:")
        if candidate.endswith("@") and len(tokens) > 1:
            candidate += tokens[1].strip("`<>()[]{}.,;:")
        return candidate

    def find_account_by_login(self, login_query: str) -> Optional[Tuple[str, AccountRow]]:
        q = self.normalize_login_field(login_query)
        for game, gs in self.games.items():
            for acc in gs.accounts:
                if self.normalize_login_field(acc.login) == q:
                    return game, acc
        return None

    def _get_cols(self, game: str, canon: str) -> List[int]:
        return self.games[game].canonical_positions.get(canon, [])

    def cell_has_plus(self, game: str, row_idx: int, col: int) -> bool:
        gs = self.games[game]
        val = gs.ws.cell(row_idx, col).value
        return isinstance(val, str) and val.strip() == "+"

    def set_cell_plus(self, game: str, row_idx: int, col: int, present: bool) -> bool:
        gs = self.games[game]
        cell = gs.ws.cell(row_idx, col)
        old = isinstance(cell.value, str) and cell.value.strip() == "+"
        if present and not old:
            cell.value = "+"
            self.dirty = True
            return True
        if (not present) and old:
            cell.value = ""
            self.dirty = True
            return True
        return False

    def set_login(self, game: str, row_idx: int, new_login: str):
        gs = self.games[game]
        gs.ws.cell(row_idx, 1).value = new_login
        for acc in gs.accounts:
            if acc.row_idx == row_idx:
                acc.login = new_login
        self.dirty = True

    def set_password(self, game: str, row_idx: int, new_password: str):
        gs = self.games[game]
        gs.ws.cell(row_idx, 2).value = new_password
        for acc in gs.accounts:
            if acc.row_idx == row_idx:
                acc.password = new_password
        self.dirty = True

    def ensure_codes_column(self, game: str) -> int:
        gs = self.games[game]
        if gs.codes_col_idx is not None:
            return gs.codes_col_idx
        ws = gs.ws
        col = ws.max_column + 1
        ws.cell(2, col).value = "Коды"
        gs.codes_col_idx = col
        return col

    def get_codes(self, game: str, row_idx: int) -> List[str]:
        gs = self.games[game]
        c = gs.codes_col_idx
        if c is None:
            return []
        val = gs.ws.cell(row_idx, c).value
        if val is None or (isinstance(val, str) and not val.strip()):
            return []
        s = str(val).replace("\r\n", "\n").split("\n")
        return [x.strip() for x in s if x.strip()]

    def set_codes(self, game: str, row_idx: int, codes: List[str]) -> None:
        self.ensure_codes_column(game)
        gs = self.games[game]
        c = gs.codes_col_idx
        if not codes:
            gs.ws.cell(row_idx, c).value = None
        else:
            gs.ws.cell(row_idx, c).value = "\n".join(codes)
        self.dirty = True

    def pop_first_code(self, game: str, row_idx: int) -> Optional[str]:
        codes = self.get_codes(game, row_idx)
        if not codes:
            return None
        self.set_codes(game, row_idx, codes[1:])
        return codes[0]

    def add_account_next_row(self, game: str, login: str, password: str, codes: Optional[List[str]] = None, version: str = "") -> int:
        gs = self.games[game]
        target_row = None
        for r in range(3, gs.ws.max_row + 2):
            lval = gs.ws.cell(r, 1).value
            pval = gs.ws.cell(r, 2).value
            if (lval is None or str(lval).strip() == "") and (pval is None or str(pval).strip() == ""):
                target_row = r
                break
        if target_row is None:
            target_row = gs.ws.max_row + 1

        gs.ws.cell(target_row, 1).value = login
        gs.ws.cell(target_row, 2).value = password
        for cols in gs.canonical_positions.values():
            for c in cols:
                gs.ws.cell(target_row, c).value = "+"

        gs.accounts.append(AccountRow(target_row, login, password))
        # Store even the explicit "Standard" choice so a password suffix
        # cannot accidentally override the edition selected in the bot.
        self.set_account_version(game, target_row, version or "Standard")
        if codes:
            self.set_codes(game, target_row, [c.strip() for c in codes if c and str(c).strip()])
        self.dirty = True
        return target_row

    def find_accounts_by_login(self, login_query: str) -> List[Tuple[str, AccountRow]]:
        q = self.normalize_login_field(login_query)
        if not q:
            return []
        found = []
        for game, gs in self.games.items():
            for acc in gs.accounts:
                if self.normalize_login_field(acc.login) == q:
                    found.append((game, acc))
        return found

    def delete_account_row(self, game: str, row_idx: int) -> bool:
        """Удалить строку аккаунта с листа и обновить список в памяти."""
        gs = self.games[game]
        if not any(acc.row_idx == row_idx for acc in gs.accounts):
            return False
        gs.ws.delete_rows(row_idx)
        accounts: List[AccountRow] = []
        for r in range(3, gs.ws.max_row + 1):
            login = gs.ws.cell(r, 1).value
            password = gs.ws.cell(r, 2).value
            if not login and not password:
                continue
            accounts.append(AccountRow(r, str(login or "").strip(), str(password or "").strip()))
        gs.accounts = accounts
        self.dirty = True
        return True

    def tmp_path(self, kind: str = "save") -> str:
        """Временный файл рядом с книгой: туда пишем, потом подменяем книгу."""
        folder, name = os.path.split(os.path.abspath(self.path))
        return os.path.join(folder, f".{name}.{kind}.tmp")

    def save(self) -> bool:
        """Сохранить книгу на диск: сначала во временный файл рядом, потом
        подменить им книгу одним шагом. Оборвалась запись — книга на диске
        осталась прежней и целой, а не наполовину записанной."""
        if not self.wb:
            return False
        tmp = self.tmp_path("save")
        try:
            self.wb.save(tmp)
            _fsync_path(tmp)
        except Exception as e:
            print(f"[save] книга не записалась: {e}")
            with contextlib.suppress(Exception):
                os.remove(tmp)
            return False
        return self.finish_save(tmp)

    def finish_save(self, tmp: str) -> bool:
        """Готовый файл встаёт на место книги (права и владелец — как у неё)."""
        try:
            _copy_mode(self.path, tmp)
            os.replace(tmp, self.path)
            _fsync_dir(os.path.dirname(os.path.abspath(self.path)))
            return True
        except Exception as e:
            print(f"[save] не подменил книгу записанным файлом: {e}")
            with contextlib.suppress(Exception):
                os.remove(tmp)
            return False

# ---------- FSM ----------
class IssueStates(StatesGroup):
    ChoosingGame = State()
    ChoosingVersion = State()
    ChoosingPosition = State()
    Offering = State()
    StealDecision = State()
    StealOffering = State()
    StealWrapConfirm = State()
    StealAwaitJump = State()
    IssuedCode = State()

class SearchStates(StatesGroup):
    Entry = State()
    WaitingLogin = State()
    AwaitDeleteLogin = State()
    Showing = State()
    EditMenu = State()
    AwaitLogin = State()
    AwaitPassword = State()
    AwaitCodes = State()
    AwaitNote = State()

class ExcelStates(StatesGroup):
    WaitingUpload = State()

class AddAccStates(StatesGroup):
    ChoosingGame = State()
    ChoosingEdition = State()
    WaitingNewEdition = State()
    ChoosingMode = State()
    WaitingCreds = State()
    WaitingBulkCreds = State()
    AskRemove = State()

class AuditStates(StatesGroup):
    WaitingLogins = State()

class CheckStates(StatesGroup):
    WaitingLogin = State()

# ---------- UI ----------
def main_menu_kb(user_id: int = 0):
    kb = ReplyKeyboardBuilder()
    kb.button(text="🎮 Выдать игру")
    kb.button(text="🔍 Поиск аккаунта")
    kb.button(text="➕ Добавить аккаунт")
    kb.button(text="🧾 Сверить аккаунты")
    if can_manage_excel(user_id):
        kb.button(text="📤 Загрузить Excel")
    if is_audit_user(user_id):
        kb.button(text="🛠 Проверить аккаунт")
    kb.button(text="💾 Сохранить изменения")
    kb.adjust(2)
    return kb.as_markup(resize_keyboard=True)

def back_inline_kb(extra: List[Tuple[str, str]] = None):
    kb = InlineKeyboardBuilder()
    if extra:
        for text, data in extra:
            kb.button(text=text, callback_data=data)
    kb.button(text="⬅️ Назад", callback_data="back")
    return kb.as_markup()

def positions_kb():
    kb = InlineKeyboardBuilder()
    kb.button(text="П2 PS4/PS5", callback_data="pos:P2")
    kb.button(text="П3 PS4", callback_data="pos:P3PS4")
    kb.button(text="П3 PS5", callback_data="pos:P3PS5")
    kb.button(text="⬅️ Назад", callback_data="back")
    kb.adjust(2, 1, 1)
    return kb.as_markup()

def edition_kb(prefix: str, versions: List[str], *, include_all: bool = False, include_new: bool = False):
    kb = InlineKeyboardBuilder()
    for i, version in enumerate(versions):
        kb.button(text=version[:60], callback_data=f"{prefix}:{i}")
    if include_all:
        kb.button(text="Все версии", callback_data=f"{prefix}:all")
    if include_new:
        kb.button(text="➕ Добавить новую версию", callback_data=f"{prefix}:new")
    kb.button(text="⬅️ Назад", callback_data="back")
    kb.adjust(1)
    return kb.as_markup()


def add_mode_kb():
    kb = InlineKeyboardBuilder()
    kb.button(text="👤 Один аккаунт", callback_data="addmode:single")
    kb.button(text="📚 Пачка аккаунтов", callback_data="addmode:bulk")
    kb.button(text="⬅️ Назад", callback_data="back")
    kb.adjust(1)
    return kb.as_markup()


def accept_kb():
    kb = InlineKeyboardBuilder()
    kb.button(text="✅", callback_data="accept")
    kb.button(text="❌", callback_data="reject")
    kb.button(text="⬅️ Назад", callback_data="back")
    kb.adjust(3)
    return kb.as_markup()

def yes_no_back_kb():
    kb = InlineKeyboardBuilder()
    kb.button(text="Да", callback_data="steal_yes")
    kb.button(text="Нет", callback_data="steal_no")
    kb.button(text="⬅️ Назад", callback_data="back")
    kb.adjust(3)
    return kb.as_markup()

def wrap_confirm_kb():
    kb = InlineKeyboardBuilder()
    kb.button(text="✅", callback_data="wrap_yes")
    kb.button(text="❌", callback_data="wrap_no")
    kb.button(text="⬅️ Назад", callback_data="back")
    kb.adjust(3)
    return kb.as_markup()


def search_entry_kb():
    kb = InlineKeyboardBuilder()
    kb.button(text="🔍 Найти по логину", callback_data="search:find")
    kb.button(text="🗑 Удалить аккаунт", callback_data="search:delete")
    kb.button(text="⬅️ Назад", callback_data="search:cancel")
    kb.adjust(1)
    return kb.as_markup()


def delete_confirm_kb():
    kb = InlineKeyboardBuilder()
    kb.button(text="✅ Да, удалить", callback_data="del:yes")
    kb.button(text="❌ Отмена", callback_data="del:cancel")
    kb.adjust(2)
    return kb.as_markup()


def steal_offer_kb():
    kb = InlineKeyboardBuilder()
    kb.button(text="✅", callback_data="accept")
    kb.button(text="❌", callback_data="reject")
    kb.button(text="🔢 №", callback_data="steal_jump")
    kb.button(text="⬅️ Назад", callback_data="back")
    kb.adjust(3, 1)
    return kb.as_markup()


def edit_menu_kb():
    kb = InlineKeyboardBuilder()
    kb.button(text="✏️ Изменить логин", callback_data="acc:edit:login")
    kb.button(text="🔑 Изменить пароль", callback_data="acc:edit:password")
    kb.button(text="📝 Коды подтверждения", callback_data="acc:codes")
    kb.button(text="⬅️ Назад", callback_data="acc:edit_back")
    kb.adjust(1)
    return kb.as_markup()


def issue_next_code_kb():
    kb = InlineKeyboardBuilder()
    kb.button(text="🔄 Другой код", callback_data="issue:nextcode")
    kb.adjust(1)
    return kb.as_markup()


async def safe_edit_text(msg: Message, text: str, reply_markup=None) -> None:
    for attempt in range(10):
        try:
            await msg.edit_text(text, reply_markup=reply_markup)
            return
        except TelegramBadRequest as e:
            err = str(e).lower()
            if "message is not modified" in err:
                try:
                    await msg.edit_reply_markup(reply_markup=reply_markup)
                except TelegramBadRequest:
                    pass
                return
            if "retry" in err or "flood" in err or "too many" in err or "wait" in err:
                await asyncio.sleep(0.35 + attempt * 0.12)
                continue
            raise


async def safe_bot_edit(bot, chat_id: int, message_id: int, text: str, reply_markup=None) -> None:
    for attempt in range(10):
        try:
            await bot.edit_message_text(
                chat_id=chat_id,
                message_id=message_id,
                text=text,
                reply_markup=reply_markup,
            )
            return
        except TelegramBadRequest as e:
            err = str(e).lower()
            if "message is not modified" in err:
                try:
                    await bot.edit_message_reply_markup(
                        chat_id=chat_id,
                        message_id=message_id,
                        reply_markup=reply_markup,
                    )
                except TelegramBadRequest:
                    pass
                return
            if "retry" in err or "flood" in err or "too many" in err or "wait" in err:
                await asyncio.sleep(0.35 + attempt * 0.12)
                continue
            raise


async def try_answer(cq: CallbackQuery, text: str = "", show_alert: bool = False) -> None:
    try:
        await cq.answer(text=text, show_alert=show_alert)
    except TelegramBadRequest:
        pass


def format_note_block(note: str) -> str:
    note = str(note or "").strip()
    if not note:
        return ""
    return f"\n\n⚠️ ПОМЕТКА:\n{note}"


def format_issue_offer_text(
    *,
    pos: str,
    game: str,
    version: str,
    login: str,
    password: str,
    note: str,
    header: str = "",
) -> str:
    body = f"{header}{pos}\n{game}\nВерсия: {version}\n{login}\n{password}"
    return body + format_note_block(note) + "\n\nЭтот аккаунт подойдёт?"


def build_issue_success_text(game: str, row_idx: int, pos: str, code: Optional[str], version: str = "") -> str:
    login = repo.get_account_login(game, row_idx)
    password = repo.get_account_password(game, row_idx)
    note = repo.get_account_note(game, row_idx)
    lines = ["✅ Вы выдали этот аккаунт", "", pos, game, f"Версия: {version or 'Standard'}", login, password]
    text = "\n".join(lines) + format_note_block(note)
    if code:
        text += f"\n\nКод подтверждения - {code}"
    return text

def render_positions_summary(game: str, row_idx: int) -> str:
    gs = repo.games[game]
    lines: List[str] = []
    cols_p2 = repo._get_cols(game, "П2 PS4/PS5")
    cols_p3p4 = repo._get_cols(game, "П3 PS4")
    cols_p3p5 = repo._get_cols(game, "П3 PS5")

    def add_lines(label: str, cols: List[int]):
        for c in cols:
            val = gs.ws.cell(row_idx, c).value
            has = isinstance(val, str) and val.strip() == "+"
            mark = "✅" if has else "❌"
            lines.append(f"• {label}: {mark}")

    add_lines("П2 PS4/PS5", cols_p2)
    add_lines("П3 PS4", cols_p3p4)
    add_lines("П3 PS5", cols_p3p5)

    body = "\n".join(lines) if lines else "• (нет колонок позиций)"
    return f"Позиции на аккаунте:\n{body}"


def format_account_card(game: str, row_idx: int) -> str:
    login = repo.get_account_login(game, row_idx)
    password = repo.get_account_password(game, row_idx)
    version = repo.get_account_version(game, row_idx) or "Standard"
    note = repo.get_account_note(game, row_idx)
    text = "\n".join([game, f"Версия: {version}", login, password])
    text += format_note_block(note)
    text += "\n\n" + render_positions_summary(game, row_idx)
    return text


async def refresh_account_message(msg: Message, game: str, row_idx: int, *, show_done: bool = False, show_code_button: bool = False):
    text = format_account_card(game, row_idx)
    kb = per_cell_buttons(game, row_idx, show_done=show_done, show_code_button=show_code_button)
    await safe_edit_text(msg, text, reply_markup=kb)


def per_cell_buttons(game: str, row_idx: int, *, show_done: bool = False, show_code_button: bool = False):
    """Кнопки по ячейкам + правка данных + назад; при show_done — завершение сценария «добавить аккаунт»."""
    kb = InlineKeyboardBuilder()
    cols_p2 = repo._get_cols(game, "П2 PS4/PS5")
    cols_p3p4 = repo._get_cols(game, "П3 PS4")
    cols_p3p5 = repo._get_cols(game, "П3 PS5")

    def add_buttons(label: str, cols: List[int]):
        for c in cols:
            has = repo.cell_has_plus(game, row_idx, c)
            text = ("❌ Убрать " + label if has else "➕ Вернуть " + label)
            kb.button(text=text, callback_data=f"acc:cell:{c}")

    add_buttons("П2 PS4/PS5", cols_p2)
    add_buttons("П3 PS4", cols_p3p4)
    add_buttons("П3 PS5", cols_p3p5)

    kb.button(text="⚠️ Пометка", callback_data="acc:note")
    if show_code_button:
        kb.button(text="🔐 Показать резервный код", callback_data="acc:revealcode")
    kb.button(text="✏️ Изменить данные", callback_data="acc:edit")
    if show_done:
        kb.button(text="✅ Готово", callback_data="add:done")
    kb.button(text="⬅️ Назад", callback_data="acc:back")
    kb.adjust(1)
    return kb.as_markup()


def card_markup(game: str, row_idx: int, mode: str):
    return per_cell_buttons(
        game,
        row_idx,
        show_done=(mode == "add"),
        show_code_button=(mode == "search"),
    )

# ---------- Bot ----------
class MenuText(BaseFilter):
    """Совпадение по подстроке (эмодзи в начале кнопки не мешают)."""

    def __init__(self, substr: str):
        self.substr = substr.lower()

    async def __call__(self, message: Message) -> bool:
        t = (message.text or "").lower()
        return self.substr in t


router = Router()
repo = GameRepo(EXCEL_PATH, MASTER_SHEET)

_issue_locks: Dict[int, asyncio.Lock] = {}


def _issue_lock(chat_id: int) -> asyncio.Lock:
    if chat_id not in _issue_locks:
        _issue_locks[chat_id] = asyncio.Lock()
    return _issue_locks[chat_id]


def admin_check(user_id: int) -> bool:
    return (not ADMIN_IDS) or (user_id in ADMIN_IDS)


STALE_UI_MSG = (
    "Это сообщение устарело. Действуй только с последним экраном сценария или начни заново с меню ниже."
)


async def _active_ui_matches(cq: CallbackQuery, state: FSMContext) -> bool:
    """Один активный message_id на сценарий — старые inline-кнопки не обрабатываем."""
    data = await state.get_data()
    expected = data.get("active_ui_message_id")
    if expected is None:
        return True
    if cq.message.message_id != int(expected):
        await try_answer(cq, STALE_UI_MSG, show_alert=True)
        return False
    return True


AUDIT_PROMPT = (
    "Отправь список почт сообщением или файлом .txt / .csv.\n"
    "Можно прислать файл как есть: логины с паролями, двоеточия и лишний текст отброшу, сверю только почты.\n"
    "В ответ придёт Excel: все найденные, ненайденные и дубли на отдельных вкладках."
)


# === Excel send/upload ===
@router.message(MenuText("загрузить excel"))
async def send_excel_file(m: Message, state: FSMContext):
    if not admin_check(m.from_user.id) or not can_manage_excel(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    await state.clear()
    if not EXCEL_PATH or not os.path.exists(EXCEL_PATH):
        await m.answer("Файл Excel не найден. Проверь EXCEL_PATH в .env")
        return

    await repo_call(lambda: repo.log_action(
        m.from_user.id,
        ACT_EXCEL_DOWN,
        detail="книга отправлена в чат",
    ))
    result = await save_and_push()
    if result == "fail":
        await m.answer("Не удалось сохранить книгу перед отправкой.")
        return

    try:
        if int(m.from_user.id) != EXCEL_PUSH_ID or result != "saved":
            doc = FSInputFile(EXCEL_PATH, filename=os.path.basename(EXCEL_PATH))
            await m.answer_document(
                document=doc,
                caption=("Это рабочий Excel-файл. "
                         "Отредактируй и пришли его сюда как документ.\n\n"
                         "Важно: закрой файл в Excel перед отправкой.")
            )
        await state.set_state(ExcelStates.WaitingUpload)
        sent = await m.answer("Жду новый .xlsx ⬇️", reply_markup=back_inline_kb())
        await state.update_data(active_ui_message_id=sent.message_id)
    except Exception as e:
        await m.answer(f"Ошибка при отправке файла: {e}")


@router.message(ExcelStates.WaitingUpload, F.text)
async def excel_waiting_text(m: Message, state: FSMContext):
    if await interrupt_if_main_menu(m, state):
        return
    await m.answer("Пришли файл .xlsx документом или выбери другое действие в меню ниже.")


@router.message(ExcelStates.WaitingUpload, F.document)
async def receive_excel(m: Message, state: FSMContext):
    if not admin_check(m.from_user.id) or not can_manage_excel(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return

    doc = m.document
    name = (doc.file_name or "").lower()
    if not name.endswith(".xlsx"):
        await m.answer("Нужен файл .xlsx. Пришли Excel-файл.", reply_markup=back_inline_kb())
        return

    # Всю замену — под замком записи: автосохранение не должно положить
    # старую книгу поверх только что загруженной.
    async with _get_save_gate():
        await _save_and_push_locked()
        # backup
        try:
            ts = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
            if os.path.exists(EXCEL_PATH):
                backup = f"{EXCEL_PATH}.bak_{ts}"
                shutil.copy2(EXCEL_PATH, backup)
        except Exception as e:
            await m.answer(f"⚠️ Не удалось сделать бэкап: {e}\nПродолжаю замену.")

        try:
            # direct download
            try:
                await m.bot.download(doc, destination=EXCEL_PATH)
            except Exception:
                file = await m.bot.get_file(doc.file_id)
                await m.bot.download_file(file.file_path, EXCEL_PATH)

            def _replaced():
                repo.load()
                repo.log_action(m.from_user.id, ACT_EXCEL_UP, detail="книга заменена загруженным файлом")

            await repo_call(_replaced)
            await _save_and_push_locked()
            await m.answer("✅ Файл получен и применён. Excel перезагружен.")
        except Exception as e:
            await m.answer(f"❌ Ошибка при замене файла: {e}")
        finally:
            await state.clear()
            await m.answer("Готово.", reply_markup=main_menu_kb(m.from_user.id))

# === Start / Main ===
@router.message(CommandStart())
async def start(m: Message, state: FSMContext):
    if not admin_check(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    await m.answer(
        "Привет! Панель управления аккаунтами.\n"
        "Выбери действие на клавиатуре ниже.",
        reply_markup=main_menu_kb(m.from_user.id),
    )
    await state.clear()

def _save_reply(result: str) -> str:
    if result == "saved":
        return "✅ Изменения сохранены. Файл отправлен."
    if result == "clean":
        return "Новых изменений нет."
    if result == "saved_not_sent":
        return "✅ Файл сохранён на диск, но отправить его в Telegram не удалось."
    return "❌ Не удалось сохранить."

# === Manual save ===
@router.message(F.text == "💾 Сохранить изменения")
async def manual_save_btn(m: Message):
    if not admin_check(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    await m.answer(_save_reply(await save_and_push()))

@router.message(Command("save"))
async def manual_save_cmd(m: Message):
    if not admin_check(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    await m.answer(_save_reply(await save_and_push()))


async def interrupt_if_main_menu(m: Message, state: FSMContext) -> bool:
    """Сброс сценария и переход по кнопке нижнего меню."""
    if not m.text or not admin_check(m.from_user.id):
        return False
    t = m.text.lower()
    if "добавить аккаунт" in t:
        await state.clear()
        await state.set_state(AddAccStates.ChoosingGame)
        sent = await m.answer(
            "В какую игру добавляем аккаунт? Напиши название или часть названия.",
            reply_markup=back_inline_kb(),
        )
        await state.update_data(active_ui_message_id=sent.message_id)
        return True
    if "проверить аккаунт" in t:
        if not is_audit_user(m.from_user.id):
            await m.answer("Доступ ограничен.")
            return True
        await state.clear()
        await state.set_state(CheckStates.WaitingLogin)
        sent = await m.answer("Пришли логин проблемного аккаунта.", reply_markup=back_inline_kb())
        await state.update_data(active_ui_message_id=sent.message_id)
        return True
    if "сверить аккаунты" in t:
        await state.clear()
        await state.set_state(AuditStates.WaitingLogins)
        sent = await m.answer(AUDIT_PROMPT, reply_markup=back_inline_kb())
        await state.update_data(active_ui_message_id=sent.message_id)
        return True
    if "поиск аккаунта" in t:
        await state.clear()
        await state.set_state(SearchStates.Entry)
        sent = await m.answer("Выбери действие:", reply_markup=search_entry_kb())
        await state.update_data(active_ui_message_id=sent.message_id)
        return True
    if "загрузить excel" in t:
        await state.clear()
        await send_excel_file(m, state)
        return True
    if "выдать игру" in t:
        await state.clear()
        await state.set_state(IssueStates.ChoosingGame)
        await state.update_data(actor_id=m.from_user.id)
        sent = await m.answer(
            "Какую выдаём? Напиши название или часть названия.",
            reply_markup=back_inline_kb(),
        )
        await state.update_data(active_ui_message_id=sent.message_id)
        return True
    if "сохранить изменения" in t or (m.text and m.text.strip().startswith("💾")):
        await state.clear()
        await m.answer(_save_reply(await save_and_push()))
        return True
    return False


# === Issue flow ===
@router.message(MenuText("выдать игру"))
async def issue_begin(m: Message, state: FSMContext):
    if not admin_check(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    await state.clear()
    await state.set_state(IssueStates.ChoosingGame)
    await state.update_data(actor_id=m.from_user.id)
    sent = await m.answer(
        "Какую выдаём? Напиши название или часть названия.",
        reply_markup=back_inline_kb(),
    )
    await state.update_data(active_ui_message_id=sent.message_id)

@router.message(IssueStates.ChoosingGame)
async def choose_game_input(m: Message, state: FSMContext):
    if not admin_check(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    if await interrupt_if_main_menu(m, state):
        return
    query = (m.text or "").strip()
    try:
        matches = repo.find_games_fuzzy(query, limit=12, score_cutoff=80)
    except Exception as e:
        await m.answer(f"Ошибка чтения Excel: {e}")
        return
    if not matches:
        await m.answer("Не нашёл совпадений ≥ 80%. Попробуй точнее.", reply_markup=back_inline_kb())
        return
    kb = InlineKeyboardBuilder()
    for name in matches:
        kb.button(text=name[:64], callback_data=f"game:{name}")
    kb.button(text="⬅️ Назад", callback_data="back")
    kb.adjust(1)
    sent = await m.answer("Выбери игру:", reply_markup=kb.as_markup())
    await state.update_data(active_ui_message_id=sent.message_id)

@router.callback_query(F.data.startswith("game:"))
async def select_game(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    await cq.answer()
    game = cq.data.split("game:", 1)[1]
    versions = repo.get_versions(game)
    await state.update_data(game=game, issue_versions=versions)
    await state.set_state(IssueStates.ChoosingVersion)
    await cq.message.edit_text(
        f"Игра: {game}\nСначала выбери версию:",
        reply_markup=edition_kb("issuever", versions, include_all=True),
    )
    await state.update_data(active_ui_message_id=cq.message.message_id)

@router.callback_query(F.data.startswith("issuever:"))
async def select_issue_version(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    data = await state.get_data()
    versions = data.get("issue_versions", [])
    token = cq.data.split(":", 1)[1]
    if token == "all":
        version = None
        label = "Все версии"
    else:
        try:
            version = versions[int(token)]
        except (ValueError, IndexError):
            await cq.answer("Список версий устарел. Начни заново.", show_alert=True)
            return
        label = version
    await cq.answer()
    await state.update_data(issue_version=version, issue_version_label=label)
    game = data["game"]
    await state.set_state(IssueStates.ChoosingPosition)
    await cq.message.edit_text(f"Игра: {game}\nВерсия: {label}\nВыбери позицию:", reply_markup=positions_kb())
    await state.update_data(active_ui_message_id=cq.message.message_id)

@router.callback_query(F.data == "back")
async def go_back(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    st = await state.get_state()
    data = await state.get_data()
    if data.get("active_ui_message_id") is not None:
        if not await _active_ui_matches(cq, state):
            return
    await cq.answer()
    if st == IssueStates.ChoosingVersion.state:
        await state.set_state(IssueStates.ChoosingGame)
        await cq.message.edit_text("Какую выдаём? Напиши название или часть названия.", reply_markup=back_inline_kb())
    elif st == IssueStates.ChoosingPosition.state:
        data = await state.get_data()
        game = data.get("game")
        versions = data.get("issue_versions") or repo.get_versions(game)
        await state.set_state(IssueStates.ChoosingVersion)
        await cq.message.edit_text(f"Игра: {game}\nВыбери версию:", reply_markup=edition_kb("issuever", versions, include_all=True))
    elif st == IssueStates.StealAwaitJump.state:
        await state.set_state(IssueStates.StealOffering)
        await offer_current(cq.message, state)
    elif st == AddAccStates.ChoosingEdition.state:
        await state.set_state(AddAccStates.ChoosingGame)
        await cq.message.edit_text("В какую игру добавляем аккаунт? Напиши название или часть названия.", reply_markup=back_inline_kb())
    elif st in (AddAccStates.WaitingNewEdition.state, AddAccStates.ChoosingMode.state):
        data = await state.get_data()
        game = data.get("add_game")
        versions = repo.get_versions(game)
        await state.update_data(add_versions=versions)
        await state.set_state(AddAccStates.ChoosingEdition)
        await cq.message.edit_text(f"Игра: {game}\nВыбери версию аккаунта или добавь новую:", reply_markup=edition_kb("addver", versions, include_new=True))
    elif st in (AddAccStates.WaitingCreds.state, AddAccStates.WaitingBulkCreds.state):
        await state.set_state(AddAccStates.ChoosingMode)
        data = await state.get_data()
        await cq.message.edit_text(f"Игра: {data.get('add_game')}\nВерсия: {data.get('add_version') or 'Standard'}\nКак добавляем?", reply_markup=add_mode_kb())
    elif st in (AddAccStates.AskRemove.state, AuditStates.WaitingLogins.state, CheckStates.WaitingLogin.state):
        await state.clear()
        await cq.message.edit_text("Действие отменено.")
        await cq.message.answer("Главное меню — выбери действие ниже.", reply_markup=main_menu_kb(cq.from_user.id))
    elif st in (SearchStates.WaitingLogin.state, SearchStates.AwaitDeleteLogin.state, SearchStates.Entry.state):
        await state.set_state(SearchStates.Entry)
        await cq.message.edit_text("Выбери действие:", reply_markup=search_entry_kb())
        await state.update_data(active_ui_message_id=cq.message.message_id)
    elif st in (
        SearchStates.AwaitLogin.state,
        SearchStates.AwaitPassword.state,
        SearchStates.AwaitNote.state,
        SearchStates.AwaitCodes.state,
    ):
        data = await state.get_data()
        game = data.get("game")
        row = data.get("row")
        mode = data.get("mode")
        await state.set_state(SearchStates.Showing)
        await cq.message.edit_text("Отменено.")
        if game and row is not None:
            sent = await cq.message.answer(
                format_account_card(game, row),
                reply_markup=card_markup(game, row, mode or ""),
            )
            await state.update_data(active_ui_message_id=sent.message_id)
    elif st in (
        IssueStates.Offering.state,
        IssueStates.StealDecision.state,
        IssueStates.StealOffering.state,
        IssueStates.StealWrapConfirm.state,
    ):
        game = data.get("game", "—")
        await state.set_state(IssueStates.ChoosingPosition)
        await cq.message.edit_text(f"Игра: {game}\nВыбери позицию:", reply_markup=positions_kb())
    else:
        await state.clear()
        await cq.message.edit_text("Главное меню. Выбирай действие.")
        await cq.message.answer("Готово.", reply_markup=main_menu_kb(cq.from_user.id))

@router.callback_query(F.data.startswith("pos:"))
async def select_position(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    await cq.answer()
    mapping = {"pos:P2": "П2 PS4/PS5", "pos:P3PS4": "П3 PS4", "pos:P3PS5": "П3 PS5"}
    pos = mapping[cq.data]
    data = await state.get_data()
    game = data["game"]

    selected_version = data.get("issue_version")
    queue: List[Tuple[int, int]] = [(acc.row_idx, col) for acc, col in repo.iter_free_accounts(game, pos, selected_version)]
    await state.update_data(
        position=pos,
        queue=queue,
        ptr=0,
        steal_mode=False,
        current=None,
        steal_idx=0,
        actor_id=cq.from_user.id,
    )

    if queue:
        await state.set_state(IssueStates.Offering)
        await offer_current(cq.message, state)
    else:
        await state.set_state(IssueStates.StealDecision)
        await cq.message.edit_text("Закончилась эта позиция. Воровать?", reply_markup=yes_no_back_kb())
        await state.update_data(active_ui_message_id=cq.message.message_id)

async def offer_current(msg: Message, state: FSMContext):
    chat_id = msg.chat.id
    async with _issue_lock(chat_id):
        await _offer_current_impl(msg, state)


async def _offer_current_impl(msg: Message, state: FSMContext):
    data = await state.get_data()
    game = data["game"]
    pos = data.get("position", "")
    queue: List[Tuple[int, int]] = data.get("queue", [])
    ptr: int = data.get("ptr", 0)
    steal_mode: bool = data.get("steal_mode", False)

    if steal_mode:
        gs = repo.games[game]
        selected_version = data.get("issue_version")
        all_rows = [acc.row_idx for acc in gs.accounts if selected_version is None or (repo.get_account_version(game, acc.row_idx) or "Standard").casefold() == selected_version.casefold()]
        n = len(all_rows)
        if n == 0:
            await safe_edit_text(msg, "Больше аккаунтов нет.", reply_markup=back_inline_kb())
            await state.update_data(active_ui_message_id=msg.message_id)
            return

        steal_idx = int(data.get("steal_idx", 0))
        if steal_idx < 0 or steal_idx >= n:
            steal_idx = 0
            await state.update_data(steal_idx=0)

        row = all_rows[steal_idx]
        login = repo.get_account_login(game, row)
        password = repo.get_account_password(game, row)
        await state.update_data(current=(row, None))
        version = repo.get_account_version(game, row) or "Standard"
        note = repo.get_account_note(game, row)
        actor_id = int(data.get("actor_id") or 0)
        if actor_id:
            await repo_call(lambda: repo.log_row(
                actor_id,
                ACT_VIEW,
                game,
                row,
                position=pos,
                detail="листает все аккаунты",
            ))
        text = format_issue_offer_text(
            header=f"Ворование · аккаунт {steal_idx + 1} из {n}\n",
            pos=pos,
            game=game,
            version=version,
            login=login,
            password=password,
            note=note,
        )
        await safe_edit_text(msg, text, reply_markup=steal_offer_kb())
        await state.update_data(active_ui_message_id=msg.message_id)
        return

    if ptr >= len(queue):
        await state.set_state(IssueStates.StealDecision)
        await safe_edit_text(
            msg,
            "Закончились аккаунты с этой позицией. Воровать?",
            reply_markup=yes_no_back_kb(),
        )
        await state.update_data(active_ui_message_id=msg.message_id)
        return

    row_idx, col_idx = queue[ptr]
    login = repo.get_account_login(game, row_idx)
    password = repo.get_account_password(game, row_idx)

    await state.update_data(current=(row_idx, col_idx))
    version = repo.get_account_version(game, row_idx) or "Standard"
    note = repo.get_account_note(game, row_idx)
    actor_id = int(data.get("actor_id") or 0)
    if actor_id:
        await repo_call(lambda: repo.log_row(
            actor_id,
            ACT_VIEW,
            game,
            row_idx,
            position=pos,
            detail="очередь свободных",
        ))
    await safe_edit_text(
        msg,
        format_issue_offer_text(
            pos=pos,
            game=game,
            version=version,
            login=login,
            password=password,
            note=note,
        ),
        reply_markup=accept_kb(),
    )
    await state.update_data(active_ui_message_id=msg.message_id)

@router.callback_query(F.data == "reject")
async def reject_offer(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await try_answer(cq, "Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    await try_answer(cq)
    await asyncio.sleep(0)
    data = await state.get_data()
    steal_mode: bool = data.get("steal_mode", False)
    if steal_mode:
        game = data["game"]
        gs = repo.games[game]
        selected_version = data.get("issue_version")
        all_rows = [acc.row_idx for acc in gs.accounts if selected_version is None or (repo.get_account_version(game, acc.row_idx) or "Standard").casefold() == selected_version.casefold()]
        n = len(all_rows)
        if n == 0:
            await offer_current(cq.message, state)
            return
        steal_idx = int(data.get("steal_idx", 0))
        old_idx = steal_idx
        steal_idx = (steal_idx + 1) % n
        if steal_idx == 0 and old_idx == n - 1:
            await state.set_state(IssueStates.StealWrapConfirm)
            await state.update_data(steal_idx=0)
            await safe_edit_text(
                cq.message,
                "Прокрутка аккаунтов начинается заново. Продолжаем?",
                reply_markup=wrap_confirm_kb(),
            )
            await state.update_data(active_ui_message_id=cq.message.message_id)
            return
        await state.update_data(steal_idx=steal_idx)
        await offer_current(cq.message, state)
        return

    ptr = data.get("ptr", 0) + 1
    await state.update_data(ptr=ptr)
    await offer_current(cq.message, state)

@router.callback_query(F.data == "accept")
async def accept_offer(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await try_answer(cq, "Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    data = await state.get_data()
    game = data["game"]
    pos = data.get("position", "")
    current = data.get("current")
    steal_mode: bool = data.get("steal_mode", False)

    if not current:
        await try_answer(cq, "Не удалось получить текущий аккаунт.", show_alert=True)
        return

    await try_answer(cq)
    await asyncio.sleep(0)

    if steal_mode:
        row_idx, col_idx = current[0], None
    else:
        row_idx, col_idx = current

    version = repo.get_account_version(game, row_idx) or "Standard"

    def _issue():
        if col_idx is not None:
            repo.remove_plus(game, row_idx, col_idx)
        code_value = repo.pop_first_code(game, row_idx)
        repo.log_row(
            cq.from_user.id,
            ACT_ISSUED,
            game,
            row_idx,
            position=pos,
            detail=("резервный код показан" if code_value else "кодов не было"),
        )
        return code_value

    try:
        code = await repo_call(_issue)
    except Exception as e:
        await try_answer(cq, f"Ошибка: {e}", show_alert=True)
        return
    remaining = repo.get_codes(game, row_idx)
    text = build_issue_success_text(game, row_idx, pos, code, version)
    if remaining:
        await state.set_state(IssueStates.IssuedCode)
        await state.update_data(
            issued_game=game,
            issued_row=row_idx,
            issued_pos=pos,
            issued_version=version,
            issued_steal=steal_mode,
        )
        await safe_edit_text(cq.message, text, reply_markup=issue_next_code_kb())
    else:
        await safe_edit_text(cq.message, text, reply_markup=None)
        await state.clear()

@router.callback_query(F.data == "steal_yes")
async def steal_yes(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    await cq.answer()
    await state.update_data(steal_mode=True, steal_idx=0, current=None)
    await state.set_state(IssueStates.StealOffering)
    await offer_current(cq.message, state)

@router.callback_query(F.data == "steal_jump")
async def steal_jump_ask(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    data = await state.get_data()
    game = data.get("game")
    selected_version = data.get("issue_version")
    n = sum(1 for acc in repo.games[game].accounts if selected_version is None or (repo.get_account_version(game, acc.row_idx) or "Standard").casefold() == selected_version.casefold())
    if n == 0:
        await cq.answer("Нет аккаунтов.", show_alert=True)
        return
    await cq.answer()
    await state.update_data(steal_jump_total=n, active_ui_message_id=cq.message.message_id)
    await state.set_state(IssueStates.StealAwaitJump)
    await cq.message.edit_text(
        f"Напиши номер аккаунта от 1 до {n} (ответом в чат).\n"
        f"Это порядковый номер в списке выдачи, не номер строки в Excel.",
        reply_markup=back_inline_kb(),
    )


@router.message(IssueStates.StealAwaitJump, F.text)
async def steal_jump_apply(m: Message, state: FSMContext):
    if not admin_check(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    if await interrupt_if_main_menu(m, state):
        return
    data = await state.get_data()
    n = int(data.get("steal_jump_total", 0))
    mid = data.get("active_ui_message_id")
    if n <= 0 or not mid:
        await state.clear()
        await m.answer("Сессия сброшена. Начни выдачу снова.", reply_markup=main_menu_kb(m.from_user.id))
        return
    try:
        num = int((m.text or "").strip())
    except ValueError:
        await m.answer(f"Нужно целое число от 1 до {n}.")
        return
    if num < 1 or num > n:
        await m.answer(f"От 1 до {n}.")
        return
    await state.update_data(steal_idx=num - 1)
    await state.set_state(IssueStates.StealOffering)
    try:
        await m.delete()
    except Exception:
        pass
    async with _issue_lock(m.chat.id):
        data = await state.get_data()
        game = data["game"]
        pos = data.get("position", "")
        gs = repo.games[game]
        selected_version = data.get("issue_version")
        all_rows = [acc.row_idx for acc in gs.accounts if selected_version is None or (repo.get_account_version(game, acc.row_idx) or "Standard").casefold() == selected_version.casefold()]
        n2 = len(all_rows)
        steal_idx = int(data.get("steal_idx", 0))
        if steal_idx < 0 or steal_idx >= n2:
            steal_idx = 0
        row = all_rows[steal_idx]
        login = repo.get_account_login(game, row)
        password = repo.get_account_password(game, row)
        await state.update_data(current=(row, None), actor_id=m.from_user.id)
        version = repo.get_account_version(game, row) or "Standard"
        note = repo.get_account_note(game, row)
        await repo_call(lambda: repo.log_row(
            m.from_user.id,
            ACT_VIEW,
            game,
            row,
            position=pos,
            detail="листает все аккаунты",
        ))
        text = format_issue_offer_text(
            header=f"Ворование · аккаунт {steal_idx + 1} из {n2}\n",
            pos=pos,
            game=game,
            version=version,
            login=login,
            password=password,
            note=note,
        )
        await safe_bot_edit(m.bot, m.chat.id, mid, text, reply_markup=steal_offer_kb())


@router.callback_query(F.data == "issue:nextcode")
async def issue_next_code_handler(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await try_answer(cq, "Доступ ограничен.", show_alert=True)
        return
    if await state.get_state() != IssueStates.IssuedCode.state:
        await try_answer(cq, "Это сообщение устарело.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    await try_answer(cq)
    data = await state.get_data()
    game = data.get("issued_game")
    row = data.get("issued_row")
    pos = data.get("issued_pos")
    version = data.get("issued_version", "")
    if not game or row is None:
        await state.clear()
        return
    def _next_code():
        code_value = repo.pop_first_code(game, int(row))
        repo.log_row(
            cq.from_user.id,
            ACT_NEXT_CODE,
            game,
            int(row),
            position=pos or "",
            detail=("код списан" if code_value else "кодов не было"),
        )
        return code_value

    code = await repo_call(_next_code)
    if not code:
        text = build_issue_success_text(game, int(row), pos, None, version)
        await safe_edit_text(cq.message, text, reply_markup=None)
        await state.clear()
        return
    remaining = repo.get_codes(game, int(row))
    text = build_issue_success_text(game, int(row), pos, code, version)
    if remaining:
        await safe_edit_text(cq.message, text, reply_markup=issue_next_code_kb())
    else:
        await safe_edit_text(cq.message, text, reply_markup=None)
        await state.clear()


@router.callback_query(F.data == "steal_no")
async def steal_no(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    await cq.answer()
    data = await state.get_data()
    game = data.get("game", "—")
    await state.set_state(IssueStates.ChoosingPosition)
    await cq.message.edit_text(f"Игра: {game}\nВыбери позицию:", reply_markup=positions_kb())

@router.callback_query(F.data == "wrap_yes")
async def wrap_yes(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    await cq.answer()
    await state.update_data(steal_idx=0, current=None)
    await state.set_state(IssueStates.StealOffering)
    await offer_current(cq.message, state)

@router.callback_query(F.data == "wrap_no")
async def wrap_no(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    await cq.answer()
    data = await state.get_data()
    game = data.get("game", "—")
    await state.set_state(IssueStates.ChoosingPosition)
    await cq.message.edit_text(f"Игра: {game}\nВыбери позицию:", reply_markup=positions_kb())

@router.message(Command("reload"))
async def reload_cmd(m: Message):
    if not admin_check(m.from_user.id):
        await m.reply("Доступ ограничен.")
        return
    try:
        async with _get_save_gate():
            await _save_and_push_locked()
            await repo_call(lambda: repo.load())
            await _save_and_push_locked()
        await m.reply("Excel перезагружен.")
    except Exception as e:
        await m.reply(f"Ошибка: {e}")

@router.message(Command("help"))
async def help_cmd(m: Message):
    if not admin_check(m.from_user.id):
        await m.reply("Доступ ограничен.")
        return
    await m.reply(
        "Команды:\n"
        "• /reload — перечитать Excel\n"
        "• /save — сохранить Excel\n\n"
        "Клавиатура: выдача, поиск, добавление, сверка и сохранение.\n"
        "Кнопка «📥 Внести в базу» в рабочем чате вносит купленный аккаунт: почта, пароль, коды.\n"
        "Excel и проверка одного аккаунта есть только у владельцев.",
        reply_markup=main_menu_kb(m.from_user.id),
    )

# === Поиск аккаунта + Редактирование ===
@router.message(MenuText("поиск аккаунта"))
async def search_start(m: Message, state: FSMContext):
    if not admin_check(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    await state.clear()
    await state.set_state(SearchStates.Entry)
    sent = await m.answer("Выбери действие:", reply_markup=search_entry_kb())
    await state.update_data(active_ui_message_id=sent.message_id)


@router.callback_query(F.data == "search:find")
async def search_find_cb(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    await cq.answer()
    await state.set_state(SearchStates.WaitingLogin)
    await cq.message.edit_text("Пришли логин (email) аккаунта.", reply_markup=back_inline_kb())


@router.callback_query(F.data == "search:delete")
async def search_delete_cb(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    await cq.answer()
    await state.set_state(SearchStates.AwaitDeleteLogin)
    await cq.message.edit_text(
        "Пришли логин (email) аккаунта, который нужно удалить из таблицы.",
        reply_markup=back_inline_kb(),
    )


@router.callback_query(F.data == "search:cancel")
async def search_cancel_cb(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    await cq.answer()
    await state.clear()
    await cq.message.edit_text("Главное меню.", reply_markup=None)
    await cq.message.answer("Готово.", reply_markup=main_menu_kb(cq.from_user.id))


@router.message(SearchStates.Entry)
async def search_entry_stray_text(m: Message, state: FSMContext):
    if await interrupt_if_main_menu(m, state):
        return
    await m.answer("Нажми кнопку под предыдущим сообщением или выбери пункт в меню ниже.")


async def _show_search_account(msg: Message, state: FSMContext, game: str, row: int, *, edit: bool = False, user_id: int = 0):
    await state.update_data(mode="search", game=game, row=row, actor_id=user_id)
    await state.set_state(SearchStates.Showing)
    if user_id:
        await repo_call(lambda: repo.log_row(user_id, ACT_SEARCH, game, row, detail="карточка по логину"))
    text = format_account_card(game, row)
    kb = card_markup(game, row, "search")
    if edit:
        await safe_edit_text(msg, text, reply_markup=kb)
        await state.update_data(active_ui_message_id=msg.message_id)
        return
    sent = await msg.answer(text, reply_markup=kb)
    await state.update_data(active_ui_message_id=sent.message_id)


@router.message(SearchStates.WaitingLogin)
async def search_by_login(m: Message, state: FSMContext):
    if not admin_check(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    if await interrupt_if_main_menu(m, state):
        return

    login = (m.text or "").strip()
    found = repo.find_accounts_by_login(login)
    if not found:
        await repo_call(lambda: repo.log_action(
            m.from_user.id,
            ACT_SEARCH,
            login=login,
            detail="не найден",
        ))
        await m.answer("Не нашёл такой логин. Проверь написание.", reply_markup=back_inline_kb())
        return

    if len(found) == 1:
        game, acc = found[0]
        await _show_search_account(m, state, game, acc.row_idx, user_id=m.from_user.id)
        return

    hits = [(game, acc.row_idx) for game, acc in found]
    await state.update_data(search_hits=hits)
    kb = InlineKeyboardBuilder()
    for i, (game, row) in enumerate(hits):
        version = repo.get_account_version(game, row) or "Standard"
        kb.button(text=f"{game} ({version})"[:64], callback_data=f"searchhit:{i}")
    kb.button(text="⬅️ Назад", callback_data="back")
    kb.adjust(1)
    sent = await m.answer(
        f"Логин найден в {len(hits)} играх. Выбери нужную:",
        reply_markup=kb.as_markup(),
    )
    await state.update_data(active_ui_message_id=sent.message_id)


@router.callback_query(F.data.startswith("searchhit:"))
async def search_hit_pick(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    data = await state.get_data()
    hits = data.get("search_hits") or []
    try:
        idx = int(cq.data.split(":", 1)[1])
        game, row = hits[idx]
    except (ValueError, IndexError, TypeError):
        await cq.answer("Список устарел. Найди логин заново.", show_alert=True)
        return
    await cq.answer()
    await _show_search_account(cq.message, state, game, int(row), edit=True, user_id=cq.from_user.id)


@router.message(SearchStates.AwaitDeleteLogin)
async def delete_by_login(m: Message, state: FSMContext):
    if not admin_check(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    if await interrupt_if_main_menu(m, state):
        return
    login = (m.text or "").strip()
    found = repo.find_accounts_by_login(login)
    if not found:
        await m.answer("Не нашёл такой логин. Проверь написание.", reply_markup=back_inline_kb())
        return
    if len(found) == 1:
        game, acc = found[0]
        await state.update_data(del_game=game, del_row=acc.row_idx, del_login=acc.login)
        sent = await m.answer(
            f"Удалить аккаунт «{acc.login}» из игры «{game}»?\n"
            f"Строка будет удалена из листа Excel.",
            reply_markup=delete_confirm_kb(),
        )
        await state.update_data(active_ui_message_id=sent.message_id)
        return
    hits = [(game, acc.row_idx, acc.login) for game, acc in found]
    await state.update_data(del_hits=hits)
    kb = InlineKeyboardBuilder()
    for i, (game, _row, _login) in enumerate(hits):
        kb.button(text=game[:64], callback_data=f"delpick:{i}")
    kb.button(text="⬅️ Назад", callback_data="back")
    kb.adjust(1)
    sent = await m.answer(
        f"Логин найден в {len(hits)} играх. Из какой удалить?",
        reply_markup=kb.as_markup(),
    )
    await state.update_data(active_ui_message_id=sent.message_id)


@router.callback_query(F.data.startswith("delpick:"))
async def delete_hit_pick(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    data = await state.get_data()
    hits = data.get("del_hits") or []
    try:
        idx = int(cq.data.split(":", 1)[1])
        game, row, login = hits[idx]
    except (ValueError, IndexError, TypeError):
        await cq.answer("Список устарел. Начни удаление заново.", show_alert=True)
        return
    await cq.answer()
    await state.update_data(del_game=game, del_row=row, del_login=login)
    await cq.message.edit_text(
        f"Удалить аккаунт «{login}» из игры «{game}»?\n"
        f"Строка будет удалена из листа Excel.",
        reply_markup=delete_confirm_kb(),
    )


@router.callback_query(F.data == "del:yes")
async def delete_confirm_yes(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    data = await state.get_data()
    game = data.get("del_game")
    row = data.get("del_row")
    if not game or row is None:
        await cq.answer("Данные устарели.", show_alert=True)
        return
    await cq.answer()
    await repo_call(lambda: (
        repo.log_row(cq.from_user.id, ACT_DELETED, game, int(row), detail="строка удалена"),
        repo.delete_account_row(game, int(row)),
    ))
    await state.clear()
    await cq.message.edit_text("✅ Аккаунт удалён из списка этой игры.")
    await cq.message.answer("Готово.", reply_markup=main_menu_kb(cq.from_user.id))


@router.callback_query(F.data == "del:cancel")
async def delete_confirm_no(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    await cq.answer()
    await state.set_state(SearchStates.Entry)
    await cq.message.edit_text("Выбери действие:", reply_markup=search_entry_kb())


@router.callback_query(F.data == "acc:back")
async def search_back(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    await cq.answer()
    data = await state.get_data()
    mode = data.get("mode")
    await state.clear()
    if mode == "add":
        await cq.message.edit_text("✅ Аккаунт добавлен.\n\nГлавное меню — выбери действие ниже.", reply_markup=None)
    else:
        await cq.message.edit_text("Главное меню — выбери действие ниже.", reply_markup=None)
    await cq.message.answer("Готово.", reply_markup=main_menu_kb(cq.from_user.id))

@router.callback_query(F.data.startswith("acc:cell:"))
async def toggle_specific_cell(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return

    data = await state.get_data()
    if data.get("mode") not in ("search", "add"):
        await cq.answer("Контекст потерян. Начни снова: поиск или добавление аккаунта.", show_alert=True)
        return

    game = data["game"]
    row = data["row"]
    try:
        col = int(cq.data.split("acc:cell:", 1)[1])
    except ValueError:
        await cq.answer("Некорректная колонка.", show_alert=True)
        return

    has = repo.cell_has_plus(game, row, col)
    label = repo.position_label_for_col(game, col)
    mode = data.get("mode") or ""

    def _toggle():
        repo.set_cell_plus(game, row, col, not has)
        repo.log_row(
            cq.from_user.id,
            ACT_SLOT,
            game,
            row,
            position=label,
            detail=("убрал" if has else "вернул"),
        )

    await repo_call(_toggle)
    await refresh_account_message(cq.message, game, row, show_done=(mode == "add"), show_code_button=(mode == "search"))
    await cq.answer("Убрано" if has else "Добавлено")


@router.callback_query(F.data == "acc:revealcode")
async def reveal_backup_code(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    data = await state.get_data()
    if data.get("mode") != "search":
        await cq.answer("Кнопка доступна из поиска аккаунта.", show_alert=True)
        return
    game = data.get("game")
    row = data.get("row")
    if not game or row is None:
        await cq.answer("Карточка устарела.", show_alert=True)
        return

    def _take():
        code_value = repo.pop_first_code(game, row)
        repo.log_row(
            cq.from_user.id,
            ACT_CODE,
            game,
            row,
            detail=("код списан" if code_value else "кодов не было"),
        )
        return code_value

    code = await repo_call(_take)
    if code:
        await cq.answer()
        await cq.message.answer(f"Резервный код списан:\n{code}")
    else:
        await cq.answer("Резервных кодов нет. Нажатие записано.", show_alert=True)
    await refresh_account_message(cq.message, game, row, show_code_button=True)


@router.callback_query(F.data == "acc:edit")
async def edit_entrypoint(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    await cq.answer()
    await state.set_state(SearchStates.EditMenu)
    await cq.message.edit_reply_markup(reply_markup=edit_menu_kb())

@router.callback_query(F.data == "acc:edit_back")
async def edit_back_to_show(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    await cq.answer()
    data = await state.get_data()
    game = data["game"]
    row = data["row"]
    await state.set_state(SearchStates.Showing)
    mode = data.get("mode") or ""
    await cq.message.edit_text(
        format_account_card(game, row),
        reply_markup=card_markup(game, row, mode),
    )

@router.callback_query(F.data == "acc:edit:login")
async def edit_login_ask(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    await cq.answer()
    await state.set_state(SearchStates.AwaitLogin)
    sent = await cq.message.answer(
        "Отправь новый логин для этого аккаунта.\n\n(Чтобы отменить — нажми «⬅️ Назад»)",
        reply_markup=back_inline_kb(),
    )
    await state.update_data(active_ui_message_id=sent.message_id)

@router.callback_query(F.data == "acc:edit:password")
async def edit_password_ask(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    await cq.answer()
    await state.set_state(SearchStates.AwaitPassword)
    sent = await cq.message.answer(
        "Отправь новый пароль для этого аккаунта.\n\n(Чтобы отменить — нажми «⬅️ Назад»)",
        reply_markup=back_inline_kb(),
    )
    await state.update_data(active_ui_message_id=sent.message_id)


@router.callback_query(F.data == "acc:note")
async def acc_note_prompt(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    await cq.answer()
    data = await state.get_data()
    game, row = data.get("game"), data.get("row")
    current = repo.get_account_note(game, row) if game and row else ""
    await state.set_state(SearchStates.AwaitNote)
    prompt = "Отправь пометку для менеджеров. Она будет видна при поиске и выдаче аккаунта.\n\nЧтобы удалить текущую пометку, отправь: -"
    if current:
        prompt += f"\n\nТекущая пометка: {current}"
    sent = await cq.message.answer(prompt, reply_markup=back_inline_kb())
    await state.update_data(active_ui_message_id=sent.message_id)


@router.message(SearchStates.AwaitNote)
async def acc_note_save(m: Message, state: FSMContext):
    if not admin_check(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    if await interrupt_if_main_menu(m, state):
        return
    data = await state.get_data()
    game, row = data.get("game"), data.get("row")
    note = (m.text or "").strip()
    if len(note) > 500:
        await m.answer("Пометка слишком длинная. Максимум 500 символов.", reply_markup=back_inline_kb())
        return
    cleared = note in ("-", "—", "/clear")
    mode = data.get("mode") or ""

    def _note():
        repo.set_account_note(game, row, "" if cleared else note)
        repo.log_row(m.from_user.id, ACT_NOTE, game, row, detail=("пометка удалена" if cleared else "пометка сохранена"))

    await repo_call(_note)
    await state.set_state(SearchStates.Showing)
    await m.answer("✅ Пометка удалена." if cleared else "✅ Пометка сохранена.")
    sent = await m.answer(format_account_card(game, row), reply_markup=card_markup(game, row, mode))
    await state.update_data(active_ui_message_id=sent.message_id)


@router.callback_query(F.data == "acc:codes")
async def acc_codes_prompt(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    data = await state.get_data()
    if data.get("mode") not in ("search", "add"):
        await cq.answer("Контекст потерян.", show_alert=True)
        return
    await cq.answer()
    await state.set_state(SearchStates.AwaitCodes)
    sent = await cq.message.answer(
        "Пришли коды: одна строка — один код.\n"
        "Текущий список в Excel будет заменён на присланный.",
        reply_markup=back_inline_kb(),
    )
    await state.update_data(active_ui_message_id=sent.message_id)


@router.message(SearchStates.AwaitCodes)
async def acc_codes_save(m: Message, state: FSMContext):
    if not admin_check(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    if await interrupt_if_main_menu(m, state):
        return
    data = await state.get_data()
    game = data["game"]
    row = data["row"]
    lines = [ln.strip() for ln in (m.text or "").splitlines() if ln.strip()]
    mode = data.get("mode") or ""

    def _codes():
        repo.set_codes(game, row, lines)
        repo.log_row(m.from_user.id, ACT_CODES, game, row, detail=f"в списке кодов: {len(lines)}")

    await repo_call(_codes)
    await state.set_state(SearchStates.Showing)
    await m.answer("✅ Коды сохранены в таблице.")
    sent = await m.answer(
        format_account_card(game, row),
        reply_markup=card_markup(game, row, mode),
    )
    await state.update_data(active_ui_message_id=sent.message_id)


@router.message(SearchStates.AwaitLogin)
async def edit_login_set(m: Message, state: FSMContext):
    if not admin_check(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    if await interrupt_if_main_menu(m, state):
        return
    new_login = (m.text or "").strip()
    data = await state.get_data()
    game = data["game"]
    row = data["row"]
    mode = data.get("mode") or ""
    old_login = repo.get_account_login(game, row)

    def _login():
        repo.set_login(game, row, new_login)
        repo.log_action(
            m.from_user.id,
            ACT_LOGIN,
            game=game,
            version=repo.get_account_version(game, row) or "Standard",
            login=new_login,
            note=repo.get_account_note(game, row),
            detail=f"было: {old_login}",
        )

    await repo_call(_login)
    await state.set_state(SearchStates.Showing)
    await m.answer("✅ Логин обновлён.")
    sent = await m.answer(
        format_account_card(game, row),
        reply_markup=card_markup(game, row, mode),
    )
    await state.update_data(active_ui_message_id=sent.message_id)

@router.message(SearchStates.AwaitPassword)
async def edit_password_set(m: Message, state: FSMContext):
    if not admin_check(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    if await interrupt_if_main_menu(m, state):
        return
    new_password = (m.text or "").strip()
    data = await state.get_data()
    game = data["game"]
    row = data["row"]
    mode = data.get("mode") or ""

    def _password():
        repo.set_password(game, row, new_password)
        repo.log_row(m.from_user.id, ACT_PASSWORD, game, row, detail="пароль изменён")

    await repo_call(_password)
    await state.set_state(SearchStates.Showing)
    await m.answer("✅ Пароль обновлён.")
    sent = await m.answer(
        format_account_card(game, row),
        reply_markup=card_markup(game, row, mode),
    )
    await state.update_data(active_ui_message_id=sent.message_id)

# === Добавить аккаунт ===
@router.message(MenuText("добавить аккаунт"))
async def add_acc_begin(m: Message, state: FSMContext):
    if not admin_check(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    await state.clear()
    await state.set_state(AddAccStates.ChoosingGame)
    sent = await m.answer(
        "В какую игру добавляем аккаунт? Напиши название или часть названия.",
        reply_markup=back_inline_kb(),
    )
    await state.update_data(active_ui_message_id=sent.message_id)

@router.message(AddAccStates.ChoosingGame)
async def add_acc_choose_game(m: Message, state: FSMContext):
    if not admin_check(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    if await interrupt_if_main_menu(m, state):
        return
    query = (m.text or "").strip()
    try:
        matches = repo.find_games_fuzzy(query, limit=12, score_cutoff=80)
    except Exception as e:
        await m.answer(f"Ошибка чтения Excel: {e}")
        return
    if not matches:
        await m.answer("Не нашёл совпадений ≥ 80%. Попробуй точнее.", reply_markup=back_inline_kb())
        return
    kb = InlineKeyboardBuilder()
    for name in matches:
        kb.button(text=name[:64], callback_data=f"addgame:{name}")
    kb.button(text="⬅️ Назад", callback_data="back")
    kb.adjust(1)
    sent = await m.answer("Выбери игру:", reply_markup=kb.as_markup())
    await state.update_data(active_ui_message_id=sent.message_id)

@router.callback_query(F.data.startswith("addgame:"))
async def add_acc_selected_game(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    await cq.answer()
    game = cq.data.split("addgame:", 1)[1]
    versions = repo.get_versions(game)
    await state.update_data(add_game=game, add_versions=versions)
    await state.set_state(AddAccStates.ChoosingEdition)
    await cq.message.edit_text(
        f"Игра: {game}\nВыбери версию аккаунта или добавь новую:",
        reply_markup=edition_kb("addver", versions, include_new=True),
    )
    await state.update_data(active_ui_message_id=cq.message.message_id)

@router.callback_query(F.data.startswith("addver:"))
async def add_acc_choose_edition(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    data = await state.get_data()
    token = cq.data.split(":", 1)[1]
    if token == "new":
        await cq.answer()
        await state.set_state(AddAccStates.WaitingNewEdition)
        await cq.message.edit_text("Напиши название версии, например Standard, Ultimate, Deluxe или Gold:", reply_markup=back_inline_kb())
        await state.update_data(active_ui_message_id=cq.message.message_id)
        return
    versions = data.get("add_versions", [])
    try:
        version = versions[int(token)]
    except (ValueError, IndexError):
        await cq.answer("Список версий устарел. Начни добавление заново.", show_alert=True)
        return
    if version == "Standard":
        version = "Standard"
    await cq.answer()
    await state.update_data(add_version=version)
    await state.set_state(AddAccStates.ChoosingMode)
    game = data.get("add_game")
    await cq.message.edit_text(f"Игра: {game}\nВерсия: {version or 'Standard'}\nКак добавляем?", reply_markup=add_mode_kb())
    await state.update_data(active_ui_message_id=cq.message.message_id)

@router.message(AddAccStates.WaitingNewEdition)
async def add_acc_new_edition_text(m: Message, state: FSMContext):
    if not admin_check(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    if await interrupt_if_main_menu(m, state):
        return
    version = repo.canonicalize_version_name((await state.get_data()).get("add_game", ""), (m.text or "").strip())
    if not version or len(version) > 64:
        await m.answer("Название версии должно содержать от 1 до 64 символов.", reply_markup=back_inline_kb())
        return
    await state.update_data(add_version=version)
    await state.set_state(AddAccStates.ChoosingMode)
    data = await state.get_data()
    sent = await m.answer(f"Игра: {data.get('add_game')}\nВерсия: {version}\nКак добавляем?", reply_markup=add_mode_kb())
    await state.update_data(active_ui_message_id=sent.message_id)

@router.callback_query(F.data.startswith("addmode:"))
async def add_acc_choose_mode(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    mode = cq.data.split(":", 1)[1]
    await cq.answer()
    if mode == "single":
        await state.set_state(AddAccStates.WaitingCreds)
        prompt = ("Отправь данные одного аккаунта: первая строка — логин, вторая — пароль, дальше (по строке) — коды.\n\n"
                  "email@example.com\nPassword123\nUPwrPT\nbweRf2")
    else:
        await state.set_state(AddAccStates.WaitingBulkCreds)
        prompt = (
            "Отправь аккаунты пачкой — можно как есть, текст от поставщика чистить не нужно.\n\n"
            "Пойму и простой список, и карточки вида «Аккаунт 1 из 20»: почта, пароль "
            "(в том числе строка Joy.Fp.10! | … |), короткие коды. "
            "Пустые строки, заголовки заказа и длинные ключи отбросятся сами.\n\n"
            "Если не влезает в одно сообщение Telegram — пришли .txt файлом."
        )
    await cq.message.edit_text(prompt, reply_markup=back_inline_kb())
    await state.update_data(active_ui_message_id=cq.message.message_id)

@router.message(AddAccStates.WaitingCreds)
async def add_acc_receive_creds(m: Message, state: FSMContext):
    if not admin_check(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    if await interrupt_if_main_menu(m, state):
        return
    text = (m.text or "").strip()
    parsed, parse_error = parse_bulk_accounts(text)
    if parsed:
        if len(parsed) > 1:
            await m.answer(
                f"В сообщении {len(parsed)} аккаунтов. Для пачки выбери «📚 Пачка аккаунтов».",
                reply_markup=back_inline_kb(),
            )
            return
        login, password, codes = parsed[0]
    else:
        parts = [line.strip() for line in text.splitlines() if line.strip()]
        if len(parts) < 2:
            if " " in text:
                first, rest = text.split(" ", 1)
                parts = [first.strip(), rest.strip()]
        if len(parts) < 2:
            await m.answer(
                parse_error or (
                    "Нужны минимум логин и пароль, затем при желании коды (по строке).\n"
                    "Можно прислать карточку как есть — с пустыми строками и лишним текстом."
                ),
                reply_markup=back_inline_kb(),
            )
            return
        login, password = parts[0], parts[1]
        codes = parts[2:] if len(parts) > 2 else []
    data = await state.get_data()
    game = data.get("add_game")

    def _add_one():
        new_row = repo.add_account_next_row(game, login, password, codes=codes if codes else None, version=data.get("add_version", ""))
        repo.log_row(
            m.from_user.id,
            ACT_ADDED,
            game,
            new_row,
            detail=f"резервных кодов: {len(codes or [])}",
        )
        return new_row

    try:
        new_row = await repo_call(_add_one)
    except Exception as e:
        await m.answer(f"Не удалось добавить аккаунт: {e}")
        return

    await state.update_data(mode="add", game=game, row=new_row)
    await state.set_state(AddAccStates.AskRemove)

    card = format_account_card(game, new_row) + "\n\nКнопки ниже — позиции. «Готово» — завершить."
    sent = await m.answer(card, reply_markup=per_cell_buttons(game, new_row, show_done=True))
    await state.update_data(active_ui_message_id=sent.message_id)


_EMAIL_IN_TEXT_RE = re.compile(r"(?i)[a-z0-9._%+\-]+@[a-z0-9.\-]+\.[a-z]{2,}")
_SKIP_ACCOUNT_LINE_RE = re.compile(
    r"(?i)^(аккаунт\b|заказ\b|осталось\b|выполнил\b|количество\b|в рублях\b|"
    r"поставщик\b|отправил\b|получил\b)"
)
_EDITION_LINE_NAMES = {
    "standard", "standart", "ultimate", "deluxe", "gold", "premium",
    "extra", "essential", "complete", "definitive", "goty",
}


def _is_backup_blob(value: str) -> bool:
    compact = re.sub(r"\s+", "", value or "")
    return len(compact) >= 40 and bool(re.fullmatch(r"[A-Za-z0-9+\-/=]+", compact))


def _is_recovery_code(value: str) -> bool:
    s = str(value or "").strip()
    if not s or " " in s or "@" in s or _is_backup_blob(s):
        return False
    if s.casefold() in _EDITION_LINE_NAMES:
        return False
    return bool(re.fullmatch(r"[A-Za-z0-9_\-]{4,16}", s))


def _password_score(value: str) -> int:
    s = str(value or "").strip()
    if not s or "@" in s or " " in s or _is_backup_blob(s):
        return -10
    if _SKIP_ACCOUNT_LINE_RE.search(s) or s.casefold() in _EDITION_LINE_NAMES:
        return -10
    score = 1
    if re.search(r"[A-Z]", s) and re.search(r"\d", s):
        score += 3
    if re.search(r"[.!_\-]", s):
        score += 3
    if s.islower() and s.isalnum():
        score -= 2
    if _is_recovery_code(s) and len(s) <= 8:
        score -= 1
    if not (3 <= len(s) <= 64):
        score -= 5
    return score


def _parse_one_supplier_account(login: str, body_lines: List[str]) -> Optional[Tuple[str, str, List[str]]]:
    cleaned: List[str] = []
    for line in body_lines:
        s = str(line or "").strip()
        if not s or s == "---":
            continue
        if _SKIP_ACCOUNT_LINE_RE.search(s) or _is_backup_blob(s):
            continue
        if s.casefold() in _EDITION_LINE_NAMES:
            continue
        if not any(ch.isalnum() for ch in s):
            continue
        cleaned.append(s)
    if not cleaned:
        return None

    password = None
    pw_idx = None
    for i, s in enumerate(cleaned):
        if "|" not in s:
            continue
        parts = [x.strip() for x in s.split("|") if x.strip() and "@" not in x]
        cand = parts[0] if parts else ""
        if cand and 3 <= len(cand) <= 64:
            password, pw_idx = cand, i
            break
    if password is None:
        ranked = sorted(
            ((_password_score(s), i, s) for i, s in enumerate(cleaned)),
            reverse=True,
        )
        if ranked and ranked[0][0] >= 1:
            _, pw_idx, password = ranked[0]
        else:
            for i, s in enumerate(cleaned):
                if not _is_recovery_code(s) or len(s) > 10:
                    password, pw_idx = s, i
                    break
            if password is None and ranked:
                _, pw_idx, password = ranked[0]
    if not password or pw_idx is None:
        return None
    codes = [s for s in cleaned[pw_idx + 1:] if _is_recovery_code(s)]
    return login.strip(), password, codes


def parse_supplier_accounts(raw_text: str) -> List[Tuple[str, str, List[str]]]:
    """Pull login/password/short codes out of supplier order cards."""
    text = (raw_text or "").replace("\r", "")
    matches = list(_EMAIL_IN_TEXT_RE.finditer(text))
    if not matches:
        return []
    accounts = []
    seen = set()
    for i, match in enumerate(matches):
        login = match.group(0)
        key = login.casefold()
        if key in seen:
            continue
        seen.add(key)
        start = match.end()
        end = matches[i + 1].start() if i + 1 < len(matches) else len(text)
        parsed = _parse_one_supplier_account(login, text[start:end].split("\n"))
        if parsed:
            accounts.append(parsed)
    return accounts


def parse_bulk_accounts(raw_text: str):
    """Accept pair-per-line lists, separated blocks, or messy supplier pastes."""
    raw_lines = [line.strip() for line in (raw_text or "").replace("\r", "").split("\n")]
    if not any(line for line in raw_lines):
        return [], "Список пустой."

    # Compact format: one account per line: login | password | code1;code2
    compact = [line for line in raw_lines if line and line != "---"]
    if compact and all("|" in line for line in compact):
        accounts = []
        for line in compact:
            parts = [x.strip() for x in line.split("|")]
            if len(parts) < 2 or not parts[0] or not parts[1]:
                return [], f"Не удалось разобрать строку: {line}"
            codes = []
            if len(parts) > 2:
                codes = [x.strip() for x in re.split(r"[,;]", "|".join(parts[2:])) if x.strip()]
            accounts.append((parts[0], parts[1], codes))
        return accounts, ""

    supplier = parse_supplier_accounts(raw_text)
    if supplier:
        return supplier, ""

    blocks, current = [], []
    for line in raw_lines:
        if not line or line == "---":
            if current:
                blocks.append(current); current = []
        else:
            current.append(line)
    if current:
        blocks.append(current)
    # A single unseparated block with an even number of lines is interpreted as login/password pairs.
    if len(blocks) == 1 and len(blocks[0]) > 2 and len(blocks[0]) % 2 == 0:
        lines = blocks[0]
        return [(lines[i], lines[i+1], []) for i in range(0, len(lines), 2)], ""
    accounts = []
    for i, block in enumerate(blocks, 1):
        if len(block) < 2:
            return [], f"В блоке №{i} не хватает пароля."
        accounts.append((block[0], block[1], block[2:]))
    return accounts, ""


@router.message(AddAccStates.WaitingBulkCreds)
async def add_acc_receive_bulk(m: Message, state: FSMContext):
    if not admin_check(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    if await interrupt_if_main_menu(m, state):
        return
    raw_text = (m.text or "").strip()
    if m.document:
        name = (m.document.file_name or "").lower()
        if not name.endswith((".txt", ".csv", ".log")):
            await m.answer("Для пачки нужен текст в чат или файл .txt / .csv.", reply_markup=back_inline_kb())
            return
        try:
            buf = BytesIO()
            await m.bot.download(m.document, destination=buf)
            raw_text = decode_uploaded_text(buf.getvalue())
        except Exception as e:
            await m.answer(f"Не удалось прочитать файл: {e}", reply_markup=back_inline_kb())
            return
    accounts, error = parse_bulk_accounts(raw_text)
    if error:
        await m.answer(f"❌ {error}\nПроверь формат и отправь список ещё раз.", reply_markup=back_inline_kb())
        return
    if not accounts:
        await m.answer("Не нашёл аккаунтов в сообщении.", reply_markup=back_inline_kb())
        return
    logins = [a[0].casefold() for a in accounts]
    duplicates = sorted({x for x in logins if logins.count(x) > 1})
    if duplicates:
        await m.answer("В списке есть повторяющиеся логины: " + ", ".join(duplicates[:10]) + ". Удали дубли и отправь заново.", reply_markup=back_inline_kb())
        return
    data = await state.get_data()
    game = data.get("add_game")
    version = data.get("add_version", "")
    def _add_many():
        added_rows = []
        for login, password, codes in accounts:
            row = repo.add_account_next_row(game, login, password, codes=codes or None, version=version)
            repo.log_row(
                m.from_user.id,
                ACT_ADDED,
                game,
                row,
                detail=f"резервных кодов: {len(codes or [])}",
            )
            added_rows.append((row, login))
        return added_rows

    try:
        added = await repo_call(_add_many)
    except Exception as e:
        await m.answer(f"⚠️ Ошибка при добавлении аккаунтов: {e}\nПроверь Excel перед повторной отправкой.")
        return
    await state.clear()
    await m.answer(
        f"✅ Добавлено аккаунтов: {len(added)}\nИгра: {game}\nВерсия: {version or 'Standard'}\n\n"
        "Все стандартные позиции отмечены доступными (+). При необходимости можно открыть аккаунт через поиск и изменить позиции.",
        reply_markup=main_menu_kb(m.from_user.id),
    )


@router.callback_query(F.data == "add:done")
async def add_acc_done(cq: CallbackQuery, state: FSMContext):
    if not admin_check(cq.from_user.id):
        await cq.answer("Доступ ограничен.", show_alert=True)
        return
    if not await _active_ui_matches(cq, state):
        return
    data = await state.get_data()
    if data.get("mode") != "add":
        await cq.answer("Сначала добавь аккаунт.", show_alert=True)
        return
    await cq.answer()
    await state.clear()
    await cq.message.edit_text("✅ Аккаунт добавлен.\n\nГлавное меню — выбери действие ниже.", reply_markup=None)
    await cq.message.answer("Готово.", reply_markup=main_menu_kb(cq.from_user.id))

# === Сверка аккаунтов по списку логинов ===
def decode_uploaded_text(data: bytes) -> str:
    if data.startswith(b"\xff\xfe") or data.startswith(b"\xfe\xff"):
        return data.decode("utf-16", errors="replace")
    for enc in ("utf-8-sig", "utf-8", "cp1251"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace")


_EMAIL_TLDS = {
    "com", "ru", "net", "org", "gg", "io", "me", "co", "uk", "de", "fr", "ua", "kz",
    "pro", "info", "online", "shop", "store", "xyz", "pw", "su", "by", "app", "dev",
    "live", "site", "cloud", "email", "us", "eu", "tv", "cc", "ws", "biz", "club",
    "world", "space", "fun", "vip", "top", "game", "games", "plus", "icu", "tech",
    "group", "company", "digital", "services", "community", "international",
}
_EMAIL_MULTI_TLDS = {"co.uk", "com.ru", "net.ru", "org.ru", "com.ua", "co.il", "com.br", "org.uk", "ac.uk", "com.kz"}
_EMAIL_LOCAL_CHARS = set("abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789._%+-")


def _longest_tld_prefix(label: str) -> str:
    low = label.lower()
    found = ""
    for tld in _EMAIL_TLDS:
        if low.startswith(tld) and len(tld) > len(found):
            found = tld
    return found


def _domain_from_labels(labels: List[str]) -> str:
    labels = [part for part in labels if part]
    while len(labels) >= 2:
        pair = f"{labels[-2].lower()}.{labels[-1].lower()}"
        if pair in _EMAIL_MULTI_TLDS:
            return ".".join(labels)
        last = labels[-1].lower()
        if last in _EMAIL_TLDS:
            return ".".join(labels)
        trimmed = _longest_tld_prefix(last)
        if trimmed:
            labels[-1] = trimmed
            return ".".join(labels)
        labels.pop()
    return ""


def parse_emails_from_text(raw: str) -> List[str]:
    """Вытащить только почты. Пароль, двоеточие и прочий текст рядом отбрасываются."""
    text = raw or ""
    found: List[str] = []
    seen = set()
    start = 0
    while True:
        at = text.find("@", start)
        if at < 0:
            break
        local_end = at
        local_start = at
        while local_start > 0 and text[local_start - 1] in _EMAIL_LOCAL_CHARS:
            local_start -= 1
        local = text[local_start:local_end].strip("._%+-")
        labels: List[str] = []
        buf: List[str] = []
        i = at + 1
        size = len(text)
        while i < size:
            ch = text[i]
            if ch == ".":
                if not buf:
                    break
                labels.append("".join(buf))
                buf = []
                i += 1
                if i >= size or not (text[i].isalnum() or text[i] == "-"):
                    break
                continue
            if ch.isalnum() or ch == "-":
                buf.append(ch)
                i += 1
                continue
            break
        if buf:
            labels.append("".join(buf))
        domain = _domain_from_labels(labels)
        if local and domain and len(local) <= 64 and any(ch.isalnum() for ch in local):
            email = f"{local}@{domain}"
            key = email.casefold()
            if key not in seen:
                seen.add(key)
                found.append(email)
            start = at + 1 + len(domain)
        else:
            start = at + 1
    return found


def _duplicate_kind(games: List[str]) -> str:
    unique_games = {game.casefold() for game in games}
    if len(games) < 2:
        return ""
    if len(unique_games) == 1:
        return "несколько раз в одной игре"
    if len(unique_games) == len(games):
        return "в разных играх"
    return "и в одной игре, и в разных"


@router.message(MenuText("сверить аккаунты"))
async def audit_begin(m: Message, state: FSMContext):
    if not admin_check(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    await state.clear()
    await state.set_state(AuditStates.WaitingLogins)
    sent = await m.answer(AUDIT_PROMPT, reply_markup=back_inline_kb())
    await state.update_data(active_ui_message_id=sent.message_id)


async def _audit_raw_from_message(m: Message) -> Optional[str]:
    if m.document:
        name = (m.document.file_name or "").lower()
        if not name.endswith((".txt", ".csv", ".log")):
            return None
        buf = BytesIO()
        await m.bot.download(m.document, destination=buf)
        return decode_uploaded_text(buf.getvalue())
    text = (m.text or "").strip()
    return text or None


@router.message(AuditStates.WaitingLogins)
async def audit_receive_logins(m: Message, state: FSMContext):
    if not admin_check(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    if await interrupt_if_main_menu(m, state):
        return
    if m.document:
        name = (m.document.file_name or "").lower()
        if not name.endswith((".txt", ".csv", ".log")):
            await m.answer(
                "Для сверки нужен текстовый файл .txt (или .csv). Можно также прислать список обычным сообщением.",
                reply_markup=back_inline_kb(),
            )
            return
    try:
        raw = await _audit_raw_from_message(m)
    except Exception as e:
        await m.answer(f"Не удалось прочитать файл: {e}", reply_markup=back_inline_kb())
        return
    unique = parse_emails_from_text(raw or "")
    if not unique:
        await m.answer(
            "Не нашёл почт. Отправь адреса текстом или файлом .txt, по одной на строку.",
            reply_markup=back_inline_kb(),
        )
        return
    status = await m.answer(f"Сверяю {len(unique)} почт…")
    wb = __import__("openpyxl").Workbook()
    found_ws = wb.active
    found_ws.title = "Все аккаунты"
    missing_ws = wb.create_sheet("Не найденные")
    duplicate_ws = wb.create_sheet("Дубли")
    found_ws.append(["Почта", "Игра", "Версия"])
    missing_ws.append(["Почта"])
    duplicate_ws.append(["Почта", "Игра", "Версия", "Записей в базе", "Какой повтор"])
    found_count = 0
    missing = []
    duplicate_logins = []
    for login in unique:
        matches = repo.find_accounts_by_login(login)
        if not matches:
            missing.append(login)
            missing_ws.append([login])
            continue
        found_count += 1
        game_names = [game for game, _acc in matches]
        kind = _duplicate_kind(game_names)
        if kind:
            duplicate_logins.append(login)
        for game, acc in matches:
            version = repo.get_account_version(game, acc.row_idx) or "Standard"
            found_ws.append([login, game, version])
            if kind:
                duplicate_ws.append([login, game, version, len(matches), kind])
    for sheet, widths in (
        (found_ws, (38, 48, 18)),
        (missing_ws, (38,)),
        (duplicate_ws, (38, 48, 18, 18, 36)),
    ):
        for idx, width in enumerate(widths, start=1):
            sheet.column_dimensions[chr(64 + idx)].width = width
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = f"A1:{chr(64 + len(widths))}{max(sheet.max_row, 2)}"
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    await m.answer_document(
        BufferedInputFile(output.getvalue(), filename=f"sverka_akkauntov_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"),
        caption=(
            f"Сверка завершена.\nВсего почт: {len(unique)}\nНайдено: {found_count}\n"
            f"Не найдено: {len(missing)}\nДубли: {len(duplicate_logins)}\n\n"
            "Вкладки: Все аккаунты, Не найденные, Дубли."
        ),
    )
    with contextlib.suppress(Exception):
        await status.delete()
    if missing:
        preview = "\n".join(f"• {x}" for x in missing[:40])
        tail = f"\n… и ещё {len(missing)-40} (полный список в Excel)" if len(missing) > 40 else ""
        await m.answer(f"❌ Не найдены в базе ({len(missing)}):\n{preview}{tail}")
    else:
        await m.answer("✅ Все переданные аккаунты найдены в базе.")
    if duplicate_logins:
        preview = "\n".join(f"• {x}" for x in duplicate_logins[:40])
        tail = f"\n… и ещё {len(duplicate_logins)-40} (полный список на вкладке «Дубли»)" if len(duplicate_logins) > 40 else ""
        await m.answer(f"⚠️ Дубли в базе ({len(duplicate_logins)}):\n{preview}{tail}")
    await state.clear()
    await m.answer("Готово.", reply_markup=main_menu_kb(m.from_user.id))


def _pack_messages(chunks: List[str], limit: int = 3500) -> List[str]:
    messages: List[str] = []
    current = ""
    for chunk in chunks:
        piece = chunk if not current else "\n\n" + chunk
        if current and len(current) + len(piece) > limit:
            messages.append(current)
            current = chunk
        else:
            current += piece
    if current:
        messages.append(current)
    return messages


def build_login_report(login: str) -> List[str]:
    events = repo.journal_events_for_login(login)
    found = repo.find_accounts_by_login(login)
    header = f"Аккаунт: {login}\nСобытий в журнале: {len(events)}"
    if found:
        places = []
        for game, acc in found:
            version = repo.get_account_version(game, acc.row_idx) or "Standard"
            places.append(f"{game} ({version})")
        header += "\nСейчас в базе: " + "; ".join(places)
    else:
        header += "\nСейчас в базе этой почты нет."
    if not events:
        header += (
            "\n\nЗаписей нет. В журнал перенесены выдачи с 24 ноября 2026. "
            "Поиски, просмотры и коды до обновления бота не сохранялись."
        )
        return [header]
    blocks = []
    for ev in events:
        vals = list(ev) + [""] * 9
        stamp, name, action, game, version, _login, position, note, detail = vals[:9]
        lines = [f"{stamp}", f"{name} · {action}"]
        if game:
            lines.append(str(game))
        if version:
            lines.append(f"Версия: {version}")
        if position:
            lines.append(f"Позиция: {position}")
        if detail:
            lines.append(str(detail))
        if note:
            lines.append(f"Пометка: {note}")
        blocks.append("\n".join(lines))
    return _pack_messages([header, *blocks])


@router.message(MenuText("проверить аккаунт"))
async def check_account_begin(m: Message, state: FSMContext):
    if not admin_check(m.from_user.id) or not is_audit_user(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    await state.clear()
    await state.set_state(CheckStates.WaitingLogin)
    sent = await m.answer("Пришли логин проблемного аккаунта.", reply_markup=back_inline_kb())
    await state.update_data(active_ui_message_id=sent.message_id)


@router.message(CheckStates.WaitingLogin)
async def check_account_login(m: Message, state: FSMContext):
    if not is_audit_user(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    if await interrupt_if_main_menu(m, state):
        return
    login = (m.text or "").strip()
    if not login:
        await m.answer("Пришли логин.", reply_markup=back_inline_kb())
        return
    messages = await repo_call(lambda: build_login_report(login))
    for text in messages:
        await m.answer(text)
    await state.clear()
    await m.answer("Готово.", reply_markup=main_menu_kb(m.from_user.id))


# === Оптовый кабинет JoyStick Store → «📥 Внести в базу» ===
#
# В рабочем чате магазина под каждым купленным аккаунтом стоят почта с
# паролем PSN и кнопка «📥 Внести в базу» — ссылка сюда: /start acc_<номер>.
#
# Бот показывает логин и пароль и спрашивает, в какую игру добавить; дальше
# версия — и аккаунт в таблице, а на экране его карточка, как после обычного
# «Добавить аккаунт». Почту, пароль PSN и резервные коды бот забирает у
# кабинета сам; коды — в «Коды», выдаются покупателям по одному, целиком в
# боте не показываются. Пароля почты и ключа 2FA кабинет боту не отдаёт.
#
# Нажали кнопку снова — бот смотрит, есть ли этот аккаунт у него в таблице:
# нет — снова предлагает добавить; есть — пишет, где он, и спрашивает,
# добавить ли ещё куда-то.
#
# .env:
#   STOCK_API_URL=https://bis.joystickstore.net
#   STOCK_API_KEY=ключ из кабинета (Права → Магазины → Бот склада)

cab_router = Router()

CAB_PREFIX = "acc_"
CAB_TOKEN_RE = re.compile(r"^[A-Za-z0-9_-]{16,40}$")
CAB_STALE = "Это сообщение устарело. Нажми «📥 Внести в базу» в чате ещё раз."
CAB_ASK_GAME = "В какую игру добавляем аккаунт? Напиши название или часть названия."
_cab_locks: Dict[int, asyncio.Lock] = {}


class CabStates(StatesGroup):
    AskAgain = State()
    ChoosingGame = State()
    ChoosingVersion = State()
    WaitingVersion = State()


def cabinet_ready() -> bool:
    """Ключ уходит в заголовке — только по https (http — лишь для проверки на этой же машине)."""
    if not STOCK_API_URL or len(STOCK_API_KEY) < 20:
        return False
    low = STOCK_API_URL.lower()
    return low.startswith("https://") or low.startswith(("http://127.0.0.1", "http://localhost"))


class CabinetError(Exception):
    def __init__(self, status: int, message: str, data: Optional[dict] = None):
        super().__init__(message)
        self.status = status
        self.message = message
        self.data = data or {}


async def cabinet_call(path: str, payload: dict) -> dict:
    """POST в кабинет с ключом магазина. Ответ — словарь с ok; иначе CabinetError
    (status 0 — бот не подключён, -1 — кабинет не ответил)."""
    if not cabinet_ready():
        raise CabinetError(0, "бот не подключён к кабинету")
    try:
        timeout = aiohttp.ClientTimeout(total=15)
        async with aiohttp.ClientSession(timeout=timeout) as session:
            async with session.post(
                STOCK_API_URL + path,
                json=payload,
                headers={"x-stock-key": STOCK_API_KEY},
            ) as resp:
                try:
                    data = await resp.json(content_type=None)
                except Exception:
                    data = None
                if not isinstance(data, dict):
                    data = {}
                if resp.status == 200 and data.get("ok"):
                    return data
                raise CabinetError(resp.status, str(data.get("error") or f"кабинет ответил {resp.status}"), data)
    except CabinetError:
        raise
    except (aiohttp.ClientError, asyncio.TimeoutError, OSError):
        raise CabinetError(-1, "кабинет не отвечает")


def cab_error_text(e: CabinetError) -> str:
    if e.status == 0:
        return ("Бот не подключён к кабинету: в .env нет STOCK_API_URL и STOCK_API_KEY "
                "(или адрес не https). Сообщи владельцу.")
    if e.status == -1:
        return "Кабинет не отвечает. Аккаунт не добавлен — попробуй ещё раз через минуту."
    if e.status == 404 and e.message == "not found":
        return ("Кабинет не узнал ключ бота. Скорее всего, в .env не тот STOCK_API_KEY "
                "или его сменили в кабинете — сообщи владельцу.")
    if e.status == 404:
        return "Такого аккаунта в кабинете нет. Нажми кнопку под сообщением в чате ещё раз."
    if e.status == 409:
        return ("Кабинет считает этот аккаунт уже внесённым и второй раз не отдаёт — "
                "значит, кабинет ещё старой версии. Сообщи владельцу: его нужно обновить.")
    if e.status == 410:
        return ("Этот аккаунт в заказе заменили или убрали. "
                "Добавь новый — кнопкой под свежим сообщением в чате.")
    if e.status == 422:
        return ("Аккаунт не разобрался на почту и пароль — его нужно добавить вручную. "
                "Целиком он у владельца магазина в кабинете.")
    if e.status == 429:
        return "Слишком часто. Подожди минуту и нажми ещё раз."
    return f"Кабинет ответил ошибкой: {e.message}"


def cab_staff_name(user) -> str:
    try:
        uid = int(user.id)
    except (TypeError, ValueError, AttributeError):
        return "неизвестно"
    return STAFF_NAMES.get(uid) or (getattr(user, "full_name", "") or "").strip()[:40] or str(uid)


def _cab_lock(user_id: int) -> asyncio.Lock:
    if user_id not in _cab_locks:
        _cab_locks[user_id] = asyncio.Lock()
    return _cab_locks[user_id]


async def _cab_tg(call, *args, **kwargs):
    """Телеграм просит подождать (слишком частые сообщения) — ждём и повторяем."""
    for _ in range(3):
        try:
            return await call(*args, **kwargs)
        except TelegramRetryAfter as e:
            await asyncio.sleep(min(float(getattr(e, "retry_after", 1) or 1), 30) + 0.3)
    return await call(*args, **kwargs)


def _cab_head(data: dict) -> str:
    return "\n".join(["📥 Внести в базу", "", str(data.get("cab_email") or ""), str(data.get("cab_pass") or "")])


def _cab_cancel_row(kb: InlineKeyboardBuilder) -> None:
    kb.button(text="✖️ Отмена", callback_data="cab:cancel")


def _cab_games_kb(games: List[str]):
    kb = InlineKeyboardBuilder()
    for i, name in enumerate(games):
        kb.button(text=name[:64], callback_data=f"cabg:{i}")
    _cab_cancel_row(kb)
    kb.adjust(1)
    return kb.as_markup()


def _cab_suggest(item: str) -> List[str]:
    """Игры из таблицы, похожие на товар заказа."""
    item = str(item or "").strip()
    if not item or not repo.games:
        return []
    try:
        return repo.find_games_fuzzy(item, limit=6, score_cutoff=70)
    except Exception:
        return []


def _cab_where(login: str) -> List[Tuple[str, int]]:
    """Где этот логин уже лежит в таблице: (игра, строка)."""
    if not login:
        return []
    try:
        return [(g, acc.row_idx) for g, acc in repo.find_accounts_by_login(login)]
    except Exception:
        return []


async def _cab_ui(msg: Message, state: FSMContext, text: str, kb, *, edit: bool) -> Message:
    if edit:
        await _cab_tg(safe_edit_text, msg, text, reply_markup=kb)
        await state.update_data(active_ui_message_id=msg.message_id)
        return msg
    sent = await _cab_tg(msg.answer, text, reply_markup=kb)
    await state.update_data(active_ui_message_id=sent.message_id)
    return sent


async def _cab_show_games(msg: Message, state: FSMContext, *, edit: bool) -> None:
    data = await state.get_data()
    games = _cab_suggest(data.get("cab_item", ""))
    await state.update_data(cab_games=games)
    await state.set_state(CabStates.ChoosingGame)
    await _cab_ui(msg, state, _cab_head(data) + "\n\n" + CAB_ASK_GAME, _cab_games_kb(games), edit=edit)


async def _cab_show_versions(msg: Message, state: FSMContext, game: str, *, edit: bool) -> None:
    data = await state.get_data()
    versions = list(repo.get_versions(game))
    # Версия из заказа — первой, но только настоящая: уже есть у этой игры или
    # известное издание (Deluxe, Ultimate…). Сумма пополнения («2199 ₴»),
    # тариф подписки и прочее из заказа версией не становятся.
    ed = str(data.get("cab_ed") or "").strip()
    want = repo.canonicalize_version_name(game, ed) if ed and not is_amount_version(ed) else ""
    known = {v.casefold() for v in versions}
    if want and (want.casefold() in known or repo._normalize_edition_token(want)):
        versions = [v for v in versions if v.casefold() != want.casefold()]
        versions.insert(0, want)
    versions = versions[:30]
    await state.update_data(cab_game=game, cab_versions=versions)
    await state.set_state(CabStates.ChoosingVersion)
    kb = InlineKeyboardBuilder()
    for i, v in enumerate(versions):
        kb.button(text=v[:60], callback_data=f"cabv:{i}")
    kb.button(text="➕ Добавить новую версию", callback_data="cabv:new")
    kb.button(text="⬅️ Назад", callback_data="cab:games")
    _cab_cancel_row(kb)
    kb.adjust(1)
    await _cab_ui(msg, state, f"Игра: {game}\nВыбери версию аккаунта или добавь новую:", kb.as_markup(), edit=edit)


async def _cab_check(cq: CallbackQuery, state: FSMContext, *states) -> Optional[dict]:
    """Доступ, свежесть кнопки и шаг сценария. None — уже ответили."""
    if not admin_check(cq.from_user.id):
        await try_answer(cq, "Доступ ограничен.", show_alert=True)
        return None
    if not await _active_ui_matches(cq, state):
        return None
    st = await state.get_state()
    data = await state.get_data()
    if not data.get("cab_token") or (states and st not in {x.state for x in states}):
        await try_answer(cq, CAB_STALE, show_alert=True)
        return None
    return data


@cab_router.message(CommandStart(deep_link=True, magic=F.args.startswith(CAB_PREFIX)))
async def cab_start(m: Message, state: FSMContext, command: CommandObject):
    # Кнопку из чата Телеграм присылает командой «/start» (номер аккаунта в
    # ней скрыт). В переписке от неё остаётся голое «/start» — нажмут на
    # него, и бот получит пустой /start с приветствием. Убираем её сразу:
    # входящие сообщения в личке бот удалять может.
    with contextlib.suppress(Exception):
        await m.delete()
    if not admin_check(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    await state.clear()
    menu = main_menu_kb(m.from_user.id)
    token = (command.args or "")[len(CAB_PREFIX):].strip()
    if not CAB_TOKEN_RE.fullmatch(token):
        await m.answer("Ссылка битая. Нажми «📥 Внести в базу» под сообщением в чате ещё раз.", reply_markup=menu)
        return
    try:
        info = await cabinet_call("/api/stock/peek", {"token": token})
    except CabinetError as e:
        await m.answer(cab_error_text(e), reply_markup=menu)
        return
    if info.get("state") == "stale":
        await m.answer(cab_error_text(CabinetError(410, "")), reply_markup=menu)
        return
    if not info.get("ready") or not info.get("email"):
        await m.answer(cab_error_text(CabinetError(422, "")), reply_markup=menu)
        return
    await state.update_data(
        cab_token=token,
        cab_num=str(info.get("num") or ""),
        cab_idx=int(info.get("idx") or 1),
        cab_total=int(info.get("total") or 1),
        cab_item=str(info.get("item") or "")[:120],
        cab_ed=str(info.get("ed") or "")[:60],
        cab_email=str(info.get("email") or "")[:120],
        cab_pass=str(info.get("pass") or "")[:120],
    )
    data = await state.get_data()
    # Есть ли он уже в таблице — решает таблица бота, а не кабинет.
    where = _cab_where(data["cab_email"])
    if where:
        games = []
        for g, _ in where:
            if g not in games:
                games.append(g)
        kb = InlineKeyboardBuilder()
        kb.button(text="➕ Добавить ещё", callback_data="cab:again")
        kb.button(text="✖️ Нет", callback_data="cab:cancel")
        kb.adjust(1)
        await state.set_state(CabStates.AskAgain)
        await _cab_ui(m, state, _cab_head(data) + "\n\nЭтот аккаунт уже есть в базе: " + ", ".join(games) +
                      ".\nДобавить его ещё куда-то?", kb.as_markup(), edit=False)
        return
    await _cab_show_games(m, state, edit=False)


@cab_router.callback_query(F.data == "cab:again")
async def cab_again(cq: CallbackQuery, state: FSMContext):
    data = await _cab_check(cq, state, CabStates.AskAgain)
    if data is None:
        return
    await try_answer(cq)
    await _cab_show_games(cq.message, state, edit=True)


@cab_router.message(CabStates.ChoosingGame, F.text, ~F.text.startswith("/"))
async def cab_game_text(m: Message, state: FSMContext):
    if not admin_check(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    if await interrupt_if_main_menu(m, state):
        return
    query = (m.text or "").strip()
    try:
        matches = repo.find_games_fuzzy(query, limit=12, score_cutoff=80)
    except Exception as e:
        await m.answer(f"Ошибка чтения Excel: {e}")
        return
    if not matches:
        kb = InlineKeyboardBuilder()
        _cab_cancel_row(kb)
        await m.answer("Не нашёл совпадений ≥ 80%. Попробуй точнее.", reply_markup=kb.as_markup())
        return
    await state.update_data(cab_games=matches)
    await _cab_ui(m, state, "Выбери игру:", _cab_games_kb(matches), edit=False)


@cab_router.callback_query(F.data.startswith("cabg:"))
async def cab_pick_game(cq: CallbackQuery, state: FSMContext):
    data = await _cab_check(cq, state, CabStates.ChoosingGame)
    if data is None:
        return
    games = data.get("cab_games") or []
    try:
        game = games[int(cq.data.split(":", 1)[1])]
    except (ValueError, IndexError):
        await try_answer(cq, CAB_STALE, show_alert=True)
        return
    if game not in repo.games:
        await try_answer(cq, "Этой игры уже нет в таблице. Выбери другую.", show_alert=True)
        return
    if any(g == game for g, _ in _cab_where(data.get("cab_email", ""))):
        await try_answer(cq, "В этой игре он уже есть — выбери другую.", show_alert=True)
        return
    await try_answer(cq)
    await _cab_show_versions(cq.message, state, game, edit=True)


@cab_router.callback_query(F.data.startswith("cabv:"))
async def cab_pick_version(cq: CallbackQuery, state: FSMContext):
    data = await _cab_check(cq, state, CabStates.ChoosingVersion)
    if data is None:
        return
    pick = cq.data.split(":", 1)[1]
    if pick == "new":
        await try_answer(cq)
        await state.set_state(CabStates.WaitingVersion)
        kb = InlineKeyboardBuilder()
        kb.button(text="⬅️ Назад", callback_data="cab:vers")
        _cab_cancel_row(kb)
        kb.adjust(1)
        await _cab_ui(cq.message, state, f"Игра: {data.get('cab_game')}\nНапиши название новой версии:",
                      kb.as_markup(), edit=True)
        return
    versions = data.get("cab_versions") or []
    try:
        version = versions[int(pick)]
    except (ValueError, IndexError):
        await try_answer(cq, CAB_STALE, show_alert=True)
        return
    await _cab_go(cq.from_user, cq.message, state, version, cq=cq)


@cab_router.message(CabStates.WaitingVersion, F.text, ~F.text.startswith("/"))
async def cab_version_text(m: Message, state: FSMContext):
    if not admin_check(m.from_user.id):
        await m.answer("Доступ ограничен.")
        return
    if await interrupt_if_main_menu(m, state):
        return
    data = await state.get_data()
    version = repo.canonicalize_version_name(data.get("cab_game", ""), (m.text or "").strip())
    if not version or len(version) > 64:
        await m.answer("Название версии — от 1 до 64 символов.")
        return
    await _cab_go(m.from_user, m, state, version, cq=None)


@cab_router.callback_query(F.data == "cab:games")
async def cab_back_games(cq: CallbackQuery, state: FSMContext):
    data = await _cab_check(cq, state, CabStates.ChoosingVersion)
    if data is None:
        return
    await try_answer(cq)
    await _cab_show_games(cq.message, state, edit=True)


@cab_router.callback_query(F.data == "cab:vers")
async def cab_back_versions(cq: CallbackQuery, state: FSMContext):
    data = await _cab_check(cq, state, CabStates.WaitingVersion)
    if data is None:
        return
    game = data.get("cab_game")
    await try_answer(cq)
    if game not in repo.games:
        await _cab_show_games(cq.message, state, edit=True)
        return
    await _cab_show_versions(cq.message, state, game, edit=True)


@cab_router.callback_query(F.data == "cab:cancel")
async def cab_cancel(cq: CallbackQuery, state: FSMContext):
    data = await _cab_check(cq, state)
    if data is None:
        return
    await try_answer(cq)
    await state.clear()
    await _cab_tg(safe_edit_text, cq.message, "Хорошо, ничего не добавляю.", reply_markup=None)


async def _cab_go(user, msg: Message, state: FSMContext, version: str, *, cq: Optional[CallbackQuery]) -> None:
    """Версию выбрали — добавляем. По кнопке экран версий превращается в
    карточку аккаунта; после набранной версии карточка приходит новым
    сообщением — как в обычном «Добавить аккаунт»."""
    lock = _cab_lock(user.id)
    if lock.locked():
        if cq:
            await try_answer(cq, "Уже добавляю…")
        return
    async with lock:
        st = await state.get_state()
        if st not in (CabStates.ChoosingVersion.state, CabStates.WaitingVersion.state):
            if cq:
                await try_answer(cq, CAB_STALE, show_alert=True)
            return
        if cq:
            await try_answer(cq, "Добавляю…")
        data = await state.get_data()
        await state.set_state(None)   # повторное нажатие дальше не пройдёт
        await _cab_file(user, msg, state, data, version, edit=bool(cq))


async def _cab_fail(msg: Message, state: FSMContext, text: str, *, edit: bool) -> None:
    await state.clear()
    if edit:
        await _cab_tg(safe_edit_text, msg, text, reply_markup=None)
    else:
        await _cab_tg(msg.answer, text)


async def _cab_file(user, msg: Message, state: FSMContext, data: dict, version: str, *, edit: bool) -> None:
    token = data["cab_token"]
    game = str(data.get("cab_game") or "")
    if game not in repo.games:
        await _cab_fail(msg, state, "Этой игры уже нет в таблице. Аккаунт не добавлен — начни заново кнопкой в чате.", edit=edit)
        return
    if any(g == game for g, _ in _cab_where(data.get("cab_email", ""))):
        await _cab_fail(msg, state, f"В «{game}» этот аккаунт уже есть — ничего не добавляю.", edit=edit)
        return
    ref = secrets.token_urlsafe(12)
    where = f"{game} · {version}"
    try:
        got = await cabinet_call("/api/stock/take", {
            "token": token, "by": cab_staff_name(user), "where": where, "ref": ref,
        })
    except CabinetError as e:
        if e.status == -1:
            # Ответ мог потеряться, а отметка в кабинете — встать: снимаем свою.
            with contextlib.suppress(CabinetError):
                await cabinet_call("/api/stock/undo", {"token": token, "ref": ref})
        await _cab_fail(msg, state, cab_error_text(e), edit=edit)
        return

    # Только то, что нужно складу: почта, пароль PSN, резервные коды.
    acc = got.get("account") or {}
    login = str(acc.get("email") or "").strip()
    password = str(acc.get("pass") or "").strip()
    codes = [str(c).strip() for c in (acc.get("codes") or []) if str(c).strip()][:20]
    num, idx, total = data.get("cab_num"), data.get("cab_idx"), data.get("cab_total")
    detail = (f"из кабинета · заказ №{num}" + (f" · аккаунт {idx} из {total}" if int(total or 1) > 1 else "")
              + f" · резервных кодов: {len(codes)}")
    uid = user.id

    def _write():
        if game not in repo.games:
            raise RuntimeError(f"игры «{game}» больше нет в таблице")
        if not login or not password:
            raise RuntimeError("кабинет прислал аккаунт без почты или пароля")
        if any(g == game for g, _ in repo.find_accounts_by_login(login)):
            raise RuntimeError(f"в «{game}» этот аккаунт уже есть")
        row = repo.add_account_next_row(game, login, password, codes=codes or None, version=version)
        repo.log_row(uid, ACT_ADDED, game, row, detail=detail)
        return row

    try:
        row = await repo_call(_write)
    except Exception as e:
        with contextlib.suppress(CabinetError):
            await cabinet_call("/api/stock/undo", {"token": token, "ref": ref})
        await _cab_fail(msg, state, f"Не смог добавить: {e}", edit=edit)
        return

    # На диск — с обычным автосохранением, как всё остальное. Раньше здесь
    # книга писалась целиком сразу: нажавший ждал записи, а все остальные
    # сотрудники — пока она освободится.

    # Дальше — как после обычного «Добавить аккаунт»: карточка с позициями.
    await state.clear()
    await state.update_data(mode="add", game=game, row=row)
    await state.set_state(AddAccStates.AskRemove)
    card = format_account_card(game, row) + "\n\nКнопки ниже — позиции. «Готово» — завершить."
    kb = per_cell_buttons(game, row, show_done=True)
    shown = None
    if edit:
        try:
            await _cab_tg(safe_edit_text, msg, card, reply_markup=kb)
            shown = msg
        except Exception as e:
            print(f"[cabinet] карточку не поставил на место выбора версии: {e}")
    if shown is None:
        try:
            shown = await _cab_tg(msg.answer, card, reply_markup=kb)
        except Exception as e:
            print(f"[cabinet] карточку не отправил: {e}")
            with contextlib.suppress(Exception):
                await msg.answer(f"✅ Добавлен в «{game}», строка {row}.")
            return
    await state.update_data(active_ui_message_id=shown.message_id)


# === Resilient runner with autosave ===
autosave_task = None
_repo_save_lock: Optional[asyncio.Lock] = None


def _get_repo_save_lock() -> asyncio.Lock:
    global _repo_save_lock
    if _repo_save_lock is None:
        _repo_save_lock = asyncio.Lock()
    return _repo_save_lock


current_bot: Optional[Bot] = None


async def repo_call(fn):
    """Мутации книги только по очереди с сохранением, чтобы лист не писался во время save."""
    async with _get_repo_save_lock():
        return fn()


async def push_saved_excel() -> bool:
    bot = current_bot
    if bot is None or not EXCEL_PATH or not os.path.exists(EXCEL_PATH):
        print("[excel push] бот или файл недоступны")
        return False
    try:
        await bot.send_document(
            EXCEL_PUSH_ID,
            FSInputFile(EXCEL_PATH, filename=os.path.basename(EXCEL_PATH)),
            caption=f"Сохранено {now_yekt_str()} (Екатеринбург)",
        )
        return True
    except Exception as e:
        print(f"[excel push] {e}")
        return False


# Записи книги — по одной (автосохранение, кнопка, /save, замена Excel).
_save_gate: Optional[asyncio.Lock] = None


def _get_save_gate() -> asyncio.Lock:
    global _save_gate
    if _save_gate is None:
        _save_gate = asyncio.Lock()
    return _save_gate


async def save_and_push(*, background: bool = True) -> str:
    """Сохраняет книгу, только если были изменения, и отправляет файл PlayStationArea_Manager."""
    async with _get_save_gate():
        return await _save_and_push_locked(background=background)


async def _save_and_push_locked(*, background: bool = True) -> str:
    """То же, когда замок записи уже взят (замена Excel, /reload)."""
    if not repo or not repo.wb:
        return "fail"
    if repo.dirty:
        if not await _write_book(background=background):
            return "fail"
        repo.needs_push = True
    elif not repo.needs_push:
        return "clean"
    pushed = await push_saved_excel()
    if not pushed:
        return "saved_not_sent"
    if not repo.dirty:
        repo.needs_push = False
    return "saved"


async def _write_book(*, background: bool = True) -> bool:
    """Записать книгу на диск.

    Фоном: снимок книги — копия процесса (fork), она и пишет файл, а бот
    сразу работает дальше — книга занята лишь на мгновение снимка, а не на
    всю запись (на большой книге это секунды, и раньше все сотрудники столько
    ждали). Правки после снимка остаются в памяти и уйдут следующей записью.
    Фон не вышел (нет fork, мало памяти, копия упала) — пишем как раньше:
    книга занята, пока файл не записан."""
    lock = _get_repo_save_lock()
    pid = None
    tmp = repo.tmp_path("bg") if repo else ""
    async with lock:
        if not repo or not repo.wb:
            return False
        repo.dirty = False
        if background and _bg_save_possible():
            try:
                pid = _fork_writer(tmp)
            except Exception as e:
                print(f"[save] фоновая запись не запустилась ({e}) — пишу как раньше")
                pid = None
        if pid is None:
            return await _save_in_thread()
    t0 = time.monotonic()
    try:
        ok = await _wait_writer(pid)
    except BaseException:
        # Бота останавливают посреди фоновой записи: снимок не записан —
        # его правки сохранит последняя запись при выходе.
        repo.dirty = True
        with contextlib.suppress(Exception):
            os.remove(tmp)
        raise
    if ok:
        ok = repo.finish_save(tmp)
    if ok:
        print(f"[save] книга записана фоном за {time.monotonic() - t0:.1f} с")
        return True
    with contextlib.suppress(Exception):
        os.remove(tmp)
    print("[save] фоновая запись не удалась — пишу как раньше")
    async with lock:
        repo.dirty = False
        return await _save_in_thread()


async def _save_in_thread() -> bool:
    """Запись книги в потоке (книга при этом занята — вызывать под замком).
    Отмену (остановка бота) пережидаем: запись дописывается до конца, иначе
    следующая пошла бы поверх недописанной."""
    fut = asyncio.ensure_future(asyncio.to_thread(repo.save))
    try:
        ok = await asyncio.shield(fut)
    except asyncio.CancelledError:
        ok = False
        with contextlib.suppress(BaseException):
            ok = await fut
        if not ok:
            repo.dirty = True
        raise
    if not ok:
        repo.dirty = True
    return ok


def _meminfo_bytes(path: str, field: str) -> Optional[int]:
    try:
        with open(path, encoding="ascii", errors="ignore") as f:
            for line in f:
                if line.startswith(field + ":"):
                    return int(line.split()[1]) * 1024
    except Exception:
        return None
    return None


def _bg_save_possible() -> bool:
    """Копии процесса на время записи нужна память — до размера самого бота.
    Если свободной меньше (с запасом), пишем как раньше, не рискуя памятью."""
    if not BG_SAVE:
        return False
    avail = _meminfo_bytes("/proc/meminfo", "MemAvailable")
    rss = _meminfo_bytes("/proc/self/status", "VmRSS")
    if avail is None or rss is None:
        return True
    if avail < rss + 256 * 1024 * 1024:
        print(f"[save] мало свободной памяти ({avail // 1048576} МБ) — пишу книгу как раньше")
        return False
    return True


def _fork_writer(tmp: str) -> int:
    """Копия процесса пишет книгу в tmp и завершается. Возвращает её pid."""
    with contextlib.suppress(Exception):
        os.remove(tmp)
    with contextlib.suppress(Exception):
        sys.stdout.flush()
        sys.stderr.flush()
    with warnings.catch_warnings():
        # Python 3.12+ предупреждает про fork при живых потоках. Копия не
        # трогает ни потоки, ни сеть, ни цикл событий — только пишет файл.
        warnings.simplefilter("ignore", DeprecationWarning)
        pid = os.fork()
    if pid == 0:
        _bg_child_write(tmp)   # не возвращается
    return pid


def _bg_child_write(tmp: str) -> None:
    """В копии процесса: записать книгу и выйти. Никакого кода бота дальше:
    ни цикла событий, ни finally с сохранением — только os._exit."""
    code = 1
    try:
        with contextlib.suppress(Exception):
            signal.set_wakeup_fd(-1)
        for sig in (signal.SIGINT, signal.SIGTERM):
            with contextlib.suppress(Exception):
                signal.signal(sig, signal.SIG_DFL)
        gc.disable()
        with contextlib.suppress(Exception):
            os.nice(10)   # бот и остальные процессы — вперёд
        repo.wb.save(tmp)
        _fsync_path(tmp)
        code = 0
    except BaseException:
        code = 1
    finally:
        os._exit(code)


async def _wait_writer(pid: int) -> bool:
    """Ждём копию, не занимая бота. True — книга записана в tmp."""
    deadline = time.monotonic() + BG_SAVE_TIMEOUT
    pause = 0.05
    try:
        while True:
            got, status = os.waitpid(pid, os.WNOHANG)
            if got == pid:
                return os.WIFEXITED(status) and os.WEXITSTATUS(status) == 0
            if time.monotonic() > deadline:
                print("[save] фоновая запись не закончилась вовремя — останавливаю её")
                _kill_writer(pid)
                return False
            await asyncio.sleep(pause)
            pause = min(pause * 1.5, 0.5)
    except ChildProcessError:
        return False
    except BaseException:
        # Бота останавливают посреди записи — копию тоже, чтобы она не
        # дописала файл, когда бот уже пишет свой.
        _kill_writer(pid)
        raise


def _kill_writer(pid: int) -> None:
    with contextlib.suppress(Exception):
        os.kill(pid, signal.SIGKILL)
    with contextlib.suppress(Exception):
        os.waitpid(pid, 0)


async def autosave_loop():
    while True:
        try:
            await asyncio.sleep(AUTOSAVE_SECONDS)
            if repo and repo.wb:
                result = await save_and_push()
                if result == "saved":
                    print(f"[OK] autosave done ({now_yekt_str()})")
                elif result == "saved_not_sent":
                    print(f"[autosave] файл сохранён, отправка не удалась ({now_yekt_str()})")
                elif result == "fail":
                    print(f"[autosave] не удалось сохранить ({now_yekt_str()})")
        except asyncio.CancelledError:
            break
        except Exception as e:
            print(f"[autosave] пропуск: {e}")
            await asyncio.sleep(5)

async def run_bot():
    if not BOT_TOKEN:
        raise RuntimeError("BOT_TOKEN не задан в .env")
    if not EXCEL_PATH:
        raise RuntimeError("EXCEL_PATH не задан в .env")

    global repo, autosave_task, current_bot
    repo = GameRepo(EXCEL_PATH, MASTER_SHEET)
    repo.load()

    bot = Bot(BOT_TOKEN, session=AiohttpSession(timeout=300.0))
    current_bot = bot
    dp = Dispatcher(storage=MemoryStorage())
    dp.include_router(cab_router)
    dp.include_router(router)
    if cabinet_ready():
        print(f"[cabinet] кнопка «Внести в базу» включена: {STOCK_API_URL}")
    elif STOCK_API_URL or STOCK_API_KEY:
        print("[cabinet] кнопка «Внести в базу» выключена: проверь STOCK_API_URL и STOCK_API_KEY в .env")

    try:
        result = await save_and_push()
        if result == "fail":
            print("[migration] Excel migration loaded in memory but initial save failed")
        elif result == "saved_not_sent":
            print("[migration] книга сохранена, отправить копию не удалось")
    except Exception as e:
        print(f"[migration] initial save failed: {e}")

    autosave_task = asyncio.create_task(autosave_loop())
    print("[save] книга пишется " + ("фоном — сотрудники во время записи не ждут" if BG_SAVE
                                     else "как раньше — на время записи книга занята"))

    backoff = 1
    try:
        while True:
            try:
                await dp.start_polling(bot)
                # Опрос закончился сам — значит, бота остановили (systemctl
                # stop/restart, Ctrl+C). Раньше здесь опрос запускался заново,
                # бот не останавливался, и через 90 секунд systemd убивал его
                # без последнего сохранения. Теперь — выходим и сохраняем.
                print("[Runner] остановка: сохраняю книгу и выхожу")
                break
            except Exception as e:
                try:
                    await save_and_push()
                except Exception:
                    pass
                try:
                    print(f"[Runner] Polling crashed: {e}. Restarting in {backoff}s...")
                except Exception:
                    pass
                await asyncio.sleep(backoff)
                backoff = min(backoff * 2, 30)
    finally:
        try:
            if autosave_task:
                autosave_task.cancel()
                with contextlib.suppress(BaseException):
                    await autosave_task
        except Exception:
            pass
        try:
            result = await save_and_push(background=False)
            print(f"[Runner] последнее сохранение: {result}")
        except Exception as e:
            print(f"[Runner] последнее сохранение не удалось: {e}")

if __name__ == "__main__":
    try:
        asyncio.run(run_bot())
    except KeyboardInterrupt:
        # финальный сейв уже выполнится в finally run_bot
        pass
