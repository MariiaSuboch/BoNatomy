
import asyncio
import json
import logging
import os
import re
from dotenv import load_dotenv
import sqlite3
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

import openpyxl
from PIL import Image, ImageDraw
from aiogram import Bot, Dispatcher, F, Router
from aiogram.client.default import DefaultBotProperties
from aiogram.enums import ChatAction, ParseMode
from aiogram.exceptions import TelegramBadRequest
from aiogram.filters import CommandStart
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.fsm.storage.memory import MemoryStorage
from aiogram.types import BufferedInputFile, CallbackQuery, InlineKeyboardButton, Message
from aiogram.utils.keyboard import InlineKeyboardBuilder

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

load_dotenv()

BASE_DIR = Path(__file__).resolve().parent.parent
DATASET_PATH = Path(os.getenv("DATASET_PATH", BASE_DIR / "data" / "body_dynamics_bot_dataset_with_bodymap.xlsx"))
BODYMAP_FRONT_PATH = Path(os.getenv("BODYMAP_FRONT_PATH", BASE_DIR / "data" / "bodymap_front.png"))
BODYMAP_BACK_PATH = Path(os.getenv("BODYMAP_BACK_PATH", BASE_DIR / "data" / "bodymap_back.png"))
DATABASE_PATH = Path(os.getenv("DATABASE_PATH", BASE_DIR / "data" / "bot.sqlite3"))
CACHE_DIR = Path(os.getenv("CACHE_DIR", BASE_DIR / "data" / "cache"))
BOT_TOKEN = os.getenv("BOT_TOKEN", "").strip()

if not BOT_TOKEN:
    raise RuntimeError("Не знайдено BOT_TOKEN у змінних середовища.")

CACHE_DIR.mkdir(parents=True, exist_ok=True)
DATABASE_PATH.parent.mkdir(parents=True, exist_ok=True)

ITEMS_PER_PAGE = 10


def _safe_text(value: Optional[str]) -> str:
    if value is None:
        return ""
    return str(value).strip()


def normalize_for_search(value: str) -> str:
    value = _safe_text(value).lower().replace("’", "'").replace("ʼ", "'")
    replacements = {
        "звяз": "зв'яз",
        "самоствердження": "самоутвердження",
        "патрони ": "патерни ",
        "контейнування": "контейнування",
        "управління енергією": "контейнування енергії",
        "заземлення і тестування реальності": "заземлення/тестування реальності",
        "заземлення та тестування реальності": "заземлення/тестування реальності",
    }
    for old, new in replacements.items():
        value = value.replace(old, new)
    value = re.sub(r"\s+", " ", value)
    return value.strip()


def slugify_label(value: str) -> str:
    value = normalize_for_search(value)
    mapping = {
        "зв'язанність": "Звʼязанність",
        "позиціонування": "Позиціонування",
        "центрування": "Центрування",
        "кордони": "Кордони",
        "заземлення/тестування реальності": "Заземлення/Тестування реальності",
        "соціальні баланси": "Соціальні баланси",
        "когнітивні навички": "Когнітивні навички",
        "контейнування енергії": "Контейнування енергії",
        "самоутвердження": "Самоствердження",
        "патерни міжособистісного спілкування": "Патрони міжособистісного спілкування",
        "гендерні навички": "Гендерні навички",
    }
    return mapping.get(value, value.title())


@dataclass
class MuscleRecord:
    card_id: str
    number_display: str
    number_clean: str
    main_number: Optional[int]
    is_testable: bool
    menu_bucket: str
    search_number_keys: List[str]
    name_eng: str
    name_ua: str
    subtitle: str
    title_for_card: str
    bodymap_side: Optional[str]
    bodymap_matches: List[dict]
    bodymap_label_hint: str
    structures: List[str]
    ego_functions: List[str]
    card_text: str
    source_pdf: str

    @property
    def short_label(self) -> str:
        num = self.number_display or "•"
        title = self.name_eng or self.name_ua
        title_ua = self.name_ua
        if title and title_ua and title_ua not in title:
            title = f"{title} / {title_ua}"
        return f"{num} — {title}".strip(" —")

    @property
    def favorite_key(self) -> str:
        return self.card_id


class DataRepository:
    def __init__(self, workbook_path: Path) -> None:
        self.workbook_path = workbook_path
        self.records: Dict[str, MuscleRecord] = {}
        self.testable_ids: List[str] = []
        self.notest_ids: List[str] = []
        self.buckets: List[str] = []
        self.ego_labels: List[str] = []
        self.structure_labels: List[str] = []
        self._load()

    def _sheet_records(self, ws) -> List[dict]:
        header_row_index = 2
        headers = [ws.cell(header_row_index, c).value for c in range(1, ws.max_column + 1)]
        rows = []
        for row_idx in range(header_row_index + 1, ws.max_row + 1):
            values = [ws.cell(row_idx, c).value for c in range(1, ws.max_column + 1)]
            if not any(v is not None and str(v).strip() for v in values):
                continue
            rows.append(dict(zip(headers, values)))
        return rows

    def _parse_list_field(self, raw_value: Optional[str], *, splitter: str = ";") -> List[str]:
        raw = _safe_text(raw_value)
        if not raw:
            return []
        parts = [p.strip() for p in raw.split(splitter)]
        return [p for p in parts if p]

    def _load(self) -> None:
        wb = openpyxl.load_workbook(self.workbook_path, data_only=True)
        self.ego_labels = [
            _safe_text(wb["Его_функції"].cell(r, 1).value)
            for r in range(2, wb["Его_функції"].max_row + 1)
            if _safe_text(wb["Его_функції"].cell(r, 1).value)
        ]
        self.structure_labels = [
            _safe_text(wb["Структури"].cell(r, 1).value)
            for r in range(2, wb["Структури"].max_row + 1)
            if _safe_text(wb["Структури"].cell(r, 1).value)
        ]

        for sheet_name, id_list_name in [("Тестуються", "testable_ids"), ("Не_тестуються", "notest_ids")]:
            rows = self._sheet_records(wb[sheet_name])
            for row in rows:
                card_id = _safe_text(row["card_id"])
                if not card_id:
                    continue

                bucket = _safe_text(row["menu_bucket"])
                if bucket and bucket not in self.buckets and bucket != "Не тестуються":
                    self.buckets.append(bucket)

                match_json = _safe_text(row.get("bodymap_matches_json"))
                try:
                    matches = json.loads(match_json) if match_json else []
                except json.JSONDecodeError:
                    matches = []

                search_keys = self._parse_list_field(row.get("search_number_keys"), splitter="|")
                search_keys.extend([
                    _safe_text(row.get("number_display")),
                    _safe_text(row.get("number_clean")),
                    str(row.get("main_number") or "").strip(),
                ])
                search_keys = [normalize_for_search(k) for k in search_keys if _safe_text(k)]

                structures = self._parse_list_field(row.get("структури_для_пошуку"))
                ego_functions = self._parse_list_field(row.get("его_функції_для_пошуку"))

                record = MuscleRecord(
                    card_id=card_id,
                    number_display=_safe_text(row.get("number_display")),
                    number_clean=_safe_text(row.get("number_clean")),
                    main_number=int(row.get("main_number")) if row.get("main_number") is not None else None,
                    is_testable=_safe_text(row.get("is_testable")).lower() == "так",
                    menu_bucket=bucket,
                    search_number_keys=search_keys,
                    name_eng=_safe_text(row.get("name_eng")),
                    name_ua=_safe_text(row.get("name_ua")),
                    subtitle=_safe_text(row.get("subtitle")),
                    title_for_card=_safe_text(row.get("title_for_card")),
                    bodymap_side=_safe_text(row.get("bodymap_side")).lower() or None,
                    bodymap_matches=matches,
                    bodymap_label_hint=_safe_text(row.get("bodymap_label_hint")),
                    structures=structures,
                    ego_functions=ego_functions,
                    card_text=_safe_text(row.get("card_text")),
                    source_pdf=_safe_text(row.get("source_pdf")),
                )
                self.records[record.card_id] = record
                getattr(self, id_list_name).append(record.card_id)

        self.buckets = sorted(self.buckets, key=lambda x: int(re.findall(r"\d+", x)[0]) if re.findall(r"\d+", x) else 999)

    def get_record(self, card_id: str) -> Optional[MuscleRecord]:
        return self.records.get(card_id)

    def get_records_by_bucket(self, bucket: str) -> List[MuscleRecord]:
        ids = [cid for cid in self.testable_ids if self.records[cid].menu_bucket == bucket]
        return [self.records[cid] for cid in ids]

    def get_records_by_ego(self, ego_label: str) -> List[MuscleRecord]:
        key = normalize_for_search(ego_label)
        out = []
        for cid in self.testable_ids:
            record = self.records[cid]
            if any(normalize_for_search(v) == key for v in record.ego_functions):
                out.append(record)
        return out

    def get_records_by_structure(self, structure_label: str) -> List[MuscleRecord]:
        key = normalize_for_search(structure_label)
        out = []
        for cid in self.testable_ids:
            record = self.records[cid]
            if any(normalize_for_search(v) == key for v in record.structures):
                out.append(record)
        return out

    def search_by_number(self, query: str) -> List[MuscleRecord]:
        q = normalize_for_search(query)
        if not q:
            return []
        exact = []
        partial = []
        for cid, record in self.records.items():
            if q in record.search_number_keys:
                exact.append(record)
                continue
            haystack = " | ".join(record.search_number_keys + [record.short_label])
            hay_norm = normalize_for_search(haystack)
            if q in hay_norm:
                partial.append(record)
        def sort_key(rec: MuscleRecord):
            return (rec.main_number if rec.main_number is not None else 9999, rec.number_clean)
        return sorted(exact, key=sort_key) + sorted(partial, key=sort_key)

    def recent_records(self, card_ids: List[str]) -> List[MuscleRecord]:
        return [self.records[cid] for cid in card_ids if cid in self.records]


class UserStore:
    def __init__(self, db_path: Path) -> None:
        self.db_path = db_path
        self._init_db()

    def _connect(self):
        return sqlite3.connect(self.db_path)

    def _init_db(self) -> None:
        with self._connect() as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS favorites (
                    user_id INTEGER NOT NULL,
                    card_id TEXT NOT NULL,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    PRIMARY KEY (user_id, card_id)
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS recent (
                    user_id INTEGER NOT NULL,
                    card_id TEXT NOT NULL,
                    opened_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
                """
            )
            conn.execute("CREATE INDEX IF NOT EXISTS idx_recent_user_opened ON recent(user_id, opened_at DESC)")
            conn.commit()

    def toggle_favorite(self, user_id: int, card_id: str) -> bool:
        with self._connect() as conn:
            exists = conn.execute(
                "SELECT 1 FROM favorites WHERE user_id = ? AND card_id = ?",
                (user_id, card_id),
            ).fetchone()
            if exists:
                conn.execute("DELETE FROM favorites WHERE user_id = ? AND card_id = ?", (user_id, card_id))
                conn.commit()
                return False
            conn.execute("INSERT INTO favorites (user_id, card_id) VALUES (?, ?)", (user_id, card_id))
            conn.commit()
            return True

    def is_favorite(self, user_id: int, card_id: str) -> bool:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT 1 FROM favorites WHERE user_id = ? AND card_id = ?",
                (user_id, card_id),
            ).fetchone()
            return bool(row)

    def get_favorites(self, user_id: int) -> List[str]:
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT card_id FROM favorites WHERE user_id = ? ORDER BY created_at DESC",
                (user_id,),
            ).fetchall()
            return [r[0] for r in rows]

    def add_recent(self, user_id: int, card_id: str) -> None:
        with self._connect() as conn:
            conn.execute("DELETE FROM recent WHERE user_id = ? AND card_id = ?", (user_id, card_id))
            conn.execute("INSERT INTO recent (user_id, card_id) VALUES (?, ?)", (user_id, card_id))
            conn.execute(
                """
                DELETE FROM recent
                WHERE rowid IN (
                    SELECT rowid
                    FROM recent
                    WHERE user_id = ?
                    ORDER BY opened_at DESC
                    LIMIT -1 OFFSET 20
                )
                """,
                (user_id,),
            )
            conn.commit()

    def get_recent(self, user_id: int, limit: int = 10) -> List[str]:
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT card_id FROM recent WHERE user_id = ? ORDER BY opened_at DESC LIMIT ?",
                (user_id, limit),
            ).fetchall()
            return [r[0] for r in rows]


class BodyMapRenderer:
    def __init__(self, front_path: Path, back_path: Path, cache_dir: Path) -> None:
        self.front_path = front_path
        self.back_path = back_path
        self.cache_dir = cache_dir
        self.cache_dir.mkdir(parents=True, exist_ok=True)
        self._base_images = {
            "front": Image.open(front_path).convert("RGBA"),
            "back": Image.open(back_path).convert("RGBA"),
        }

    def _draw_underlines(self, image: Image.Image, matches: List[dict]) -> Image.Image:
        img = image.copy()
        draw = ImageDraw.Draw(img, "RGBA")
        for m in matches:
            try:
                left = int(m["left"])
                top = int(m["top"])
                right = int(m["right"])
                bottom = int(m["bottom"])
            except Exception:
                continue
            underline_y = bottom + 4
            line_width = max(3, int((bottom - top) * 0.25))
            draw.line((left, underline_y, right, underline_y), fill=(255, 0, 0, 255), width=line_width)
            draw.rounded_rectangle(
                (left - 4, top - 2, right + 4, bottom + 8),
                radius=4,
                outline=(255, 0, 0, 120),
                width=2,
            )
        return img

    def render_for_record(self, record: MuscleRecord) -> BufferedInputFile:
        cache_file = self.cache_dir / f"{record.card_id}.png"
        if cache_file.exists():
            return BufferedInputFile(cache_file.read_bytes(), filename=cache_file.name)

        side = record.bodymap_side or "front"
        base = self._base_images.get(side, self._base_images["front"])
        highlighted = self._draw_underlines(base, record.bodymap_matches)

        if not record.bodymap_matches:
            draw = ImageDraw.Draw(highlighted, "RGBA")
            draw.rounded_rectangle((30, 30, highlighted.width - 30, 110), radius=16, fill=(255, 255, 255, 210))
            note = f"Body map: {record.title_for_card[:90]}"
            draw.text((50, 50), note, fill=(180, 0, 0, 255))

        highlighted.save(cache_file, format="PNG")
        return BufferedInputFile(cache_file.read_bytes(), filename=cache_file.name)


repo = DataRepository(DATASET_PATH)
user_store = UserStore(DATABASE_PATH)
renderer = BodyMapRenderer(BODYMAP_FRONT_PATH, BODYMAP_BACK_PATH, CACHE_DIR)

bot = Bot(BOT_TOKEN, default=DefaultBotProperties(parse_mode=ParseMode.HTML))
dp = Dispatcher(storage=MemoryStorage())
router = Router()
dp.include_router(router)


class SearchStates(StatesGroup):
    waiting_number = State()


SEARCH_CACHE: Dict[int, List[str]] = {}


def split_long_text(text: str, limit: int = 3900) -> List[str]:
    text = text or ""
    if len(text) <= limit:
        return [text]
    parts: List[str] = []
    current = ""
    for paragraph in text.split("\n\n"):
        paragraph = paragraph.strip()
        if not paragraph:
            continue
        candidate = f"{current}\n\n{paragraph}".strip() if current else paragraph
        if len(candidate) <= limit:
            current = candidate
            continue
        if current:
            parts.append(current)
            current = ""
        if len(paragraph) <= limit:
            current = paragraph
            continue
        # hard split very long paragraph
        while len(paragraph) > limit:
            parts.append(paragraph[:limit])
            paragraph = paragraph[limit:]
        current = paragraph
    if current:
        parts.append(current)
    return parts


def paginate(records: Sequence[MuscleRecord], page: int, per_page: int = ITEMS_PER_PAGE) -> Tuple[List[MuscleRecord], int]:
    if not records:
        return [], 1
    pages = (len(records) + per_page - 1) // per_page
    page = max(0, min(page, pages - 1))
    start = page * per_page
    end = start + per_page
    return list(records[start:end]), pages


def main_menu_kb() -> InlineKeyboardBuilder:
    kb = InlineKeyboardBuilder()
    kb.row(InlineKeyboardButton(text="🔍 Пошук", callback_data="tm"))
    kb.row(InlineKeyboardButton(text="📚 Всі м’язи", callback_data="am"))
    kb.row(InlineKeyboardButton(text="🧠 Его-функції", callback_data="em"))
    kb.row(InlineKeyboardButton(text="🧩 Структури характеру", callback_data="sm"))
    kb.row(InlineKeyboardButton(text="🫥 Не тестуються", callback_data="nm"))
    kb.row(InlineKeyboardButton(text="⭐ Обране", callback_data="fm"))
    return kb


def menu_buckets_kb() -> InlineKeyboardBuilder:
    kb = InlineKeyboardBuilder()
    for idx, bucket in enumerate(repo.buckets):
        kb.row(InlineKeyboardButton(text=bucket, callback_data=f"ab:{idx}:0"))
    kb.row(InlineKeyboardButton(text="🏠 Головне меню", callback_data="h"))
    return kb


def ego_menu_kb() -> InlineKeyboardBuilder:
    kb = InlineKeyboardBuilder()
    for idx, label in enumerate(repo.ego_labels):
        kb.row(InlineKeyboardButton(text=label, callback_data=f"el:{idx}:0"))
    kb.row(InlineKeyboardButton(text="🏠 Головне меню", callback_data="h"))
    return kb


def struct_menu_kb() -> InlineKeyboardBuilder:
    kb = InlineKeyboardBuilder()
    for idx, label in enumerate(repo.structure_labels):
        kb.row(InlineKeyboardButton(text=label, callback_data=f"sl:{idx}:0"))
    kb.row(InlineKeyboardButton(text="🏠 Головне меню", callback_data="h"))
    return kb


def search_menu_kb() -> InlineKeyboardBuilder:
    kb = InlineKeyboardBuilder()
    kb.row(InlineKeyboardButton(text="🔢 Ввести номер", callback_data="sn"))
    kb.row(InlineKeyboardButton(text="🧠 Вибрати его-функцію", callback_data="em"))
    kb.row(InlineKeyboardButton(text="🧩 Вибрати структуру", callback_data="sm"))
    kb.row(InlineKeyboardButton(text="🏠 Головне меню", callback_data="h"))
    return kb


def favorites_menu_kb(user_id: int) -> InlineKeyboardBuilder:
    kb = InlineKeyboardBuilder()
    kb.row(InlineKeyboardButton(text="⭐ Обране", callback_data="fv:0"))
    kb.row(InlineKeyboardButton(text="🕘 Нещодавно відкриті", callback_data="rc:0"))
    kb.row(InlineKeyboardButton(text="🏠 Головне меню", callback_data="h"))
    return kb


def record_list_kb(records: Sequence[MuscleRecord], page: int, prefix: str) -> InlineKeyboardBuilder:
    kb = InlineKeyboardBuilder()
    chunk, pages = paginate(records, page)
    for record in chunk:
        kb.row(InlineKeyboardButton(text=record.short_label[:64], callback_data=f"m:{record.card_id}"))

    nav_buttons = []
    if page > 0:
        nav_buttons.append(InlineKeyboardButton(text="⬅️", callback_data=f"{prefix}:{page-1}"))
    nav_buttons.append(InlineKeyboardButton(text=f"{page+1}/{pages}", callback_data="noop"))
    if page < pages - 1:
        nav_buttons.append(InlineKeyboardButton(text="➡️", callback_data=f"{prefix}:{page+1}"))
    kb.row(*nav_buttons)

    if prefix.startswith("ab:"):
        kb.row(InlineKeyboardButton(text="📚 До діапазонів", callback_data="am"))
    elif prefix.startswith("el:"):
        kb.row(InlineKeyboardButton(text="🧠 До его-функцій", callback_data="em"))
    elif prefix.startswith("sl:"):
        kb.row(InlineKeyboardButton(text="🧩 До структур", callback_data="sm"))
    elif prefix.startswith("fv:") or prefix.startswith("rc:"):
        kb.row(InlineKeyboardButton(text="⭐ До швидкого доступу", callback_data="fm"))
    elif prefix.startswith("nm"):
        kb.row(InlineKeyboardButton(text="🫥 Не тестуються", callback_data="nm"))
    kb.row(InlineKeyboardButton(text="🏠 Головне меню", callback_data="h"))
    return kb


def muscle_card_kb(user_id: int, card_id: str) -> InlineKeyboardBuilder:
    is_favorite = user_store.is_favorite(user_id, card_id)
    fav_text = "⭐ Прибрати з обраного" if is_favorite else "⭐ Додати в обране"
    kb = InlineKeyboardBuilder()
    kb.row(InlineKeyboardButton(text="🏠 Головне меню", callback_data="h"))
    kb.row(InlineKeyboardButton(text=fav_text, callback_data=f"ft:{card_id}"))
    return kb


async def show_main_menu(target: Message | CallbackQuery, text: Optional[str] = None) -> None:
    text = text or (
        "Привіт 👋\n\n"
        "Це бот-шпаргалка по бодинамічним м’язам.\n"
        "Обери, як хочеш працювати з довідником:"
    )
    kb = main_menu_kb().as_markup()
    if isinstance(target, Message):
        await target.answer(text, reply_markup=kb)
    else:
        try:
            await target.message.edit_text(text, reply_markup=kb)
        except TelegramBadRequest:
            await target.message.answer(text, reply_markup=kb)


async def show_list_from_records(callback: CallbackQuery, records: Sequence[MuscleRecord], title: str, page: int, prefix: str) -> None:
    if not records:
        await callback.message.edit_text(
            f"{title}\n\nПоки що тут нічого не знайдено.",
            reply_markup=main_menu_kb().as_markup(),
        )
        return
    chunk, pages = paginate(records, page)
    count_text = f"{len(records)} м’яз(ів)"
    text = f"{title}\n\nЗнайдено: {count_text}.\nОберіть картку."
    await callback.message.edit_text(text, reply_markup=record_list_kb(records, page, prefix).as_markup())


async def show_muscle_card(target: Message | CallbackQuery, record: MuscleRecord, user_id: int) -> None:
    user_store.add_recent(user_id, record.card_id)
    chat_id = target.chat.id if isinstance(target, Message) else target.message.chat.id
    await bot.send_chat_action(chat_id=chat_id, action=ChatAction.UPLOAD_PHOTO)
    image = renderer.render_for_record(record)
    caption = f"🖼 Body Map — підсвічено м’яз: {record.number_display} {record.name_eng} / {record.name_ua}"
    await bot.send_photo(chat_id=chat_id, photo=image, caption=caption)
    chunks = split_long_text(record.card_text)
    for idx, chunk in enumerate(chunks):
        reply_markup = muscle_card_kb(user_id, record.card_id).as_markup() if idx == len(chunks) - 1 else None
        await bot.send_message(chat_id=chat_id, text=chunk, reply_markup=reply_markup)


@router.message(CommandStart())
async def cmd_start(message: Message, state: FSMContext) -> None:
    await state.clear()
    await show_main_menu(message)


@router.callback_query(F.data == "noop")
async def noop(callback: CallbackQuery) -> None:
    await callback.answer()


@router.callback_query(F.data == "h")
async def cb_home(callback: CallbackQuery, state: FSMContext) -> None:
    await state.clear()
    await callback.answer()
    await show_main_menu(callback)


@router.callback_query(F.data == "am")
async def cb_all(callback: CallbackQuery) -> None:
    await callback.answer()
    await callback.message.edit_text(
        "📚 Всі м’язи\n\nОберіть діапазон номерів:",
        reply_markup=menu_buckets_kb().as_markup(),
    )


@router.callback_query(F.data.startswith("ab:"))
async def cb_bucket(callback: CallbackQuery) -> None:
    _, idx_str, page_str = callback.data.split(":")
    idx = int(idx_str)
    page = int(page_str)
    bucket = repo.buckets[idx]
    records = repo.get_records_by_bucket(bucket)
    await callback.answer()
    await show_list_from_records(callback, records, f"📚 Діапазон {bucket}", page, f"ab:{idx}")


@router.callback_query(F.data == "em")
async def cb_ego_menu(callback: CallbackQuery) -> None:
    await callback.answer()
    await callback.message.edit_text(
        "🧠 Его-функції\n\nОберіть категорію:",
        reply_markup=ego_menu_kb().as_markup(),
    )


@router.callback_query(F.data.startswith("el:"))
async def cb_ego_list(callback: CallbackQuery) -> None:
    _, idx_str, page_str = callback.data.split(":")
    idx = int(idx_str)
    page = int(page_str)
    label = repo.ego_labels[idx]
    records = repo.get_records_by_ego(label)
    await callback.answer()
    await show_list_from_records(callback, records, f"🧠 Его-функція: {label}", page, f"el:{idx}")


@router.callback_query(F.data == "sm")
async def cb_struct_menu(callback: CallbackQuery) -> None:
    await callback.answer()
    await callback.message.edit_text(
        "🧩 Структури характеру\n\nОберіть структуру:",
        reply_markup=struct_menu_kb().as_markup(),
    )


@router.callback_query(F.data.startswith("sl:"))
async def cb_struct_list(callback: CallbackQuery) -> None:
    _, idx_str, page_str = callback.data.split(":")
    idx = int(idx_str)
    page = int(page_str)
    label = repo.structure_labels[idx]
    records = repo.get_records_by_structure(label)
    await callback.answer()
    await show_list_from_records(callback, records, f"🧩 Структура: {label}", page, f"sl:{idx}")


@router.callback_query(F.data == "tm")
async def cb_search_menu(callback: CallbackQuery, state: FSMContext) -> None:
    await state.clear()
    await callback.answer()
    await callback.message.edit_text(
        "🔍 Пошук\n\nОберіть спосіб пошуку:",
        reply_markup=search_menu_kb().as_markup(),
    )


@router.callback_query(F.data == "sn")
async def cb_search_number_prompt(callback: CallbackQuery, state: FSMContext) -> None:
    await state.set_state(SearchStates.waiting_number)
    await callback.answer()
    await callback.message.edit_text(
        "🔢 Введіть номер м’яза.\n\n"
        "Приклади:\n"
        "• 1\n"
        "• 01a\n"
        "• 1b\n"
        "• 106a\n\n"
        "Щоб скасувати, надішліть /start",
        reply_markup=InlineKeyboardBuilder().row(
            InlineKeyboardButton(text="🏠 Головне меню", callback_data="h")
        ).as_markup(),
    )


@router.message(SearchStates.waiting_number)
async def process_search_number(message: Message, state: FSMContext) -> None:
    query = message.text or ""
    results = repo.search_by_number(query)
    await state.clear()

    if not results:
        await message.answer(
            "Нічого не знайдено за цим номером.\nСпробуй ще раз або обери пошук через меню.",
            reply_markup=search_menu_kb().as_markup(),
        )
        return

    if len(results) == 1:
        await show_muscle_card(message, results[0], message.from_user.id)
        return

    SEARCH_CACHE[message.from_user.id] = [r.card_id for r in results]
    text = f"🔎 За запитом <b>{query}</b> знайдено кілька карток. Обери потрібну:"
    kb = record_list_kb(results, 0, "sr").as_markup()
    await message.answer(text, reply_markup=kb)



@router.callback_query(F.data.startswith("sr:"))
async def cb_search_results(callback: CallbackQuery) -> None:
    page = int(callback.data.split(":")[1])
    result_ids = SEARCH_CACHE.get(callback.from_user.id, [])
    records = [repo.records[cid] for cid in result_ids if cid in repo.records]
    await callback.answer()
    await show_list_from_records(callback, records, "🔎 Результати пошуку", page, "sr")


@router.callback_query(F.data == "fm")
async def cb_favorites_menu(callback: CallbackQuery) -> None:
    await callback.answer()
    await callback.message.edit_text(
        "⭐ Швидкий доступ\n\nОберіть розділ:",
        reply_markup=favorites_menu_kb(callback.from_user.id).as_markup(),
    )


@router.callback_query(F.data.startswith("fv:"))
async def cb_favorites_list(callback: CallbackQuery) -> None:
    page = int(callback.data.split(":")[1])
    favorites = repo.recent_records(user_store.get_favorites(callback.from_user.id))
    await callback.answer()
    await show_list_from_records(callback, favorites, "⭐ Обране", page, "fv")


@router.callback_query(F.data.startswith("rc:"))
async def cb_recent_list(callback: CallbackQuery) -> None:
    page = int(callback.data.split(":")[1])
    recents = repo.recent_records(user_store.get_recent(callback.from_user.id))
    await callback.answer()
    await show_list_from_records(callback, recents, "🕘 Нещодавно відкриті", page, "rc")


@router.callback_query(F.data == "nm")
async def cb_notest_menu(callback: CallbackQuery) -> None:
    await callback.answer()
    records = [repo.records[cid] for cid in repo.notest_ids]
    await show_list_from_records(callback, records, "🫥 Не тестуються", 0, "nm")


@router.callback_query(F.data.startswith("nm:"))
async def cb_notest_paged(callback: CallbackQuery) -> None:
    page = int(callback.data.split(":")[1])
    records = [repo.records[cid] for cid in repo.notest_ids]
    await callback.answer()
    await show_list_from_records(callback, records, "🫥 Не тестуються", page, "nm")


@router.callback_query(F.data == "sr:0")
async def cb_search_results_placeholder(callback: CallbackQuery) -> None:
    await callback.answer("Для нового пошуку скористайся меню 🔍")


@router.callback_query(F.data.startswith("m:"))
async def cb_open_card(callback: CallbackQuery) -> None:
    card_id = callback.data.split(":", 1)[1]
    record = repo.get_record(card_id)
    if not record:
        await callback.answer("Картку не знайдено.", show_alert=True)
        return
    await callback.answer()
    await show_muscle_card(callback, record, callback.from_user.id)


@router.callback_query(F.data.startswith("ft:"))
async def cb_toggle_favorite(callback: CallbackQuery) -> None:
    card_id = callback.data.split(":", 1)[1]
    added = user_store.toggle_favorite(callback.from_user.id, card_id)
    text = "Додано в обране ⭐" if added else "Прибрано з обраного"
    record = repo.get_record(card_id)
    if record:
        try:
            await callback.message.edit_reply_markup(reply_markup=muscle_card_kb(callback.from_user.id, card_id).as_markup())
        except TelegramBadRequest:
            pass
    await callback.answer(text)


async def main() -> None:
    logger.info("Loaded %s testable and %s non-testable records.", len(repo.testable_ids), len(repo.notest_ids))
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
