"""
Qoraqalpog'iston Respublikasi RIO Kimyo fanidan metodik ko'maklashish boti
============================================================================
Kutubxona: aiogram 3.x
Vazifa: Foydalanuvchidan FSM orqali ketma-ket ma'lumot so'rab olish va
        yakunda "foydalanuvchilar.xlsx" fayliga saqlash.

O'rnatish (terminalda ishga tushirishdan oldin):
    pip install aiogram openpyxl

Ishga tushirish:
    python bot.py
"""

import asyncio
import logging
import os
from datetime import datetime

from aiogram import Bot, Dispatcher, F, Router
from aiogram.client.default import DefaultBotProperties
from aiogram.enums import ParseMode
from aiogram.filters import CommandStart, Command
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.fsm.storage.memory import MemoryStorage
from aiogram.types import (
    Message,
    CallbackQuery,
    ReplyKeyboardMarkup,
    KeyboardButton,
    ReplyKeyboardRemove,
    InlineKeyboardMarkup,
    InlineKeyboardButton,
    FSInputFile,
)

from openpyxl import Workbook, load_workbook

# ============================================================================
# SOZLAMALAR (CONFIG)
# ============================================================================

# Bot tokeni va admin ID'lar server muhitidagi "Environment Variables" orqali olinadi.
# Railway'da bularni "Variables" bo'limida BOT_TOKEN va ADMIN_IDS nomlari bilan kiritasiz.
# Agar mahalliy (lokal) kompyuterda sinab ko'rmoqchi bo'lsangiz, pastdagi
# os.getenv(...) ning ikkinchi argumentiga to'g'ridan-to'g'ri qiymat yozib qo'yishingiz mumkin.

BOT_TOKEN = os.getenv("BOT_TOKEN", "8306918232:AAHGEbdfqqYEWxbggPFpuFEJqucnkC5qTh4")

# Admin ID'lar vergul bilan ajratilgan holda beriladi, masalan: "123456789,987654321"
_admin_ids_raw = os.getenv("ADMIN_IDS", "1429595460")
ADMIN_IDS = [int(x.strip()) for x in _admin_ids_raw.split(",") if x.strip()]

# Excel fayl nomi (bot ishga tushirilgan papkada saqlanadi)
EXCEL_FILE = "foydalanuvchilar.xlsx"

# Excel fayldagi ustun sarlavhalari
EXCEL_HEADERS = [
    "Telegram ID",
    "Username",
    "Fani",
    "Familiya",
    "Ism",
    "Sharifi",
    "Tuman (Shahar)",
    "Maktab raqami/nomi",
    "Mutaxassisligi",
    "Qaysi OTMni bitirgan",
    "Mehnat staji",
    "Toifa",
    "Dars beradigan til",
    "Ro'yxatdan o'tgan sana",
]

# Logging sozlamalari
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)


# ============================================================================
# FSM HOLATLARI (STATES)
# ============================================================================

class Anketa(StatesGroup):
    fani = State()             # 1. Fani
    familiya = State()         # 2. Familiya
    ism = State()               # 3. Ism
    sharifi = State()           # 4. Sharifi
    tuman = State()             # 5. Tuman (Shahar)
    maktab = State()            # 6. Maktab raqami (yoki nomi)
    mutaxassislik = State()     # 7. Mutaxassisligi
    otm = State()                # 8. Qaysi OTMni bitirgan
    staj = State()               # 9. Mehnat staji
    toifa = State()              # 10. Toifa (inline tugmalar)
    til = State()                 # 11. Til (inline tugmalar)
    tasdiqlash = State()          # Yakuniy tasdiqlash bosqichi


# ============================================================================
# KLAVIATURALAR (KEYBOARDS)
# ============================================================================

def cancel_keyboard() -> ReplyKeyboardMarkup:
    """Har bir bosqichda anketani bekor qilish uchun tugma."""
    return ReplyKeyboardMarkup(
        keyboard=[[KeyboardButton(text="❌ Bekor qilish")]],
        resize_keyboard=True,
    )


def toifa_keyboard() -> InlineKeyboardMarkup:
    """10-savol uchun toifa tanlash inline klaviaturasi."""
    toifalar = ["Oliy", "Birinchi", "Ikkinchi", "Mutaxassis", "Toifasiz"]
    tugmalar = [
        [InlineKeyboardButton(text=t, callback_data=f"toifa:{t}")]
        for t in toifalar
    ]
    return InlineKeyboardMarkup(inline_keyboard=tugmalar)


def til_keyboard() -> InlineKeyboardMarkup:
    """11-savol uchun til tanlash inline klaviaturasi."""
    tillar = ["O'zbek", "Qoraqalpoq", "Rus"]
    tugmalar = [
        [InlineKeyboardButton(text=t, callback_data=f"til:{t}")]
        for t in tillar
    ]
    return InlineKeyboardMarkup(inline_keyboard=tugmalar)


def tasdiqlash_keyboard() -> InlineKeyboardMarkup:
    """Yakuniy tasdiqlash uchun tugmalar."""
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="✅ Tasdiqlash", callback_data="confirm:yes"),
                InlineKeyboardButton(text="🔄 Qaytadan to'ldirish", callback_data="confirm:no"),
            ]
        ]
    )


# ============================================================================
# EXCEL BILAN ISHLASH FUNKSIYALARI
# ============================================================================

def excel_faylni_tayyorlash() -> None:
    """
    Agar EXCEL_FILE mavjud bo'lmasa, uni yaratadi va sarlavhalarni qo'yadi.
    Bot ishga tushganda bir marta chaqiriladi.
    """
    if not os.path.exists(EXCEL_FILE):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Foydalanuvchilar"
        sheet.append(EXCEL_HEADERS)
        workbook.save(EXCEL_FILE)
        logger.info("Yangi Excel fayl yaratildi: %s", EXCEL_FILE)


def malumotni_excelga_saqlash(data: dict) -> None:
    """
    Foydalanuvchi ma'lumotlarini Excel faylga yangi qator sifatida qo'shadi.
    Agar fayl mavjud bo'lmasa, avtomatik yaratiladi.
    """
    excel_faylni_tayyorlash()

    workbook = load_workbook(EXCEL_FILE)
    sheet = workbook.active

    qator = [
        data.get("telegram_id"),
        data.get("username"),
        data.get("fani"),
        data.get("familiya"),
        data.get("ism"),
        data.get("sharifi"),
        data.get("tuman"),
        data.get("maktab"),
        data.get("mutaxassislik"),
        data.get("otm"),
        data.get("staj"),
        data.get("toifa"),
        data.get("til"),
        data.get("sana"),
    ]
    sheet.append(qator)
    workbook.save(EXCEL_FILE)
    logger.info("Ma'lumot Excelga saqlandi: %s", data.get("telegram_id"))


# ============================================================================
# YORDAMCHI FUNKSIYA: YAKUNIY MA'LUMOTLARNI CHIROYLI KO'RSATISH
# ============================================================================

def anketa_matnini_shakllantirish(data: dict) -> str:
    """Foydalanuvchi kiritgan barcha ma'lumotlarni tekshirish uchun matn shaklida qaytaradi."""
    return (
        "📋 <b>Quyidagi ma'lumotlarni tekshiring:</b>\n\n"
        f"1️⃣ Fani: <b>{data.get('fani')}</b>\n"
        f"2️⃣ Familiya: <b>{data.get('familiya')}</b>\n"
        f"3️⃣ Ism: <b>{data.get('ism')}</b>\n"
        f"4️⃣ Sharifi: <b>{data.get('sharifi')}</b>\n"
        f"5️⃣ Tuman (Shahar): <b>{data.get('tuman')}</b>\n"
        f"6️⃣ Maktab raqami/nomi: <b>{data.get('maktab')}</b>\n"
        f"7️⃣ Mutaxassisligi: <b>{data.get('mutaxassislik')}</b>\n"
        f"8️⃣ Bitirgan OTM: <b>{data.get('otm')}</b>\n"
        f"9️⃣ Mehnat staji: <b>{data.get('staj')}</b>\n"
        f"🔟 Toifa: <b>{data.get('toifa')}</b>\n"
        f"1️⃣1️⃣ Dars beradigan til: <b>{data.get('til')}</b>\n\n"
        "Ma'lumotlar to'g'ri bo'lsa <b>✅ Tasdiqlash</b>, "
        "xato bo'lsa <b>🔄 Qaytadan to'ldirish</b> tugmasini bosing."
    )


# ============================================================================
# ROUTER VA HANDLERLAR
# ============================================================================

router = Router()


# ---------------------------- /start buyrug'i -------------------------------

@router.message(CommandStart())
async def cmd_start(message: Message, state: FSMContext) -> None:
    """Bot ishga tushganda xush kelibsiz xabari va birinchi savol beriladi."""
    await state.clear()  # Avvalgi holatlarni tozalash

    await message.answer(
        "👋 <b>Assalomu alaykum!</b>\n\n"
        "Siz Qoraqalpog'iston Respublikasi RIO "
        "<b>Kimyo fanidan metodik ko'maklashish botiga</b> xush kelibsiz.\n\n"
        "Quyidagi savollarga ketma-ket javob bering. "
        "Istalgan vaqtda \"❌ Bekor qilish\" tugmasi orqali to'xtatishingiz mumkin.\n\n"
        "1️⃣ <b>Fanini kiriting</b> (Masalan: Kimyo):",
        reply_markup=cancel_keyboard(),
    )
    await state.set_state(Anketa.fani)


# ---------------------------- Bekor qilish -----------------------------------

@router.message(F.text == "❌ Bekor qilish")
async def bekor_qilish(message: Message, state: FSMContext) -> None:
    """Foydalanuvchi anketani istalgan bosqichda bekor qilishi mumkin."""
    await state.clear()
    await message.answer(
        "🚫 Anketa bekor qilindi. Qaytadan boshlash uchun /start buyrug'ini yuboring.",
        reply_markup=ReplyKeyboardRemove(),
    )


# ---------------------------- 1. Fani -----------------------------------------

@router.message(Anketa.fani)
async def anketa_fani(message: Message, state: FSMContext) -> None:
    await state.update_data(fani=message.text)
    await message.answer("2️⃣ <b>Familiyangizni kiriting:</b>")
    await state.set_state(Anketa.familiya)


# ---------------------------- 2. Familiya -------------------------------------

@router.message(Anketa.familiya)
async def anketa_familiya(message: Message, state: FSMContext) -> None:
    await state.update_data(familiya=message.text)
    await message.answer("3️⃣ <b>Ismingizni kiriting:</b>")
    await state.set_state(Anketa.ism)


# ---------------------------- 3. Ism -------------------------------------------

@router.message(Anketa.ism)
async def anketa_ism(message: Message, state: FSMContext) -> None:
    await state.update_data(ism=message.text)
    await message.answer("4️⃣ <b>Sharifingizni (otangizning ismi) kiriting:</b>")
    await state.set_state(Anketa.sharifi)


# ---------------------------- 4. Sharifi ---------------------------------------

@router.message(Anketa.sharifi)
async def anketa_sharifi(message: Message, state: FSMContext) -> None:
    await state.update_data(sharifi=message.text)
    await message.answer("5️⃣ <b>Tuman (Shahar) nomini kiriting:</b>")
    await state.set_state(Anketa.tuman)


# ---------------------------- 5. Tuman ------------------------------------------

@router.message(Anketa.tuman)
async def anketa_tuman(message: Message, state: FSMContext) -> None:
    await state.update_data(tuman=message.text)
    await message.answer("6️⃣ <b>Maktab raqami (yoki nomi)ni kiriting:</b>")
    await state.set_state(Anketa.maktab)


# ---------------------------- 6. Maktab ------------------------------------------

@router.message(Anketa.maktab)
async def anketa_maktab(message: Message, state: FSMContext) -> None:
    await state.update_data(maktab=message.text)
    await message.answer("7️⃣ <b>Mutaxassisligingizni kiriting:</b>")
    await state.set_state(Anketa.mutaxassislik)


# ---------------------------- 7. Mutaxassislik ------------------------------------

@router.message(Anketa.mutaxassislik)
async def anketa_mutaxassislik(message: Message, state: FSMContext) -> None:
    await state.update_data(mutaxassislik=message.text)
    await message.answer("8️⃣ <b>Qaysi OTMni bitirganingizni kiriting:</b>")
    await state.set_state(Anketa.otm)


# ---------------------------- 8. OTM -----------------------------------------------

@router.message(Anketa.otm)
async def anketa_otm(message: Message, state: FSMContext) -> None:
    await state.update_data(otm=message.text)
    await message.answer("9️⃣ <b>Mehnat stajingizni kiriting (faqat raqam, masalan: 7):</b>")
    await state.set_state(Anketa.staj)


# ---------------------------- 9. Staj (raqam tekshiruvi bilan) ----------------------

@router.message(Anketa.staj)
async def anketa_staj(message: Message, state: FSMContext) -> None:
    # Kiritilgan qiymat raqam ekanligini tekshirish
    if not message.text.strip().isdigit():
        await message.answer(
            "⚠️ Iltimos, mehnat stajini <b>faqat raqam</b> ko'rinishida kiriting "
            "(masalan: 5, 10, 12):"
        )
        return  # Holatni o'zgartirmasdan, foydalanuvchidan qayta so'raymiz

    await state.update_data(staj=message.text.strip())
    await message.answer(
        "🔟 <b>Toifangizni tanlang:</b>",
        reply_markup=toifa_keyboard(),
    )
    await state.set_state(Anketa.toifa)


# ---------------------------- 10. Toifa (inline callback) ---------------------------

@router.callback_query(Anketa.toifa, F.data.startswith("toifa:"))
async def anketa_toifa(callback: CallbackQuery, state: FSMContext) -> None:
    toifa = callback.data.split(":", 1)[1]
    await state.update_data(toifa=toifa)

    await callback.message.edit_text(f"🔟 Toifa: <b>{toifa}</b> ✅")
    await callback.message.answer(
        "1️⃣1️⃣ <b>Qaysi tilda dars berasiz?</b>",
        reply_markup=til_keyboard(),
    )
    await state.set_state(Anketa.til)
    await callback.answer()


# ---------------------------- 11. Til (inline callback) -----------------------------

@router.callback_query(Anketa.til, F.data.startswith("til:"))
async def anketa_til(callback: CallbackQuery, state: FSMContext) -> None:
    til = callback.data.split(":", 1)[1]
    await state.update_data(til=til)

    await callback.message.edit_text(f"1️⃣1️⃣ Dars beradigan til: <b>{til}</b> ✅")

    data = await state.get_data()
    matn = anketa_matnini_shakllantirish(data)

    await callback.message.answer(matn, reply_markup=tasdiqlash_keyboard())
    await state.set_state(Anketa.tasdiqlash)
    await callback.answer()


# ---------------------------- Yakuniy tasdiqlash --------------------------------------

@router.callback_query(Anketa.tasdiqlash, F.data == "confirm:yes")
async def anketa_tasdiqlash(callback: CallbackQuery, state: FSMContext) -> None:
    """Foydalanuvchi ma'lumotlarni tasdiqlaganda Excelga yoziladi."""
    data = await state.get_data()

    # Telegram ID, username va sanani qo'shib to'liq ma'lumotlar lug'atini tayyorlaymiz
    to_liq_data = {
        **data,
        "telegram_id": callback.from_user.id,
        "username": f"@{callback.from_user.username}" if callback.from_user.username else "yo'q",
        "sana": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }

    malumotni_excelga_saqlash(to_liq_data)

    await callback.message.edit_text(
        "✅ <b>Rahmat!</b> Ma'lumotlaringiz muvaffaqiyatli saqlandi.\n\n"
        "Qaytadan to'ldirish uchun /start buyrug'ini yuboring."
    )
    await state.clear()
    await callback.answer("Saqlandi ✅")


@router.callback_query(Anketa.tasdiqlash, F.data == "confirm:no")
async def anketa_qaytadan(callback: CallbackQuery, state: FSMContext) -> None:
    """Foydalanuvchi ma'lumotlarni qayta to'ldirmoqchi bo'lsa, anketa boshidan boshlanadi."""
    await state.clear()
    await callback.message.edit_text("🔄 Anketa qaytadan boshlanadi.")
    await callback.message.answer(
        "1️⃣ <b>Fanini kiriting</b> (Masalan: Kimyo):",
        reply_markup=cancel_keyboard(),
    )
    await state.set_state(Anketa.fani)
    await callback.answer()


# ============================================================================
# ADMIN BUYRUQLARI
# ============================================================================

@router.message(Command("export"))
@router.message(Command("excel"))
async def cmd_export(message: Message) -> None:
    """
    Faqat ADMIN_IDS ro'yxatidagi foydalanuvchilar Excel faylni
    /export yoki /excel buyrug'i orqali yuklab olishlari mumkin.
    """
    if message.from_user.id not in ADMIN_IDS:
        await message.answer("⛔️ Bu buyruq faqat adminlar uchun.")
        return

    if not os.path.exists(EXCEL_FILE):
        await message.answer("📭 Hozircha Excel faylda hech qanday ma'lumot yo'q.")
        return

    excel_fayl = FSInputFile(EXCEL_FILE)
    await message.answer_document(
        excel_fayl,
        caption="📊 Barcha foydalanuvchilar ma'lumotlari.",
    )


# ============================================================================
# BOTNI ISHGA TUSHIRISH (MAIN)
# ============================================================================

async def main() -> None:
    # Bot ishga tushishidan oldin Excel faylni tayyorlab qo'yamiz
    excel_faylni_tayyorlash()

    # parse_mode="HTML" — shu orqali xabarlardagi <b>, <i> kabi teglar
    # Telegram tomonidan formatlash (qalin, kursiv va h.k.) sifatida o'qiladi
    bot = Bot(
        token=BOT_TOKEN,
        default=DefaultBotProperties(parse_mode=ParseMode.HTML),
    )
    dp = Dispatcher(storage=MemoryStorage())

    # Routerni dispatcherga ulaymiz
    dp.include_router(router)

    # Eski (webhook orqali kelgan) yangilanishlarni tashlab, pollingni boshlaymiz
    await bot.delete_webhook(drop_pending_updates=True)
    logger.info("Bot ishga tushdi...")
    await dp.start_polling(bot)


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        logger.info("Bot to'xtatildi.")
