import asyncio
import json
import os
import re
from io import BytesIO

from aiohttp import web
from aiogram import Bot, Dispatcher, F, Router
from aiogram.filters import CommandStart
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import (
    BufferedInputFile,
    KeyboardButton,
    Message,
    ReplyKeyboardMarkup,
)
from google import genai
from google.genai import types
from openpyxl import Workbook
from pypdf import PdfReader

# Maxfiy kalitlarni server sozlamalaridan olish
BOT_TOKEN = os.getenv("BOT_TOKEN")
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY")

client = genai.Client(api_key=GEMINI_API_KEY)
router = Router()


class GradingStates(StatesGroup):
    waiting_for_topic = State()
    waiting_for_criteria = State()
    waiting_for_pdfs = State()


def main_keyboard():
    return ReplyKeyboardMarkup(
        keyboard=[[KeyboardButton(text="📝 Yangi tekshiruv")]],
        resize_keyboard=True,
    )


def upload_keyboard():
    return ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text="✅ Tekshirishni boshlash")],
            [KeyboardButton(text="❌ Bekor qilish")],
        ],
        resize_keyboard=True,
    )


def extract_text_from_pdf(pdf_bytes: bytes) -> str:
    reader = PdfReader(BytesIO(pdf_bytes))
    text_parts = []
    for page in reader.pages:
        extracted = page.extract_text()
        if extracted:
            text_parts.append(extracted)
    return "\n".join(text_parts).strip()


def evaluate_work(topic: str, criteria: str, filename: str, student_text: str) -> dict:
    prompt = f"""
Sen AutoGrader — o'quvchi va talabalarning topshiriqlarini xolis, aniq va professional tekshiruvchi sun'iy intellekt tizimisan.

TOPSHIRIQ MAVZUSI / SAVOLI:
{topic}

USTOZNING BAHOLASH MEZONI VA QOIDALARI:
{criteria}

FAYL NOMI: {filename}

TALABA TOPSHIRIG'I MATNI:
{student_text[:25000]}

VAZIFA:
1. Fayl nomi yoki matn ichidan talabaning Ism-Familiyasini aniqla (topilmasa fayl nomini yoz).
2. Matn berilgan mavzuga necha foiz mos va yaqin yozilganini hisobla (0 dan 100 gacha butun son).
3. Ustoz bergan baholash mezonlariga qat'iy amal qilgan holda ball va yakuniy bahoni chiqar.
4. Qisqa, aniq va asosli izoh yoz (o'zbek tilida, 1-2 gap).

Javobni FAQAT quyidagi JSON formatida qaytar, boshqa hech qanday matn qo'shma:
{{
  "student_name": "Talaba F.I.Sh",
  "relevance_percent": 85,
  "score": "85 ball",
  "grade": "4",
  "comment": "Mavzu yaxshi yoritilgan, lekin xulosa qismi qisqa."
}}
"""
    response = client.models.generate_content(
        model="gemini-2.5-flash",
        contents=prompt,
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            temperature=0.2,
        ),
    )
    raw = response.text.strip()
    raw = re.sub(r"^```json\s*|\s*```$", "", raw)
    return json.loads(raw)


def create_excel_report(results: list[dict], topic: str) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Natijalar"

    ws.append(["Mavzu:", topic])
    ws.append([])
    headers = ["№", "Fayl nomi", "Talaba F.I.Sh", "Mavzuga moslik (%)", "Ball", "Baho", "AI Izohi"]
    ws.append(headers)

    for idx, item in enumerate(results, start=1):
        ws.append([
            idx,
            item.get("filename", ""),
            item.get("student_name", ""),
            item.get("relevance_percent", 0),
            item.get("score", ""),
            item.get("grade", ""),
            item.get("comment", ""),
        ])

    for col in ws.columns:
        max_len = 0
        col_letter = col[0].column_letter
        for cell in col:
            val = str(cell.value or "")
            if len(val) > max_len:
                max_len = len(val)
        ws.column_dimensions[col_letter].width = min(max_len + 4, 50)

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output.read()


@router.message(CommandStart())
async def cmd_start(message: Message, state: FSMContext):
    await state.clear()
    await message.answer(
        "👋 Assalomu alaykum! **AutoGrader** tizimiga xush kelibsiz.\n\n"
        "Men talabalarning PDF formatdagi mustaqil ishlari va topshiriqlarini siz bergan mezonlar asosida tekshirib, umumiy Excel jadvalda natija chiqarib beraman.\n\n"
        "Boshlash uchun pastdagi **📝 Yangi tekshiruv** tugmasini bosing.",
        parse_mode="Markdown",
        reply_markup=main_keyboard(),
    )


@router.message(F.text == "❌ Bekor qilish")
async def cancel_process(message: Message, state: FSMContext):
    await state.clear()
    await message.answer("Jarayon bekor qilindi.", reply_markup=main_keyboard())


@router.message(F.text == "📝 Yangi tekshiruv")
async def start_grading(message: Message, state: FSMContext):
    await state.clear()
    await state.set_state(GradingStates.waiting_for_topic)
    await message.answer(
        "1️⃣ **Topshiriq mavzusi yoki savolini yozing:**\n"
        "*(Masalan: Amir Temur davlati boshqaruv tizimi)*",
        parse_mode="Markdown",
    )


@router.message(GradingStates.waiting_for_topic)
async def process_topic(message: Message, state: FSMContext):
    if not message.text:
        await message.answer("Iltimos, mavzuni matn ko'rinishida yuboring.")
        return
    await state.update_data(topic=message.text)
    await state.set_state(GradingStates.waiting_for_criteria)
    await message.answer(
        "2️⃣ **Baholash tartibi va mezonlarini yozing:**\n"
        "*(Masalan: 100 ballik tizimda bahola. 86-100 ball: 5, 71-85 ball: 4, 56-70 ball: 3. Mavzuga mosligi 60% dan kam bo'lsa 2 qo'y)*",
        parse_mode="Markdown",
    )


@router.message(GradingStates.waiting_for_criteria)
async def process_criteria(message: Message, state: FSMContext):
    if not message.text:
        await message.answer("Iltimos, baholash mezonlarini matn ko'rinishida yozing.")
        return
    await state.update_data(criteria=message.text, files=[])
    await state.set_state(GradingStates.waiting_for_pdfs)
    await message.answer(
        "3️⃣ **Endi talabalarning PDF fayllarini yuboring:**\n"
        "Bir nechta PDF faylni birdaniga yoki ketma-ket tashlashingiz mumkin.\n\n"
        "Barcha fayllarni yuklab bo'lgach, **✅ Tekshirishni boshlash** tugmasini bosing.",
        parse_mode="Markdown",
        reply_markup=upload_keyboard(),
    )


@router.message(GradingStates.waiting_for_pdfs, F.document)
async def handle_pdf_upload(message: Message, state: FSMContext, bot: Bot):
    doc = message.document
    if not doc.file_name.lower().endswith(".pdf"):
        await message.answer(f"⚠️ `{doc.file_name}` PDF emas. Faqat `.pdf` fayl yuboring.", parse_mode="Markdown")
        return

    file_info = await bot.get_file(doc.file_id)
    downloaded = await bot.download_file(file_info.file_path)
    pdf_bytes = downloaded.read()

    data = await state.get_data()
    files = data.get("files", [])
    files.append({"filename": doc.file_name, "bytes": pdf_bytes})
    await state.update_data(files=files)

    await message.answer(f"📥 Qabul qilindi: **{doc.file_name}** (Jami: {len(files)} ta fayl)", parse_mode="Markdown")


@router.message(GradingStates.waiting_for_pdfs, F.text == "✅ Tekshirishni boshlash")
async def run_grading(message: Message, state: FSMContext):
    data = await state.get_data()
    files = data.get("files", [])
    topic = data.get("topic", "")
    criteria = data.get("criteria", "")

    if not files:
        await message.answer("Hali hech qanday PDF fayl yuklamadingiz. Avval PDF fayllarni yuboring.")
        return

    status_msg = await message.answer(f"⏳ Tekshirish boshlandi... Jami {len(files)} ta ish tahlil qilinmoqda.")

    results = []
    summary_lines = ["📊 **TEKSHIRUV NATIJALARI:**\n"]

    for idx, f in enumerate(files, start=1):
        fname = f["filename"]
        try:
            text = extract_text_from_pdf(f["bytes"])
            if not text:
                res = {
                    "filename": fname,
                    "student_name": fname,
                    "relevance_percent": 0,
                    "score": "0",
                    "grade": "Tekshirilmadi",
                    "comment": "PDF ichidan matn o'qib bo'lmadi (skaner qilingan rasm bo'lishi mumkin).",
                }
            else:
                res = await asyncio.to_thread(evaluate_work, topic, criteria, fname, text)
                res["filename"] = fname
        except Exception as e:
            res = {
                "filename": fname,
                "student_name": fname,
                "relevance_percent": 0,
                "score": "Xato",
                "grade": "-",
                "comment": f"Texnik xatolik: {str(e)[:80]}",
            }

        results.append(res)
        summary_lines.append(
            f"{idx}. **{res['student_name']}** — Moslik: `{res['relevance_percent']}%` | Baho: **{res['grade']}** ({res['score']})\n"
            f"   _Izoh: {res['comment']}_"
        )

    await status_msg.delete()

    summary_text = "\n".join(summary_lines)
    if len(summary_text) > 4000:
        summary_text = summary_text[:3950] + "\n\n...To'liq natijalar quyidagi Excel faylda."

    await message.answer(summary_text, parse_mode="Markdown", reply_markup=main_keyboard())

    excel_bytes = create_excel_report(results, topic)
    excel_file = BufferedInputFile(excel_bytes, filename="AutoGrader_Natijalar.xlsx")
    await message.answer_document(excel_file, caption="📑 Barcha o'quvchilarning umumiy natijalar jadvali.")

    await state.clear()


async def health_check(request):
    return web.Response(text="AutoGrader Bot is running!")


async def start_web_server():
    app = web.Application()
    app.router.add_get("/", health_check)
    runner = web.AppRunner(app)
    await runner.setup()
    port = int(os.getenv("PORT", 8080))
    site = web.TCPSite(runner, "0.0.0.0", port)
    await site.start()


async def main():
    if not BOT_TOKEN or not GEMINI_API_KEY:
        raise ValueError("BOT_TOKEN yoki GEMINI_API_KEY topilmadi!")

    await start_web_server()
    bot = Bot(token=BOT_TOKEN)
    dp = Dispatcher()
    dp.include_router(router)
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
