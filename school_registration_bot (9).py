"""
School Registration Telegram Bot
Built for Pydroid3 (Android)

SETUP STEPS:
1. In Pydroid3: tap the menu -> Pip -> search and install each of these:
     - pyTelegramBotAPI
     - python-docx
     - Pillow
     - opencv-python-headless
   (Or use the Pydroid3 terminal:
      pip install pyTelegramBotAPI python-docx Pillow opencv-python-headless)
2. Your old bot token was shared in chat, so it is no longer private.
   In Telegram, open @BotFather -> your bot -> API Token -> Revoke,
   then paste the NEW token into BOT_TOKEN below.
3. Edit ABOUT_SCHOOL_TEXT below to describe your actual school.
4. Run this file inside Pydroid3. Keep the app open for the bot to stay online.
"""

import io
import json
import os
import traceback
from datetime import datetime, timezone, timedelta

import telebot
from telebot import types, apihelper
from docx import Document
from docx.shared import Inches
from PIL import Image

# Telegram enforces a soft per-chat rate limit (~1 message/second). Rapid
# back-to-back registrations (or a chatty registration flow, or a burst of
# admin notifications) can trip "Too Many Requests" (HTTP 429). Without this,
# such an error is raised as an exception straight out of bot.send_message
# and, if unhandled, silently kills that message's processing -- which looks
# exactly like "the bot stopped responding." This makes the underlying HTTP
# calls retry automatically (honoring Telegram's requested retry-after delay)
# instead of raising.
apihelper.RETRY_ON_ERROR = True

try:
    import cv2
    import numpy as np
    _FACE_DETECTOR = cv2.CascadeClassifier(
        cv2.data.haarcascades + "haarcascade_frontalface_default.xml"
    )
    _FACE_DETECTION_AVAILABLE = True
except Exception:
    _FACE_DETECTION_AVAILABLE = False

# ---------- CONFIG ----------
BOT_TOKEN = "8795197436:AAED7HKK-C_12sJO4S7AWDz_lhUK6OUbQZ0"   # <-- replace after revoking the old one
ADMIN_ID = 1113367089                     # your Telegram ID
DATA_FILE = "registrations.docx"          # single growing Word document
INDEX_FILE = "registrations_index.json"   # fast/accurate lookup used for filtered exports
PHOTO_DIR = "photos"                      # folder where student photos are saved

ABOUT_SCHOOL_TEXT = (
    "🏫 About Our School\n\n"
    "Write your school's real description here: address, mission, "
    "grades offered, office hours, contact phone/email, etc.\n\n"
    "(Edit the ABOUT_SCHOOL_TEXT variable near the top of this file.)"
)

# ---------- SOCIAL LINKS ----------
SCHOOL_YOUTUBE_URL = "https://youtube.com/@yourschool"          # <-- replace with your real link
SCHOOL_TIKTOK_URL = "https://tiktok.com/@yourschool"            # <-- replace with your real link

# Each category has its own set of grade channels -- e.g. School's Grade 3
# channel is a different Telegram channel from Begena's Grade 3 channel.
# Fill in the real invite link (url) and the channel's @username or numeric
# chat id (id) for every grade, in every category that uses it.
# The bot must be added as an ADMIN of every one of these channels.
GRADE_CHANNELS = {
    "School": {
        "1": {"url": "https://t.me/yebgnamezmur", "id": "@yebgnamezmur"},
        "2": {"url": "https://t.me/yourschool_school_grade2", "id": "@yourschool_school_grade2"},
        "3": {"url": "https://t.me/yourschool_school_grade3", "id": "@yourschool_school_grade3"},
        "4": {"url": "https://t.me/yourschool_school_grade4", "id": "@yourschool_school_grade4"},
        "5": {"url": "https://t.me/yourschool_school_grade5", "id": "@yourschool_school_grade5"},
    },
    "Begena": {
        "1": {"url": "https://t.me/yourschool_begena_grade1", "id": "@yourschool_begena_grade1"},
        "2": {"url": "https://t.me/yourschool_begena_grade2", "id": "@yourschool_begena_grade2"},
        "3": {"url": "https://t.me/yourschool_begena_grade3", "id": "@yourschool_begena_grade3"},
        "4": {"url": "https://t.me/yourschool_begena_grade4", "id": "@yourschool_begena_grade4"},
        "5": {"url": "https://t.me/yourschool_begena_grade5", "id": "@yourschool_begena_grade5"},
    },
    "Course": {
        "1": {"url": "https://t.me/yourschool_course_grade1", "id": "@yourschool_course_grade1"},
        "2": {"url": "https://t.me/yourschool_course_grade2", "id": "@yourschool_course_grade2"},
        "3": {"url": "https://t.me/yourschool_course_grade3", "id": "@yourschool_course_grade3"},
        "4": {"url": "https://t.me/yourschool_course_grade4", "id": "@yourschool_course_grade4"},
        "5": {"url": "https://t.me/yourschool_course_grade5", "id": "@yourschool_course_grade5"},
    },
    "Ascwala": {
        "1": {"url": "https://t.me/yourschool_ascwala_grade1", "id": "@yourschool_ascwala_grade1"},
        "2": {"url": "https://t.me/yourschool_ascwala_grade2", "id": "@yourschool_ascwala_grade2"},
        "3": {"url": "https://t.me/yourschool_ascwala_grade3", "id": "@yourschool_ascwala_grade3"},
        "4": {"url": "https://t.me/yourschool_ascwala_grade4", "id": "@yourschool_ascwala_grade4"},
        "5": {"url": "https://t.me/yourschool_ascwala_grade5", "id": "@yourschool_ascwala_grade5"},
    },
}

# In addition to their own category+grade channel, every student must also
# join this single channel shared across all categories and grades. The bot
# must be an ADMIN here too.
ALL_GRADES_CHANNEL = {"url": "https://t.me/yebgnamezmur", "id": "@yebgnamezmur"}

# ---------- CATEGORIES (departments) ----------
# School, Begena, Course, and Ascwala all use the same overall registration
# flow (name/age/grade/phone/photo/channels), but each is reviewed by its
# own admin, and School is the only one where grade is auto-computed from
# age -- see AGE_BASED_GRADE_CATEGORIES below.
# GLOBAL_ADMIN_ID (the "for all" admin) additionally receives every
# registration and support message from every category.
CATEGORIES = ["School", "Begena", "Course", "Ascwala"]
CATEGORY_LABELS = {
    "School": "🏫 School",
    "Begena": "🎶 Begena",
    "Course": "📘 Course",
    "Ascwala": "📌 Ascwala",
}
CATEGORY_ADMINS = {
    "School": ADMIN_ID,          # <-- replace if School should have a different admin than the "for all" one
    "Begena": 0000000000,        # <-- PLACEHOLDER: replace with the Begena admin's real Telegram ID
    "Course": 0000000000,        # <-- PLACEHOLDER: replace with the Course admin's real Telegram ID
    "Ascwala": 0000000000,       # <-- PLACEHOLDER: replace with the Ascwala admin's real Telegram ID
}
GLOBAL_ADMIN_ID = ADMIN_ID  # the single "for all" admin who sees everything, in every category

# Short prefix used in grade labels shown to users/admins, e.g. "S.Grade 1"
# for School, "B.Grade 1" for Begena -- makes it clear which category a
# grade button belongs to, now that each category has its own grades/channels.
CATEGORY_GRADE_PREFIX = {
    "School": "S",
    "Begena": "B",
    "Course": "C",
    "Ascwala": "A",
}


def grade_label(category, grade):
    """e.g. grade_label('School', '1') -> 'S.Grade 1'."""
    prefix = CATEGORY_GRADE_PREFIX.get(category, category[:1].upper())
    return f"{prefix}.Grade {grade}"


# Categories where grade is auto-computed from age (see age_to_grade below).
# Every category now asks the student to pick their own grade/level instead
# (age is still collected, for the record, but no longer determines grade).
AGE_BASED_GRADE_CATEGORIES = set()


def is_category_admin(user_id, category):
    """True if `user_id` is allowed to administer `category` -- either
    because they're that category's own admin, or because they're the
    single "for all" global admin (who can administer every category)."""
    return user_id == GLOBAL_ADMIN_ID or user_id == CATEGORY_ADMINS.get(category)

# Age ranges used to automatically assign a grade -- only for categories in
# AGE_BASED_GRADE_CATEGORIES. (min_age, max_age): grade
AGE_TO_GRADE_RANGES = [
    (1, 10, "1"),
    (11, 20, "2"),
    (21, 30, "3"),
    (31, 40, "4"),
    (41, 50, "5"),
]


def age_to_grade(age):
    """Return the grade (as a string) for a given age, or None if out of range."""
    for min_age, max_age, grade in AGE_TO_GRADE_RANGES:
        if min_age <= age <= max_age:
            return grade
    return None


bot = telebot.TeleBot(BOT_TOKEN)


def _extract_chat_id(update_obj):
    """Pull a chat id out of either a Message or a CallbackQuery."""
    chat = getattr(update_obj, "chat", None)
    if chat:
        return chat.id
    msg = getattr(update_obj, "message", None)
    if msg and getattr(msg, "chat", None):
        return msg.chat.id
    return None


def safe_handler(func):
    """Wrap a handler so a bug or API error can't silently kill the chat.

    Without this, any exception raised inside a handler (a flood-control
    error from Telegram, a bad index, whatever) just aborts that message's
    processing with nothing sent back -- from the user's side that looks
    exactly like "the bot stopped responding." This makes sure the user
    always gets *something* back, and sends the real traceback to the admin
    so it can actually get diagnosed and fixed.
    """
    def wrapper(*args, **kwargs):
        try:
            return func(*args, **kwargs)
        except Exception:
            tb = traceback.format_exc()
            print(tb)  # visible in the Pydroid3 console
            chat_id = _extract_chat_id(args[0]) if args else None
            try:
                if chat_id:
                    bot.send_message(
                        chat_id,
                        "⚠️ Something went wrong on our end. Please try again, "
                        "or type /cancel and start over.",
                    )
            except Exception:
                pass
            try:
                bot.send_message(ADMIN_ID, f"⚠️ Handler error in {func.__name__}:\n{tb[-1500:]}")
            except Exception:
                pass
    wrapper.__name__ = func.__name__
    return wrapper

# Registration progress per chat: {chat_id: {"step": "name", "data": {...}}}
user_state = {}
# Chat IDs currently typing a message for Support
support_mode = set()
admin_reply_target = {}  # {admin_chat_id: student_chat_id} -- pending "Reply" from a support alert
edit_session = {}  # {admin_chat_id: {"target_id": telegram_id, "field": "name"/"age"/"parent_phone"/"photo"}}
# Which category an in-progress Edit Student / Export session is scoped to.
# category == None means "all categories" (only the GLOBAL_ADMIN_ID may hold
# a None-scoped session); category == "School"/"Begena"/etc. means the
# session is restricted to that one category (held by that category's own
# admin, or by the global admin browsing that category's submenu).
edit_admin_scope = {}    # {admin_chat_id: category_or_None}
export_admin_scope = {}  # {admin_chat_id: category_or_None}


def _is_authorized_edit(user_id, chat_id):
    if chat_id not in edit_admin_scope:
        return False
    category = edit_admin_scope[chat_id]
    if category is None:
        return user_id == GLOBAL_ADMIN_ID
    return is_category_admin(user_id, category)


def _is_authorized_export(user_id, chat_id):
    if chat_id not in export_admin_scope:
        return False
    category = export_admin_scope[chat_id]
    if category is None:
        return user_id == GLOBAL_ADMIN_ID
    return is_category_admin(user_id, category)

def student_fields(category, student_type):
    """Ordered list of registration questions for this category + student type.

    Grade is either implicit -- folded into the "age" question, for
    categories in AGE_BASED_GRADE_CATEGORIES -- or its own explicit "grade"
    question, for categories where the student picks their own grade/level.
    """
    fields = ["name", "age"]
    if category not in AGE_BASED_GRADE_CATEGORIES:
        fields.append("grade")
    fields.append("parent_phone")
    if student_type == "old":
        fields.append("start_date")
    fields += ["photo", "channels"]
    return fields


PROMPTS = {
    "name": "👋 Let's get you registered.\n\nWhat is the student's full name?",
    "age": "🎂 What is the student's age?",
    "grade": "🏷️ Please select the student's grade/level:",
    "parent_phone": "📞 What is a parent or guardian's phone number?",
    "start_date": "📅 What date did this student originally register at the school? (Ethiopian calendar, e.g. 05/01/17 -- this can be a past date, since they're already enrolled and only now being added to the bot.)",
    "photo": "📷 Please send a photo of the student to finish registration.",
    "channels": (
        "📣 One last step!\n\n"
        "Please check out our channels below. Joining BOTH your grade's "
        "Telegram channel AND the all-grades Telegram channel is required "
        "to complete registration.\n\n"
        "Tap ✅ I've Joined once you've joined both."
    ),
}

def record_date(rec):
    """Single merged "Date" value for display: the school registration date
    if we have one (this is the date that actually matters -- when the
    student started at the school), otherwise the bot registration
    timestamp as a fallback (e.g. for older records or edge cases where
    start_date wasn't set)."""
    return rec.get("start_date") or rec.get("timestamp", "")


HEADERS = [
    "Date (E.C.)", "Telegram ID", "Telegram Username",
    "Category", "Name", "Roll Number", "Age", "Grade", "Parent Phone", "Photo",
]


def channels_menu(category, grade):
    channel = GRADE_CHANNELS.get(category, {}).get(str(grade))
    markup = types.InlineKeyboardMarkup(row_width=1)
    markup.add(
        types.InlineKeyboardButton("▶️ YouTube", url=SCHOOL_YOUTUBE_URL),
        types.InlineKeyboardButton("🎵 TikTok", url=SCHOOL_TIKTOK_URL),
    )
    if channel:
        markup.add(types.InlineKeyboardButton(f"📢 {grade_label(category, grade)} Telegram Channel", url=channel["url"]))
    markup.add(types.InlineKeyboardButton("📢 All-Grades Telegram Channel", url=ALL_GRADES_CHANNEL["url"]))
    markup.add(types.InlineKeyboardButton("✅ I've Joined", callback_data="check_channel_join"))
    return markup

# Ethiopia does not observe daylight saving time, so a fixed UTC+3 offset
# (East Africa Time) is accurate year-round.
ETHIOPIA_TZ = timezone(timedelta(hours=3))

ETHIOPIAN_MONTHS = [
    "Meskerem", "Tikimt", "Hidar", "Tahsas", "Tir", "Yekatit",
    "Megabit", "Miazia", "Ginbot", "Sene", "Hamle", "Nehase", "Pagume",
]


def _is_gregorian_leap(year):
    return year % 4 == 0 and (year % 100 != 0 or year % 400 == 0)


def gregorian_to_ethiopian(greg_date):
    """Convert a datetime.date to (ethiopian_year, ethiopian_month, ethiopian_day)."""
    year, month, day = greg_date.year, greg_date.month, greg_date.day

    if _is_gregorian_leap(year + 1):
        new_year_month, new_year_day = 9, 12
    else:
        new_year_month, new_year_day = 9, 11

    from datetime import date as _date
    if (month, day) >= (new_year_month, new_year_day):
        eth_year = year - 7
        days_since = (_date(year, month, day) - _date(year, new_year_month, new_year_day)).days
    else:
        if _is_gregorian_leap(year):
            prev_month, prev_day = 9, 12
        else:
            prev_month, prev_day = 9, 11
        eth_year = year - 8
        days_since = (_date(year, month, day) - _date(year - 1, prev_month, prev_day)).days

    eth_month = days_since // 30 + 1
    eth_day = days_since % 30 + 1
    return eth_year, eth_month, eth_day


def ethiopian_timestamp():
    """Current date (Ethiopian calendar) as a numeric dd/mm/yy string."""
    now_eat = datetime.now(ETHIOPIA_TZ)
    eth_year, eth_month, eth_day = gregorian_to_ethiopian(now_eat.date())
    return f"{eth_day:02d}/{eth_month:02d}/{eth_year % 100:02d}"


def _detect_face_box(img):
    """Return (x, y, w, h) of the largest detected face, or None."""
    if not _FACE_DETECTION_AVAILABLE:
        return None
    gray = cv2.cvtColor(np.array(img), cv2.COLOR_RGB2GRAY)
    faces = _FACE_DETECTOR.detectMultiScale(gray, scaleFactor=1.1, minNeighbors=5, minSize=(60, 60))
    if len(faces) == 0:
        return None
    # pick the largest face found
    return max(faces, key=lambda f: f[2] * f[3])


def crop_to_square(image_bytes):
    """Crop image bytes to a 1:1 ID-card style square.

    Automatically centers the crop on the detected face when possible.
    Falls back to a top-biased center crop if no face is found or
    face detection isn't available.
    """
    img = Image.open(io.BytesIO(image_bytes)).convert("RGB")
    width, height = img.size
    side = min(width, height)

    face_box = _detect_face_box(img)
    if face_box is not None:
        fx, fy, fw, fh = face_box
        face_cx = fx + fw / 2
        face_cy = fy + fh / 2
        left = int(face_cx - side / 2)
        top = int(face_cy - side / 2)
    else:
        left = (width - side) // 2
        top = int((height - side) * 0.25)  # top-biased fallback

    left = max(0, min(left, width - side))
    top = max(0, min(top, height - side))

    img = img.crop((left, top, left + side, top + side))
    output = io.BytesIO()
    img.save(output, format="JPEG", quality=90)
    return output.getvalue()


# ---------- MENU ----------
# Chat IDs currently inside a category submenu: {chat_id: "School"/"Begena"/"Course"/"Ascwala"}
pending_category = {}


def main_menu(user_id=None):
    markup = types.ReplyKeyboardMarkup(resize_keyboard=True, row_width=2)
    markup.add(*[types.KeyboardButton(CATEGORY_LABELS[c]) for c in CATEGORIES])
    markup.add(
        types.KeyboardButton("🆘 Support"),
        types.KeyboardButton("ℹ️ About Me"),
    )
    # Edit Student / Export buttons live in each category's own submenu now
    # (see category_menu below) -- the global admin can still reach the
    # all-categories versions via the /edituser and /export commands.
    return markup


def category_menu(user_id, category):
    markup = types.ReplyKeyboardMarkup(resize_keyboard=True, row_width=2)
    markup.add(
        types.KeyboardButton("📝 Register"),
        types.KeyboardButton("👤 My Profile"),
    )
    markup.add(
        types.KeyboardButton("🆘 Support"),
        types.KeyboardButton("ℹ️ About Me"),
    )
    if is_category_admin(user_id, category):
        markup.add(
            types.KeyboardButton("✏️ Edit Student"),
            types.KeyboardButton("📄 Export"),
        )
    markup.add(types.KeyboardButton("⬅️ Back"))
    return markup


@bot.message_handler(func=lambda m: m.text in CATEGORY_LABELS.values())
@safe_handler
def open_category_menu(message):
    category = next(c for c, label in CATEGORY_LABELS.items() if label == message.text)
    pending_category[message.chat.id] = category
    bot.send_message(
        message.chat.id,
        f"{CATEGORY_LABELS[category]} menu:",
        reply_markup=category_menu(message.from_user.id, category),
    )


@bot.message_handler(func=lambda m: m.text == "⬅️ Back")
@safe_handler
def close_school_menu(message):
    pending_category.pop(message.chat.id, None)
    bot.send_message(message.chat.id, "👋 Main menu:", reply_markup=main_menu(message.from_user.id))


def manual_valid_grades(category):
    """Grades a student may pick for themselves (categories outside
    AGE_BASED_GRADE_CATEGORIES). Limited to grades that have a channel
    configured for this category in GRADE_CHANNELS, since a grade without
    one can't complete the channel-join step later in registration."""
    return sorted(GRADE_CHANNELS.get(category, {}).keys(), key=int)


def grade_choice_keyboard(category):
    """Reply keyboard for manually picking a grade/level."""
    markup = types.ReplyKeyboardMarkup(resize_keyboard=True, row_width=5, one_time_keyboard=True)
    markup.add(*[types.KeyboardButton(grade_label(category, g)) for g in manual_valid_grades(category)])
    return markup


def parse_grade_choice(category, text):
    """Map a tapped grade_choice_keyboard button (e.g. "S.Grade 1") back to
    the underlying grade number ("1") for `category`. Also tolerates a bare
    digit being typed in directly. Returns None if `text` isn't a valid
    choice for this category."""
    valid = manual_valid_grades(category)
    label_to_grade = {grade_label(category, g): g for g in valid}
    if text in label_to_grade:
        return label_to_grade[text]
    if text in valid:
        return text
    return None


# ---------- DOCUMENT STORAGE ----------
def ensure_data_file():
    if os.path.exists(DATA_FILE):
        # If an older version of the file exists without the Photo column,
        # rename it out of the way instead of crashing on it.
        try:
            existing = Document(DATA_FILE)
            existing_cols = len(existing.tables[0].columns) if existing.tables else 0
        except Exception:
            existing_cols = 0

        if existing_cols != len(HEADERS):
            backup_name = DATA_FILE.replace(".docx", "_old.docx")
            os.replace(DATA_FILE, backup_name)

    if not os.path.exists(DATA_FILE):
        doc = Document()
        doc.add_heading("Student Registrations", level=1)
        table = doc.add_table(rows=1, cols=len(HEADERS))
        table.style = "Light Grid Accent 1"
        header_cells = table.rows[0].cells
        for i, header in enumerate(HEADERS):
            header_cells[i].text = header
        doc.save(DATA_FILE)

    if not os.path.exists(INDEX_FILE):
        save_index([])


def load_index():
    """Return the list of registration records from the JSON index."""
    if not os.path.exists(INDEX_FILE):
        return []
    try:
        with open(INDEX_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except (json.JSONDecodeError, OSError):
        # Corrupt or unreadable index shouldn't crash the bot -- treat as empty
        # and let it get rebuilt going forward.
        return []


def save_index(records):
    with open(INDEX_FILE, "w", encoding="utf-8") as f:
        json.dump(records, f, ensure_ascii=False, indent=2)


def append_to_index(record):
    records = load_index()
    records.append(record)
    save_index(records)


def recompute_roll_numbers_for_grade(category, grade):
    """Reassign roll numbers 1..N to every student in `grade` WITHIN `category`,
    in alphabetical order of name, and persist the result to the index.

    If a student has re-registered (via "Edit My Profile") there may be more
    than one index record for the same telegram_id; only their most recent
    record is counted, so old duplicates don't take up a roll number.

    Returns the full (updated) list of index records.
    """
    records = load_index()

    latest_by_user = {}
    for i, rec in enumerate(records):
        if str(rec.get("grade")) == str(grade) and rec.get("category", "School") == category:
            latest_by_user[rec.get("telegram_id")] = i

    ordered_indices = sorted(
        latest_by_user.values(),
        key=lambda i: records[i].get("name", "").strip().lower(),
    )
    for position, idx in enumerate(ordered_indices, start=1):
        records[idx]["roll_number"] = str(position)

    save_index(records)
    return records


def rebuild_docx_from_index():
    """Regenerate the whole registrations docx from the index (source of truth).

    Rebuilding from scratch every time -- rather than patching individual
    rows in place -- keeps the docx always in sync with the index, and
    makes admin edits (which update a record in place) just as easy to
    reflect as brand-new registrations (which append one).
    """
    doc = Document()
    doc.add_heading("Student Registrations", level=1)
    table = doc.add_table(rows=1, cols=len(HEADERS))
    table.style = "Light Grid Accent 1"
    header_cells = table.rows[0].cells
    for i, header in enumerate(HEADERS):
        header_cells[i].text = header

    for rec in load_index():
        row_cells = table.add_row().cells
        row_cells[0].text = record_date(rec)
        row_cells[1].text = str(rec.get("telegram_id", ""))
        row_cells[2].text = rec.get("telegram_username", "")
        row_cells[3].text = rec.get("category", "School")
        row_cells[4].text = rec.get("name", "")
        row_cells[5].text = rec.get("roll_number", "")
        row_cells[6].text = rec.get("age", "")
        row_cells[7].text = rec.get("grade", "")
        row_cells[8].text = rec.get("parent_phone", "")

        photo_path = rec.get("photo_path")
        if photo_path and os.path.exists(photo_path):
            run = row_cells[9].paragraphs[0].add_run()
            run.add_picture(photo_path, width=Inches(1))
        else:
            row_cells[9].text = "No photo"

    doc.save(DATA_FILE)


def generate_synthetic_student_id():
    """Placeholder id for a student registered by the admin from their own
    account, when that account already has a registration on file.

    Real Telegram user ids are always positive, so counting down from -1
    guarantees this can never collide with a real one -- it just needs to
    be unique within our own data.
    """
    used_negative_ids = [
        rec.get("telegram_id") for rec in load_index()
        if isinstance(rec.get("telegram_id"), int) and rec.get("telegram_id") < 0
    ]
    return min(used_negative_ids, default=0) - 1


def save_registration(user, data, telegram_id_override=None):
    """Create a brand-new registration for a student who has never registered.

    `telegram_id_override` lets the admin register more than one student
    from their own account: each additional student after the admin's own
    first registration gets its own placeholder id (see
    generate_synthetic_student_id) instead of colliding with it.
    """
    ensure_data_file()
    timestamp = ethiopian_timestamp()
    photo_path = data.get("photo_path")
    has_photo = bool(photo_path and os.path.exists(photo_path))
    category = data.get("category", "School")
    grade = data.get("grade", "")
    telegram_id = telegram_id_override if telegram_id_override is not None else user.id

    # Add this student to the index first (roll number filled in just below),
    # so they're included when we recompute alphabetical order for their grade.
    append_to_index({
        "timestamp": timestamp,
        "telegram_id": telegram_id,
        "telegram_username": user.username or "",
        "category": category,
        "name": data.get("name", ""),
        "roll_number": "",
        "age": data.get("age", ""),
        "grade": grade,
        "parent_phone": data.get("parent_phone", ""),
        "start_date": data.get("start_date", ""),
        "photo_path": photo_path if has_photo else None,
    })

    # Recalculate roll numbers for this category+grade -- a new name can
    # shift everyone who alphabetically comes after it. This is what gets
    # stored permanently, rather than being computed fresh at export time.
    records = recompute_roll_numbers_for_grade(category, grade)
    roll_number = records[-1].get("roll_number", "")  # the record we just added
    data["roll_number"] = roll_number

    rebuild_docx_from_index()


def update_registration(telegram_id, data):
    """Update an ALREADY-registered student's existing record in place.

    Used only for admin-driven edits. Unlike save_registration, this never
    creates a new row/record -- it overwrites the student's existing index
    entry, recomputes roll numbers (for both the old and new grade, if the
    grade changed), and rebuilds the docx from the updated index.

    Returns the updated record dict, or None if this telegram_id has no
    existing registration to update.
    """
    records = load_index()
    match_i = None
    for i, rec in enumerate(records):
        if str(rec.get("telegram_id")) == str(telegram_id):
            match_i = i  # keep looking -- we want their LATEST record

    if match_i is None:
        return None

    old_grade = records[match_i].get("grade", "")
    new_grade = data.get("grade", old_grade)
    new_photo_path = data.get("photo_path", records[match_i].get("photo_path"))
    category = records[match_i].get("category", "School")

    records[match_i].update({
        "name": data.get("name", records[match_i].get("name", "")),
        "age": data.get("age", records[match_i].get("age", "")),
        "grade": new_grade,
        "parent_phone": data.get("parent_phone", records[match_i].get("parent_phone", "")),
        "start_date": data.get("start_date", records[match_i].get("start_date", "")),
        "photo_path": new_photo_path,
    })
    save_index(records)

    recompute_roll_numbers_for_grade(category, new_grade)
    if str(old_grade) != str(new_grade):
        recompute_roll_numbers_for_grade(category, old_grade)

    rebuild_docx_from_index()
    return load_index()[match_i]


def find_profile(telegram_id, category=None):
    """Return this user's registration record from the index, or None.

    If `category` is given, only that category's record for this user is
    considered (a student can be registered in more than one category).
    Otherwise the single most recent record across all categories is used.

    The index is the source of truth (the docx is rebuilt from it), so
    looking a student up here is both simpler and always accurate --
    including right after an admin edit, before any docx rebuild finishes.
    """
    match = None
    for rec in load_index():
        if str(rec.get("telegram_id")) != str(telegram_id):
            continue
        if category is not None and rec.get("category", "School") != category:
            continue
        match = rec  # keep looking -- we want their LATEST matching record
    if match is None:
        return None
    return {
        "timestamp": match.get("timestamp", ""),
        "category": match.get("category", "School"),
        "name": match.get("name", ""),
        "roll_number": match.get("roll_number", ""),
        "age": match.get("age", ""),
        "grade": match.get("grade", ""),
        "parent_phone": match.get("parent_phone", ""),
        "start_date": match.get("start_date", ""),
    }


# ---------- MENU HANDLERS ----------
@bot.message_handler(commands=["start"])
def start(message):
    bot.send_message(
        message.chat.id,
        "👋 Welcome to the School Registration Bot!\nUse the menu below to get started.",
        reply_markup=main_menu(message.from_user.id),
    )


def registration_type_menu():
    markup = types.InlineKeyboardMarkup(row_width=1)
    markup.add(
        types.InlineKeyboardButton("🆕 New Student", callback_data="regtype_new"),
        types.InlineKeyboardButton("📋 Old Student (already enrolled, not yet on the bot)", callback_data="regtype_old"),
    )
    return markup


def check_already_registered(message, category):
    """Returns True (and sends the "already registered" notice) if this
    account can't register another student right now, for this category.

    Regular users are limited to one registration per category; the admin
    is exempt, since they may need to register several students (e.g. ones
    who don't have their own Telegram account) from one chat.
    """
    if message.from_user.id != GLOBAL_ADMIN_ID and find_profile(message.from_user.id, category=category):
        bot.send_message(
            message.chat.id,
            f"✅ You're already registered for {category}!\n\n"
            "Each Telegram account can only register one student per category, and "
            "students can't edit their own profile. If something needs to "
            "be corrected, please contact the admin via 🆘 Support.",
            reply_markup=category_menu(message.from_user.id, category),
        )
        return True
    return False


def ask_registration_type(message, category):
    """Ask whether this is a new or old student, then wait for their tap on
    the regtype_new / regtype_old inline button (handled below).

    Only School distinguishes new vs. old students (old students need a
    past start_date recorded). Every other category just registers
    straight through as "new" -- no such question is asked."""
    if check_already_registered(message, category):
        return
    if category != "School":
        begin_registration(message.chat.id, category, "new")
        return
    bot.send_message(
        message.chat.id,
        "📝 Is this a new student, or an old student who's already enrolled "
        "but hasn't been registered on the bot yet?",
        reply_markup=registration_type_menu(),
    )


@bot.message_handler(func=lambda m: m.text == "📝 Register")
@safe_handler
def start_registration_button(message):
    category = pending_category.get(message.chat.id)
    if category is None:
        bot.send_message(message.chat.id, "Please pick a category first.", reply_markup=main_menu(message.from_user.id))
        return
    ask_registration_type(message, category)


@bot.message_handler(commands=["register"])
@safe_handler
def start_registration(message):
    category = pending_category.get(message.chat.id, "School")
    ask_registration_type(message, category)


@bot.callback_query_handler(func=lambda call: call.data in ("regtype_new", "regtype_old"))
@safe_handler
def handle_registration_type(call):
    student_type = "new" if call.data == "regtype_new" else "old"
    category = pending_category.get(call.message.chat.id, "School")
    bot.answer_callback_query(call.id)
    begin_registration(call.message.chat.id, category, student_type)


def begin_registration(chat_id, category, student_type="new"):
    fields = student_fields(category, student_type)
    data = {"student_type": student_type, "category": category}
    if student_type == "new":
        # New students are registering today, so there's nothing to ask --
        # just record today's date as their school registration date.
        data["start_date"] = ethiopian_timestamp()
    user_state[chat_id] = {"step": fields[0], "data": data, "fields": fields}
    bot.send_message(chat_id, PROMPTS[fields[0]], reply_markup=types.ReplyKeyboardRemove())


@bot.message_handler(commands=["cancel"])
def cancel_registration(message):
    user_state.pop(message.chat.id, None)
    bot.send_message(
        message.chat.id,
        "Registration cancelled. Pick a category, then 📝 Register to begin again.",
        reply_markup=main_menu(message.from_user.id),
    )


@bot.message_handler(func=lambda m: m.text == "ℹ️ About Me")
def about_school(message):
    bot.send_message(message.chat.id, ABOUT_SCHOOL_TEXT)


def find_latest_photo(telegram_id):
    """Return the path to this user's most recently saved photo, or None."""
    if not os.path.isdir(PHOTO_DIR):
        return None
    prefix = f"{telegram_id}_"
    matches = [f for f in os.listdir(PHOTO_DIR) if f.startswith(prefix)]
    if not matches:
        return None
    matches.sort()  # filenames end in a timestamp, so this sorts oldest -> newest
    return os.path.join(PHOTO_DIR, matches[-1])


@bot.message_handler(func=lambda m: m.text == "👤 My Profile")
def my_profile(message):
    category = pending_category.get(message.chat.id, "School")
    profile = find_profile(message.from_user.id, category=category)
    if not profile:
        bot.send_message(message.chat.id, f"You haven't registered for {category} yet. Tap 📝 Register to sign up.")
        return
    caption = (
        f"👤 Your {profile['category']} Registration\n\n"
        f"Name: {profile['name']}\n"
        f"Roll number: {profile['roll_number']}\n"
        f"Age: {profile['age']}\n"
        f"Grade: {profile['grade']}\n"
        f"Parent phone: {profile['parent_phone']}\n"
        f"School registration date: {record_date(profile)}\n\n"
        "ℹ️ To correct any of this, please contact the admin via "
        "🆘 Support -- students can't edit their own profile."
    )

    photo_path = find_latest_photo(message.from_user.id)
    if photo_path and os.path.exists(photo_path):
        with open(photo_path, "rb") as photo_f:
            bot.send_photo(message.chat.id, photo_f, caption=caption)
    else:
        bot.send_message(message.chat.id, caption + "\n\n(No photo on file.)")


@bot.message_handler(func=lambda m: m.text == "🆘 Support")
def support_start(message):
    support_mode.add(message.chat.id)
    bot.send_message(message.chat.id, "🆘 Type your question or issue and I'll forward it to the school admin.")


@bot.message_handler(func=lambda m: m.chat.id in support_mode)
def support_forward(message):
    support_mode.discard(message.chat.id)

    student = message.from_user
    profile = find_profile(student.id)
    full_name = " ".join(filter(None, [student.first_name, student.last_name])) or "(no name on Telegram)"
    username_line = f"@{student.username}" if student.username else "(no username)"
    student_line = (
        f"{profile['name']} — Grade {profile['grade']}, Roll {profile['roll_number']}"
        if profile else "⚠️ Not registered as a student"
    )

    alert = (
        "🚨 NEW SUPPORT REQUEST 🚨\n\n"
        f"From: {full_name} ({username_line})\n"
        f"Telegram ID: {student.id}\n"
        f"Student record: {student_line}\n"
        f"Time: {ethiopian_timestamp()}\n\n"
        f"Message:\n{message.text}"
    )

    reply_markup = types.InlineKeyboardMarkup()
    reply_markup.add(types.InlineKeyboardButton("💬 Reply", callback_data=f"support_reply_{message.chat.id}"))
    bot.send_message(ADMIN_ID, alert, reply_markup=reply_markup)

    bot.send_message(
        message.chat.id,
        "✅ Sent to the school admin. They'll get back to you soon.",
        reply_markup=main_menu(message.from_user.id),
    )


@bot.callback_query_handler(func=lambda call: call.data.startswith("support_reply_"))
@safe_handler
def handle_support_reply_button(call):
    if call.from_user.id != ADMIN_ID:
        bot.answer_callback_query(call.id, "This is admin only.", show_alert=True)
        return

    target_chat_id = int(call.data[len("support_reply_"):])
    admin_reply_target[call.message.chat.id] = target_chat_id
    bot.answer_callback_query(call.id)
    bot.send_message(call.message.chat.id, "💬 Type your reply and I'll send it to them.")


@bot.message_handler(func=lambda m: m.chat.id in admin_reply_target)
@safe_handler
def handle_admin_reply_message(message):
    target_chat_id = admin_reply_target.pop(message.chat.id)
    try:
        bot.send_message(target_chat_id, f"💬 Message from the school admin:\n\n{message.text}")
        bot.send_message(message.chat.id, "✅ Reply sent.", reply_markup=main_menu(ADMIN_ID))
    except Exception:
        bot.send_message(
            message.chat.id,
            "⚠️ Couldn't deliver the reply -- the student may have blocked the bot or never started a chat with it.",
        )


# Columns available for export docs, and the order they appear in.
FIELD_DEFS = [
    ("category", "Category"),
    ("roll_number", "Roll Number"),
    ("date", "Date"),
    ("telegram_username", "Telegram Username"),
    ("name", "Name"),
    ("age", "Age"),
    ("grade", "Grade"),
    ("parent_phone", "Phone Number"),
    ("photo", "Photo"),
]
DEFAULT_EXPORT_FIELDS = {key for key, _ in FIELD_DEFS}

# In-progress export sessions per admin chat: {chat_id: {"scope": ..., "fields": {...}}}
export_state = {}


def _diagnose_channel(label, channel):
    """Return one status line for a single channel's setup."""
    chat_id = channel.get("id")
    try:
        chat = bot.get_chat(chat_id)
        # Being able to fetch the chat isn't enough -- the bot also needs
        # to be an admin/member to check other users' membership later.
        bot_member = bot.get_chat_member(chat_id, bot.get_me().id)
        if bot_member.status in ("administrator", "creator"):
            return f"✅ {label}: OK — resolved \"{chat.title}\", bot is admin."
        return (
            f"⚠️ {label}: resolved \"{chat.title}\", but the bot is only "
            f"'{bot_member.status}' there — it needs to be an ADMIN to check "
            "student membership."
        )
    except Exception as e:
        return f"❌ {label}: FAILED for id=\"{chat_id}\" — {e}"


def get_channel_diagnostics():
    """Check every configured channel (per-category+grade, plus all-grades) and return status lines."""
    lines = []
    for category in CATEGORIES:
        for grade in sorted(GRADE_CHANNELS.get(category, {}).keys(), key=int):
            lines.append(_diagnose_channel(grade_label(category, grade), GRADE_CHANNELS[category][grade]))
    lines.append(_diagnose_channel("All-Grades", ALL_GRADES_CHANNEL))
    return lines


def edituser_grade_menu(category=None):
    """Inline keyboard of grades that currently have registered students.

    If `category` is given, only grades with registrations in that category
    are listed. If `category` is None (global admin, browsing all
    categories), grades are grouped PER category rather than merged into
    one flat list -- the same grade number can hold different students in
    different categories, so callback data always carries both the
    category and grade. Returns None if there's nothing to show.
    """
    records = load_index()
    markup = types.InlineKeyboardMarkup(row_width=2)
    categories_to_scan = [category] if category is not None else CATEGORIES
    any_grades = False
    for c in categories_to_scan:
        c_records = [r for r in records if r.get("category", "School") == c]
        grades = sorted(
            {str(r.get("grade")) for r in c_records if r.get("grade")},
            key=lambda g: (0, int(g)) if g.isdigit() else (1, g),
        )
        if grades:
            any_grades = True
            markup.add(*[
                types.InlineKeyboardButton(grade_label(c, g), callback_data=f"edituser_catgrade_{c}_{g}")
                for g in grades
            ])
    if not any_grades:
        return None
    return markup


def edituser_student_menu(grade, category=None):
    """Inline keyboard listing every registered student in `grade` by name.

    If `category` is given, only students in that category are listed --
    important since the same grade number can hold students from more than
    one category.
    """
    records = load_index()
    latest_by_user = {}
    for rec in records:
        if str(rec.get("grade")) != str(grade):
            continue
        if category is not None and rec.get("category", "School") != category:
            continue
        latest_by_user[rec.get("telegram_id")] = rec

    students = sorted(latest_by_user.values(), key=lambda r: r.get("name", "").strip().lower())
    markup = types.InlineKeyboardMarkup(row_width=1)
    for rec in students:
        label = f"{rec.get('roll_number', '?')}. {rec.get('name', '(no name)')}"
        markup.add(types.InlineKeyboardButton(label, callback_data=f"edituser_pick_{rec.get('telegram_id')}"))
    markup.add(types.InlineKeyboardButton("🔙 Back", callback_data="edituser_back"))
    return markup


def profile_summary_text(rec):
    return (
        f"Name: {rec['name']}\n"
        f"Roll number: {rec['roll_number']}\n"
        f"Age: {rec['age']}\n"
        f"Grade: {rec['grade']}\n"
        f"Parent phone: {rec['parent_phone']}\n"
        f"School registration date: {rec.get('start_date', '')}"
    )


def edit_field_menu(target_id, profile):
    """Inline keyboard with one button per editable field, showing its current value."""
    category = profile.get("category", "School")
    markup = types.InlineKeyboardMarkup(row_width=1)
    markup.add(types.InlineKeyboardButton(f"📝 Name: {profile['name']}", callback_data=f"editfield_name_{target_id}"))
    if category in AGE_BASED_GRADE_CATEGORIES:
        markup.add(types.InlineKeyboardButton(
            f"🎂 Age: {profile['age']} (Grade {profile['grade']})", callback_data=f"editfield_age_{target_id}"
        ))
    else:
        markup.add(types.InlineKeyboardButton(f"🎂 Age: {profile['age']}", callback_data=f"editfield_age_{target_id}"))
        markup.add(types.InlineKeyboardButton(
            f"🏷️ Grade: {profile['grade']}", callback_data=f"editfield_grade_{target_id}"
        ))
    markup.add(types.InlineKeyboardButton(
        f"📞 Parent Phone: {profile['parent_phone']}", callback_data=f"editfield_parent_phone_{target_id}"
    ))
    markup.add(types.InlineKeyboardButton(
        f"📅 School Reg. Date: {profile.get('start_date', '')}", callback_data=f"editfield_start_date_{target_id}"
    ))
    markup.add(types.InlineKeyboardButton("📷 Photo", callback_data=f"editfield_photo_{target_id}"))
    markup.add(types.InlineKeyboardButton("✅ Done", callback_data=f"editfield_done_{target_id}"))
    return markup


def show_edit_field_menu(chat_id, target_id, message_id=None):
    """Show (or refresh) the per-field edit menu for `target_id`."""
    profile = find_profile(target_id)
    if not profile:
        bot.send_message(chat_id, "⚠️ That student's record couldn't be found.")
        return

    text = (
        f"✏️ Editing {profile['name']}'s profile (Telegram ID {target_id}).\n"
        "Tap a field below to change it, or ✅ Done when you're finished."
    )
    markup = edit_field_menu(target_id, profile)
    if message_id:
        bot.edit_message_text(text, chat_id, message_id, reply_markup=markup)
    else:
        bot.send_message(chat_id, text, reply_markup=markup)


@bot.message_handler(commands=["edituser"])
@bot.message_handler(func=lambda m: m.text == "✏️ Edit Student")
@safe_handler
def edit_user_command(message):
    """Admin-only: pick any already-registered student, by button, to edit.

    Instead of walking through every field in sequence, the admin picks the
    student, then taps one field at a time (Name / Age / Parent Phone /
    Photo) to change just that value. Each edit is saved immediately, and
    the field menu re-appears so the admin can edit another field or tap
    ✅ Done to finish.
    """
    category = pending_category.get(message.chat.id)  # None => opened from the main menu (all categories)
    authorized = (
        message.from_user.id == GLOBAL_ADMIN_ID
        if category is None
        else is_category_admin(message.from_user.id, category)
    )
    if not authorized:
        bot.send_message(message.chat.id, "This command is admin only.")
        return

    edit_admin_scope[message.chat.id] = category

    markup = edituser_grade_menu(category)
    if markup is None:
        bot.send_message(message.chat.id, "No registrations yet.")
        return
    bot.send_message(message.chat.id, "✏️ Which grade is the student in?", reply_markup=markup)


@bot.callback_query_handler(func=lambda call: call.data.startswith("edituser_catgrade_"))
@safe_handler
def handle_edituser_grade(call):
    if not _is_authorized_edit(call.from_user.id, call.message.chat.id):
        bot.answer_callback_query(call.id, "This is admin only.", show_alert=True)
        return

    scope = edit_admin_scope.get(call.message.chat.id)
    remainder = call.data[len("edituser_catgrade_"):]
    category, _, grade = remainder.rpartition("_")
    # A category-scoped admin's buttons only ever offer their own category,
    # but guard against a stale/tampered callback anyway.
    if scope is not None and category != scope:
        bot.answer_callback_query(call.id, "This is admin only.", show_alert=True)
        return
    bot.answer_callback_query(call.id)
    bot.edit_message_text(
        f"✏️ {grade_label(category, grade)} -- choose a student to edit:",
        call.message.chat.id,
        call.message.message_id,
        reply_markup=edituser_student_menu(grade, category),
    )


@bot.callback_query_handler(func=lambda call: call.data == "edituser_back")
@safe_handler
def handle_edituser_back(call):
    if not _is_authorized_edit(call.from_user.id, call.message.chat.id):
        bot.answer_callback_query(call.id, "This is admin only.", show_alert=True)
        return

    category = edit_admin_scope.get(call.message.chat.id)
    markup = edituser_grade_menu(category)
    bot.answer_callback_query(call.id)
    if markup is None:
        bot.edit_message_text("No registrations yet.", call.message.chat.id, call.message.message_id)
        return
    bot.edit_message_text(
        "✏️ Which grade is the student in?",
        call.message.chat.id,
        call.message.message_id,
        reply_markup=markup,
    )


@bot.callback_query_handler(func=lambda call: call.data.startswith("edituser_pick_"))
@safe_handler
def handle_edituser_pick(call):
    if not _is_authorized_edit(call.from_user.id, call.message.chat.id):
        bot.answer_callback_query(call.id, "This is admin only.", show_alert=True)
        return

    target_id = int(call.data[len("edituser_pick_"):])
    profile = find_profile(target_id)
    if not profile:
        bot.answer_callback_query(call.id, "That student's record couldn't be found.", show_alert=True)
        return

    bot.answer_callback_query(call.id)
    show_edit_field_menu(call.message.chat.id, target_id, message_id=call.message.message_id)


@bot.callback_query_handler(func=lambda call: call.data.startswith("editfield_"))
@safe_handler
def handle_editfield_button(call):
    if not _is_authorized_edit(call.from_user.id, call.message.chat.id):
        bot.answer_callback_query(call.id, "This is admin only.", show_alert=True)
        return

    payload = call.data[len("editfield_"):]

    if payload.startswith("done_"):
        target_id = int(payload[len("done_"):])
        edit_session.pop(call.message.chat.id, None)
        bot.answer_callback_query(call.id, "Done editing.")
        bot.edit_message_text(
            f"✅ Finished editing Telegram ID {target_id}'s profile.",
            call.message.chat.id,
            call.message.message_id,
        )
        return

    field = None
    target_id = None
    for candidate in ("parent_phone", "start_date", "name", "age", "photo", "grade"):
        prefix = f"{candidate}_"
        if payload.startswith(prefix):
            field = candidate
            target_id = int(payload[len(prefix):])
            break

    if field is None:
        bot.answer_callback_query(call.id, "Unknown field.", show_alert=True)
        return

    edit_session[call.message.chat.id] = {"target_id": target_id, "field": field}
    bot.answer_callback_query(call.id)

    if field == "grade":
        profile = find_profile(target_id)
        category = profile.get("category", "School") if profile else "School"
        bot.send_message(
            call.message.chat.id,
            "🏷️ Select the student's new grade:",
            reply_markup=grade_choice_keyboard(category),
        )
        return

    prompts = {
        "name": "📝 Send the student's new full name.",
        "age": "🎂 Send the student's new age.",
        "parent_phone": "📞 Send the new parent/guardian phone number.",
        "start_date": "📅 Send the new school registration date (e.g. 05/01/17, Ethiopian calendar).",
        "photo": "📷 Send the student's new photo.",
    }
    bot.send_message(call.message.chat.id, prompts[field])


@bot.message_handler(
    func=lambda m: edit_session.get(m.chat.id, {}).get("field") not in (None, "photo")
)
@safe_handler
def handle_editfield_answer(message):
    session = edit_session[message.chat.id]
    target_id = session["target_id"]
    field = session["field"]
    answer = (message.text or "").strip()

    if not answer:
        bot.send_message(message.chat.id, "Please enter a valid value.")
        return

    data = {}
    if field == "age":
        if not answer.isdigit():
            bot.send_message(message.chat.id, "Please enter the age as a number.")
            return
        data["age"] = answer
        profile = find_profile(target_id)
        category = profile.get("category", "School") if profile else "School"
        if category in AGE_BASED_GRADE_CATEGORIES:
            grade = age_to_grade(int(answer))
            if grade is None:
                bot.send_message(message.chat.id, "Please enter an age between 1 and 50.")
                return
            data["grade"] = grade
    elif field == "grade":
        profile = find_profile(target_id)
        category = profile.get("category", "School") if profile else "School"
        grade = parse_grade_choice(category, answer)
        if grade is None:
            bot.send_message(
                message.chat.id,
                "Please choose a grade using the buttons below.",
                reply_markup=grade_choice_keyboard(category),
            )
            return
        data["grade"] = grade
    else:
        data[field] = answer

    updated = update_registration(target_id, data)
    edit_session.pop(message.chat.id, None)
    if not updated:
        bot.send_message(message.chat.id, "⚠️ Could not find that student's record to update.")
        return

    bot.send_message(
        message.chat.id,
        f"✅ Updated.\n\n{profile_summary_text(updated)}",
        reply_markup=types.ReplyKeyboardRemove(),
    )
    show_edit_field_menu(message.chat.id, target_id)

    try:
        bot.send_message(
            target_id,
            "ℹ️ Your registered profile was just updated by the school admin.\n\n" + profile_summary_text(updated),
        )
    except Exception:
        pass  # student may have blocked the bot, or never started a chat with it


@bot.message_handler(
    content_types=["photo", "document"],
    func=lambda m: edit_session.get(m.chat.id, {}).get("field") == "photo",
)
@safe_handler
def handle_editfield_photo(message):
    session = edit_session[message.chat.id]
    target_id = session["target_id"]

    if message.content_type == "photo":
        file_id = message.photo[-1].file_id
    elif message.content_type == "document" and message.document.mime_type and message.document.mime_type.startswith("image/"):
        file_id = message.document.file_id
    else:
        bot.send_message(message.chat.id, "📷 That doesn't look like an image. Please send a photo.")
        return

    file_info = bot.get_file(file_id)
    downloaded = bot.download_file(file_info.file_path)
    squared = crop_to_square(downloaded)
    os.makedirs(PHOTO_DIR, exist_ok=True)
    photo_path = os.path.join(PHOTO_DIR, f"{target_id}_{int(datetime.now().timestamp())}.jpg")
    with open(photo_path, "wb") as f:
        f.write(squared)

    updated = update_registration(target_id, {"photo_path": photo_path})
    edit_session.pop(message.chat.id, None)
    if not updated:
        bot.send_message(message.chat.id, "⚠️ Could not find that student's record to update.")
        return

    bot.send_message(message.chat.id, f"✅ Photo updated.\n\n{profile_summary_text(updated)}")
    show_edit_field_menu(message.chat.id, target_id)

    try:
        bot.send_message(target_id, "ℹ️ Your photo was just updated by the school admin.")
    except Exception:
        pass  # student may have blocked the bot, or never started a chat with it


@bot.message_handler(commands=["checkchannels"])
def check_channels(message):
    if message.from_user.id != ADMIN_ID:
        bot.send_message(message.chat.id, "This command is admin only.")
        return
    bot.send_message(message.chat.id, "🔍 Checking all configured grade channels...")
    bot.send_message(message.chat.id, "\n\n".join(get_channel_diagnostics()))


def export_menu(category=None):
    """Build the export scope picker.

    If `category` is None (opened from the main menu by the global admin),
    show every scope: all students, each category, and each category's own
    grades -- grades are grouped per category rather than merged into one
    flat "Grade 1"/"Grade 2" list, since the same grade number can mean
    different things (and different students) in different categories.
    If `category` is set (opened from that category's own submenu), the
    admin only ever administers that one category, so the picker is
    narrowed to that category's own "all students" button plus only the
    grades that actually have students in that category.
    """
    markup = types.InlineKeyboardMarkup(row_width=2)
    if category is None:
        markup.add(types.InlineKeyboardButton("👥 All Students", callback_data="export_all"))
        markup.add(*[
            types.InlineKeyboardButton(f"{CATEGORY_LABELS[c]}", callback_data=f"export_category_{c}")
            for c in CATEGORIES
        ])
        records = load_index()
        for c in CATEGORIES:
            grades = sorted(
                {str(r.get("grade")) for r in records
                 if r.get("category", "School") == c and r.get("grade")},
                key=int,
            )
            if grades:
                markup.add(*[
                    types.InlineKeyboardButton(
                        grade_label(c, g), callback_data=f"export_catgrade_{c}_{g}"
                    )
                    for g in grades
                ])
    else:
        markup.add(types.InlineKeyboardButton(
            f"👥 All {CATEGORY_LABELS[category]}", callback_data=f"export_category_{category}"
        ))
        grades = sorted(
            {str(r.get("grade")) for r in load_index()
             if r.get("category", "School") == category and r.get("grade")},
            key=int,
        )
        grade_buttons = [
            types.InlineKeyboardButton(grade_label(category, g), callback_data=f"export_grade_{g}")
            for g in grades
        ]
        markup.add(*grade_buttons)
    return markup


def fields_menu(chat_id):
    """Inline keyboard letting the admin toggle which columns go in the export."""
    state = export_state[chat_id]
    markup = types.InlineKeyboardMarkup(row_width=2)
    buttons = [
        types.InlineKeyboardButton(
            f"{'✅' if key in state['fields'] else '⬜'} {label}",
            callback_data=f"toggle_field_{key}",
        )
        for key, label in FIELD_DEFS
    ]
    markup.add(*buttons)
    markup.add(types.InlineKeyboardButton("📄 Generate Export", callback_data="export_generate"))
    markup.add(
        types.InlineKeyboardButton("🔙 Back", callback_data="export_back"),
        types.InlineKeyboardButton("❌ Cancel", callback_data="export_cancel"),
    )
    return markup


def build_export_docx(records, title, fields, include_diagnostics=False):
    """Build a Word document containing only the given records and columns."""
    active_fields = [(key, label) for key, label in FIELD_DEFS if key in fields]
    if not active_fields:
        active_fields = [("name", "Name")]  # never produce a document with zero columns

    doc = Document()
    doc.add_heading(title, level=1)
    table = doc.add_table(rows=1, cols=len(active_fields))
    table.style = "Light Grid Accent 1"
    header_cells = table.rows[0].cells
    for i, (_, label) in enumerate(active_fields):
        header_cells[i].text = label

    for rec in records:
        row_cells = table.add_row().cells
        for i, (key, _) in enumerate(active_fields):
            if key == "photo":
                photo_path = rec.get("photo_path")
                if photo_path and os.path.exists(photo_path):
                    run = row_cells[i].paragraphs[0].add_run()
                    run.add_picture(photo_path, width=Inches(1))
                else:
                    row_cells[i].text = "No photo"
            elif key == "date":
                row_cells[i].text = record_date(rec)
            else:
                row_cells[i].text = str(rec.get(key, ""))

    if include_diagnostics:
        doc.add_heading("Channel Diagnostics", level=2)
        for line in get_channel_diagnostics():
            doc.add_paragraph(line)

    return doc


@bot.message_handler(commands=["export"])
@bot.message_handler(func=lambda m: m.text == "📄 Export")
def export_registrations(message):
    category = pending_category.get(message.chat.id)  # None => opened from the main menu (all categories)
    authorized = (
        message.from_user.id == GLOBAL_ADMIN_ID
        if category is None
        else is_category_admin(message.from_user.id, category)
    )
    if not authorized:
        bot.send_message(message.chat.id, "This command is admin only.")
        return

    export_admin_scope[message.chat.id] = category

    if not load_index():
        bot.send_message(message.chat.id, "No registrations yet.")
        return
    bot.send_message(
        message.chat.id,
        "📄 Which registrations would you like to export?",
        reply_markup=export_menu(category),
    )


@bot.callback_query_handler(
    func=lambda call: (
        call.data == "export_all"
        or call.data.startswith("export_grade_")
        or call.data.startswith("export_category_")
        or call.data.startswith("export_catgrade_")
    )
)
def handle_export_scope(call):
    if not _is_authorized_export(call.from_user.id, call.message.chat.id):
        bot.answer_callback_query(call.id, "This is admin only.", show_alert=True)
        return

    restrict_category = export_admin_scope.get(call.message.chat.id)

    if call.data == "export_all":
        scope = "all"
    elif call.data.startswith("export_category_"):
        picked_category = call.data[len("export_category_"):]
        # A category-scoped admin's buttons only ever offer their own
        # category, but guard against a stale/tampered callback anyway.
        if restrict_category is not None and picked_category != restrict_category:
            bot.answer_callback_query(call.id, "This is admin only.", show_alert=True)
            return
        scope = "category_" + picked_category
    elif call.data.startswith("export_catgrade_"):
        # These buttons only ever appear in the global (all-categories)
        # export menu, so restrict_category should always be None here --
        # guard anyway in case of a stale/tampered callback.
        if restrict_category is not None:
            bot.answer_callback_query(call.id, "This is admin only.", show_alert=True)
            return
        remainder = call.data[len("export_catgrade_"):]
        picked_category, _, grade = remainder.rpartition("_")
        scope = f"catgrade_{picked_category}_{grade}"
    else:
        scope = call.data[len("export_grade_"):]
    export_state[call.message.chat.id] = {
        "scope": scope,
        "fields": set(DEFAULT_EXPORT_FIELDS),
        "restrict_category": restrict_category,
    }

    bot.answer_callback_query(call.id)
    bot.edit_message_text(
        "🧩 Choose which columns to include, then tap Generate Export:",
        call.message.chat.id,
        call.message.message_id,
        reply_markup=fields_menu(call.message.chat.id),
    )


@bot.callback_query_handler(func=lambda call: call.data == "export_back")
def handle_export_back(call):
    if not _is_authorized_export(call.from_user.id, call.message.chat.id):
        bot.answer_callback_query(call.id, "This is admin only.", show_alert=True)
        return

    category = export_admin_scope.get(call.message.chat.id)
    export_state.pop(call.message.chat.id, None)
    bot.answer_callback_query(call.id)
    bot.edit_message_text(
        "📄 Which registrations would you like to export?",
        call.message.chat.id,
        call.message.message_id,
        reply_markup=export_menu(category),
    )


@bot.callback_query_handler(func=lambda call: call.data.startswith("toggle_field_"))
def handle_toggle_field(call):
    if not _is_authorized_export(call.from_user.id, call.message.chat.id):
        bot.answer_callback_query(call.id, "This is admin only.", show_alert=True)
        return

    state = export_state.get(call.message.chat.id)
    if not state:
        bot.answer_callback_query(call.id, "This export session expired. Run /export again.", show_alert=True)
        return

    key = call.data[len("toggle_field_"):]
    if key in state["fields"]:
        state["fields"].discard(key)
    else:
        state["fields"].add(key)

    bot.answer_callback_query(call.id)
    bot.edit_message_reply_markup(
        call.message.chat.id,
        call.message.message_id,
        reply_markup=fields_menu(call.message.chat.id),
    )


@bot.callback_query_handler(func=lambda call: call.data == "export_cancel")
def handle_export_cancel(call):
    export_state.pop(call.message.chat.id, None)
    export_admin_scope.pop(call.message.chat.id, None)
    bot.answer_callback_query(call.id, "Export cancelled.")
    bot.edit_message_text("Export cancelled.", call.message.chat.id, call.message.message_id)


@bot.callback_query_handler(func=lambda call: call.data == "export_generate")
def handle_export_generate(call):
    if not _is_authorized_export(call.from_user.id, call.message.chat.id):
        bot.answer_callback_query(call.id, "This is admin only.", show_alert=True)
        return

    state = export_state.get(call.message.chat.id)
    if not state:
        bot.answer_callback_query(call.id, "This export session expired. Run /export again.", show_alert=True)
        return

    records = load_index()
    scope = state["scope"]
    fields = state["fields"]
    restrict_category = state.get("restrict_category")

    if scope == "all":
        filtered = records
        title = "Student Registrations - All"
        filename = "registrations_all.docx"
        include_diagnostics = True  # per your earlier request: All Students export also gets channel status
    elif scope.startswith("category_"):
        category = scope[len("category_"):]
        filtered = [r for r in records if r.get("category", "School") == category]
        title = f"Student Registrations - {category}"
        filename = f"registrations_{category.lower()}.docx"
        include_diagnostics = False
    elif scope.startswith("catgrade_"):
        remainder = scope[len("catgrade_"):]
        cat, _, grade = remainder.rpartition("_")
        filtered = [
            r for r in records
            if r.get("category", "School") == cat and str(r.get("grade")) == grade
        ]
        title = f"Student Registrations - {CATEGORY_LABELS.get(cat, cat)} ({grade_label(cat, grade)})"
        filename = f"registrations_{cat.lower()}_grade_{grade}.docx"
        include_diagnostics = False
    else:
        # Reached only from a category-scoped admin's own submenu, so
        # restrict_category tells us which category this grade belongs to.
        filtered = [r for r in records if str(r.get("grade")) == scope]
        label = grade_label(restrict_category, scope) if restrict_category else f"Grade {scope}"
        title = f"Student Registrations - {label}"
        filename = f"registrations_grade_{scope}.docx"
        include_diagnostics = False

    # A category-scoped admin's own grade export can still span multiple
    # categories sharing that grade number -- keep it to just their category.
    if restrict_category is not None:
        filtered = [r for r in filtered if r.get("category", "School") == restrict_category]

    bot.answer_callback_query(call.id)
    export_state.pop(call.message.chat.id, None)
    export_admin_scope.pop(call.message.chat.id, None)

    if not filtered:
        bot.send_message(call.message.chat.id, "No registrations found for that selection.")
        return

    doc = build_export_docx(filtered, title, fields, include_diagnostics=include_diagnostics)
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    buffer.name = filename
    bot.send_document(
        call.message.chat.id,
        buffer,
        caption=f"📄 {title} ({len(filtered)} student{'s' if len(filtered) != 1 else ''})",
    )


# ---------- REGISTRATION FLOW ----------
def finish_registration(chat_id, user, state):
    category = state["data"].get("category", "School")

    telegram_id_override = None
    if user.id == GLOBAL_ADMIN_ID and find_profile(GLOBAL_ADMIN_ID, category=category):
        # The admin already has a registration under their own account --
        # this is an ADDITIONAL student, so give it its own placeholder id
        # instead of overwriting/colliding with that existing record.
        telegram_id_override = generate_synthetic_student_id()

    save_registration(user, state["data"], telegram_id_override=telegram_id_override)
    summary = (
        f"✅ {category} registration complete!\n\n"
        f"Name: {state['data']['name']}\n"
        f"Roll number: {state['data']['roll_number']}\n"
        f"Age: {state['data']['age']}\n"
        f"Grade: {state['data']['grade']}\n"
        f"Parent phone: {state['data']['parent_phone']}\n"
        f"School registration date: {state['data']['start_date']}"
    )
    bot.send_message(chat_id, summary, reply_markup=main_menu(user.id))

    admin_note = (
        f"📥 New {category} registration:\n" + summary +
        f"\n\nFrom: @{user.username or user.id}"
    )
    # The category's own admin, plus the global "for all" admin -- deduped,
    # in case one person holds both roles.
    notify_ids = {CATEGORY_ADMINS.get(category, GLOBAL_ADMIN_ID), GLOBAL_ADMIN_ID}
    photo_path = state["data"].get("photo_path")
    for admin_id in notify_ids:
        try:
            bot.send_message(admin_id, admin_note)
            if photo_path and os.path.exists(photo_path):
                with open(photo_path, "rb") as photo_f:
                    bot.send_photo(admin_id, photo_f)
        except Exception as e:
            # Don't let one bad/placeholder admin ID (e.g. a CATEGORY_ADMINS
            # entry that's still "0000000000") stop the OTHER admins in
            # notify_ids from being notified. Surface the problem to the
            # global admin instead of silently losing the notification.
            print(f"Failed to notify admin {admin_id} for {category} registration: {e}")
            if admin_id != GLOBAL_ADMIN_ID:
                try:
                    bot.send_message(
                        GLOBAL_ADMIN_ID,
                        f"⚠️ Couldn't notify the {category} admin (id {admin_id}) about a new "
                        f"registration -- check that CATEGORY_ADMINS['{category}'] is set to "
                        "their real Telegram ID.\n\n" + admin_note,
                    )
                except Exception:
                    pass

    user_state.pop(chat_id, None)


@bot.message_handler(
    content_types=["photo", "document"],
    func=lambda m: user_state.get(m.chat.id, {}).get("step") == "photo",
)
@safe_handler
def handle_photo_step(message):
    state = user_state[message.chat.id]
    os.makedirs(PHOTO_DIR, exist_ok=True)

    if message.content_type == "photo":
        file_id = message.photo[-1].file_id
    elif message.content_type == "document" and message.document.mime_type and message.document.mime_type.startswith("image/"):
        file_id = message.document.file_id
    else:
        bot.send_message(message.chat.id, "📷 That doesn't look like an image. Please send a photo.")
        return

    file_info = bot.get_file(file_id)
    downloaded = bot.download_file(file_info.file_path)
    squared = crop_to_square(downloaded)
    photo_path = os.path.join(PHOTO_DIR, f"{message.chat.id}_{int(datetime.now().timestamp())}.jpg")
    with open(photo_path, "wb") as f:
        f.write(squared)
    state["data"]["photo_path"] = photo_path
    state["step"] = "channels"
    bot.send_message(
        message.chat.id,
        PROMPTS["channels"],
        reply_markup=channels_menu(state["data"].get("category", "School"), state["data"]["grade"]),
    )


@bot.message_handler(func=lambda m: user_state.get(m.chat.id, {}).get("step") == "photo")
def remind_photo(message):
    bot.send_message(message.chat.id, "📷 Please send a photo (not text) to finish registration.")


@bot.message_handler(func=lambda m: user_state.get(m.chat.id, {}).get("step") == "channels")
def remind_channels(message):
    state = user_state[message.chat.id]
    bot.send_message(
        message.chat.id,
        "👆 Please tap the ✅ I've Joined button above once you've joined both Telegram channels.",
        reply_markup=channels_menu(state["data"].get("category", "School"), state["data"]["grade"]),
    )


def _check_membership(channel, user_id):
    """Check whether user_id has joined `channel`.

    Returns one of:
      ("ok", None)          -- confirmed member
      ("not_joined", None)  -- confirmed NOT a member
      ("error", exception)  -- the check itself failed (bot not admin, bad id, etc.)
    """
    try:
        member = bot.get_chat_member(channel["id"], user_id)
    except Exception as e:
        return ("error", e)
    if member.status in ("member", "administrator", "creator"):
        return ("ok", None)
    return ("not_joined", None)


@bot.callback_query_handler(func=lambda call: call.data == "check_channel_join")
@safe_handler
def check_channel_join(call):
    chat_id = call.message.chat.id
    state = user_state.get(chat_id)

    if not state or state.get("step") != "channels":
        bot.answer_callback_query(call.id, "This step has already been completed or expired.")
        return

    category = state["data"].get("category", "School")
    grade = state["data"].get("grade")
    grade_channel = GRADE_CHANNELS.get(category, {}).get(str(grade))

    if not grade_channel:
        bot.answer_callback_query(
            call.id,
            "⚠️ Couldn't verify membership right now. Please try again in a moment.",
            show_alert=True,
        )
        bot.send_message(
            ADMIN_ID,
            f"⚠️ No Telegram channel is configured for {grade_label(category, grade)} in GRADE_CHANNELS.",
        )
        return

    # Both channels are required, so check each one.
    to_check = [
        (grade_label(category, grade), grade_channel),
        ("All-Grades", ALL_GRADES_CHANNEL),
    ]

    not_joined_labels = []
    for label, channel in to_check:
        status, error = _check_membership(channel, call.from_user.id)

        if status == "error":
            # This means the CHECK ITSELF failed — almost always because the
            # bot hasn't been added as an admin of this channel, or the
            # channel id is wrong. This is NOT the same as the student simply
            # not having joined yet.
            bot.answer_callback_query(
                call.id,
                "⚠️ Couldn't verify membership right now. Please try again in a moment.",
                show_alert=True,
            )
            bot.send_message(
                ADMIN_ID,
                f"⚠️ Channel-join check failed for the {label} channel.\n"
                f"Error: {error}\n\n"
                "Check that:\n"
                f"1) The bot is added as an ADMIN of the {label} channel, and\n"
                "2) That channel's id matches exactly.",
            )
            return

        if status == "not_joined":
            not_joined_labels.append(label)

    if not_joined_labels:
        missing = " and ".join(not_joined_labels)
        bot.answer_callback_query(
            call.id,
            f"You still need to join the {missing} channel(s). Please join, then tap the button again.",
            show_alert=True,
        )
        return

    bot.answer_callback_query(call.id, "✅ Membership confirmed!")
    finish_registration(chat_id, call.from_user, state)


@bot.message_handler(
    func=lambda m: m.chat.id in user_state and user_state[m.chat.id]["step"] not in ("photo", "channels")
)
@safe_handler
def handle_step(message):
    state = user_state[message.chat.id]
    current_field = state["step"]
    answer = (message.text or "").strip()
    category = state["data"].get("category", "School")

    if not answer:
        bot.send_message(message.chat.id, "Please enter a valid answer.")
        return

    if current_field == "age":
        if not answer.isdigit():
            bot.send_message(message.chat.id, "Please enter the student's age as a number.")
            return
        age = int(answer)
        state["data"]["age"] = answer
        if category in AGE_BASED_GRADE_CATEGORIES:
            grade = age_to_grade(age)
            if grade is None:
                bot.send_message(message.chat.id, "Please enter an age between 1 and 50.")
                return
            state["data"]["grade"] = grade
            bot.send_message(message.chat.id, f"✅ Based on that age, the student is assigned to {grade_label(category, grade)}.")
        # else: this category picks its own grade next -- age is just recorded
    elif current_field == "grade":
        grade = parse_grade_choice(category, answer)
        if grade is None:
            bot.send_message(
                message.chat.id,
                "Please choose a grade using the buttons below.",
                reply_markup=grade_choice_keyboard(category),
            )
            return
        state["data"]["grade"] = grade
    else:
        state["data"][current_field] = answer

    fields = state.get("fields", ["name", "age", "parent_phone", "photo", "channels"])
    current_index = fields.index(current_field)
    next_field = fields[current_index + 1]
    state["step"] = next_field
    next_markup = grade_choice_keyboard(category) if next_field == "grade" else types.ReplyKeyboardRemove()
    bot.send_message(message.chat.id, PROMPTS[next_field], reply_markup=next_markup)


@bot.message_handler(func=lambda m: True)
def fallback(message):
    bot.send_message(
        message.chat.id,
        "Use the menu below, or /register to sign up.",
        reply_markup=main_menu(message.from_user.id),
    )


if __name__ == "__main__":
    ensure_data_file()
    print("Bot is running. Press the Pydroid3 stop button to end.")
    bot.infinity_polling()
