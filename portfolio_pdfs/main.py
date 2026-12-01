import base64
import html
import io
import json
import os
import re
import uuid
from datetime import date
from pathlib import Path
from typing import Optional

import anthropic
import bcrypt
import httpx
from docx import Document as DocxDocument
from docx.oxml import parse_xml
from docx.shared import Pt, RGBColor
from dotenv import load_dotenv
from fastapi import FastAPI, File, Form, Request, UploadFile
from fastapi.responses import HTMLResponse, RedirectResponse, StreamingResponse
from fastapi.templating import Jinja2Templates
from jinja2 import TemplateNotFound
from starlette.middleware.sessions import SessionMiddleware
from supabase import Client, create_client

load_dotenv()

SUPABASE_URL = os.getenv("SUPABASE_URL", "")
SUPABASE_KEY = os.getenv("SUPABASE_KEY", "")
SESSION_SECRET = os.getenv("SESSION_SECRET", "dev-secret-key")
ANTHROPIC_API_KEY = os.getenv("ANTHROPIC_API_KEY", "").strip()
ENV_CLAUDE_MODEL = os.getenv("CLAUDE_MODEL", "").strip()

MODEL_CANDIDATES = [
    m
    for m in [
        ENV_CLAUDE_MODEL,
        "claude-sonnet-4-5-20250929",
        "claude-haiku-4-5-20251001",
        "claude-opus-4-5-20251101",
    ]
    if m
]

if not SUPABASE_URL or not SUPABASE_KEY:
    raise RuntimeError(".env файлында SUPABASE_URL немесе SUPABASE_KEY көрсетілмеген")

supabase: Client = create_client(SUPABASE_URL, SUPABASE_KEY)
claude_client = (
    anthropic.Anthropic(api_key=ANTHROPIC_API_KEY, timeout=90.0)
    if ANTHROPIC_API_KEY
    else None
)
BUCKET_NAME = "portfolio_pdfs"

ALLOWED_PLATFORM_DOCS = {
    ".pdf": "application/pdf",
    ".doc": "application/msword",
    ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    ".xls": "application/vnd.ms-excel",
    ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ".ppt": "application/vnd.powerpoint",
    ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    ".txt": "text/plain",
    ".html": "text/html",
    ".htm": "text/html",
}

FALLBACK_TESTS: dict[str, dict] = {}
FALLBACK_RESULTS: list[dict] = []

CATEGORY_KEYS = [
    "own_achievements",
    "competitions",
    "order_130",
    "platforms",
    "curator",
    "student_achievements",
]

TRANSLATIONS = {
    "kk": {
        "app_title": "AI ұстаз",
        "login_page_title": "Кіру / Тіркелу — AI ұстаз",
        "app_subtitle": "Оқытушының цифрлық базасы",
        "nav_title": "Портфолио бөлімдері",
        "ai_nav": "130-бұйрық тәрбие жоспары",
        "test_nav": "Тәрбие тест",
        "upload_photo_title": "Суретті өзгерту",
        "page_subtitle": "Құжаттарды, сертификаттарды және оқу-әдістемелік материалдарды жүйелеу",
        "in_section": "Бұл бөлімде:",
        "records_word": "жазба",
        "add_title": "Жаңа материал қосу",
        "field_title": "Материал атауы *",
        "placeholder_title": "Мысалы: Сабақ жоспары — Python функциялары",
        "field_extra": "Қосымша мәлімет (деңгейі, топ, сілтеме)",
        "placeholder_extra": "Мысалы: Республикалық / 2-курс / Moodle",
        "field_date": "Күні",
        "field_desc": "Қысқаша сипаттамасы",
        "placeholder_desc": "Жұмыстың мазмұны, нәтижесі немесе ескертпе...",
        "field_pdf": "Құжат тіркеу (PDF немесе DOCX, міндетті емес, 50 МБ дейін)",
        "field_doc_platforms": "Құжат тіркеу (PDF, DOC, DOCX, XLS, PPT, HTML, 50 МБ дейін)",
        "drop_hint": "PDF немесе DOCX файлды таңдау үшін басыңыз немесе осы жерге сүйреп әкеліңіз",
        "drop_hint_platforms": "Құжатты (PDF, DOC, DOCX, HTML т.б.) таңдау үшін басыңыз немесе осында сүйреп әкеліңіз",
        "selected_prefix": "Таңдалды:",
        "btn_save": "Портфолиоға сақтау",
        "list_title": "Сақталған материалдар тізімі",
        "open_pdf": "PDF ашу",
        "open_doc": "Құжатты ашу",
        "no_pdf": "Құжат тіркелмеген",
        "btn_delete": "Өшіру",
        "confirm_delete": "Бұл жазбаны өшіруге сенімдісіз бе?",
        "empty_title": "Бұл бөлімде әзірге жазба жоқ",
        "empty_desc": "Жоғарыдағы форма арқылы алғашқы құжатты немесе жетістікті қосыңыз.",
        "logout_title": "Жүйеден шығу",
        "ai_title": "130-бұйрық бойынша тәрбие сабағының жоспары",
        "ai_subtitle": "Тақырып жазыңыз немесе үлгі PDF/DOCX файл жүктеңіз — AI тақырыпқа сай толық жоспар құрастырып, .docx етіп жүктеуге береді",
        "field_topic": "Тәрбие сабағының тақырыбы",
        "placeholder_topic": "Мысалы: Адалдық — ар тазалығы",
        "field_group": "Топ / Курс",
        "placeholder_group": "Мысалы: 1-курс, ПО-26 тобы",
        "field_lesson_time": "Уақыты / Күні",
        "placeholder_lesson_time": "Мысалы: 27.11.2026, 45 минут",
        "ai_placeholder": "Қосымша мәлімет немесе нұсқау (мысалы: ескертпе, формат немесе арнайы тапсырма)...",
        "ai_btn": "130-бұйрық жоспарын жасау",
        "ai_download_btn": "Word (.docx) жүктеу",
        "ai_answer_label": "Дайын 130-бұйрық жоспары:",
        "ai_missing_key": "Render Environment немесе .env файлында ANTHROPIC_API_KEY көрсетілмеген.",
        "ai_empty_prompt": "PDF/DOCX файл жүктеңіз немесе тақырып/нұсқау жазыңыз.",
        "ai_error": "Claude API қатесі:",
        "avatar_error": "Суретті жүктеу қатесі:",
        "test_title_heading": "Тәрбие тест",
        "test_subtitle": "Студенттерге тәрбие бағытында тест құрастыру, сілтеме жіберу және нәтижені көру",
        "test_create_title": "Жаңа тәрбие тестін құру",
        "test_name_label": "Тест атауы *",
        "test_name_placeholder": "Мысалы: Адалдық және сыбайлас жемқорлыққа қарсы мәдениет",
        "test_raw_label": "Сұрақтар мен жауаптар (әр сұрақты нөмірлеп жазыңыз)*",
        "test_raw_placeholder": (
            "1. Адалдық деген не?\n"
            "А) Шыншылдық пен әділдік\n"
            "Ә) Айлакерлік\n"
            "Б) Немқұрайлылық\n"
            "Дұрыс: А\n"
            "2. Командалық жұмыста қандай қасиет маңызды?\n"
            "А) Өзара құрмет\n"
            "Ә) Менмендік\n"
            "Б) Жауапкершіліктен қашу\n"
            "Дұрыс: А"
        ),
        "test_create_btn": "Тест жасау және сілтеме алу",
        "test_created_list": "Құрылған тесттер және студент сілтемесі",
        "test_link_label": "Студент сілтемесі:",
        "test_results_title": "Студенттердің нәтижелері",
        "student_col": "Студент",
        "group_col": "Топ",
        "test_col": "Тест",
        "score_col": "Нәтиже",
        "no_results": "Әзірге ешбір студент тест тапсырмаған.",
        "no_tests": "Әзірге тест құрылмаған.",
        "login_heading": "Жүйеге кіру",
        "field_login": "Логин",
        "field_password": "Пароль",
        "btn_login": "Кіру",
        "reg_heading": "Жаңа оқытушы тіркеу",
        "field_fullname": "Аты-жөні (Т.А.Ә.)",
        "field_subject": "Пәні / Модулі",
        "default_subject": "Арнайы пәндер",
        "btn_register": "Тіркелу",
        "err_credentials": "Логин немесе пароль қате",
        "err_login_taken": "Бұл логин бос емес",
        "info_logged_out": "Жүйеден шықтыңыз",
        "categories": {
            "own_achievements": "Өз жетістіктерім",
            "competitions": "Шеберлік сынып және конференция",
            "order_130": "Сабақ жоспары",
            "platforms": "Оқыту платформалары",
            "curator": "Кураторлық жұмыс және сыныптан тыс іс-шаралар",
            "student_achievements": "Студенттер жетістігі",
        },
    },
    "ru": {
        "app_title": "AI ұстаз",
        "login_page_title": "Вход / Регистрация — AI ұстаз",
        "app_subtitle": "Цифровая база преподавателя",
        "nav_title": "Разделы портфолио",
        "ai_nav": "План воспитания (№130)",
        "test_nav": "Воспитательный тест",
        "upload_photo_title": "Изменить фото",
        "page_subtitle": "Систематизация документов, сертификатов и учебно-методических материалов",
        "in_section": "В разделе:",
        "records_word": "зап.",
        "add_title": "Добавить новый материал",
        "field_title": "Название материала *",
        "placeholder_title": "Например: План урока — Функции Python",
        "field_extra": "Дополнительно (уровень, группа, ссылка)",
        "placeholder_extra": "Например: Республиканский / 2 курс / Moodle",
        "field_date": "Дата",
        "field_desc": "Краткое описание",
        "placeholder_desc": "Содержание работы, результат или примечание...",
        "field_pdf": "Прикрепить документ (PDF или DOCX, необязательно, до 50 МБ)",
        "field_doc_platforms": "Прикрепить документ (PDF, DOC, DOCX, XLS, PPT, HTML, до 50 МБ)",
        "drop_hint": "Нажмите, чтобы выбрать PDF или DOCX файл, или перетащите его сюда",
        "drop_hint_platforms": "Нажмите, чтобы выбрать документ (PDF, DOC, DOCX, HTML и др.), или перетащите сюда",
        "selected_prefix": "Выбрано:",
        "btn_save": "Сохранить в портфолио",
        "list_title": "Список сохранённых материалов",
        "open_pdf": "Открыть PDF",
        "open_doc": "Открыть документ",
        "no_pdf": "Документ не прикреплён",
        "btn_delete": "Удалить",
        "confirm_delete": "Вы уверены, что хотите удалить эту запись?",
        "empty_title": "В этом разделе пока нет записей",
        "empty_desc": "Добавьте первый документ или достижение через форму выше.",
        "logout_title": "Выйти из системы",
        "ai_title": "План воспитательного занятия по приказу №130",
        "ai_subtitle": "Укажите тему или загрузите шаблон PDF/DOCX — ИИ составит план под заданную тему и даст скачать в .docx",
        "field_topic": "Тема воспитательного занятия",
        "placeholder_topic": "Например: Честность — чистота совести",
        "field_group": "Группа / Курс",
        "placeholder_group": "Например: 1 курс, группа ПО-26",
        "field_lesson_time": "Время / Дата",
        "placeholder_lesson_time": "Например: 27.11.2026, 45 минут",
        "ai_placeholder": "Дополнительные данные или инструкция (например: примечание, формат или особое задание)...",
        "ai_btn": "Сформировать план по №130",
        "ai_download_btn": "Скачать Word (.docx)",
        "ai_answer_label": "Готовый план по приказу №130:",
        "ai_missing_key": "В Environment на Render или в файле .env не указан ANTHROPIC_API_KEY.",
        "ai_empty_prompt": "Загрузите PDF/DOCX файл или укажите тему/инструкцию.",
        "ai_error": "Ошибка Claude API:",
        "avatar_error": "Ошибка загрузки фото:",
        "test_title_heading": "Воспитательный тест",
        "test_subtitle": "Создание теста для студентов, отправка ссылки и просмотр результатов",
        "test_create_title": "Создать новый воспитательный тест",
        "test_name_label": "Название теста *",
        "test_name_placeholder": "Например: Честность и антикоррупционная культура",
        "test_raw_label": "Вопросы и варианты ответов (нумеруйте каждый вопрос)*",
        "test_raw_placeholder": (
            "1. Что такое честность?\n"
            "А) Правдивость и справедливость\n"
            "Б) Хитрость\n"
            "В) Равнодушие\n"
            "Ответ: А\n"
            "2. Что важно в командной работе?\n"
            "А) Взаимное уважение\n"
            "Б) Высокомерие\n"
            "В) Уход от ответственности\n"
            "Ответ: А"
        ),
        "test_create_btn": "Создать тест и получить ссылку",
        "test_created_list": "Созданные тесты и ссылка для студентов",
        "test_link_label": "Ссылка для студентов:",
        "test_results_title": "Результаты студентов",
        "student_col": "Студент",
        "group_col": "Группа",
        "test_col": "Тест",
        "score_col": "Результат",
        "no_results": "Пока ни один студент не прошёл тест.",
        "no_tests": "Тесты ещё не созданы.",
        "login_heading": "Вход в систему",
        "field_login": "Логин",
        "field_password": "Пароль",
        "btn_login": "Войти",
        "reg_heading": "Регистрация преподавателя",
        "field_fullname": "Ф.И.О.",
        "field_subject": "Предмет / Модуль",
        "default_subject": "Специальные дисциплины",
        "btn_register": "Зарегистрироваться",
        "err_credentials": "Неверный логин или пароль",
        "err_login_taken": "Этот логин уже занят",
        "info_logged_out": "Вы вышли из системы",
        "categories": {
            "own_achievements": "Собственные достижения",
            "competitions": "Мастер-классы и конференции",
            "order_130": "Планы уроков",
            "platforms": "Образовательные платформы",
            "curator": "Кураторская работа и внеклассные мероприятия",
            "student_achievements": "Достижения студентов",
        },
    },
}

BASE_DIR = Path(__file__).resolve().parent
app = FastAPI(title="AI ұстаз")
app.add_middleware(SessionMiddleware, secret_key=SESSION_SECRET)
templates = Jinja2Templates(directory=str(BASE_DIR / "templates"))

LAST_GENERATED_PLANS: dict[str, dict[str, str]] = {}


def extract_docx_structure_and_text(file_bytes: bytes) -> tuple[str, list[list[str]]]:
    doc = DocxDocument(io.BytesIO(file_bytes))
    parts: list[str] = []
    template_tables: list[list[str]] = []

    for p in doc.paragraphs:
        txt = re.sub(r"\s+", " ", p.text).strip()
        if txt:
            parts.append(txt)

    for t_idx, table in enumerate(doc.tables, start=1):
        t_lines: list[str] = [f"[Кесте {t_idx}]"]
        for r_idx, row in enumerate(table.rows):
            cells = [re.sub(r"\s+", " ", c.text).strip() for c in row.cells]
            if any(cells):
                line_str = " | ".join(cells)
                t_lines.append(line_str)
                joined_low = " ".join(c.lower() for c in cells)
                if len(cells) >= 2 and not joined_low.startswith("бөлім:"):
                    if not template_tables or len(cells) > len(template_tables[-1]):
                        template_tables.append(cells)
        if len(t_lines) > 1:
            parts.append("\n".join(t_lines))

    return "\n".join(parts), template_tables


def _strip_md(text: str) -> str:
    cleaned = re.sub(r"\*\*(.*?)\*\*", r"\1", text)
    cleaned = re.sub(r"__(.*?)__", r"\1", cleaned)
    cleaned = cleaned.replace("`", "").strip()
    return cleaned


def _split_md_table_cells(row_str: str) -> list[str]:
    s = row_str.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|"):
        s = s[:-1]
    placeholder = "__PIPE_ESC__"
    s = s.replace("\\|", placeholder)
    raw_cells = s.split("|")
    return [_strip_md(c.replace(placeholder, "|").strip()) for c in raw_cells]


def _is_md_table_row(line: str) -> bool:
    s = line.strip()
    if not s or "|" not in s:
        return False
    if s.startswith("|") and s.endswith("|") and s.count("|") >= 2:
        return True
    if not s.startswith("|") and s.count("|") >= 1:
        return True
    return False


def _is_md_separator_row(line: str) -> bool:
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|"):
        s = s[:-1]
    if not s:
        return False
    parts = [p.strip() for p in s.split("|")]
    non_empty = [p for p in parts if p != ""]
    if not non_empty:
        return False
    return all(re.match(r"^:?-{2,}:?$", p) for p in non_empty)


def _write_table_to_doc(doc, rows: list[list[str]], forced_header: Optional[list[str]] = None) -> None:
    if not rows:
        return
    prepared_rows = [list(r) for r in rows]
    if forced_header and len(forced_header) >= 2:
        first_row_lower = " ".join(c.lower() for c in prepared_rows[0])
        hdr_lower = " ".join(c.lower() for c in forced_header)
        if len(prepared_rows[0]) != len(forced_header) or (
            any(w in hdr_lower for w in ("кезең", "уақыт", "педагог", "оқушы"))
            and not any(w in first_row_lower for w in ("кезең", "уақыт", "педагог", "оқушы"))
        ):
            prepared_rows.insert(0, list(forced_header))
        else:
            prepared_rows[0] = list(forced_header)

    col_count = max(1, min(8, max(len(r) for r in prepared_rows)))
    table = doc.add_table(rows=len(prepared_rows), cols=col_count)
    table.style = "Table Grid"
    for r_i, r_vals in enumerate(prepared_rows):
        non_empty_vals = [v.strip() for v in r_vals if v and v.strip()]
        if len(non_empty_vals) == 1 and r_i > 0:
            merged_cell = table.cell(r_i, 0)
            for c_i in range(1, col_count):
                merged_cell.merge(table.cell(r_i, c_i))
            p = merged_cell.paragraphs[0]
            run = p.add_run(non_empty_vals[0])
            run.bold = True
            continue

        for c_i in range(col_count):
            val = r_vals[c_i] if c_i < len(r_vals) else ""
            cell = table.cell(r_i, c_i)
            p = cell.paragraphs[0]
            parts = [seg.strip() for seg in re.split(r"<br\s*/?>|\n", val) if seg.strip()]
            if not parts:
                parts = [""]
            for p_i, part in enumerate(parts):
                if p_i > 0:
                    p = cell.add_paragraph()
                run = p.add_run(part)
                if r_i == 0:
                    run.bold = True
    doc.add_paragraph("")



LAST_TEMPLATE_DOCS: dict[str, bytes] = {}


def _clean_cell_text(raw: str) -> str:
    s = re.sub(r"<td[^>]*>", "", raw, flags=re.IGNORECASE)
    s = re.sub(r"</td[^>]*>", "", s, flags=re.IGNORECASE)
    s = re.sub(r"<br\s*/?>", "\n", s, flags=re.IGNORECASE)
    s = re.sub(r"\*\*(.*?)\*\*", r"\1", s)
    s = re.sub(r"__(.*?)__", r"\1", s)
    s = s.replace("`", "").strip()
    return s


def _parse_markdown_tables(md_text: str) -> list[list[list[str]]]:
    tables_out: list[list[list[str]]] = []
    lines = md_text.splitlines()
    i = 0
    n = len(lines)
    while i < n:
        line = lines[i].strip()
        if _is_md_table_row(line) and not _is_md_separator_row(line):
            rows: list[list[str]] = []
            while i < n:
                cur = lines[i].strip()
                if not cur:
                    i += 1
                    continue
                if _is_md_table_row(cur):
                    if not _is_md_separator_row(cur):
                        cells = [_clean_cell_text(c) for c in _split_md_table_cells(cur)]
                        if any(cells):
                            rows.append(cells)
                    i += 1
                    continue
                break
            if rows:
                tables_out.append(rows)
            continue
        i += 1
    return tables_out


def _populate_template_docx(template_bytes: bytes, title_text: str, plan_body: str) -> bytes:
    """
    Пайдаланушы жіберген DOCX үлгідегі кестелердің құрылымын және ұяшықтарын өзгертпей,
    мәтіндерін таза қазақша жаңа жоспар мазмұнымен толтырады.
    """
    doc = DocxDocument(io.BytesIO(template_bytes))
    generated_tables = _parse_markdown_tables(plan_body)

    gen_main_rows: list[list[str]] = []
    for tbl in generated_tables:
        if tbl and max(len(r) for r in tbl) >= 4:
            for r in tbl[1:]:
                if len(r) >= 2 and not all(not x for x in r):
                    gen_main_rows.append(r)

    gen_meta_pairs: dict[str, str] = {}
    for tbl in generated_tables:
        for r in tbl:
            if len(r) == 2 and r[0] and r[1]:
                gen_meta_pairs[r[0].lower()] = r[1]

    for t_idx, table in enumerate(doc.tables):
        row_count = len(table.rows)
        col_count = len(table.columns)

        if col_count >= 4 and row_count >= 2:
            expected_headers = ["Сабақтың кезеңі / уақыты", "Педагогтің әрекеті", "Оқушының әрекеті", "Бағалау", "Ресурстар"]
            for c_i in range(col_count):
                hdr_cell = table.cell(0, c_i)
                cur_h = _clean_cell_text(hdr_cell.text)
                if not cur_h or "<td" in hdr_cell.text.lower():
                    hdr_cell.text = expected_headers[c_i] if c_i < len(expected_headers) else f"Баған {c_i + 1}"
                else:
                    hdr_cell.text = cur_h

            target_row_indices = [r_i for r_i in range(1, row_count) if not _clean_cell_text(table.cell(r_i, 0).text).startswith("Бөлім:")]
            if not target_row_indices:
                target_row_indices = list(range(1, row_count))

            for idx_pos, r_i in enumerate(target_row_indices):
                if idx_pos >= len(gen_main_rows):
                    break
                src_r = gen_main_rows[idx_pos]
                for c_i in range(col_count):
                    val = src_r[c_i] if c_i < len(src_r) else ""
                    cell = table.cell(r_i, c_i)
                    cell.text = val
        else:
            for r_i in range(row_count):
                row_obj = table.rows[r_i]
                for c_i in range(len(row_obj.cells)):
                    cell = row_obj.cells[c_i]
                    raw_txt = cell.text
                    cleaned = _clean_cell_text(raw_txt)
                    low_c = cleaned.lower()

                    if "<td" in raw_txt.lower():
                        cell.text = ""
                        continue

                    if "тақырыбы" in low_c and c_i + 1 < len(row_obj.cells):
                        next_c = row_obj.cells[c_i + 1]
                        if title_text:
                            clean_t = re.sub(r"^Тәрбие сабағының жоспары\s*[—–-]\s*", "", _clean_cell_text(title_text)).strip()
                            next_c.text = clean_t
                    elif "күні" in low_c and c_i + 1 < len(row_obj.cells):
                        for k, v in gen_meta_pairs.items():
                            if "күн" in k or "уақыт" in k:
                                row_obj.cells[c_i + 1].text = v
                                break
                    elif "аты-жөні" in low_c and c_i + 1 < len(row_obj.cells):
                        for k, v in gen_meta_pairs.items():
                            if "оқытушы" in k or "педагог" in k or "аты-жөні" in k:
                                row_obj.cells[c_i + 1].text = v
                                break
                    elif "сынып" in low_c or "топ" in low_c:
                        for k, v in gen_meta_pairs.items():
                            if "топ" in k or "курс" in k:
                                if c_i + 1 < len(row_obj.cells) and not _clean_cell_text(row_obj.cells[c_i + 1].text):
                                    row_obj.cells[c_i + 1].text = v
                                break
                    else:
                        cell.text = cleaned

    for p in doc.paragraphs:
        if "<td" in p.text.lower():
            p.text = _clean_cell_text(p.text)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


def build_plan_docx(title_text: str, plan_body: str, template_headers: Optional[list[list[str]]] = None) -> bytes:
    doc = DocxDocument()
    heading = doc.add_heading(
        _strip_md(title_text) or "Тәрбие сабағының жоспары (№130 бұйрық)",
        level=1,
    )
    if heading.runs:
        heading.runs[0].bold = True

    lines = plan_body.splitlines()
    i = 0
    n = len(lines)

    while i < n:
        line = lines[i].strip()
        if not line or re.match(r"^(-{3,}|\*{3,}|_{3,})$", line):
            i += 1
            continue

        if _is_md_table_row(line) and not _is_md_separator_row(line):
            merged_rows: list[list[str]] = []
            while i < n:
                cur = lines[i].strip()
                if not cur or re.match(r"^(-{3,}|\*{3,}|_{3,})$", cur):
                    i += 1
                    continue
                if _is_md_table_row(cur):
                    if not _is_md_separator_row(cur):
                        cells = _split_md_table_cells(cur)
                        if any(cells):
                            merged_rows.append(cells)
                    i += 1
                    continue
                clean_hdr = _strip_md(re.sub(r"^#{1,6}\s*", "", cur)).strip()
                if merged_rows and re.match(
                    r"^(I|II|III|IV|V)\.\s+|^(КІРІСПЕ|НЕГІЗГІ|ҚОРЫТЫНДЫ|РЕФЛЕКСИЯ)",
                    clean_hdr,
                    flags=re.IGNORECASE,
                ):
                    merged_rows.append([clean_hdr])
                    i += 1
                    continue
                break
            matched_hdr = None
            if template_headers and merged_rows:
                row_cols = max(len(r) for r in merged_rows)
                same_col_hdrs = [h for h in template_headers if len(h) == row_cols]
                if same_col_hdrs:
                    matched_hdr = same_col_hdrs[-1]
            _write_table_to_doc(doc, merged_rows, matched_hdr)
            continue

        clean = _strip_md(re.sub(r"^#{1,6}\s*", "", line)).strip()
        if re.match(r"^(I|II|III|IV|V)\.\s+", clean) or (
            re.match(r"^(\d+[\).\s]+|[А-ЯӘІҢҒҮҰҚӨҺA-Za-z]\.[\s]+)", clean) and len(clean) < 130
        ):
            p = doc.add_paragraph()
            r = p.add_run(clean)
            r.bold = True
        else:
            doc.add_paragraph(clean)
        i += 1

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


def generate_with_claude(system_prompt: str, content_blocks: list) -> str:
    if not claude_client:
        raise RuntimeError("ANTHROPIC_API_KEY көрсетілмеген")

    last_exc: Optional[Exception] = None
    for model_name in MODEL_CANDIDATES:
        try:
            message = claude_client.messages.create(
                model=model_name,
                max_tokens=4096,
                system=system_prompt,
                messages=[{"role": "user", "content": content_blocks}],
            )
            answer_parts = [
                block.text
                for block in message.content
                if getattr(block, "type", None) == "text" and getattr(block, "text", None)
            ]
            result_text = "\n".join(answer_parts).strip()
            if result_text:
                return result_text
        except Exception as exc:
            last_exc = exc
            if "404" in str(exc) or "not_found_error" in str(exc):
                continue
            raise

    raise last_exc or RuntimeError("Белсенді Claude үлгісі табылмады")


def render_direct_ai_result_page(
    topic_label: str,
    plan_text: str,
    error_text: str,
    category: str,
    download_token: str,
) -> HTMLResponse:
    safe_topic = html.escape(topic_label or "Тәрбие сабағының жоспары")
    safe_cat = html.escape(category or "order_130")
    safe_token = html.escape(download_token or "")

    if error_text:
        body_block = f"""
        <div style="background:#fef2f2;border:1px solid #fecaca;color:#b91c1c;padding:16px;border-radius:12px;font-size:14px;line-height:1.6;">
            <strong>Қате:</strong> {html.escape(error_text)}
        </div>
        """
    else:
        download_btn = ""
        if safe_token:
            download_btn = f"""
            <div style="margin-top:20px;">
                <a href="/ai/download-docx?token={safe_token}" style="display:inline-block;background:#059669;color:#fff;text-decoration:none;padding:12px 22px;border-radius:10px;font-weight:600;font-size:14px;">
                    Word (.docx) жүктеу
                </a>
            </div>
            """
        body_block = f"""
        <div style="background:#f8fafc;border:1px solid #cbd5e1;padding:20px;border-radius:12px;white-space:pre-wrap;font-size:14px;line-height:1.65;color:#0f172a;">
{html.escape(plan_text)}
        </div>
        {download_btn}
        """

    page_html = f"""<!DOCTYPE html>
<html lang="kk">
<head>
    <meta charset="UTF-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1.0" />
    <title>130-бұйрық тәрбие жоспары — {safe_topic}</title>
</head>
<body style="font-family:Arial,sans-serif;max-width:900px;margin:32px auto;padding:0 18px;background:#f1f5f9;color:#0f172a;">
    <div style="background:#ffffff;border:1px solid #e2e8f0;border-radius:16px;padding:24px;">
        <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:12px;margin-bottom:18px;">
            <h2 style="margin:0;font-size:20px;">130-бұйрық тәрбие сабағының жоспары</h2>
            <a href="/?category={safe_cat}&view=ai" style="background:#2563eb;color:#fff;text-decoration:none;padding:9px 16px;border-radius:9px;font-size:13.5px;font-weight:600;">
                ← Кері қайту
            </a>
        </div>
        {body_block}
    </div>
</body>
</html>"""
    return HTMLResponse(content=page_html)


def get_lang(request: Request) -> str:
    lang = request.session.get("lang", "kk")
    return lang if lang in TRANSLATIONS else "kk"


def get_t(request: Request) -> dict:
    return TRANSLATIONS[get_lang(request)]


def hash_password(password: str) -> str:
    return bcrypt.hashpw(password.encode("utf-8"), bcrypt.gensalt()).decode("utf-8")


def verify_password(password: str, password_hash: str) -> bool:
    try:
        return bcrypt.checkpw(password.encode("utf-8"), password_hash.encode("utf-8"))
    except Exception:
        return False


def get_current_user(request: Request) -> Optional[dict]:
    user_id = request.session.get("user_id")
    if not user_id:
        return None
    res = supabase.table("users").select("*").eq("id", user_id).execute()
    if res.data:
        user = dict(res.data[0])
        if not user.get("avatar_url") and request.session.get("avatar_url"):
            user["avatar_url"] = request.session["avatar_url"]
        return user
    return None


def parse_questions(raw_text: str) -> list[dict]:
    lines = [line.strip() for line in raw_text.strip().splitlines() if line.strip()]
    groups: list[list[str]] = []
    current: list[str] = []

    for line in lines:
        if re.match(r"^\d+[\).\s]+", line):
            if current:
                groups.append(current)
            current = [line]
        else:
            if current:
                current.append(line)
            else:
                current = [line]

    if current:
        groups.append(current)

    questions: list[dict] = []
    for idx, q_lines in enumerate(groups, start=1):
        q_text = q_lines[0]
        options: list[dict] = []
        correct_key = ""

        for line in q_lines[1:]:
            lower = line.lower()
            if lower.startswith(("дұрыс:", "жауап:", "ответ:", "правильный ответ:")):
                ans_val = line.split(":", 1)[1].strip()
                correct_key = ans_val[:1].upper() if ans_val else ""
            else:
                m = re.match(r"^([А-ЯӘІҢҒҮҰҚӨҺA-Za-z0-9]+)[\).\:]\s*(.+)$", line)
                if m:
                    opt_key = m.group(1).upper()
                    opt_label = m.group(2).strip()
                else:
                    opt_key = str(len(options) + 1)
                    opt_label = line
                options.append({"key": opt_key, "label": opt_label, "raw": line})

        if not options:
            options = [
                {"key": "А", "label": "Иә", "raw": "А) Иә"},
                {"key": "Ә", "label": "Жоқ", "raw": "Ә) Жоқ"},
            ]
        if not correct_key:
            correct_key = options[0]["key"]

        questions.append(
            {
                "index": idx,
                "question": q_text,
                "options": options,
                "correct": correct_key,
            }
        )

    return questions


def load_tests_and_results(user_id: str) -> tuple[list[dict], list[dict]]:
    tests: list[dict] = []
    results: list[dict] = []
    try:
        t_res = (
            supabase.table("tarbie_tests")
            .select("*")
            .eq("user_id", user_id)
            .order("created_at", desc=True)
            .execute()
        )
        for row in t_res.data or []:
            try:
                qs = json.loads(row.get("questions_json") or "[]")
            except Exception:
                qs = []
            tests.append({**row, "questions": qs})
    except Exception:
        pass

    if not tests:
        for row in FALLBACK_TESTS.values():
            if row.get("user_id") == user_id:
                tests.append(row)

    test_ids = {t_item["id"] for t_item in tests}
    test_titles = {t_item["id"]: t_item["title"] for t_item in tests}

    try:
        r_res = (
            supabase.table("tarbie_test_results")
            .select("*")
            .order("created_at", desc=True)
            .execute()
        )
        for row in r_res.data or []:
            if row.get("test_id") in test_ids:
                results.append({**row, "test_title": test_titles.get(row["test_id"], "")})
    except Exception:
        pass

    if not results:
        for row in FALLBACK_RESULTS:
            if row.get("test_id") in test_ids:
                results.append({**row, "test_title": test_titles.get(row["test_id"], "")})

    return tests, results


def get_single_test(test_id: str) -> Optional[dict]:
    try:
        res = supabase.table("tarbie_tests").select("*").eq("id", test_id).execute()
        if res.data:
            row = res.data[0]
            try:
                qs = json.loads(row.get("questions_json") or "[]")
            except Exception:
                qs = []
            return {**row, "questions": qs}
    except Exception:
        pass
    return FALLBACK_TESTS.get(test_id)


def render_fallback_test_page(
    test_obj: dict,
    submitted: Optional[str],
    score: Optional[int],
    total: Optional[int],
    student_name: str,
) -> HTMLResponse:
    title = html.escape(str(test_obj.get("title", "Тәрбие тесті")))
    test_id = html.escape(str(test_obj.get("id", "")))
    questions = test_obj.get("questions") or []

    result_banner = ""
    if submitted and score is not None and total is not None:
        safe_name = html.escape(student_name or "Студент")
        result_banner = (
            f'<div style="background:#e6f4ea;border:1px solid #34a853;padding:14px;'
            f'border-radius:8px;margin-bottom:20px;">'
            f'<strong>{safe_name}</strong>, тест аяқталды! Нәтиже: <strong>{score} / {total}</strong>'
            f"</div>"
        )

    q_blocks = []
    for q in questions:
        q_idx = html.escape(str(q.get("index", "")))
        q_text = html.escape(str(q.get("question", "")))
        opts_html = []
        for opt in q.get("options") or []:
            opt_key = html.escape(str(opt.get("key", "")))
            opt_raw = html.escape(str(opt.get("raw") or f"{opt.get('key', '')}) {opt.get('label', '')}"))
            opts_html.append(
                f'<label style="display:block;margin:6px 0;cursor:pointer;">'
                f'<input type="radio" name="q_{q_idx}" value="{opt_key}" required> {opt_raw}'
                f"</label>"
            )
        q_blocks.append(
            f'<div style="border:1px solid #ddd;border-radius:8px;padding:14px;margin-bottom:14px;">'
            f'<p style="margin-top:0;font-weight:600;">{q_text}</p>'
            f'{"".join(opts_html)}'
            f"</div>"
        )

    page_html = f"""<!DOCTYPE html>
<html lang="kk">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>{title}</title>
</head>
<body style="font-family:Arial,sans-serif;max-width:720px;margin:32px auto;padding:0 16px;">
    <h2>{title}</h2>
    {result_banner}
    <form method="post" action="/test/{test_id}/submit">
        <div style="margin-bottom:12px;">
            <label>Студенттің аты-жөні *:<br>
                <input type="text" name="student_name" required style="width:100%;padding:8px;margin-top:4px;">
            </label>
        </div>
        <div style="margin-bottom:18px;">
            <label>Топ:<br>
                <input type="text" name="student_group" style="width:100%;padding:8px;margin-top:4px;">
            </label>
        </div>
        {"".join(q_blocks)}
        <button type="submit" style="padding:10px 20px;font-size:15px;cursor:pointer;">
            Жауапты жіберу
        </button>
    </form>
</body>
</html>"""
    return HTMLResponse(content=page_html)


@app.get("/lang/{code}")
async def switch_language(request: Request, code: str, next: str = "/"):
    if code in TRANSLATIONS:
        request.session["lang"] = code
    safe_next = next if next.startswith("/") else "/"
    return RedirectResponse(url=safe_next, status_code=303)


@app.get("/", response_class=HTMLResponse)
async def index(request: Request, category: str = "own_achievements", view: str = "section"):
    user = get_current_user(request)
    if not user:
        return RedirectResponse(url="/login", status_code=303)

    if category not in CATEGORY_KEYS:
        category = "own_achievements"

    ai_mode = view == "ai"
    test_mode = view == "test"
    lang = get_lang(request)
    t = get_t(request)

    items_res = (
        supabase.table("portfolio_items")
        .select("*")
        .eq("user_id", user["id"])
        .eq("category", category)
        .order("created_at", desc=True)
        .execute()
    )

    all_items_res = (
        supabase.table("portfolio_items")
        .select("category")
        .eq("user_id", user["id"])
        .execute()
    )

    counts = {key: 0 for key in CATEGORY_KEYS}
    for row in all_items_res.data or []:
        cat = row.get("category")
        if cat in counts:
            counts[cat] += 1

    ai_response = request.session.get("ai_response")
    ai_topic_saved = request.session.get("ai_topic_saved", "")
    ai_error = request.session.pop("ai_error", None)
    ai_prompt = request.session.get("ai_prompt", "")
    avatar_error = request.session.pop("avatar_error", None)
    test_error = request.session.pop("test_error", None)
    item_error = request.session.pop("item_error", None)

    tests, test_results = load_tests_and_results(user["id"])
    base_url = str(request.base_url).rstrip("/")

    return templates.TemplateResponse(
        request,
        "dashboard.html",
        {
            "user": user,
            "lang": lang,
            "t": t,
            "categories": t["categories"],
            "active_category": category,
            "ai_mode": ai_mode,
            "test_mode": test_mode,
            "items": items_res.data or [],
            "counts": counts,
            "ai_response": ai_response,
            "ai_topic_saved": ai_topic_saved,
            "ai_error": ai_error,
            "ai_prompt": ai_prompt,
            "avatar_error": avatar_error,
            "test_error": test_error,
            "item_error": item_error,
            "tests": tests,
            "test_results": test_results,
            "base_url": base_url,
        },
    )


@app.post("/tests/create")
async def create_tarbie_test(
    request: Request,
    title: str = Form(...),
    raw_questions: str = Form(...),
    category: str = Form("curator"),
):
    user = get_current_user(request)
    if not user:
        return RedirectResponse(url="/login", status_code=303)

    clean_title = title.strip()
    questions = parse_questions(raw_questions)
    if not clean_title or not questions:
        request.session["test_error"] = "Тест атауын және кемінде бір сұрақты дұрыс жазыңыз."
        return RedirectResponse(url=f"/?category={category}&view=test", status_code=303)

    test_id = uuid.uuid4().hex[:8]
    payload = {
        "id": test_id,
        "user_id": user["id"],
        "title": clean_title,
        "questions_json": json.dumps(questions, ensure_ascii=False),
    }
    FALLBACK_TESTS[test_id] = {**payload, "questions": questions}
    try:
        supabase.table("tarbie_tests").insert(payload).execute()
    except Exception:
        pass

    return RedirectResponse(url=f"/?category={category}&view=test", status_code=303)


@app.get("/test/{test_id}", response_class=HTMLResponse)
async def take_tarbie_test_page(request: Request, test_id: str, submitted: Optional[str] = None):
    test_obj = get_single_test(test_id)
    if not test_obj:
        return HTMLResponse("<h3>Тест табылмады / Тест не найден</h3>", status_code=404)

    score = request.session.pop("last_test_score", None)
    total = request.session.pop("last_test_total", None)
    student_name = request.session.pop("last_student_name", "")

    context = {
        "test": test_obj,
        "submitted": submitted,
        "score": score,
        "total": total,
        "student_name": student_name,
    }
    try:
        return templates.TemplateResponse(request, "test_take.html", context)
    except TemplateNotFound:
        return render_fallback_test_page(test_obj, submitted, score, total, student_name)


@app.post("/test/{test_id}/submit")
async def submit_tarbie_test(request: Request, test_id: str):
    test_obj = get_single_test(test_id)
    if not test_obj:
        return HTMLResponse("<h3>Тест табылмады / Тест не найден</h3>", status_code=404)

    form = await request.form()
    student_name = str(form.get("student_name", "")).strip() or "Студент"
    student_group = str(form.get("student_group", "")).strip()

    questions = test_obj.get("questions") or []
    score = 0
    for q in questions:
        q_idx = str(q.get("index"))
        chosen = str(form.get(f"q_{q_idx}", "")).strip().upper()
        if chosen and chosen == str(q.get("correct", "")).strip().upper():
            score += 1

    total = len(questions)
    res_row = {
        "test_id": test_id,
        "student_name": student_name,
        "student_group": student_group,
        "score": score,
        "total": total,
    }
    FALLBACK_RESULTS.append(res_row)
    try:
        supabase.table("tarbie_test_results").insert(res_row).execute()
    except Exception:
        pass

    request.session["last_test_score"] = score
    request.session["last_test_total"] = total
    request.session["last_student_name"] = student_name
    return RedirectResponse(url=f"/test/{test_id}?submitted=1", status_code=303)


@app.post("/profile/avatar")
async def upload_avatar(
    request: Request,
    avatar_file: UploadFile = File(...),
    category: str = Form("own_achievements"),
    view: str = Form("section"),
):
    user = get_current_user(request)
    if not user:
        return RedirectResponse(url="/login", status_code=303)

    if category not in CATEGORY_KEYS:
        category = "own_achievements"

    t = get_t(request)
    suffix = f"&view={view}" if view in ("ai", "test") else ""

    if avatar_file and avatar_file.filename:
        content = await avatar_file.read()
        if content:
            ext = os.path.splitext(avatar_file.filename)[1].lower() or ".jpg"
            content_type = avatar_file.content_type or "image/jpeg"
            storage_path = f"{user['id']}/avatars/{uuid.uuid4()}{ext}"
            try:
                supabase.storage.from_(BUCKET_NAME).upload(
                    path=storage_path,
                    file=content,
                    file_options={"content-type": content_type, "upsert": "true"},
                )
                avatar_url = supabase.storage.from_(BUCKET_NAME).get_public_url(storage_path)
                request.session["avatar_url"] = avatar_url
                try:
                    supabase.table("users").update({"avatar_url": avatar_url}).eq("id", user["id"]).execute()
                except Exception:
                    pass
            except Exception as exc:
                request.session["avatar_error"] = f"{t['avatar_error']} {exc}"

    return RedirectResponse(url=f"/?category={category}{suffix}", status_code=303)


@app.post("/ai/ask", response_class=HTMLResponse)
async def ask_ai(
    request: Request,
    prompt: str = Form(""),
    topic: str = Form(""),
    group_name: str = Form(""),
    lesson_time: str = Form(""),
    category: str = Form("order_130"),
    pdf_file: Optional[UploadFile] = File(None),
):
    if category not in CATEGORY_KEYS:
        category = "order_130"

    lang = get_lang(request)
    t = get_t(request)

    clean_prompt = prompt.strip()
    clean_topic = topic.strip()
    clean_group = group_name.strip()
    clean_time = lesson_time.strip()

    doc_bytes: Optional[bytes] = None
    doc_filename = ""
    doc_ext = ""
    if pdf_file and pdf_file.filename:
        doc_filename = pdf_file.filename
        doc_ext = os.path.splitext(doc_filename)[1].lower()
        doc_bytes = await pdf_file.read()

    if not doc_bytes and not clean_prompt and not clean_topic:
        return render_direct_ai_result_page(clean_topic, "", t["ai_empty_prompt"], category, "")

    if not claude_client:
        return render_direct_ai_result_page(clean_topic, "", t["ai_missing_key"], category, "")

    user_obj = get_current_user(request) or {}
    section_name = t["categories"].get(category, category)
    lang_rule = (
        "Жауапты тек қазақ тілінде, грамматикалық және орфографиялық қатесіз, табиғи әрі ресми әдістемелік стильде жаз."
        if lang == "kk"
        else "Пиши ответ только на русском языке, без орфографических и пунктуационных ошибок, в деловом методическом стиле."
    )

    system_prompt = (
        "Сен колледж оқытушысы мен кураторына арналған тәжірибелі әдіскерсің. "
        "Міндетің: берілген ТАҚЫРЫПҚА толық сай, №130 бұйрық талаптарына сәйкес толық, түсінікті әрі сауатты **Тәрбие сабағының жоспарын** құрастыру. "
        "Егер файл үлгі/құрылым ретінде тіркелсе, сол үлгідегі кесте бағандарын және құрылымын ӨЗГЕРТПЕЙ сақта, тек мазмұнын жаңа тақырып пен топ/уақыт деректеріне сай толтыр. "
        "ҚАТАҢ ЕРЕЖЕ: Мәтінде мағынасыз немесе бұзылған сөздерді ('өндіктіктіге', 'өндіктіктік', 'ой түндіктіктік', 'белбеулі тақта', 'пожалуйста', 'қайша' т.б.) ҚОЛДАНБА. Барлық сөйлемдер грамматикалық жағынан дұрыс, нақты және табиғи қазақ тілінде жазылсын. "
        "Сабақтың барысы кестесінде Кіріспе, Негізгі бөлім (І, ІІ, ІІІ кезеңдер) және Қорытынды / Рефлексия толық әрі үзілмей жазылсын. "
        "Кестелерді нақты Markdown кесте (`| ... |` және `| --- | --- |`) түрінде құрастыр; ұяшық ішіндегі жол бөлуге `<br>` қолдан, бір кесте қатарын бөлшектеме. "
        f"Оқытушы: {user_obj.get('full_name', '')}, пәні/модулі: {user_obj.get('subject', '')}, бөлім: {section_name}. "
        f"{lang_rule}"
    )

    meta_lines = []
    if clean_topic:
        meta_lines.append(f"Негізгі тақырыбы: {clean_topic}")
    if clean_group:
        meta_lines.append(f"Топ / Курс: {clean_group}")
    if clean_time:
        meta_lines.append(f"Уақыты / Күні: {clean_time}")
    if doc_filename:
        meta_lines.append(f"Үлгі файл: {doc_filename}")

    base_instruction = (
        clean_prompt
        if clean_prompt
        else "Көрсетілген тақырып пен деректерге сай 130-бұйрық бойынша тәрбие сабағының толық жоспарын кестелермен қоса жасап бер."
    )
    user_text = ("\n".join(meta_lines) + "\nНұсқау: " + base_instruction) if meta_lines else base_instruction

    content_blocks: list = []
    if doc_bytes:
        if doc_ext == ".pdf":
            content_blocks.append(
                {
                    "type": "document",
                    "source": {
                        "type": "base64",
                        "media_type": "application/pdf",
                        "data": base64.standard_b64encode(doc_bytes).decode("utf-8"),
                    },
                }
            )
        elif doc_ext == ".docx":
            try:
                extracted, tpl_tables = extract_docx_structure_and_text(doc_bytes)
            except Exception as exc:
                return render_direct_ai_result_page(clean_topic, "", f"DOCX құжатты оқу қатесі: {exc}", category, "")
            if tpl_tables:
                hdr_desc = "\n".join(f"- {' | '.join(h)}" for h in tpl_tables)
                user_text = (
                    f"{user_text}\n\nМАҢЫЗДЫ: Үлгі файлдағы кесте бағандарын ӨЗГЕРТПЕ, дәл осы бағандармен толтыр:\n{hdr_desc}"
                    f"\n\nҚұрылымдық үлгі ретінде жүктелген Word (.docx) құжат мәтіні:\n{extracted[:25000]}"
                )
            else:
                user_text = f"{user_text}\n\nҚұрылымдық үлгі ретінде жүктелген Word (.docx) құжат мәтіні:\n{extracted[:25000]}"
        elif doc_ext == ".doc":
            return render_direct_ai_result_page(
                clean_topic,
                "",
                "Ескі .doc форматы тікелей оқылмайды. Файлды Word-та ашып, «Документ Word (*.docx)» ретінде сақтап қайта жүктеңіз.",
                category,
                "",
            )
        elif doc_ext == ".txt":
            text_val = doc_bytes.decode("utf-8", errors="replace")
            user_text = f"{user_text}\n\nҚұрылымдық үлгі мәтіні:\n{text_val[:25000]}"
        else:
            return render_direct_ai_result_page(
                clean_topic,
                "",
                "Тәрбие жоспары үшін PDF немесе DOCX (.docx) файлын жүктеңіз.",
                category,
                "",
            )

    content_blocks.append({"type": "text", "text": user_text})

    try:
        answer = generate_with_claude(system_prompt, content_blocks)
    except Exception as exc:
        return render_direct_ai_result_page(clean_topic, "", f"{t['ai_error']} {exc}", category, "")

    token = uuid.uuid4().hex[:12]
    LAST_GENERATED_PLANS[token] = {
        "topic": clean_topic,
        "text": answer,
        "headers": json.dumps(tpl_tables, ensure_ascii=False) if doc_ext == ".docx" and "tpl_tables" in locals() else "[]",
    }
    if doc_bytes and doc_ext == ".docx":
        LAST_TEMPLATE_DOCS[token] = doc_bytes
    return render_direct_ai_result_page(clean_topic, answer, "", category, token)


@app.get("/ai/download-docx")
async def download_ai_plan_docx(request: Request, token: str = ""):
    plan_item = LAST_GENERATED_PLANS.get(token) if token else None
    if plan_item:
        plan_text = plan_item.get("text", "").strip()
        topic_label = plan_item.get("topic", "").strip()
    else:
        plan_text = (request.session.get("ai_response") or "").strip()
        topic_label = (request.session.get("ai_topic_saved") or "").strip()

    if not plan_text:
        return HTMLResponse("<h3>Алдымен тәрбие сабағының жоспарын жасаңыз</h3>", status_code=400)

    doc_title = (
        f"Тәрбие сабағының жоспары — {topic_label}"
        if topic_label
        else "Тәрбие сабағының жоспары (№130 бұйрық)"
    )
    tpl_hdrs: list[list[str]] = []
    if plan_item and plan_item.get("headers"):
        try:
            tpl_hdrs = json.loads(plan_item["headers"])
        except Exception:
            tpl_hdrs = []
    try:
        tpl_bytes = LAST_TEMPLATE_DOCS.get(token) if token else None
        if tpl_bytes:
            docx_bytes = _populate_template_docx(tpl_bytes, doc_title, plan_text)
        else:
            docx_bytes = build_plan_docx(doc_title, plan_text, tpl_hdrs)
    except Exception as exc:
        return HTMLResponse(
            f"<h3>DOCX құжатты жинау қатесі:</h3><pre>{html.escape(str(exc))}</pre>",
            status_code=500,
        )

    safe_slug = re.sub(r"[^A-Za-z0-9_-]+", "_", topic_label)[:30].strip("_") or "tarbie_zhospary_130"
    filename = f"{safe_slug}.docx"

    return StreamingResponse(
        io.BytesIO(docx_bytes),
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.get("/login", response_class=HTMLResponse)
async def login_page(request: Request, error: Optional[str] = None, info: Optional[str] = None):
    if get_current_user(request):
        return RedirectResponse(url="/", status_code=303)
    lang = get_lang(request)
    t = get_t(request)
    return templates.TemplateResponse(
        request,
        "login.html",
        {"lang": lang, "t": t, "error": error, "info": info},
    )


@app.post("/login")
async def login_submit(
    request: Request,
    login: str = Form(...),
    password: str = Form(...),
):
    t = get_t(request)
    clean_login = login.strip()
    res = supabase.table("users").select("*").eq("login", clean_login).execute()
    if not res.data:
        return RedirectResponse(url=f"/login?error={t['err_credentials']}", status_code=303)

    user = res.data[0]
    if not verify_password(password, user["password_hash"]):
        return RedirectResponse(url=f"/login?error={t['err_credentials']}", status_code=303)

    request.session["user_id"] = user["id"]
    if user.get("avatar_url"):
        request.session["avatar_url"] = user["avatar_url"]
    return RedirectResponse(url="/", status_code=303)


@app.post("/register")
async def register_submit(
    request: Request,
    full_name: str = Form(...),
    subject: str = Form("Арнайы пәндер"),
    login: str = Form(...),
    password: str = Form(...),
):
    t = get_t(request)
    clean_login = login.strip()
    existing = supabase.table("users").select("id").eq("login", clean_login).execute()
    if existing.data:
        return RedirectResponse(url=f"/login?error={t['err_login_taken']}", status_code=303)

    created = (
        supabase.table("users")
        .insert(
            {
                "full_name": full_name.strip(),
                "subject": subject.strip() or t["default_subject"],
                "login": clean_login,
                "password_hash": hash_password(password),
            }
        )
        .execute()
    )
    if created.data:
        request.session["user_id"] = created.data[0]["id"]
    return RedirectResponse(url="/", status_code=303)


@app.get("/logout")
async def logout(request: Request):
    t = get_t(request)
    current_lang = get_lang(request)
    request.session.clear()
    request.session["lang"] = current_lang
    return RedirectResponse(url=f"/login?info={t['info_logged_out']}", status_code=303)


@app.post("/items/create")
async def create_item(
    request: Request,
    category: str = Form(...),
    title: str = Form(...),
    description: str = Form(""),
    extra_info: str = Form(""),
    event_date: str = Form(""),
    pdf_file: Optional[UploadFile] = File(None),
):
    user = get_current_user(request)
    if not user:
        return RedirectResponse(url="/login", status_code=303)

    if category not in CATEGORY_KEYS:
        category = "own_achievements"

    pdf_url = None
    pdf_path = None

    if pdf_file and pdf_file.filename:
        content = await pdf_file.read()
        if content:
            ext = os.path.splitext(pdf_file.filename)[1].lower()
            allowed_map = (
                ALLOWED_PLATFORM_DOCS
                if category == "platforms"
                else {".pdf": "application/pdf"}
            )
            if ext not in allowed_map:
                request.session["item_error"] = f"Қолдау көрсетілмейтін файл форматы: {ext}"
                return RedirectResponse(url=f"/?category={category}", status_code=303)

            content_type = allowed_map[ext]
            storage_path = f"{user['id']}/{category}/{uuid.uuid4()}{ext}"
            try:
                supabase.storage.from_(BUCKET_NAME).upload(
                    path=storage_path,
                    file=content,
                    file_options={"content-type": content_type},
                )
                pdf_path = storage_path
                pdf_url = supabase.storage.from_(BUCKET_NAME).get_public_url(storage_path)
            except Exception as exc:
                request.session["item_error"] = f"Файлды жүктеу қатесі: {exc}"
                return RedirectResponse(url=f"/?category={category}", status_code=303)

    parsed_date = None
    if event_date:
        try:
            date.fromisoformat(event_date)
            parsed_date = event_date
        except ValueError:
            parsed_date = None

    supabase.table("portfolio_items").insert(
        {
            "user_id": user["id"],
            "category": category,
            "title": title.strip(),
            "description": description.strip() or None,
            "extra_info": extra_info.strip() or None,
            "event_date": parsed_date,
            "pdf_url": pdf_url,
            "pdf_path": pdf_path,
        }
    ).execute()

    return RedirectResponse(url=f"/?category={category}", status_code=303)


@app.get("/doc/{item_id}")
async def view_document(request: Request, item_id: str):
    user = get_current_user(request)
    if not user:
        return RedirectResponse(url="/login", status_code=303)

    res = (
        supabase.table("portfolio_items")
        .select("*")
        .eq("id", item_id)
        .eq("user_id", user["id"])
        .execute()
    )
    if not res.data:
        return HTMLResponse("<h3>Құжат табылмады</h3>", status_code=404)

    item = res.data[0]
    pdf_url = item.get("pdf_url") or ""
    pdf_path = (item.get("pdf_path") or "").lower()

    if not pdf_url:
        return HTMLResponse("<h3>Файл тіркелмеген</h3>", status_code=404)

    if pdf_path.endswith((".html", ".htm")):
        try:
            async with httpx.AsyncClient(timeout=20.0) as client:
                resp = await client.get(pdf_url)
                resp.raise_for_status()
                raw_bytes = resp.content
        except Exception as exc:
            return HTMLResponse(f"<h3>HTML құжатты ашу қатесі: {html.escape(str(exc))}</h3>", status_code=502)

        try:
            html_content = raw_bytes.decode("utf-8")
        except UnicodeDecodeError:
            html_content = raw_bytes.decode("cp1251", errors="replace")

        return HTMLResponse(content=html_content, media_type="text/html; charset=utf-8")

    return RedirectResponse(url=pdf_url, status_code=307)


@app.post("/items/{item_id}/delete")
async def delete_item(request: Request, item_id: str, category: str = Form("own_achievements")):
    user = get_current_user(request)
    if not user:
        return RedirectResponse(url="/login", status_code=303)

    res = (
        supabase.table("portfolio_items")
        .select("*")
        .eq("id", item_id)
        .eq("user_id", user["id"])
        .execute()
    )
    if res.data:
        item = res.data[0]
        if item.get("pdf_path"):
            try:
                supabase.storage.from_(BUCKET_NAME).remove([item["pdf_path"]])
            except Exception:
                pass
        supabase.table("portfolio_items").delete().eq("id", item_id).eq("user_id", user["id"]).execute()

    return RedirectResponse(url=f"/?category={category}", status_code=303)
