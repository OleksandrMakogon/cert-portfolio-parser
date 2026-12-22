import os
import re
import io
import json
import base64
import time
import zipfile
import yaml
import requests
import pymupdf as fitz
from collections import defaultdict
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload
from docx import Document

# 1. Налаштування Google Drive API
DRIVE_SCOPE = "".join(["https://", "www.", "googleapis", ".com/auth/drive.readonly"])
creds_info = json.loads(os.environ["GDRIVE_CREDENTIALS"])
creds = service_account.Credentials.from_service_account_info(
    creds_info, scopes=[DRIVE_SCOPE]
)
drive_service = build("drive", "v3", credentials=creds)

# 2. Ланцюжок безкоштовних моделей Gemini (від найшвидших і найвільніших)
GEMINI_MODELS = [
    "gemini-3.5-flash-lite",
    "gemini-3.6-flash",
    "gemini-3.1-flash-lite",
    "gemini-3.8-flash",
    "gemini-4-hydrogen",
]

DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
GDOC_MIME = "application/vnd.google-apps.document"
CODE_FENCE = "`" * 3

# Український алфавіт для правильного сортування прізвищ (з урахуванням Ґ, Є, І, Ї)
UKR_ALPHABET = "абвгґдеєжзиіїйклмнопрстуфхцчшщьюя"
UKR_ORDER = {char: idx for idx, char in enumerate(UKR_ALPHABET)}


def ukrainian_sort_key(text):
    return [UKR_ORDER.get(ch, 100 + ord(ch)) for ch in text.lower()]


# 3. Завантаження промпту та довідника кафедри
with open(".github/prompts/parse-cert.prompt.yml", "r", encoding="utf-8") as f:
    prompt_config = yaml.safe_load(f)

with open("staff.json", "r", encoding="utf-8") as f:
    staff_list_text = "\n".join(json.load(f))


def call_gemini(system_prompt, user_text, image_b64=None, image_mime=None, temperature=0.1, json_mode=False):
    parts = [{"text": user_text}]
    if image_b64 and image_mime:
        parts.append({
            "inlineData": {
                "mimeType": image_mime,
                "data": image_b64,
            }
        })

    generation_config = {
        "temperature": temperature,
        "maxOutputTokens": 8192
    }
    if json_mode:
        generation_config["responseMimeType"] = "application/json"

    payload = {
        "systemInstruction": {"parts": [{"text": system_prompt}]},
        "contents": [{"role": "user", "parts": parts}],
        "generationConfig": generation_config,
    }

    last_error = ""
    for attempt in range(2):
        for model_name in GEMINI_MODELS:
            api_url = "".join([
                "https://", "generativelanguage.", "googleapis",
                f".com/v1beta/models/{model_name}:generateContent"
            ])
            try:
                resp = requests.post(
                    api_url,
                    params={"key": os.environ["GEMINI_API_KEY"].strip()},
                    json=payload,
                    headers={"Content-Type": "application/json"},
                    timeout=30,
                )
            except requests.exceptions.RequestException as e:
                last_error = f"{model_name} (тайм-аут/мережа): {e}"
                print(f"      Модель {model_name} не відповіла за 30 с, пробую наступну...")
                continue

            if resp.ok:
                data = resp.json()
                first_cand = next(iter(data["candidates"]))
                first_part = next(iter(first_cand["content"]["parts"]))
                return first_part["text"]

            last_error = f"{model_name} ({resp.status_code}): {resp.text[:300]}"
            if resp.status_code in (400, 404, 429, 500, 502, 503, 504):
                print(f"      Модель {model_name} повернула {resp.status_code}, пробую наступну...")
                time.sleep(1.5)
                continue
            else:
                raise RuntimeError(f"Помилка Gemini API: {last_error}")

        print("      Пауза 8 секунд перед повторною спробою...")
        time.sleep(8)

    raise RuntimeError(f"Не вдалося отримати відповідь від Gemini. Остання помилка: {last_error}")


def get_subfolders(parent_id, name_contains=None):
    query = f"'{parent_id}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
    if name_contains:
        query += f" and name contains '{name_contains}'"
    res = drive_service.files().list(
        q=query,
        fields="files(id, name)",
        supportsAllDrives=True,
        includeItemsFromAllDrives=True,
    ).execute()
    return res.get("files", [])


def get_files_in_period(folder_id, date_from, date_to):
    query = (
        f"'{folder_id}' in parents and trashed = false "
        f"and mimeType != 'application/vnd.google-apps.folder' "
        f"and createdTime >= '{date_from}T00:00:00Z' "
        f"and createdTime <= '{date_to}T23:59:59Z'"
    )
    res = drive_service.files().list(
        q=query,
        fields="files(id, name, mimeType)",
        supportsAllDrives=True,
        includeItemsFromAllDrives=True,
    ).execute()
    return res.get("files", [])

def make_dedup_key(staff_name, parsed):
    norm_act = re.sub(r"[\W_]+", "", parsed.get("activity_and_doc", "").lower())
    norm_dur = re.sub(r"[\W_]+", "", parsed.get("date_and_duration", "").lower())
    return (staff_name, norm_act, norm_dur)

def download_file_bytes(file_id, export_mime=None):
    if export_mime:
        request = drive_service.files().export_media(fileId=file_id, mimeType=export_mime)
    else:
        request = drive_service.files().get_media(fileId=file_id, supportsAllDrives=True)
    fh = io.BytesIO()
    downloader = MediaIoBaseDownload(fh, request)
    done = False
    while not done:
        _, done = downloader.next_chunk(num_retries=3)
    return fh.getvalue()


def extract_document_payload(file_id, file_name, mime_type):
    # 1. Документ Word (.docx) або нативний Google Документ
    if mime_type in (DOCX_MIME, GDOC_MIME) or file_name.lower().endswith(".docx"):
        export_mime = DOCX_MIME if mime_type == GDOC_MIME else None
        file_bytes = download_file_bytes(file_id, export_mime=export_mime)
        doc = Document(io.BytesIO(file_bytes))

        # Витягуємо весь XML-текст документа (включно з таблицями, рамками та написами)
        all_text_parts = [t.strip() for t in doc.element.body.itertext() if t.strip()]
        extracted_text = " ".join(all_text_parts)

        if len(extracted_text) > 30:
            return None, None, extracted_text

        # Якщо тексту замало (наприклад, скан вставили картинкою всередину Word) — дістаємо зображення
        with zipfile.ZipFile(io.BytesIO(file_bytes)) as z:
            media_files = [
                f for f in z.namelist()
                if f.startswith("word/media/") and f.lower().endswith((".png", ".jpg", ".jpeg"))
            ]
            if media_files:
                first_media = next(iter(media_files))
                img_bytes = z.read(first_media)
                out_mime = "image/png" if first_media.lower().endswith(".png") else "image/jpeg"
                b64 = base64.b64encode(img_bytes).decode("utf-8")
                return b64, out_mime, None

        return None, None, None

    file_bytes = download_file_bytes(file_id)

    # 2. PDF-файл -> конвертуємо першу сторінку в PNG
    if mime_type == "application/pdf" or file_name.lower().endswith(".pdf"):
        doc = fitz.open(stream=file_bytes, filetype="pdf")
        pix = doc.load_page(0).get_pixmap(dpi=150)
        img_bytes = pix.tobytes("png")
        doc.close()
        out_mime = "image/png"
    # 3. Зображення (JPG, PNG, WEBP)
    elif mime_type.startswith("image/") or file_name.lower().endswith((".jpg", ".jpeg", ".png", ".webp")):
        img_bytes = file_bytes
        out_mime = mime_type if mime_type.startswith("image/") else "image/jpeg"
    else:
        return None, None, None

    b64 = base64.b64encode(img_bytes).decode("utf-8")
    return b64, out_mime, None


def parse_certificate(image_b64, image_mime, raw_text, folder_hint):
    first_msg = next(iter(prompt_config["messages"]))
    sys_prompt = (
        first_msg["content"]
        .replace("{{folder_hint}}", folder_hint)
        .replace("{{staff_list}}", staff_list_text)
    )
    if raw_text:
        user_msg = f"Витягни дані з тексту документа згідно з інструкцією:\n\n{raw_text}"
    else:
        user_msg = "Витягни дані з документа згідно з інструкцією."

    raw_content = call_gemini(
        system_prompt=sys_prompt,
        user_text=user_msg,
        image_b64=image_b64,
        image_mime=image_mime,
        temperature=0.1,
        json_mode=True,
    )
    clean_json = (
        raw_content.strip()
        .removeprefix(CODE_FENCE + "json")
        .removesuffix(CODE_FENCE)
        .strip()
    )
    data = json.loads(clean_json)

    if isinstance(data, list):
        data = next(iter(data), {})

    if not isinstance(data, dict) or not data.get("matched_staff") or not data.get("activity_and_doc"):
        raise ValueError(f"Модель повернула порожній або неповний JSON: {clean_json[:200]}")

    return data


def fill_activity_cell(cell, text):
    p = next(iter(cell.paragraphs))
    p.text = ""
    # Розбиваємо текст по фрагментах у зірочках *...*, щоб виділити реквізити курсивом
    parts = re.split(r"(\*[^*]+\*)", text)
    for part in parts:
        if part.startswith("*") and part.endswith("*") and len(part) > 2:
            run = p.add_run(part.strip("*"))
            run.italic = True
        else:
            p.add_run(part)


def update_header_year(doc, year_label):
    if not year_label:
        return
    pattern = re.compile(r"за\s*(?:20\d{2}(?:\s*[–-]\s*20\d{2})?|_+|{{YEAR}})?\s*рік", re.IGNORECASE)

    for p in doc.paragraphs:
        if pattern.search(p.text):
            # Якщо вся фраза в одному фрагменті (run) — міняємо прямо в ньому, щоб 100% зберегти стиль
            for run in p.runs:
                if pattern.search(run.text):
                    run.text = pattern.sub(f"за {year_label} рік", run.text)
                    return

            # Якщо фраза розбита на кілька фрагментів — зберігаємо шрифт першого фрагмента
            first_run = next(iter(p.runs), None)
            font_name = first_run.font.name if first_run else None
            font_size = first_run.font.size if first_run else None
            is_bold = first_run.bold if first_run else None

            p.text = pattern.sub(f"за {year_label} рік", p.text)
            for run in p.runs:
                if font_name:
                    run.font.name = font_name
                if font_size:
                    run.font.size = font_size
                if is_bold is not None:
                    run.bold = is_bold
            return

        
def save_outputs(grouped_data, skipped_files, parsing_notes, year_label="", custom_audit_prompt=""):
    os.makedirs("output", exist_ok=True)
    template_path = "templates/report_template.docx"
    if not os.path.exists(template_path) and os.path.exists(".github/templates/report_template.docx"):
        template_path = ".github/templates/report_template.docx"

    doc = Document(template_path)
    update_header_year(doc, year_label)
    table = doc.tables[0]

    md_lines = [
        "| № | П.І.Б., посада | Підвищення кваліфікації | Місце | Дата/тривалість | Кредити ЄКТС |",
        "|---|---|---|---|---|---|",
    ]

    # 1. Сортування викладачів за українським алфавітом
    sorted_staff = sorted(grouped_data.items(), key=lambda pair: ukrainian_sort_key(next(iter(pair))))

    for idx, (staff_name, items) in enumerate(sorted_staff, start=1):
        # 2. Сортування сертифікатів викладача за датою видачі (РРРР-ММ-ДД)
        sorted_items = sorted(items, key=lambda x: x.get("issue_date_iso") or "9999-12-31")
        start_row_idx = len(table.rows)

        for item in sorted_items:
            row = table.add_row()
            act = item.get("activity_and_doc", "")
            loc = item.get("location", "")
            dur = item.get("date_and_duration", "")
            cred = item.get("credits", "")

            cells_it = iter(row.cells)
            next(cells_it)
            next(cells_it)
            c_act, c_loc, c_dur, c_cred = next(cells_it), next(cells_it), next(cells_it), next(cells_it)

            fill_activity_cell(c_act, act)
            c_loc.text = loc
            c_dur.text = dur
            c_cred.text = cred
            md_lines.append(f"| {idx} | {staff_name} | {act} | {loc} | {dur} | {cred} |")

        end_row_idx = len(table.rows) - 1
        table.cell(start_row_idx, 0).text = str(idx)
        table.cell(start_row_idx, 1).text = staff_name

        # Об'єднуємо комірки № з/п та П.І.Б., якщо у викладача кілька документів
        if end_row_idx > start_row_idx:
            table.cell(start_row_idx, 0).merge(table.cell(end_row_idx, 0))
            table.cell(start_row_idx, 1).merge(table.cell(end_row_idx, 1))

    doc.save("output/report.docx")

    # Зберігаємо сирі дані у форматі JSON для швидкої перевірки та аналізу
    raw_export = {
        staff_name: sorted(items, key=lambda x: x.get("issue_date_iso") or "9999-12-31")
        for staff_name, items in sorted_staff
    }
    with open("output/raw_data.json", "w", encoding="utf-8") as f:
        json.dump(raw_export, f, ensure_ascii=False, indent=2)

    # Зберігаємо таблицю у форматі Markdown для швидкого перегляду та перевірки   
    markdown_table = "\n".join(md_lines)
    with open("output/report.md", "w", encoding="utf-8") as f:
        f.write(markdown_table)

    # Зберігаємо перелік усіх файлів, які не вдалося розпізнати
    if skipped_files:
        with open("output/skipped_files.txt", "w", encoding="utf-8") as f:
            f.write(f"Усього пропущено файлів: {len(skipped_files)}\n\n" + "\n".join(skipped_files))

    # Якщо користувач ввів довільний запит перевірки — запускаємо аудит таблиці
    if custom_audit_prompt.strip():
        audit_text = call_gemini(
            system_prompt=(
                "Ти — методист кафедри. Відповідай максимально стисло, по суті, у вигляді "
                "структурованого списку або таблиці. Без привітань, вступних фраз і покрокового "
                "переписування всіх сертифікатів — наводь лише фінальні цифри та висновки."
            ),
            user_text=f"Запит: {custom_audit_prompt}\n\nТаблиця:\n{markdown_table}",
            temperature=0.2,
            json_mode=False,
        )
        with open("output/audit_report.txt", "w", encoding="utf-8") as f:
            f.write(audit_text)


    if parsing_notes:
        notes_text = "Журнал обчислень та припущень ШІ:\n\n" + "\n".join(f"- {n}" for n in parsing_notes)
        with open("output/parsing_notes.txt", "w", encoding="utf-8") as f:
            f.write(notes_text)

        summary_path = os.environ.get("GITHUB_STEP_SUMMARY")
        if summary_path:
            with open(summary_path, "a", encoding="utf-8") as f:
                f.write("\n### Журнал обчислень та припущень ШІ\n" + "\n".join(f"- {n}" for n in parsing_notes) + "\n")


def main():
    root_id = os.environ["ROOT_FOLDER_ID"].strip()
    year_folder = os.environ.get("YEAR_FOLDER", "").strip()
    date_from = os.environ["DATE_FROM"].strip()
    date_to = os.environ["DATE_TO"].strip()
    staff_filter = os.environ.get("STAFF_FILTER", "").strip()
    custom_audit_prompt = os.environ.get("CUSTOM_AUDIT_PROMPT", "").strip()

    target_years = set(re.findall(r"\b20\d{2}\b", year_folder))
    if not target_years:
        start_y, end_y = int(date_from[:4]), int(date_to[:4])
        target_years = {str(y) for y in range(start_y, end_y + 1)}

    print(f"Пошук у папці ID: {root_id}, підпапка: '{year_folder or 'усі'}', викладач: '{staff_filter or 'усі'}'")
    grouped_results = defaultdict(list)
    seen_certificates = set()
    skipped_files = list()
    parsing_notes = []
    staff_folders = get_subfolders(root_id, name_contains=staff_filter or None)
    print(f"Знайдено папок викладачів: {len(staff_folders)}")

    for s_folder in staff_folders:
        print(f"Перевірка папки: {s_folder['name']}")
        year_folders = get_subfolders(s_folder["id"], name_contains=year_folder or None)
        for y_folder in year_folders:
            files = get_files_in_period(y_folder["id"], date_from, date_to)
            print(f"  У папці '{y_folder['name']}' знайдено файлів: {len(files)}")

            for file in files:
                print(f"    Обробка: {file['name']}")
                try:
                    img_b64, img_mime, raw_text = extract_document_payload(
                        file["id"], file["name"], file["mimeType"]
                    )
                    if not img_b64 and not raw_text:
                        msg = f"{s_folder['name']} / {file['name']} -> Не вдалося витягти текст або зображення"
                        print(f"      ПРОПУЩЕНО: {msg}")
                        skipped_files.append(msg)
                        continue

                    parsed = parse_certificate(img_b64, img_mime, raw_text, s_folder["name"])
                    parsed["_source_file"] = file["name"]
                    time.sleep(3.5)

                    staff_name = parsed["matched_staff"]

                    # Перевірка 1: відповідність року видачі документа обраному періоду
                    issue_date = parsed.get("issue_date_iso", "")
                    year_match = re.match(r"^(20\d{2})-", issue_date)
                    if year_match and year_match.group(1) not in target_years:
                        msg = f"{s_folder['name']} / {file['name']} -> Пропущено (рік {year_match.group(1)}): {parsed.get('activity_and_doc', '')}"
                        print(f"      ПРОПУЩЕНО (ІНШИЙ РІК): {msg}")
                        skipped_files.append(msg)
                        continue

                    # Перевірка 2: фільтрація дублікатів для одного викладача
                    dedup_key = make_dedup_key(staff_name, parsed)
                    if dedup_key in seen_certificates:
                        msg = f"{s_folder['name']} / {file['name']} -> Пропущено дублікат: {parsed.get('activity_and_doc', '')}"
                        print(f"      ПРОПУЩЕНО (ДУБЛІКАТ): {msg}")
                        skipped_files.append(msg)
                        continue

                    seen_certificates.add(dedup_key)
                    grouped_results[staff_name].append(parsed)

                    note = (parsed.get("parsing_note") or "").strip()
                    if note:
                        act_text = parsed.get("activity_and_doc") or ""
                        doc_match = re.search(r"\*([^*]+)\*", act_text)
                        iso_date = parsed.get("issue_date_iso") or ""

                        if doc_match:
                            doc_ref = doc_match.group(1)
                        elif iso_date and iso_date != "9999-12-31":
                            doc_ref = f"від {iso_date}"
                        else:
                            doc_ref = "без дати"

                        note_msg = f"{staff_name} | {file['name']} ({doc_ref}) -> {note}"
                        print(f"      ПРИМІТКА ШІ: {note_msg}")
                        parsing_notes.append(note_msg)
                        
                except Exception as e:
                    msg = f"{s_folder['name']} / {file['name']} -> Помилка: {e}"
                    print(f"      ПОМИЛКА (записано в skipped_files.txt): {msg}")
                    skipped_files.append(msg)

    year_label = "–".join(sorted(target_years))
    save_outputs(grouped_results, skipped_files, parsing_notes, year_label, custom_audit_prompt)
    print(f"Готово! Успішно оброблено викладачів: {len(grouped_results)}, пропущено файлів: {len(skipped_files)}")

if __name__ == "__main__":
    main()
