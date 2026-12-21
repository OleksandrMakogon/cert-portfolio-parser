import os
import re
import io
import json
import base64
import time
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

    generation_config = {"temperature": temperature}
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
                print(f"      Модель {model_name} не відповіла за 30с, пробую наступну...")
                continue

            if resp.ok:
                data = resp.json()
                return data["candidates"][0]["content"]["parts"][0]["text"]

            last_error = f"{model_name} ({resp.status_code}): {resp.text[:300]}"
            if resp.status_code in (400, 404, 429, 500, 502, 503, 504):
                print(f"      Модель {model_name} повернула {resp.status_code}, пробую наступну...")
                time.sleep(1.5)
                continue
            else:
                raise RuntimeError(f"Помилка Gemini API: {last_error}")

        print("      Пауза 8 секунд перед повторною спробою...")
        time.sleep(8)

    raise RuntimeError(f"Не вдалося обробити документ. Остання помилка: {last_error}")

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

def download_file_bytes(file_id):
    request = drive_service.files().get_media(fileId=file_id, supportsAllDrives=True)
    fh = io.BytesIO()
    downloader = MediaIoBaseDownload(fh, request)
    done = False
    while not done:
        _, done = downloader.next_chunk()
    return fh.getvalue()

def extract_document_payload(file_id, file_name, mime_type):
    file_bytes = download_file_bytes(file_id)

    # 1. Якщо це Word (.docx) — витягуємо текст напряму
    if mime_type == DOCX_MIME or file_name.lower().endswith(".docx"):
        doc = Document(io.BytesIO(file_bytes))
        paragraphs = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
        for tbl in doc.tables:
            for r in tbl.rows:
                paragraphs.append(" | ".join(c.text.strip() for c in r.cells))
        extracted_text = "\n".join(paragraphs)
        return None, None, extracted_text

    # 2. Якщо це PDF — конвертуємо першу сторінку в PNG
    if mime_type == "application/pdf" or file_name.lower().endswith(".pdf"):
        doc = fitz.open(stream=file_bytes, filetype="pdf")
        pix = doc[0].get_pixmap(dpi=150)
        img_bytes = pix.tobytes("png")
        out_mime = "image/png"
    # 3. Якщо це зображення (JPG, PNG, WEBP)
    elif mime_type.startswith("image/") or file_name.lower().endswith((".jpg", ".jpeg", ".png", ".webp")):
        img_bytes = file_bytes
        out_mime = mime_type if mime_type.startswith("image/") else "image/jpeg"
    else:
        return None, None, None  # Непідтримуваний формат (наприклад, .doc або архів)

    b64 = base64.b64encode(img_bytes).decode("utf-8")
    return b64, out_mime, None

def parse_certificate(image_b64, image_mime, raw_text, folder_hint):
    sys_prompt = (
        prompt_config["messages"][0]["content"]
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
    clean_json = raw_content.strip().removeprefix("```json").removesuffix("```").strip()
    data = json.loads(clean_json)
    if isinstance(data, list):
        return data[0] if data else {}
    return data

def fill_activity_cell(cell, text):
    p = cell.paragraphs[0]
    p.text = ""
    parts = re.split(r"(\*[^*]+\*)", text)
    for part in parts:
        if part.startswith("*") and part.endswith("*") and len(part) > 2:
            run = p.add_run(part[1:-1])
            run.italic = True
        else:
            p.add_run(part)

def save_outputs(grouped_data, skipped_files, custom_audit_prompt=""):
    os.makedirs("output", exist_ok=True)

    template_path = "templates/report_template.docx"
    if not os.path.exists(template_path) and os.path.exists(".github/templates/report_template.docx"):
        template_path = ".github/templates/report_template.docx"

    doc = Document(template_path)
    table = doc.tables[0]

    md_lines = [
        "| № | П.І.Б., посада | Підвищення кваліфікації | Місце | Дата/тривалість | Кредити ЄКТС |",
        "|---|---|---|---|---|---|",
    ]

    for idx, (staff_name, items) in enumerate(grouped_data.items(), start=1):
        start_row_idx = len(table.rows)
        for item in items:
            row = table.add_row()
            act = item.get("activity_and_doc", "")
            loc = item.get("location", "")
            dur = item.get("date_and_duration", "")
            cred = item.get("credits", "")

            fill_activity_cell(row.cells[2], act)
            row.cells[3].text = loc
            row.cells[4].text = dur
            row.cells[5].text = cred
            md_lines.append(f"| {idx} | {staff_name} | {act} | {loc} | {dur} | {cred} |")

        end_row_idx = len(table.rows) - 1
        table.cell(start_row_idx, 0).text = str(idx)
        table.cell(start_row_idx, 1).text = staff_name

        if end_row_idx > start_row_idx:
            table.cell(start_row_idx, 0).merge(table.cell(end_row_idx, 0))
            table.cell(start_row_idx, 1).merge(table.cell(end_row_idx, 1))

    doc.save("output/report.docx")
    markdown_table = "\n".join(md_lines)
    with open("output/report.md", "w", encoding="utf-8") as f:
        f.write(markdown_table)

    if skipped_files:
        with open("output/skipped_files.txt", "w", encoding="utf-8") as f:
            f.write("Файли, які не вдалося обробити автоматично:\n" + "\n".join(skipped_files))

    if custom_audit_prompt.strip():
        audit_text = call_gemini(
            system_prompt="Ти — методист кафедри. Проаналізуй згенеровану таблицю підвищення кваліфікації за запитом користувача.",
            user_text=f"Запит: {custom_audit_prompt}\n\nТаблиця:\n{markdown_table}",
            temperature=0.2,
            json_mode=False,
        )
        with open("output/audit_report.txt", "w", encoding="utf-8") as f:
            f.write(audit_text)

def main():
    root_id = os.environ["ROOT_FOLDER_ID"].strip()
    year_folder = os.environ.get("YEAR_FOLDER", "").strip()
    date_from = os.environ["DATE_FROM"].strip()
    date_to = os.environ["DATE_TO"].strip()
    staff_filter = os.environ.get("STAFF_FILTER", "").strip()
    custom_audit_prompt = os.environ.get("CUSTOM_AUDIT_PROMPT", "").strip()

    print(f"Пошук у папці ID: {root_id}, підпапка: '{year_folder or 'усі'}', викладач: '{staff_filter or 'усі'}'")
    grouped_results = defaultdict(list)
    skipped_files = []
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
                        msg = f"{s_folder['name']} / {file['name']} (непідтримуваний формат: {file['mimeType']})"
                        print(f"      Пропускаю: {msg}")
                        skipped_files.append(msg)
                        continue

                    parsed = parse_certificate(img_b64, img_mime, raw_text, s_folder["name"])
                    grouped_results[parsed["matched_staff"]].append(parsed)
                except Exception as e:
                    msg = f"{s_folder['name']} / {file['name']} -> {e}"
                    print(f"      ПОМИЛКА на файлі (пропускаю, йду далі): {msg}")
                    skipped_files.append(msg)

                time.sleep(3.5)

    save_outputs(grouped_results, skipped_files, custom_audit_prompt)
    print("Готово! Файли збережено в папку output/")

if __name__ == "__main__":
    main()
