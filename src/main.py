import os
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

# 2. Ендпоінт GitHub Models
MODELS_CHAT_URL = "".join(["https://", "models.", "github", ".ai/inference/chat/completions"])

# 3. Завантаження промпту та довідника кафедри
with open(".github/prompts/parse-cert.prompt.yml", "r", encoding="utf-8") as f:
    prompt_config = yaml.safe_load(f)

with open("staff.json", "r", encoding="utf-8") as f:
    staff_list_text = "\n".join(json.load(f))


def call_github_model(messages, model_name, temperature=0.1, json_mode=False):
    headers = {
        "Content-Type": "application/json",
        "Accept": "application/vnd.github+json",
        "Authorization": f"Bearer {os.environ['GITHUB_TOKEN']}",
    }
    payload = {
        "model": model_name,
        "temperature": temperature,
        "messages": messages,
    }
    if json_mode:
        payload["response_format"] = {"type": "json_object"}

    resp = requests.post(MODELS_CHAT_URL, json=payload, headers=headers, timeout=90)
    if not resp.ok:
        raise RuntimeError(f"Помилка GitHub Models ({resp.status_code}): {resp.text}")

    data = resp.json()
    return data["choices"][0]["message"]["content"]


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


def file_to_base64_url(file_id, mime_type):
    request = drive_service.files().get_media(fileId=file_id, supportsAllDrives=True)
    fh = io.BytesIO()
    downloader = MediaIoBaseDownload(fh, request)
    done = False
    while not done:
        _, done = downloader.next_chunk()
    file_bytes = fh.getvalue()

    if mime_type == "application/pdf":
        doc = fitz.open(stream=file_bytes, filetype="pdf")
        pix = doc[0].get_pixmap(dpi=150)
        img_bytes = pix.tobytes("png")
        out_mime = "image/png"
    else:
        img_bytes = file_bytes
        out_mime = mime_type if mime_type.startswith("image/") else "image/jpeg"

    b64 = base64.b64encode(img_bytes).decode("utf-8")
    return f"data:{out_mime};base64,{b64}"


def parse_certificate(image_data_url, folder_hint):
    sys_prompt = (
        prompt_config["messages"][0]["content"]
        .replace("{{folder_hint}}", folder_hint)
        .replace("{{staff_list}}", staff_list_text)
    )
    messages = [
        {"role": "system", "content": sys_prompt},
        {
            "role": "user",
            "content": [
                {"type": "text", "text": "Витягни дані з документа."},
                {"type": "image_url", "image_url": {"url": image_data_url}},
            ],
        },
    ]
    raw_content = call_github_model(
        messages=messages,
        model_name=prompt_config["model"],
        temperature=0.1,
        json_mode=True,
    )
    clean_json = raw_content.strip().removeprefix("```json").removesuffix("```").strip()
    return json.loads(clean_json)


def save_outputs(grouped_data, custom_audit_prompt=""):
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

            row.cells[2].text = act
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

    if custom_audit_prompt.strip():
        audit_text = call_github_model(
            messages=[
                {
                    "role": "system",
                    "content": "Ти — методист кафедри. Проаналізуй згенеровану таблицю підвищення кваліфікації за запитом користувача.",
                },
                {
                    "role": "user",
                    "content": f"Запит: {custom_audit_prompt}\n\nТаблиця:\n{markdown_table}",
                },
            ],
            model_name="openai/gpt-4o",
            temperature=0.2,
            json_mode=False,
        )
        with open("output/audit_report.txt", "w", encoding="utf-8") as f:
            f.write(audit_text)


def main():
    root_id = os.environ["ROOT_FOLDER_ID"].strip()
    date_from = os.environ["DATE_FROM"].strip()
    date_to = os.environ["DATE_TO"].strip()
    staff_filter = os.environ.get("STAFF_FILTER", "").strip()
    custom_audit_prompt = os.environ.get("CUSTOM_AUDIT_PROMPT", "").strip()

    print(f"Пошук у папці ID: {root_id}, фільтр: '{staff_filter}'")
    grouped_results = defaultdict(list)
    staff_folders = get_subfolders(root_id, name_contains=staff_filter or None)
    print(f"Знайдено папок викладачів: {len(staff_folders)}")

    for s_folder in staff_folders:
        print(f"Перевірка папки: {s_folder['name']}")
        year_folders = get_subfolders(s_folder["id"])
        for y_folder in year_folders:
            files = get_files_in_period(y_folder["id"], date_from, date_to)
            print(f"  У папці '{y_folder['name']}' знайдено файлів: {len(files)}")
            for file in files:
                print(f"    Обробка: {file['name']}")
                img_url = file_to_base64_url(file["id"], file["mimeType"])
                parsed = parse_certificate(img_url, s_folder["name"])
                grouped_results[parsed["matched_staff"]].append(parsed)
                time.sleep(1.5)

    save_outputs(grouped_results, custom_audit_prompt)
    print("Готово! Файли збережено в папку output/")


if __name__ == "__main__":
    main()
