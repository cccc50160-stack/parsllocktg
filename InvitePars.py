import asyncio
import os
import time
import json
from argparse import ArgumentParser
from telethon import TelegramClient
from telethon.errors import SessionPasswordNeededError
import openpyxl
import re

# ------------------- Настройки -------------------
DEFAULT_API_ID = 27476607
DEFAULT_API_HASH = "6b5650ab4f03adbb2072db0e2e514ad6"
DEFAULT_SESSION = 'parser_session'
LAST_FOLDER_FILE = 'last_folder.json'  # файл для хранения любимой папки

# ------------------- Сбор авторов с прогрессом и checkpoint -------------------
async def collect_authors_to_xlsx_progress(client, target, xlsx_path, checkpoint_path, batch_size=200):
    """
    Сбор уникальных авторов сообщений группы с прогрессом.
    Использует checkpoint для пропуска уже обработанных сообщений.
    """
    # -------------------- загрузка checkpoint --------------------
    if os.path.exists(checkpoint_path):
        with open(checkpoint_path, 'r', encoding='utf-8') as f:
            processed_msg_ids = set(json.load(f))
        print(f"[info] Загружено {len(processed_msg_ids)} уже обработанных сообщений")
    else:
        processed_msg_ids = set()

    # -------------------- загрузка XLSX --------------------
    if os.path.exists(xlsx_path):
        wb = openpyxl.load_workbook(xlsx_path)
        ws = wb.active
        seen_ids = set(row[0] for row in ws.iter_rows(min_row=2, values_only=True))
        print(f"[info] Загружено {len(seen_ids)} существующих авторов")
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Authors"
        ws.append(['id','username','first_name','last_name','is_bot'])
        seen_ids = set()
        wb.save(xlsx_path)
        print(f"[info] Новый файл создан: {xlsx_path}")

    buffer_rows = []
    total_new_authors = 0
    total_processed_messages = 0

    async for message in client.iter_messages(target):
        total_processed_messages += 1
        if message.id in processed_msg_ids:
            continue
        processed_msg_ids.add(message.id)

        user = message.sender
        if user and user.id not in seen_ids:
            seen_ids.add(user.id)
            buffer_rows.append([
                user.id,
                user.username or '',
                user.first_name or '',
                user.last_name or '',
                bool(user.bot)
            ])
            total_new_authors += 1

            if len(buffer_rows) >= batch_size:
                for row in buffer_rows:
                    ws.append(row)
                wb.save(xlsx_path)
                buffer_rows = []

        # прогресс каждые 50 сообщений
        if total_processed_messages % 50 == 0:
            print(f"[progress] Обработано {total_processed_messages} сообщений, новых авторов: {total_new_authors}")

    # сохраняем остаток
    if buffer_rows:
        for row in buffer_rows:
            ws.append(row)

    # автоширина столбцов
    for col in ws.columns:
        max_length = 0
        col_letter = col[0].column_letter
        for cell in col:
            try:
                value = str(cell.value)
                if len(value) > max_length:
                    max_length = len(value)
            except:
                pass
        ws.column_dimensions[col_letter].width = max_length + 2

    wb.save(xlsx_path)

    # сохраняем checkpoint
    with open(checkpoint_path, 'w', encoding='utf-8') as f:
        json.dump(list(processed_msg_ids), f)

    print(f"[done] Сбор завершен. Новых авторов: {total_new_authors}")
    print(f"[done] Файл сохранён: {xlsx_path}")

# ------------------- Аргументы и папка -------------------
def parse_args():
    p = ArgumentParser(description="Сбор уникальных авторов сообщений группы в XLSX с прогрессом и любимой папкой")
    p.add_argument('--api_id', type=int, default=DEFAULT_API_ID)
    p.add_argument('--api_hash', default=DEFAULT_API_HASH)
    p.add_argument('--session', default=DEFAULT_SESSION)
    p.add_argument('--link', default=None)
    p.add_argument('--batch', type=int, default=200)
    return p.parse_args()

def ensure_dir(p):
    if not os.path.exists(p):
        os.makedirs(p, exist_ok=True)

def get_default_folder():
    if os.path.exists(LAST_FOLDER_FILE):
        try:
            with open(LAST_FOLDER_FILE, 'r', encoding='utf-8') as f:
                data = json.load(f)
            return data.get('last_folder', './out')
        except:
            return './out'
    return './out'

def save_last_folder(path):
    with open(LAST_FOLDER_FILE, 'w', encoding='utf-8') as f:
        json.dump({'last_folder': path}, f)

def prompt_folder():
    default_folder = get_default_folder()
    folder = input(f"Путь к папке для сохранения (ENTER для последней '{default_folder}'): ").strip()
    if not folder:
        folder = default_folder
    ensure_dir(folder)
    save_last_folder(folder)
    return folder

def prompt_if_missing(args):
    if not args.link:
        args.link = input("Вставь ссылку-приглашение / @username / id группы: ").strip()

# ------------------- Основной сбор -------------------
async def run_collection(session, api_id, api_hash, link, out_dir, batch_size=200):
    client = TelegramClient(session, api_id, api_hash)
    await client.connect()

    if not await client.is_user_authorized():
        phone = input("Введите телефон (или bot token): ")
        try:
            await client.send_code_request(phone)
            code = input("Введите код из Telegram: ")
            try:
                await client.sign_in(phone, code)
            except SessionPasswordNeededError:
                password = input("Введите облачный пароль Telegram: ")
                await client.sign_in(password=password)
        except Exception as e:
            print(f"[Error] Авторизация не удалась: {e}")
            return

    me = await client.get_me()
    print(f"[auth] Авторизованы как: {me.username or me.id}")

    # Получение названия группы
    try:
        entity = await client.get_entity(link)
        group_name = re.sub(r'[^0-9A-Za-zА-Яа-я_ ]', '', getattr(entity, 'title', 'group'))
        if not group_name:
            group_name = f"group_{int(time.time())}"
    except:
        group_name = f"group_{int(time.time())}"

    xlsx_path = os.path.join(out_dir, f"{group_name}.xlsx")
    checkpoint_path = os.path.join(out_dir, f"{group_name}_checkpoint.json")
    await collect_authors_to_xlsx_progress(client, link, xlsx_path, checkpoint_path, batch_size=batch_size)
    await client.disconnect()

# ------------------- Главная функция -------------------
async def main():
    args = parse_args()
    prompt_if_missing(args)
    out_dir = prompt_folder()

    if not args.api_id or not args.api_hash:
        raise SystemExit("Не указан api_id / api_hash!")

    await run_collection(args.session, args.api_id, args.api_hash, args.link, out_dir, batch_size=args.batch)

if __name__ == '__main__':
    asyncio.run(main())
