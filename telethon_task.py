# telethon_task.py
# CLI-обёртка над парсером. Вызывается ботом как subprocess.
# В stdout печатает JSON: {"file": "<path>", "n": <unique_authors_total>}
# Требования: telethon, openpyxl, pandas (если используешь), python 3.9+

import asyncio
import os
import time
import json
import argparse
from telethon import TelegramClient
from telethon.errors import SessionPasswordNeededError
import openpyxl
import re

# ---------- Настройки по умолчанию (замени на свои или передавай аргументы) ----------
DEFAULT_API_ID = 27476607
DEFAULT_API_HASH = "6b5650ab4f03adbb2072db0e2e514ad6"
DEFAULT_SESSION = 'parser_session'
# -------------------------------------------------------------------------------------

async def collect_authors_to_xlsx_progress(client, target, xlsx_path, checkpoint_path, batch_size=200):
    """
    Взято и адаптировано из твоего кода.
    Возвращает количество новых уникальных авторов, и общее количество уникальных авторов в файле после обновления.
    """
    # checkpoint load
    if os.path.exists(checkpoint_path):
        with open(checkpoint_path, 'r', encoding='utf-8') as f:
            processed_msg_ids = set(json.load(f))
    else:
        processed_msg_ids = set()

    # load or create xlsx
    if os.path.exists(xlsx_path):
        wb = openpyxl.load_workbook(xlsx_path)
        ws = wb.active
        seen_ids = set(row[0] for row in ws.iter_rows(min_row=2, values_only=True))
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Authors"
        ws.append(['id','username','first_name','last_name','is_bot'])
        seen_ids = set()
        wb.save(xlsx_path)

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

        # occasional progress print to stdout/stderr for logs
        if total_processed_messages % 200 == 0:
            print(f"[progress] {total_processed_messages} messages processed, {total_new_authors} new authors", flush=True)

    # append rest and autosize
    if buffer_rows:
        for row in buffer_rows:
            ws.append(row)

    # auto width
    for col in ws.columns:
        max_length = 0
        col_letter = col[0].column_letter
        for cell in col:
            try:
                v = str(cell.value)
                if len(v) > max_length:
                    max_length = len(v)
            except:
                pass
        ws.column_dimensions[col_letter].width = max_length + 2

    wb.save(xlsx_path)

    # save checkpoint
    with open(checkpoint_path, 'w', encoding='utf-8') as f:
        json.dump(list(processed_msg_ids), f)

    # return total counts
    total_unique = len(seen_ids)
    return total_new_authors, total_unique

async def run_task(args):
    client = TelegramClient(args.session, args.api_id, args.api_hash)
    await client.connect()

    # auth if needed (interactive)
    if not await client.is_user_authorized():
        phone = args.phone or input("Phone (or bot token): ").strip()
        try:
            await client.send_code_request(phone)
            code = input("Code: ").strip()
            try:
                await client.sign_in(phone, code)
            except SessionPasswordNeededError:
                password = input("Cloud password: ").strip()
                await client.sign_in(password=password)
        except Exception as e:
            print(json.dumps({"error":"auth_failed","message":str(e)}))
            return 1

    # try get group title
    try:
        entity = await client.get_entity(args.link)
        group_name = re.sub(r'[^0-9A-Za-zА-Яа-я_ ]', '', getattr(entity, 'title', '') or '')
        if not group_name:
            group_name = f"group_{int(time.time())}"
    except Exception:
        group_name = f"group_{int(time.time())}"

    os.makedirs(args.out_dir, exist_ok=True)
    xlsx_path = os.path.join(args.out_dir, f"{group_name}.xlsx")
    checkpoint_path = os.path.join(args.out_dir, f"{group_name}_checkpoint.json")

    try:
        new_added, total_unique = await collect_authors_to_xlsx_progress(client, args.link, xlsx_path, checkpoint_path, batch_size=args.batch)
    except Exception as e:
        print(json.dumps({"error":"parse_failed","message":str(e)}))
        await client.disconnect()
        return 1

    await client.disconnect()

    result = {"file": xlsx_path, "new": new_added, "total": total_unique}
    print(json.dumps(result))
    return 0

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--link', required=True)
    parser.add_argument('--out_dir', required=True)
    parser.add_argument('--session', default=DEFAULT_SESSION)
    parser.add_argument('--api_id', type=int, default=DEFAULT_API_ID)
    parser.add_argument('--api_hash', default=DEFAULT_API_HASH)
    parser.add_argument('--batch', type=int, default=200)
    parser.add_argument('--phone', default=None, help='phone for interactive auth (optional)')
    args = parser.parse_args()

    code = asyncio.run(run_task(args))
    # exit code
    raise SystemExit(code)

if __name__ == "__main__":
    main()
