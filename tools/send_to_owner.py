"""Переслать розыгрыш из запаса владельцу (@GalArt_Off) в личку Dolli.

Запуск: python tools/send_to_owner.py https://t.me/канал/ID [--state .state/posted.json]
Канал берём из учёта (id + access_hash), владельца — из диалогов Dolli: поиск по имени не тратим.
Заодно печатаем, что Telegram говорит о канале (закрыт, ограничен, удалён).
"""
from __future__ import annotations

import argparse
import asyncio
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from telethon import errors, types  # noqa: E402

from tg_giveaway_finder import make_client  # noqa: E402

OWNER = "galart_off"


def find_entry(state: dict, link: str) -> dict | None:
    link = link.strip().rstrip("/").replace("http://", "https://")
    for name in ("queue", "backup", "over_cap"):
        for e in state.get(name) or []:
            if e.get("link", "").rstrip("/") == link:
                return e
    for e in (state.get("scheduled") or {}).values():
        if isinstance(e, dict) and e.get("link", "").rstrip("/") == link:
            return e
    return None


async def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("link")
    ap.add_argument("--state", default=".state/posted.json")
    args = ap.parse_args()

    st = json.loads(Path(args.state).read_text(encoding="utf-8")) if Path(args.state).is_file() else {}
    entry = find_entry(st, args.link)
    client = make_client()
    await client.connect()
    if not await client.is_user_authorized():
        print("Сессия Dolli не авторизована")
        return 1
    owner = None
    async for d in client.iter_dialogs(limit=300):
        if isinstance(d.entity, types.User) and (d.entity.username or "").lower() == OWNER:
            owner = d.entity
            break
    if owner is None:
        print("Владельца нет в диалогах Dolli — по имени не ищу")
        return 1

    if entry:
        peer = types.InputPeerChannel(entry["channel_id"], entry["access_hash"])
        msg_id = entry["msg_id"]
        print(f"В учёте: {entry.get('prize')} | до {entry.get('until')} | канал {entry['channel_id']}")
    else:
        # нет в учёте — открываем по имени (1 поиск)
        uname, mid = args.link.rstrip("/").split("/")[-2:]
        print(f"В учёте нет — ищу @{uname} по имени")
        try:
            peer = await client.get_input_entity(uname)
        except (errors.RPCError, ValueError) as ex:
            print(f"Канал @{uname} не открывается: {type(ex).__name__}: {ex}")
            return 1
        msg_id = int(mid)

    try:
        full = await client.get_entity(peer)
        print(f"Канал: {getattr(full, 'title', '?')} (@{getattr(full, 'username', None)}), "
              f"restricted={getattr(full, 'restricted', None)}, "
              f"restriction_reason={getattr(full, 'restriction_reason', None)}, "
              f"scam={getattr(full, 'scam', None)}, fake={getattr(full, 'fake', None)}")
    except errors.RPCError as ex:
        print(f"Канал не открывается: {type(ex).__name__}: {ex}")

    try:
        await client.forward_messages(owner, msg_id, from_peer=peer)
        print(f"✅ Переслано владельцу: {args.link}")
    except errors.RPCError as ex:
        print(f"Не удалось переслать: {type(ex).__name__}: {ex}")
        return 1
    finally:
        await client.disconnect()
    return 0


if __name__ == "__main__":
    sys.exit(asyncio.run(main()))
