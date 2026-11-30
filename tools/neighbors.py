"""Соседи каналов с розыгрышами (30.11 владелец: «мы не там ищем — каналов, которые сейчас делают розыгрыши,
нет в глобальном поиске»). Проверка 30.11: из 42 каналов с розыгрышами за день 34 нет в большой базе
(Common Crawl, GitHub, архив), 9 — вообще ни в одном списке.

Читаем веб-страницы t.me/s известных каналов с розыгрышами (без аккаунта) и собираем всё, на что они ссылаются:
@имена в тексте, ссылки t.me/…, «Forwarded from», t.me/boost/…. Это взаимный пиар, спонсоры, репосты — там и
сидят те, кто делает розыгрыши. Новые имена (которых нет ни в одном нашем списке) пишем в --out,
дальше задание neighbors.yml проверяет их на «Канал запустил розыгрыш» (tools/launch_scan.py).
"""
from __future__ import annotations

import argparse
import asyncio
import re
import sys
import time
from datetime import datetime, timedelta, timezone
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import tg_web_preview as wp  # noqa: E402

NAME = r"[A-Za-z][A-Za-z0-9_]{3,31}"
_LINK_RE = re.compile(rf'(?:https?://)?(?:t|telegram)\.me/(?:boost/|s/)?({NAME})(?![A-Za-z0-9_])', re.I)
_AT_RE = re.compile(rf'(?<![A-Za-z0-9_.@/])@({NAME})(?![A-Za-z0-9_.])')
_ID_RE = re.compile(r'data-post="[^"/]+/(\d+)"')
_DATE_RE = re.compile(r'<time datetime="([^"]+)"')
# пути t.me, которые не каналы
RESERVED = {
    "joinchat", "addstickers", "addemoji", "addtheme", "addlist", "share", "proxy", "socks", "login", "boost",
    "giftcode", "contact", "setlanguage", "invoice", "iv", "confirmphone", "bg", "addpremium", "premium",
    "telegram", "durov", "tgaGifts".lower(), "username", "channel", "channels", "admin", "support",
}


def mentions(html: str, own: str) -> set[str]:
    """Имена каналов, упомянутых на странице ленты (кроме самого канала и ботов)."""
    out: set[str] = set()
    for rx in (_LINK_RE, _AT_RE):
        for m in rx.finditer(html):
            n = m.group(1).lower()
            if n == own or n in RESERVED or n.endswith("bot") or "__" in n or n.endswith("_"):
                continue
            out.add(n)
    return out


def page_ids_dates(html: str) -> tuple[int | None, datetime | None]:
    ids = [int(x) for x in _ID_RE.findall(html)]
    dates = []
    for d in _DATE_RE.findall(html):
        try:
            dates.append(datetime.fromisoformat(d))
        except ValueError:
            pass
    return (min(ids) if ids else None), (min(dates) if dates else None)


def read_names(*files: str) -> list[str]:
    out = []
    for f in files:
        p = Path(f)
        if not p.is_file():
            continue
        for ln in p.read_text(encoding="utf-8").splitlines():
            n = ln.split("#", 1)[0].strip().split()
            if n:
                out.append(n[0].lstrip("@"))
    return out


async def collect(w: wp.WebPreview, seeds: list[str], since: datetime, pages: int, known: set[str]) -> dict[str, int]:
    """Новое имя → сколько каналов-семян на него ссылаются."""
    found: dict[str, set[str]] = {}

    async def one(name: str) -> None:
        own = name.lower()
        url = w.BASE + name
        for _ in range(pages):
            html = await w.fetch(url)
            if not html or "tgme_widget_message_wrap" not in html:
                return
            for n in mentions(html, own):
                if n not in known:
                    found.setdefault(n, set()).add(own)
            low, oldest = page_ids_dates(html)
            if low is None or low <= 1 or (oldest and oldest < since):
                return
            url = f"{w.BASE}{name}?before={low}"

    t0 = time.time()
    step = 200
    for i in range(0, len(seeds), step):
        await asyncio.gather(*(one(n) for n in seeds[i:i + step]))
        if (i // step) % 10 == 0:
            print(f"  семян {min(i + step, len(seeds))}/{len(seeds)}, новых имён {len(found)}, страниц {w.pages}, "
                  f"429: {w.limited}, {time.time() - t0:.0f} с", flush=True)
    return {n: len(s) for n, s in found.items()}


async def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--seeds", nargs="+", required=True, help="файлы с каналами-семенами")
    ap.add_argument("--known", nargs="*", default=[], help="файлы со всеми известными именами (их не выводим)")
    ap.add_argument("--days", type=int, default=30, help="насколько старые посты семян читать")
    ap.add_argument("--pages", type=int, default=5, help="страниц ленты на семя (~20 постов на страницу)")
    ap.add_argument("--shard", type=int, default=0)
    ap.add_argument("--shards", type=int, default=1)
    ap.add_argument("--parallel", type=int, default=8)
    ap.add_argument("--out", required=True, help="новые имена: @имя  # сколько семян ссылается")
    a = ap.parse_args()

    seen: set[str] = set()
    seeds = [n for n in read_names(*a.seeds) if not (n.lower() in seen or seen.add(n.lower()))]
    seeds = seeds[a.shard::a.shards]
    known = {n.lower() for n in read_names(*a.known)} | seen
    print(f"Семян {len(seeds)}, известных имён {len(known)}", flush=True)
    w = wp.WebPreview(parallel=a.parallel, max_limited=10 ** 9)
    since = datetime.now(timezone.utc) - timedelta(days=a.days)
    try:
        found = await collect(w, seeds, since, a.pages, known)
    finally:
        await w.close()
    rows = sorted(found.items(), key=lambda x: (-x[1], x[0]))
    Path(a.out).write_text("".join(f"@{n}  # {c}\n" for n, c in rows), encoding="utf-8")
    print(f"Итог: семян {len(seeds)}, страниц {w.pages}, новых имён {len(rows)} "
          f"(на 2+ семени: {sum(1 for _, c in rows if c >= 2)})")


if __name__ == "__main__":
    asyncio.run(main())
