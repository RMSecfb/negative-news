"""Fill Title_ZH (Traditional Chinese title) for risk-relevant news.

Since the unified pipeline replaced the original crawler (2026-10-23) nothing translated English titles any
more, so Title_ZH stayed blank except for natively Chinese headlines. Translating every row (2,000-5,000 a
day) is wasteful, so only rows that carry a risk event code are translated; irrelevant rows stay blank.
Translation failures never block a run: the row simply stays blank and is picked up next time.
"""
from __future__ import annotations
import argparse
import os
import re
import sys
import time
from datetime import date
from pathlib import Path
import pandas as pd
import requests
from .records import csv_frame, excel_bytes
from .repository import LocalRepository, read_json

SKIP_CODES = {'', 'NOT_RELEVANT', 'NON_CORE_SOURCE', 'UNKNOWN'}
SEPARATOR = '<<<NEWS_SPLIT>>>'
ENDPOINT = 'https://translate.googleapis.com/translate_a/single'


def needs_translation(row) -> bool:
    return (str(row.get('Event_Code', '') or '').strip() not in SKIP_CODES
            and not str(row.get('Title_ZH', '') or '').strip()
            and bool(str(row.get('Title', '') or '').strip()))


def _translate(text: str) -> str:
    params = {'client': 'gtx', 'sl': 'auto', 'tl': 'zh-TW', 'dt': 't', 'q': text}
    for attempt in range(3):
        try:
            if len(text) > 700:
                response = requests.post(ENDPOINT, data=params, headers={'User-Agent': 'Mozilla/5.0'}, timeout=(5, 20))
            else:
                response = requests.get(ENDPOINT, params=params, headers={'User-Agent': 'Mozilla/5.0'}, timeout=(5, 15))
            response.raise_for_status()
            translated = ''.join(str(part[0]) for part in response.json()[0] if part and part[0]).strip()
            if translated:
                return translated
        except Exception:
            pass
        time.sleep(1 + attempt)
    return ''


def translate_titles(titles: list[str]) -> list[str]:
    """Batch with a separator; when a batch comes back misaligned, split it and retry (down to single titles)."""
    if not titles:
        return []
    if len(titles) == 1:
        return [_translate(titles[0])]
    joined = _translate(f'\n{SEPARATOR}\n'.join(titles))
    parts = [p.strip() for p in joined.split(SEPARATOR)] if joined else []
    if len(parts) == len(titles) and all(parts):
        return parts
    middle = len(titles) // 2
    return translate_titles(titles[:middle]) + translate_titles(titles[middle:])


def _batches(titles: list[str], max_items=40, max_chars=4500):
    batch, size = [], 0
    for title in titles:
        extra = len(title) + len(SEPARATOR) + 2
        if batch and (len(batch) >= max_items or size + extra > max_chars):
            yield batch
            batch, size = [], 0
        batch.append(title)
        size += extra
    if batch:
        yield batch


def _key(title: str) -> str:
    return re.sub(r'\s+', ' ', str(title or '')).strip().casefold()


def fill_title_zh(frame: pd.DataFrame, translator=translate_titles, limit: int = 3000):
    """Return (frame, filled_count). Only blank Title_ZH of risk-coded rows is written; nothing else changes."""
    if frame is None or frame.empty or 'Title' not in frame:
        return frame, 0
    if 'Title_ZH' not in frame:
        frame = frame.copy()
        frame['Title_ZH'] = ''
    mask = frame.apply(needs_translation, axis=1)
    if not mask.any():
        return frame, 0
    unique = list(dict.fromkeys(str(t).strip() for t in frame.loc[mask, 'Title']))[:limit]
    translated: dict[str, str] = {}
    for batch in _batches(unique):
        for title, zh in zip(batch, translator(batch)):
            if zh and zh != title:
                translated[_key(title)] = zh
    if not translated:
        return frame, 0
    frame = frame.copy()
    filled = 0
    for index in frame.index[mask]:
        zh = translated.get(_key(frame.at[index, 'Title']))
        if zh:
            frame.at[index, 'Title_ZH'] = zh
            filled += 1
    return frame, filled


def backfill(repository, since: str, until: str | None = None, translator=translate_titles):
    """One transaction: fill Title_ZH for every news_daily file in [since, until]."""
    def build(read, revision):
        files, total = {}, 0
        runs = read_json(read('news_runs/index.json'), {'runs': []})['runs']
        for path in sorted(p for p in repository.list('news_daily/') if p.endswith('.csv')):
            day = Path(path).stem
            if day < since or (until and day > until):
                continue
            frame = csv_frame(read(path))
            frame, filled = fill_title_zh(frame, translator)
            if filled:
                files[f'news_daily/{day}.csv'] = frame.to_csv(index=False).encode('utf-8-sig')
                files[f'news_daily/{day}.xlsx'] = excel_bytes(frame, runs)
                total += filled
                print(f'{day}: 補 {filled} 筆', flush=True)
        return files, total
    return repository.transaction(build, f'補翻譯 Title_ZH：{since} 起')


def main(argv=None):
    parser = argparse.ArgumentParser(description='補齊 news_daily 風險新聞的 Title_ZH（中文標題）')
    parser.add_argument('--root', default='.')
    parser.add_argument('--since', default='2026-10-23')
    parser.add_argument('--until')
    parser.add_argument('--dry-run', action='store_true', help='只統計待翻譯筆數，不呼叫翻譯、不寫入')
    args = parser.parse_args(argv)
    date.fromisoformat(args.since)
    repository = LocalRepository(Path(args.root).resolve())
    if args.dry_run:
        total = 0
        for path in sorted(p for p in repository.list('news_daily/') if p.endswith('.csv')):
            day = Path(path).stem
            if day < args.since or (args.until and day > args.until):
                continue
            frame = csv_frame(repository.read(path))
            count = int(frame.apply(needs_translation, axis=1).sum()) if not frame.empty else 0
            total += count
        print(f'待翻譯 {total} 筆')
        return 0
    total = backfill(repository, args.since, args.until)
    print(f'共補 {total} 筆')
    return 0


if __name__ == '__main__':
    sys.exit(main())
