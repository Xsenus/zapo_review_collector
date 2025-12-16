#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Zapo reviews collector (Otzovik / Yandex Reviews / Yandex Maps / 2GIS / Zoon / T-Bank).

Stores in SQLite:
- text
- source
- source_url
- review_url (if available)
- published_at (if available)
- created_at
- number_9 (first standalone 9-digit number token, if present; empty string if absent)
- numbers_9 (all standalone 9-digit number tokens, comma-separated; empty string if absent)
- numbers_3_9 (all standalone 3..9 digit number tokens, comma-separated; empty string if absent)

Filters: saves ONLY reviews where text contains a standalone integer token of 3..9 digits.

Exports (optional):
- JSON / XLSX for all DB rows
- JSON / XLSX ONLY for rows containing a 9-digit standalone number token

IMPORTANT:
- Respect each site's Terms of Service and robots.txt.
- Do not attempt to bypass captchas / access controls.
"""

from __future__ import annotations

import argparse
import ast
import hashlib
import html as html_lib
import json
import logging
import os
import re
import sqlite3
import sys
import time
from dataclasses import dataclass
from datetime import datetime, timezone
from typing import Any, Dict, Iterable, List, Optional, Tuple

import requests
from bs4 import BeautifulSoup
from requests.exceptions import SSLError as RequestsSSLError

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter


# ---------- Filtering requirement ----------
# "целое число (от 3 до 9 символов)" -> 3..9 digits, standalone token.
NUM_RE = re.compile(r"(?<!\d)\d{3,9}(?!\d)")
NUM9_RE = re.compile(r"(?<!\d)\d{9}(?!\d)")
LETTER_RE = re.compile(r"[A-Za-zА-Яа-яЁё]")


# ---------- Common helpers ----------

def utc_now_iso() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat()

def normalize_text(text: str) -> str:
    text = html_lib.unescape(text or "")
    text = re.sub(r"\s+", " ", text).strip()
    return text

def has_required_number(text: str) -> bool:
    return bool(NUM_RE.search(text or ""))

def sha256_hex(s: str) -> str:
    return hashlib.sha256(s.encode("utf-8")).hexdigest()

def safe_preview(s: str, n: int = 140) -> str:
    s = normalize_text(s)
    return s if len(s) <= n else (s[: n - 1] + "…")

def make_soup(html_text: str) -> BeautifulSoup:
    try:
        return BeautifulSoup(html_text, "lxml")
    except Exception:
        return BeautifulSoup(html_text, "html.parser")

def is_valid_review_text_for_yandex_maps(text: str) -> bool:
    """
    Anti-noise guard for Yandex Maps:
    prevents UI fragments like "Отзывы164", "182" from being stored.
    """
    t = normalize_text(text)
    if len(t) < 20:
        return False
    if not LETTER_RE.search(t):
        return False
    return True

def run_async(coro):
    """
    Safe asyncio runner for CLI scripts.
    """
    import asyncio
    try:
        loop = asyncio.get_running_loop()
    except RuntimeError:
        loop = None

    if loop and loop.is_running():
        new_loop = asyncio.new_event_loop()
        try:
            return new_loop.run_until_complete(coro)
        finally:
            new_loop.close()
    return asyncio.run(coro)

def extract_numbers_3_9(text: str) -> List[str]:
    return NUM_RE.findall(text or "")

def extract_numbers_9(text: str) -> List[str]:
    return NUM9_RE.findall(text or "")

def first_number_9(text: str) -> Optional[str]:
    m = NUM9_RE.search(text or "")
    return m.group(0) if m else None

def to_csv(nums: List[str]) -> str:
    return ",".join(nums) if nums else ""

def derive_9digits_path(path: str) -> str:
    root, ext = os.path.splitext(path)
    if not ext:
        ext = ".json"
    return f"{root}_9digits{ext}"


# ---------- Data model ----------

@dataclass(frozen=True)
class Review:
    source: str
    source_url: str
    text: str
    review_url: Optional[str] = None
    published_at: Optional[str] = None


# ---------- Database ----------

class ReviewDB:
    def __init__(self, db_path: str, logger: logging.Logger):
        self.db_path = db_path
        self.logger = logger
        self.conn = sqlite3.connect(db_path, timeout=30.0)
        self.conn.execute("PRAGMA journal_mode=WAL;")
        self.conn.execute("PRAGMA synchronous=NORMAL;")
        self.conn.execute("PRAGMA busy_timeout=30000;")
        self._init_schema()
        self._backfill_numbers_if_missing()

    def close(self) -> None:
        self.conn.close()

    def _columns(self) -> List[str]:
        rows = self.conn.execute("PRAGMA table_info(reviews);").fetchall()
        return [r[1] for r in rows]  # name

    def _ensure_column(self, col: str, coltype: str) -> None:
        cols = self._columns()
        if col in cols:
            return
        self.logger.info("[db] migrate add column: %s %s", col, coltype)
        self.conn.execute(f"ALTER TABLE reviews ADD COLUMN {col} {coltype};")
        self.conn.commit()

    def _init_schema(self) -> None:
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS reviews (
                id            INTEGER PRIMARY KEY AUTOINCREMENT,
                source        TEXT NOT NULL,
                source_url    TEXT NOT NULL,
                review_url    TEXT,
                published_at  TEXT,
                text          TEXT NOT NULL,
                text_hash     TEXT NOT NULL UNIQUE,
                created_at    TEXT NOT NULL
            );
            """
        )
        self.conn.execute("CREATE INDEX IF NOT EXISTS idx_reviews_source ON reviews(source);")
        self.conn.execute("CREATE INDEX IF NOT EXISTS idx_reviews_published_at ON reviews(published_at);")
        self.conn.execute("CREATE INDEX IF NOT EXISTS idx_reviews_review_url ON reviews(review_url);")
        self.conn.commit()

        # New columns for extracted numbers (safe migration)
        self._ensure_column("number_9", "TEXT")
        self._ensure_column("numbers_9", "TEXT")
        self._ensure_column("numbers_3_9", "TEXT")

        self.conn.execute("CREATE INDEX IF NOT EXISTS idx_reviews_number_9 ON reviews(number_9);")
        self.conn.commit()

    def _backfill_numbers_if_missing(self, batch_size: int = 500, max_loops: int = 200_000) -> None:
        """
        Backfill number columns for existing rows inserted before these fields existed.

        FIX:
        - No recursion (prevents RecursionError).
        - number_9 / numbers_9 / numbers_3_9 are always stored as TEXT ('' if absent),
          otherwise rows with no 9-digit numbers would keep number_9 = NULL forever.
        - Includes "stuck" protection (no progress).
        """
        cols = set(self._columns())
        if not {"number_9", "numbers_9", "numbers_3_9"}.issubset(cols):
            return

        cur = self.conn.cursor()

        def missing_count() -> int:
            row = self.conn.execute(
                """
                SELECT COUNT(*)
                FROM reviews
                WHERE number_9 IS NULL OR numbers_9 IS NULL OR numbers_3_9 IS NULL
                """
            ).fetchone()
            return int(row[0] or 0)

        prev_missing = missing_count()
        if prev_missing == 0:
            return

        loops = 0
        while True:
            loops += 1
            if loops > max_loops:
                raise RuntimeError(f"[db] backfill aborted: exceeded max_loops={max_loops}, still missing={prev_missing}")

            cur.execute(
                """
                SELECT id, text
                FROM reviews
                WHERE number_9 IS NULL OR numbers_9 IS NULL OR numbers_3_9 IS NULL
                ORDER BY id
                LIMIT ?;
                """,
                (batch_size,),
            )
            rows = cur.fetchall()
            if not rows:
                return

            self.logger.info("[db] backfill numbers: rows=%s", len(rows))

            updates: List[Tuple[str, str, str, int]] = []
            for rid, text in rows:
                text_n = normalize_text(text or "")
                n9 = first_number_9(text_n) or ""           # IMPORTANT: store '' instead of NULL
                n9_all = extract_numbers_9(text_n)
                n3_9_all = extract_numbers_3_9(text_n)
                updates.append((n9, to_csv(n9_all), to_csv(n3_9_all), rid))

            cur.executemany(
                """
                UPDATE reviews
                SET number_9 = ?, numbers_9 = ?, numbers_3_9 = ?
                WHERE id = ?;
                """,
                updates,
            )
            self.conn.commit()

            now_missing = missing_count()
            if now_missing == 0:
                return

            # Stuck protection: if no progress, fail loudly instead of looping forever.
            if now_missing >= prev_missing:
                raise RuntimeError(
                    "[db] backfill stuck (no progress). "
                    f"missing_prev={prev_missing}, missing_now={now_missing}. "
                    "Проверьте БД/схему и что обновления применяются."
                )
            prev_missing = now_missing

    def make_hash(self, r: Review) -> str:
        base = "|".join([r.source, r.review_url or "", r.published_at or "", normalize_text(r.text)])
        return sha256_hex(base)

    def insert(self, r: Review, log_each: bool = True) -> Tuple[bool, Optional[int]]:
        th = self.make_hash(r)

        text_n = normalize_text(r.text)
        n9 = first_number_9(text_n) or ""   # IMPORTANT: do not store NULL
        n9_all = extract_numbers_9(text_n)
        n3_9_all = extract_numbers_3_9(text_n)

        cur = self.conn.cursor()
        cur.execute(
            """
            INSERT OR IGNORE INTO reviews(
                source, source_url, review_url, published_at, text, text_hash, created_at,
                number_9, numbers_9, numbers_3_9
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                r.source, r.source_url, r.review_url, r.published_at, r.text, th, utc_now_iso(),
                n9, to_csv(n9_all), to_csv(n3_9_all),
            ),
        )
        self.conn.commit()
        inserted = cur.rowcount == 1
        rowid = cur.lastrowid if inserted else None

        if log_each:
            if inserted:
                self.logger.info(
                    "DB INSERT id=%s source=%s date=%s link=%s num9=%s text=%s",
                    rowid, r.source, r.published_at or "-", r.review_url or "-", (n9 or "-"), safe_preview(r.text)
                )
            else:
                self.logger.debug(
                    "DB SKIP-DUP source=%s date=%s link=%s num9=%s text=%s",
                    r.source, r.published_at or "-", r.review_url or "-", (n9 or "-"), safe_preview(r.text)
                )

        return inserted, rowid

    def count_total(self) -> int:
        return int(self.conn.execute("SELECT COUNT(*) FROM reviews;").fetchone()[0])

    def count_by_source(self) -> List[Tuple[str, int]]:
        rows = self.conn.execute(
            "SELECT source, COUNT(*) FROM reviews GROUP BY source ORDER BY COUNT(*) DESC;"
        ).fetchall()
        return [(r[0], int(r[1])) for r in rows]

    def has_review_url(self, review_url: str) -> bool:
        if not review_url:
            return False
        row = self.conn.execute(
            "SELECT 1 FROM reviews WHERE review_url = ? LIMIT 1;", (review_url,)
        ).fetchone()
        return row is not None

    def iter_all_rows(
        self,
        sources: Optional[List[str]] = None,
        only_9digits: bool = False,
    ) -> Iterable[Dict[str, Any]]:
        cols = "id, source, source_url, review_url, published_at, text, created_at, number_9, numbers_9, numbers_3_9"
        where: List[str] = []
        params: List[Any] = []

        if sources:
            placeholders = ",".join(["?"] * len(sources))
            where.append(f"source IN ({placeholders})")
            params.extend(sources)

        if only_9digits:
            # number_9 is the first 9-digit token; numbers_9 may contain more.
            where.append("(number_9 IS NOT NULL AND number_9 != '')")

        where_sql = (" WHERE " + " AND ".join(where)) if where else ""
        sql = f"SELECT {cols} FROM reviews{where_sql} ORDER BY id;"
        cur = self.conn.execute(sql, tuple(params))

        for (rid, source, source_url, review_url, published_at, text, created_at, number_9, numbers_9, numbers_3_9) in cur:
            # Safety: if some rows exist without backfill (shouldn't), compute on the fly.
            text_n = normalize_text(text or "")
            if numbers_3_9 is None or numbers_9 is None or number_9 is None:
                n9 = first_number_9(text_n) or ""
                n9_all = extract_numbers_9(text_n)
                n3_9_all = extract_numbers_3_9(text_n)
                number_9 = number_9 if number_9 is not None else n9
                numbers_9 = numbers_9 if numbers_9 is not None else to_csv(n9_all)
                numbers_3_9 = numbers_3_9 if numbers_3_9 is not None else to_csv(n3_9_all)

            yield {
                "id": rid,
                "source": source,
                "source_url": source_url,
                "review_url": review_url,
                "published_at": published_at,
                "text": text,
                "created_at": created_at,
                "number_9": number_9 or "",
                "numbers_9": numbers_9 or "",
                "numbers_3_9": numbers_3_9 or "",
            }


# ---------- HTTP ----------

def make_session() -> requests.Session:
    s = requests.Session()
    s.headers.update({
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/120.0.0.0 Safari/537.36"
        ),
        "Accept-Language": "ru,en;q=0.9",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Connection": "keep-alive",
    })
    return s

def fetch_html(session: requests.Session, url: str, timeout: int, logger: logging.Logger) -> str:
    logger.debug("HTTP GET %s", url)
    t0 = time.time()
    resp = session.get(url, timeout=timeout)
    dt = time.time() - t0
    logger.debug("HTTP %s -> %s bytes=%s time=%.2fs", url, resp.status_code, len(resp.content), dt)
    resp.raise_for_status()
    resp.encoding = resp.apparent_encoding or resp.encoding
    return resp.text


# ---------- Playwright helper (HTML fetch fallback) ----------

async def fetch_html_playwright(logger: logging.Logger, url: str, timeout_ms: int = 120_000) -> str:
    from playwright.async_api import async_playwright

    logger.info("[playwright] fetch_html url=%s", url)
    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        context = await browser.new_context(locale="ru-RU")
        page = await context.new_page()
        await page.goto(url, wait_until="domcontentloadeddomcontentloaded", timeout=timeout_ms)
        await page.wait_for_timeout(1800)
        html_text = await page.content()
        await context.close()
        await browser.close()
        return html_text


# ---------- Export ----------

def atomic_write_bytes(path: str, data: bytes) -> None:
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    tmp = path + ".tmp"
    with open(tmp, "wb") as f:
        f.write(data)
    os.replace(tmp, path)

def export_to_json(
    db: ReviewDB,
    logger: logging.Logger,
    path: str,
    sources: Optional[List[str]] = None,
    pretty: bool = True,
    only_9digits: bool = False,
) -> int:
    rows = list(db.iter_all_rows(sources=sources, only_9digits=only_9digits))
    payload = json.dumps(rows, ensure_ascii=False, indent=2 if pretty else None)
    atomic_write_bytes(path, payload.encode("utf-8"))
    logger.info("[export] JSON written: %s rows=%s only_9digits=%s", path, len(rows), only_9digits)
    return len(rows)

def export_to_excel(
    db: ReviewDB,
    logger: logging.Logger,
    path: str,
    sources: Optional[List[str]] = None,
    only_9digits: bool = False,
) -> int:
    rows = list(db.iter_all_rows(sources=sources, only_9digits=only_9digits))

    wb = Workbook()
    ws = wb.active
    ws.title = "reviews"

    headers = [
        "id", "source", "source_url", "review_url", "published_at",
        "number_9", "numbers_9", "numbers_3_9",
        "text", "created_at",
    ]
    ws.append(headers)

    header_font = Font(bold=True)
    wrap = Alignment(wrap_text=True, vertical="top")
    top = Alignment(vertical="top")

    for col_idx, h in enumerate(headers, 1):
        ws.cell(row=1, column=col_idx).font = header_font

    for r in rows:
        ws.append([r.get(h) for h in headers])

    ws.freeze_panes = "A2"

    text_col = headers.index("text") + 1
    for row_idx in range(2, ws.max_row + 1):
        ws.cell(row=row_idx, column=text_col).alignment = wrap
        for c in range(1, len(headers) + 1):
            if c != text_col:
                ws.cell(row=row_idx, column=c).alignment = top

    max_width = {i: len(h) for i, h in enumerate(headers, 1)}
    for row_idx in range(2, ws.max_row + 1):
        for col_idx in range(1, len(headers) + 1):
            v = ws.cell(row=row_idx, column=col_idx).value
            if v is None:
                continue
            s = str(v)
            if col_idx == text_col:
                max_width[col_idx] = max(max_width[col_idx], min(60, len(s)))
            else:
                max_width[col_idx] = max(max_width[col_idx], min(45, len(s)))

    for col_idx, w in max_width.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(10, w + 2), 80)

    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    tmp = path + ".tmp"
    wb.save(tmp)
    os.replace(tmp, path)

    logger.info("[export] XLSX written: %s rows=%s only_9digits=%s", path, len(rows), only_9digits)
    return len(rows)


# ---------- Parsers: Otzovik ----------

def parse_otzovik_list(html_text: str, source_url: str) -> List[Review]:
    soup = make_soup(html_text)
    out: List[Review] = []
    for item in soup.select('div.item[itemprop="review"]'):
        url_meta = item.find("meta", attrs={"itemprop": "url"})
        review_url = url_meta.get("content") if url_meta else None

        date_el = item.select_one('.review-postdate[itemprop="datePublished"]')
        published_at = date_el.get("content") if date_el else None

        title = item.select_one("a.review-title")
        teaser = item.select_one(".review-teaser")
        plus = item.select_one(".review-plus")
        minus = item.select_one(".review-minus")

        parts = []
        for el in (title, teaser, plus, minus):
            if el:
                parts.append(el.get_text(" ", strip=True))
        text = normalize_text(" ".join(parts))
        if text:
            out.append(Review(
                source="otzovik.com",
                source_url=source_url,
                review_url=review_url,
                published_at=published_at,
                text=text,
            ))
    return out

def try_parse_otzovik_full_review(html_text: str) -> Optional[str]:
    soup = make_soup(html_text)

    el = soup.select_one('[itemprop="reviewBody"]')
    if el:
        t = normalize_text(el.get_text(" ", strip=True))
        if t:
            return t

    candidates = [".review-body", ".review-body__text", ".review-text", ".description", ".review-content"]
    for css in candidates:
        el = soup.select_one(css)
        if el:
            t = normalize_text(el.get_text(" ", strip=True))
            if t and len(t) > 80:
                return t

    return None

def collect_otzovik(
    session: requests.Session,
    db: ReviewDB,
    logger: logging.Logger,
    base_url: str,
    timeout: int,
    max_pages: int,
    fetch_full_new: bool,
) -> List[Review]:
    collected: List[Review] = []
    page_url = base_url.rstrip("/") + "/"

    for page in range(1, max_pages + 1):
        url = page_url if page == 1 else f"{page_url}{page}/"
        logger.info("[otzovik] page=%s url=%s", page, url)
        html_text = fetch_html(session, url, timeout=timeout, logger=logger)
        batch = parse_otzovik_list(html_text, source_url=url)
        logger.info("[otzovik] found_on_page=%s", len(batch))

        if fetch_full_new:
            upgraded: List[Review] = []
            for r in batch:
                if r.review_url and not db.has_review_url(r.review_url):
                    try:
                        logger.info("[otzovik] fetch_full %s", r.review_url)
                        full_html = fetch_html(session, r.review_url, timeout=timeout, logger=logger)
                        full_text = try_parse_otzovik_full_review(full_html)
                        if full_text and len(full_text) > len(r.text):
                            r = Review(
                                source=r.source,
                                source_url=r.source_url,
                                review_url=r.review_url,
                                published_at=r.published_at,
                                text=full_text,
                            )
                    except Exception:
                        logger.exception("[otzovik] fetch_full failed: %s", r.review_url)
                upgraded.append(r)
            batch = upgraded

        collected.extend(batch)

        soup = make_soup(html_text)
        has_next = bool(soup.select_one("a.pager-next, a.next, a[rel='next']"))
        if not has_next:
            logger.info("[otzovik] no_next_page -> stop")
            break

    return collected


# ---------- Parsers: Yandex Reviews (shop) ----------

def parse_jsonld_reviews_list(html_text: str) -> List[Dict[str, Any]]:
    soup = make_soup(html_text)
    script = soup.find("script", attrs={"type": "application/ld+json"})
    if not script or not script.string:
        return []
    try:
        data = json.loads(script.string)
    except Exception:
        return []
    reviews = data.get("review")
    return reviews if isinstance(reviews, list) else []

def collect_yandex_shop_jsonld(session: requests.Session, logger: logging.Logger, url: str, timeout: int) -> List[Review]:
    logger.info("[yandex-shop] url=%s", url)
    html_text = fetch_html(session, url, timeout=timeout, logger=logger)
    reviews = parse_jsonld_reviews_list(html_text)
    out: List[Review] = []
    for r in reviews:
        body = normalize_text(r.get("reviewBody", ""))
        if not body:
            continue
        out.append(Review(
            source="reviews.yandex.ru",
            source_url=url,
            review_url=None,
            published_at=r.get("datePublished"),
            text=body,
        ))
    logger.info("[yandex-shop] jsonld_reviews=%s", len(out))
    return out


# ---------- Parsers: Yandex Maps (Playwright + strict card parsing) ----------

async def collect_yandex_maps_playwright(
    logger: logging.Logger,
    url: str,
    max_scrolls: int = 40,
    stable_rounds_limit: int = 3,
) -> List[Review]:
    from playwright.async_api import async_playwright

    logger.info("[yandex-maps] playwright url=%s", url)

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        context = await browser.new_context(locale="ru-RU")
        page = await context.new_page()
        await page.goto(url, wait_until="domcontentloaded", timeout=120_000)
        await page.wait_for_timeout(1500)

        for selector in ("text=Отзывы", "a:has-text('Отзывы')", "button:has-text('Отзывы')"):
            try:
                el = await page.query_selector(selector)
                if el:
                    await el.click(timeout=2000)
                    await page.wait_for_timeout(1200)
                    break
            except Exception:
                pass

        scroller = await page.evaluate_handle(
            """
            () => {
              const card = document.querySelector('div[class*="business-review-view"]');
              if (!card) return null;
              let el = card.parentElement;
              while (el && el !== document.body) {
                const st = getComputedStyle(el);
                const oy = (st.overflowY || '').toLowerCase();
                if ((oy === 'auto' || oy === 'scroll') && el.scrollHeight > el.clientHeight + 50) {
                  return el;
                }
                el = el.parentElement;
              }
              return null;
            }
            """
        )
        scroller_is_null = await scroller.evaluate("el => el === null")

        def _key(obj: Dict[str, Any]) -> str:
            rid = (obj.get("rid") or "").strip()
            if rid:
                return "rid:" + rid
            return sha256_hex((obj.get("text") or "") + "|" + (obj.get("date") or ""))

        collected: Dict[str, Review] = {}
        prev_count = 0
        stable_rounds = 0

        for i in range(max_scrolls):
            try:
                await page.evaluate(
                    """
                    () => {
                      const texts = ['Читать полностью', 'Показать полностью', 'Ещё', 'Еще'];
                      const btns = Array.from(document.querySelectorAll('button, a'))
                        .filter(b => {
                          const t = (b.textContent || '').trim();
                          return texts.some(x => t.includes(x));
                        });
                      btns.slice(0, 30).forEach(b => { try { b.click(); } catch(e){} });
                    }
                    """
                )
            except Exception:
                pass

            raw_items: List[Dict[str, Any]] = await page.evaluate(
                """
                () => {
                  const cards = Array.from(document.querySelectorAll('div[class*="business-review-view"]'));
                  return cards.map(card => {
                    const bodyEl =
                      card.querySelector('.business-review-view__body-text') ||
                      card.querySelector('[class*="business-review-view__body-text"]') ||
                      card.querySelector('.business-review-view__body') ||
                      card.querySelector('[class*="business-review-view__body"]');

                    const dateEl =
                      card.querySelector('.business-review-view__date') ||
                      card.querySelector('[class*="business-review-view__date"]');

                    const linkEl =
                      card.querySelector('a[href*="review"]') ||
                      card.querySelector('a[href*="reviews"]');

                    const rid =
                      card.getAttribute('data-review-id') ||
                      (card.dataset ? (card.dataset.reviewId || card.dataset.id) : null);

                    return {
                      text: (bodyEl ? (bodyEl.textContent || '') : '').trim(),
                      date: (dateEl ? (dateEl.textContent || '') : '').trim(),
                      href: (linkEl ? linkEl.href : null),
                      rid: rid
                    };
                  }).filter(x => x.text && x.text.trim().length > 0);
                }
                """
            )

            added_this_round = 0
            for obj in raw_items:
                txt = normalize_text(obj.get("text") or "")
                if not txt or not is_valid_review_text_for_yandex_maps(txt):
                    continue
                r = Review(
                    source="yandex.ru/maps",
                    source_url=url,
                    review_url=obj.get("href") or None,
                    published_at=normalize_text(obj.get("date") or "") or None,
                    text=txt,
                )
                k = _key(obj)
                if k not in collected:
                    collected[k] = r
                    added_this_round += 1

            logger.info("[yandex-maps] scroll=%s cards=%s added=%s", i + 1, len(collected), added_this_round)

            if len(collected) == prev_count:
                stable_rounds += 1
                if stable_rounds >= stable_rounds_limit:
                    break
            else:
                stable_rounds = 0
                prev_count = len(collected)

            try:
                if not scroller_is_null:
                    await page.evaluate("(el) => { el.scrollTop = el.scrollHeight; }", scroller)
                else:
                    await page.mouse.wheel(0, 3000)
            except Exception:
                await page.mouse.wheel(0, 3000)

            await page.wait_for_timeout(1200)

        await context.close()
        await browser.close()

    out = list(collected.values())
    logger.info("[yandex-maps] collected=%s", len(out))
    return out

def parse_yandex_maps_offline(html_text: str, source_url: str) -> List[Review]:
    soup = make_soup(html_text)
    out: List[Review] = []
    cards = soup.select('div.business-review-view, div[class*="business-review-view"]')
    for card in cards:
        body_el = (
            card.select_one(".business-review-view__body-text")
            or card.select_one("[class*='business-review-view__body-text']")
            or card.select_one(".business-review-view__body")
            or card.select_one("[class*='business-review-view__body']")
        )
        date_el = (
            card.select_one(".business-review-view__date")
            or card.select_one("[class*='business-review-view__date']")
        )
        a = card.select_one("a[href*='review'], a[href*='reviews']")
        text = normalize_text(body_el.get_text(" ", strip=True)) if body_el else ""
        if not text or not is_valid_review_text_for_yandex_maps(text):
            continue
        out.append(Review(
            source="yandex.ru/maps",
            source_url=source_url,
            review_url=a.get("href") if a else None,
            published_at=normalize_text(date_el.get_text(" ", strip=True)) if date_el else None,
            text=text,
        ))
    return out


# ---------- Parsers: 2GIS (initialState JSON) ----------

def extract_js_json_parse_arg(js: str, var_name: str) -> Optional[str]:
    m = re.search(rf"var\s+{re.escape(var_name)}\s*=\s*JSON\.parse\('", js)
    if not m:
        return None
    i = m.end()
    buf: List[str] = []
    escaped = False
    while i < len(js):
        ch = js[i]
        if escaped:
            buf.append(ch)
            escaped = False
        else:
            if ch == "\\":
                buf.append(ch)
                escaped = True
            elif ch == "'":
                break
            else:
                buf.append(ch)
        i += 1
    raw = "".join(buf)
    try:
        return ast.literal_eval("'" + raw + "'")
    except Exception:
        return None

def collect_2gis(session: requests.Session, logger: logging.Logger, url: str, timeout: int) -> List[Review]:
    logger.info("[2gis] url=%s", url)
    html_text = fetch_html(session, url, timeout=timeout, logger=logger)
    soup = make_soup(html_text)

    js_blob = None
    for sc in soup.find_all("script"):
        st = sc.string or sc.get_text()
        if st and "var initialState = JSON.parse" in st:
            js_blob = st
            break

    if not js_blob:
        logger.warning("[2gis] initialState not found in HTML")
        return []

    json_text = extract_js_json_parse_arg(js_blob, "initialState")
    if not json_text:
        logger.warning("[2gis] failed to decode initialState JSON.parse argument")
        return []

    data = json.loads(json_text)
    reviews = (data.get("data") or {}).get("review") or {}

    out: List[Review] = []
    for _, obj in reviews.items():
        d = obj.get("data") or {}
        body = normalize_text(d.get("text", ""))
        if not body:
            continue
        out.append(Review(
            source="2gis.ru",
            source_url=url,
            review_url=None,
            published_at=d.get("date_created"),
            text=body,
        ))

    logger.info("[2gis] extracted=%s", len(out))
    return out


# ---------- Parsers: Zoon ----------

def collect_zoon(session: requests.Session, logger: logging.Logger, url: str, timeout: int) -> List[Review]:
    logger.info("[zoon] url=%s", url)

    try:
        html_text = fetch_html(session, url, timeout=timeout, logger=logger)
    except RequestsSSLError:
        logger.warning("[zoon] SSL error from requests -> fallback to Playwright")
        html_text = run_async(fetch_html_playwright(logger, url))

    soup = make_soup(html_text)
    out: List[Review] = []

    for li in soup.select("li.comment-item.js-comment"):
        container = li.select_one(".comment-item__container[itemtype='http://schema.org/Review']")
        if not container:
            continue

        text_el = container.select_one("[itemprop='text'] .js-comment-content") or container.select_one("[itemprop='text']")
        if not text_el:
            continue

        body = normalize_text(text_el.get_text(" ", strip=True))
        if not body:
            continue

        date_meta = container.select_one("meta[itemprop='datePublished']")
        published_at = date_meta.get("content") if date_meta else None

        data_id = li.get("data-id")
        review_url = f"{url}#comment{data_id}" if data_id else None

        out.append(Review(
            source="zoon.ru",
            source_url=url,
            review_url=review_url,
            published_at=published_at,
            text=body,
        ))

    logger.info("[zoon] extracted=%s", len(out))
    return out


# ---------- Parsers: T-Bank Reviews ----------

def collect_tbank(session: requests.Session, logger: logging.Logger, url: str, timeout: int) -> List[Review]:
    logger.info("[tbank] url=%s", url)
    html_text = fetch_html(session, url, timeout=timeout, logger=logger)
    soup = make_soup(html_text)

    out: List[Review] = []
    for sc in soup.find_all("script", attrs={"type": "application/ld+json"}):
        if not sc.string:
            continue
        try:
            data = json.loads(sc.string)
        except Exception:
            continue
        graph = data.get("@graph")
        if not isinstance(graph, list):
            continue
        product = next((n for n in graph if n.get("@type") == "Product" and "review" in n), None)
        if not product:
            continue
        for r in product.get("review", []):
            body = normalize_text(r.get("reviewBody", ""))
            if not body:
                continue
            out.append(Review(
                source="tbank.ru",
                source_url=url,
                review_url=None,
                published_at=r.get("datePublished"),
                text=body,
            ))
        break

    logger.info("[tbank] extracted=%s", len(out))
    return out


# ---------- Logging ----------

def setup_logging(log_dir: str, level: str) -> logging.Logger:
    os.makedirs(log_dir, exist_ok=True)
    logger = logging.getLogger("review_collector")
    logger.setLevel(getattr(logging, level.upper(), logging.INFO))
    logger.handlers.clear()

    fmt = logging.Formatter("%(asctime)s | %(levelname)-7s | %(message)s")

    sh = logging.StreamHandler(sys.stdout)
    sh.setFormatter(fmt)
    sh.setLevel(getattr(logging, level.upper(), logging.INFO))
    logger.addHandler(sh)

    fh = logging.FileHandler(os.path.join(log_dir, "collector.log"), encoding="utf-8")
    fh.setFormatter(fmt)
    fh.setLevel(logging.DEBUG)
    logger.addHandler(fh)

    return logger


# ---------- Offline helpers ----------

def load_offline_html(offline_map: Dict[str, str], source_key: str, logger: logging.Logger) -> Optional[str]:
    path = offline_map.get(source_key)
    if not path:
        return None
    if not os.path.exists(path):
        logger.warning("OFFLINE file not found: %s", path)
        return None
    logger.info("OFFLINE load source=%s file=%s", source_key, path)
    with open(path, "r", encoding="utf-8") as f:
        return f.read()


# ---------- Orchestration ----------

def process_cycle(
    session: requests.Session,
    db: ReviewDB,
    logger: logging.Logger,
    args: argparse.Namespace,
    offline_map: Dict[str, str],
) -> None:
    logger.info("=== CYCLE START === total_in_db=%s", db.count_total())

    inserted_total = 0
    seen_total = 0
    matched_total = 0

    # 1) Otzovik
    if args.enable_otzovik:
        logger.info("=== SOURCE START: otzovik ===")
        try:
            if args.offline and offline_map.get("otzovik"):
                html_text = load_offline_html(offline_map, "otzovik", logger) or ""
                reviews = parse_otzovik_list(html_text, source_url=args.otzovik_url)
            else:
                reviews = collect_otzovik(
                    session=session,
                    db=db,
                    logger=logger,
                    base_url=args.otzovik_url,
                    timeout=args.timeout,
                    max_pages=args.otzovik_pages,
                    fetch_full_new=args.otzovik_fetch_full,
                )
            seen_total += len(reviews)
            filtered = [r for r in reviews if has_required_number(r.text)]
            matched_total += len(filtered)
            logger.info("[otzovik] matched_number=%s/%s", len(filtered), len(reviews))
            for r in filtered:
                inserted, _ = db.insert(r, log_each=args.log_each_insert)
                inserted_total += int(inserted)
        except Exception:
            logger.exception("[otzovik] failed")
        logger.info("=== SOURCE END: otzovik ===")

    # 2) Yandex shop
    if args.enable_yandex_shop:
        logger.info("=== SOURCE START: yandex-shop ===")
        try:
            if args.offline and offline_map.get("yandex_shop"):
                html_text = load_offline_html(offline_map, "yandex_shop", logger) or ""
                reviews = []
                for rr in parse_jsonld_reviews_list(html_text):
                    body = normalize_text(rr.get("reviewBody", ""))
                    if body:
                        reviews.append(Review(
                            source="reviews.yandex.ru",
                            source_url=args.yandex_shop_url,
                            text=body,
                            review_url=None,
                            published_at=rr.get("datePublished"),
                        ))
                logger.info("[yandex-shop] jsonld_reviews=%s", len(reviews))
            else:
                reviews = collect_yandex_shop_jsonld(session, logger, args.yandex_shop_url, args.timeout)

            seen_total += len(reviews)
            filtered = [r for r in reviews if has_required_number(r.text)]
            matched_total += len(filtered)
            logger.info("[yandex-shop] matched_number=%s/%s", len(filtered), len(reviews))
            for r in filtered:
                inserted, _ = db.insert(r, log_each=args.log_each_insert)
                inserted_total += int(inserted)
        except Exception:
            logger.exception("[yandex-shop] failed")
        logger.info("=== SOURCE END: yandex-shop ===")

    # 3) Yandex maps
    if args.enable_yandex_maps:
        logger.info("=== SOURCE START: yandex-maps ===")
        try:
            if args.offline and offline_map.get("yandex_maps"):
                html_text = load_offline_html(offline_map, "yandex_maps", logger) or ""
                reviews = parse_yandex_maps_offline(html_text, source_url=args.yandex_maps_url)
                logger.info("[yandex-maps] offline extracted=%s", len(reviews))
            else:
                reviews = run_async(collect_yandex_maps_playwright(
                    logger,
                    args.yandex_maps_url,
                    max_scrolls=args.yandex_maps_scrolls,
                    stable_rounds_limit=args.yandex_maps_stable_rounds,
                ))

            seen_total += len(reviews)

            filtered = [
                r for r in reviews
                if has_required_number(r.text) and is_valid_review_text_for_yandex_maps(r.text)
            ]
            matched_total += len(filtered)

            logger.info("[yandex-maps] matched_number=%s/%s", len(filtered), len(reviews))
            for r in filtered:
                inserted, _ = db.insert(r, log_each=args.log_each_insert)
                inserted_total += int(inserted)
        except Exception:
            logger.exception("[yandex-maps] failed")
        logger.info("=== SOURCE END: yandex-maps ===")

    # 4) 2GIS
    if args.enable_2gis:
        logger.info("=== SOURCE START: 2gis ===")
        try:
            if args.offline and offline_map.get("2gis"):
                html_text = load_offline_html(offline_map, "2gis", logger) or ""
                soup = make_soup(html_text)
                reviews = []
                js_blob = None
                for sc in soup.find_all("script"):
                    st = sc.string or sc.get_text()
                    if st and "var initialState = JSON.parse" in st:
                        js_blob = st
                        break
                if js_blob:
                    json_text = extract_js_json_parse_arg(js_blob, "initialState") or ""
                    if json_text:
                        data = json.loads(json_text)
                        for _, obj in ((data.get("data") or {}).get("review") or {}).items():
                            d = obj.get("data") or {}
                            body = normalize_text(d.get("text", ""))
                            if body:
                                reviews.append(Review(
                                    source="2gis.ru",
                                    source_url=args.gis_url,
                                    review_url=None,
                                    published_at=d.get("date_created"),
                                    text=body,
                                ))
                logger.info("[2gis] offline extracted=%s", len(reviews))
            else:
                reviews = collect_2gis(session, logger, args.gis_url, args.timeout)

            seen_total += len(reviews)
            filtered = [r for r in reviews if has_required_number(r.text)]
            matched_total += len(filtered)
            logger.info("[2gis] matched_number=%s/%s", len(filtered), len(reviews))
            for r in filtered:
                inserted, _ = db.insert(r, log_each=args.log_each_insert)
                inserted_total += int(inserted)
        except Exception:
            logger.exception("[2gis] failed")
        logger.info("=== SOURCE END: 2gis ===")

    # 5) Zoon
    if args.enable_zoon:
        logger.info("=== SOURCE START: zoon ===")
        try:
            if args.offline and offline_map.get("zoon"):
                html_text = load_offline_html(offline_map, "zoon", logger) or ""
                soup = make_soup(html_text)
                reviews = []
                for li in soup.select("li.comment-item.js-comment"):
                    container = li.select_one(".comment-item__container[itemtype='http://schema.org/Review']")
                    if not container:
                        continue
                    text_el = container.select_one("[itemprop='text'] .js-comment-content") or container.select_one("[itemprop='text']")
                    if not text_el:
                        continue
                    body = normalize_text(text_el.get_text(" ", strip=True))
                    if not body:
                        continue
                    date_meta = container.select_one("meta[itemprop='datePublished']")
                    published_at = date_meta.get("content") if date_meta else None
                    data_id = li.get("data-id")
                    review_url = f"{args.zoon_url}#comment{data_id}" if data_id else None
                    reviews.append(Review(
                        source="zoon.ru",
                        source_url=args.zoon_url,
                        review_url=review_url,
                        published_at=published_at,
                        text=body,
                    ))
                logger.info("[zoon] offline extracted=%s", len(reviews))
            else:
                reviews = collect_zoon(session, logger, args.zoon_url, args.timeout)

            seen_total += len(reviews)
            filtered = [r for r in reviews if has_required_number(r.text)]
            matched_total += len(filtered)
            logger.info("[zoon] matched_number=%s/%s", len(filtered), len(reviews))
            for r in filtered:
                inserted, _ = db.insert(r, log_each=args.log_each_insert)
                inserted_total += int(inserted)
        except Exception:
            logger.exception("[zoon] failed")
        logger.info("=== SOURCE END: zoon ===")

    # 6) TBank
    if args.enable_tbank:
        logger.info("=== SOURCE START: tbank ===")
        try:
            if args.offline and offline_map.get("tbank"):
                html_text = load_offline_html(offline_map, "tbank", logger) or ""
                soup = make_soup(html_text)
                reviews = []
                for sc in soup.find_all("script", attrs={"type": "application/ld+json"}):
                    if not sc.string:
                        continue
                    try:
                        data = json.loads(sc.string)
                    except Exception:
                        continue
                    graph = data.get("@graph")
                    if not isinstance(graph, list):
                        continue
                    product = next((n for n in graph if n.get("@type") == "Product" and "review" in n), None)
                    if not product:
                        continue
                    for r in product.get("review", []):
                        body = normalize_text(r.get("reviewBody", ""))
                        if body:
                            reviews.append(Review(
                                source="tbank.ru",
                                source_url=args.tbank_url,
                                review_url=None,
                                published_at=r.get("datePublished"),
                                text=body,
                            ))
                    break
                logger.info("[tbank] offline extracted=%s", len(reviews))
            else:
                reviews = collect_tbank(session, logger, args.tbank_url, args.timeout)

            seen_total += len(reviews)
            filtered = [r for r in reviews if has_required_number(r.text)]
            matched_total += len(filtered)
            logger.info("[tbank] matched_number=%s/%s", len(filtered), len(reviews))
            for r in filtered:
                inserted, _ = db.insert(r, log_each=args.log_each_insert)
                inserted_total += int(inserted)
        except Exception:
            logger.exception("[tbank] failed")
        logger.info("=== SOURCE END: tbank ===")

    logger.info(
        "=== CYCLE END === inserted=%s matched=%s seen=%s total_in_db=%s",
        inserted_total, matched_total, seen_total, db.count_total(),
    )
    logger.info("DB by source: %s", db.count_by_source())

    # Export (optional)
    export_sources = args.export_source if args.export_source else None

    if args.export_json:
        try:
            export_to_json(db, logger, args.export_json, sources=export_sources, pretty=args.export_pretty_json, only_9digits=False)
        except Exception:
            logger.exception("[export] JSON failed")

        if args.export_9digits:
            try:
                json9 = args.export_json_9digits or derive_9digits_path(args.export_json)
                export_to_json(db, logger, json9, sources=export_sources, pretty=args.export_pretty_json, only_9digits=True)
            except Exception:
                logger.exception("[export] JSON 9digits failed")

    if args.export_xlsx:
        try:
            export_to_excel(db, logger, args.export_xlsx, sources=export_sources, only_9digits=False)
        except Exception:
            logger.exception("[export] XLSX failed")

        if args.export_9digits:
            try:
                xlsx9 = args.export_xlsx_9digits or derive_9digits_path(args.export_xlsx)
                export_to_excel(db, logger, xlsx9, sources=export_sources, only_9digits=True)
            except Exception:
                logger.exception("[export] XLSX 9digits failed")


# ---------- CLI ----------

def build_arg_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="Collect Zapo.ru reviews into SQLite with verbose logs + export JSON/XLSX.")
    p.add_argument("--db", default="reviews.sqlite", help="SQLite DB path")
    p.add_argument("--log-dir", default="logs", help="Directory for collector.log")
    p.add_argument("--log-level", default="INFO", help="Console log level: DEBUG/INFO/WARNING/ERROR")

    p.add_argument(
        "--log-each-insert",
        action=argparse.BooleanOptionalAction,
        default=True,
        help="Log each DB insert/skip. Use --no-log-each-insert to reduce noise.",
    )

    p.add_argument("--once", action="store_true", help="Run one cycle and exit")
    p.add_argument("--interval-sec", type=int, default=1800, help="Polling interval in seconds (default: 1800)")
    p.add_argument("--timeout", type=int, default=30, help="HTTP timeout seconds")
    p.add_argument("--offline", action="store_true", help="Parse from local HTML snapshots (paths below) instead of HTTP")

    # URLs
    p.add_argument("--otzovik-url", default="https://otzovik.com/reviews/zapo_ru-internet-magazin_avtozapchastey/")
    p.add_argument("--yandex-shop-url", default="https://reviews.yandex.ru/shop/zapo.ru")
    p.add_argument("--yandex-maps-url", default="https://yandex.ru/maps/org/zapo_ru/9298751318/reviews")
    p.add_argument("--2gis-url", dest="gis_url", default="https://2gis.ru/moscow/firm/70000001090343661/tab/reviews")
    p.add_argument("--zoon-url", default="https://zoon.ru/msk/shops/magazin_avtozapchastej_zaporu/reviews/")
    p.add_argument("--tbank-url", default="https://www.tbank.ru/reviews/company/zapo/299069/")

    # Otzovik pagination/full
    p.add_argument("--otzovik-pages", type=int, default=5, help="Max pages to scan on Otzovik (default: 5)")
    p.add_argument("--otzovik-fetch-full", action="store_true", help="Fetch full text from each new Otzovik review page")

    # Yandex Maps tuning
    p.add_argument("--yandex-maps-scrolls", type=int, default=40, help="Max scroll iterations for Yandex Maps")
    p.add_argument("--yandex-maps-stable-rounds", type=int, default=3, help="Stop after N stable rounds (no new cards)")

    # Enable/disable sources
    p.add_argument("--enable-otzovik", action="store_true", default=True)
    p.add_argument("--enable-yandex-shop", action="store_true", default=True)
    p.add_argument("--enable-yandex-maps", action="store_true", default=True)
    p.add_argument("--enable-2gis", action="store_true", default=True)
    p.add_argument("--enable-zoon", action="store_true", default=True)
    p.add_argument("--enable-tbank", action="store_true", default=True)

    p.add_argument("--disable-otzovik", action="store_false", dest="enable_otzovik")
    p.add_argument("--disable-yandex-shop", action="store_false", dest="enable_yandex_shop")
    p.add_argument("--disable-yandex-maps", action="store_false", dest="enable_yandex_maps")
    p.add_argument("--disable-2gis", action="store_false", dest="enable_2gis")
    p.add_argument("--disable-zoon", action="store_false", dest="enable_zoon")
    p.add_argument("--disable-tbank", action="store_false", dest="enable_tbank")

    # Offline file paths
    p.add_argument("--offline-otzovik", default="", help="Path to saved Otzovik HTML")
    p.add_argument("--offline-yandex-shop", default="", help="Path to saved Yandex Shop HTML")
    p.add_argument("--offline-yandex-maps", default="", help="Path to saved Yandex Maps HTML")
    p.add_argument("--offline-2gis", default="", help="Path to saved 2GIS HTML")
    p.add_argument("--offline-zoon", default="", help="Path to saved Zoon HTML")
    p.add_argument("--offline-tbank", default="", help="Path to saved TBank HTML")

    # Export
    p.add_argument("--export-json", default="", help="Path to export DB to JSON (overwrites each cycle if set)")
    p.add_argument("--export-xlsx", default="", help="Path to export DB to Excel .xlsx (overwrites each cycle if set)")
    p.add_argument("--export-pretty-json", action=argparse.BooleanOptionalAction, default=True, help="Pretty JSON formatting")
    p.add_argument("--export-source", action="append", default=[], help="Export only specific source (can be repeated)")

    # 9-digit specific export
    p.add_argument(
        "--export-9digits",
        action=argparse.BooleanOptionalAction,
        default=True,
        help="Also export separate *_9digits.json/xlsx containing only rows with a 9-digit number token.",
    )
    p.add_argument("--export-json-9digits", default="", help="Explicit path for 9digits JSON (optional)")
    p.add_argument("--export-xlsx-9digits", default="", help="Explicit path for 9digits XLSX (optional)")

    return p


def main() -> int:
    args = build_arg_parser().parse_args()
    logger = setup_logging(args.log_dir, args.log_level)

    offline_map = {
        "otzovik": args.offline_otzovik,
        "yandex_shop": args.offline_yandex_shop,
        "yandex_maps": args.offline_yandex_maps,
        "2gis": args.offline_2gis,
        "zoon": args.offline_zoon,
        "tbank": args.offline_tbank,
    }

    logger.info("Starting collector db=%s offline=%s", args.db, args.offline)

    session = make_session()
    db = ReviewDB(args.db, logger)

    try:
        while True:
            process_cycle(session, db, logger, args, offline_map)
            if args.once:
                break
            logger.info("Sleep %s sec", args.interval_sec)
            time.sleep(args.interval_sec)
    finally:
        db.close()

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
