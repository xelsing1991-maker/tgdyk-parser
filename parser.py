from __future__ import annotations

import argparse
import concurrent.futures
import html
import json
import os
import re
import sqlite3
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor, FIRST_COMPLETED, as_completed, wait
from dataclasses import asdict, dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Iterable, cast
from urllib.parse import parse_qs, urlencode, urljoin, urlparse, urlunparse

from openpyxl import Workbook, load_workbook
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
from openpyxl.cell.cell import Cell
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.worksheet import Worksheet
import pandas as pd
import requests
from bs4 import BeautifulSoup
from bs4.element import Tag


BASE_URL = "https://tgdyk.com"
DEFAULT_CATEGORY_URL = f"{BASE_URL}/category/tg-chat-activities"
DEFAULT_CATEGORY_INDEX_URL = f"{BASE_URL}/category"
DEFAULT_CATALOG_URL = f"{BASE_URL}/bots"
DEFAULT_OUTPUT_DIR = Path("output")
BOT_LINK_RE = re.compile(r"(?:https://tgdyk\.com)?/bots/[A-Za-z0-9_]+")


@dataclass
class BotRecord:
    rank: int | None = None
    id: str = ""
    category: str = ""
    title: str = ""
    username: str = ""
    telegram_url: str = ""
    telegram_handle: str = ""
    telegram_type: str = ""
    page_url: str = ""
    description: str = ""
    short_description: str = ""
    avatar: str = ""
    extra_links: str = ""
    likes: int | None = None
    comments: int | None = None
    users: int | None = None
    min_members: int | None = None
    max_members: int | None = None
    update_date: str = ""
    commands: str = ""
    tags: str = ""
    status: str = ""


@dataclass
class BotListing:
    url: str
    categories: str = ""
    users: int | None = None


@dataclass
class CategoryInfo:
    name: str
    url: str
    slug: str


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Parse Telegram bot cards from TGDYK categories.")
    parser.add_argument("--category-url", default=DEFAULT_CATEGORY_URL, help="Category URL, category slug, or category name to parse.")
    parser.add_argument("--category", help="Category slug or name to parse from the TGDYK catalog.")
    parser.add_argument("--list-categories", action="store_true", help="List discovered categories from the TGDYK catalog and exit.")
    parser.add_argument("--choose-category", action="store_true", help="Choose a category interactively from the TGDYK catalog.")
    parser.add_argument("--output-dir", default=str(DEFAULT_OUTPUT_DIR), help="Directory for CSV/XLSX output.")
    parser.add_argument("--db-path", default=str(DEFAULT_OUTPUT_DIR / "tgdyk_records.db"), help="Path to sqlite database file.")
    parser.add_argument("--max-pages", type=int, default=0, help="Limit category pages. 0 means all discovered pages.")
    parser.add_argument("--max-bots", type=int, default=0, help="Limit bot detail pages. 0 means no limit.")
    parser.add_argument("--target-count", type=int, default=0, help="Target number of bots to collect.")
    parser.add_argument("--min-users", type=int, default=0, help="Minimum bot active users for display/export.")
    parser.add_argument("--max-users", type=int, default=0, help="Maximum bot active users for display/export.")
    parser.add_argument("--min-members", type=int, default=0, help="Minimum group/channel members for display/export.")
    parser.add_argument("--max-members", type=int, default=0, help="Maximum group/channel members for display/export.")
    parser.add_argument("--min-subscribers", type=int, default=0, help="Minimum channel subscribers for display/export.")
    parser.add_argument("--max-subscribers", type=int, default=0, help="Maximum channel subscribers for display/export.")
    parser.add_argument("--include-bots", action="store_true", help="Include bots in the output.")
    parser.add_argument("--include-groups", action="store_true", help="Include groups in the output.")
    parser.add_argument("--include-channels", action="store_true", help="Include channels in the output.")
    parser.add_argument("--workers", type=int, default=10, help="Number of parallel worker threads to use.")
    parser.add_argument("--delay", type=float, default=0.5, help="Delay between HTTP requests in seconds.")
    parser.add_argument("--timeout", type=float, default=25.0, help="HTTP timeout in seconds.")
    parser.add_argument("--download-images", action="store_true", help="Download avatars to output/images.")
    parser.add_argument("--compact-lists", action="store_true", help="Create one XLSX with @bot lists only.")
    return parser


class TGDYKParser:
    def __init__(self, timeout: float = 25.0, delay: float = 0.5, max_workers: int = 10) -> None:
        self.timeout = timeout
        self.delay = delay
        self.max_workers = max_workers
        self.session = requests.Session()
        self.session.headers.update(
            {
                "User-Agent": (
                    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                    "AppleWebKit/537.36 (KHTML, like Gecko) "
                    "Chrome/126.0 Safari/537.36"
                ),
                "Accept-Language": "ru,en;q=0.9",
            }
        )
        retry_strategy = Retry(
            total=3,
            backoff_factor=0.5,
            status_forcelist=[429, 500, 502, 503, 504],
            allowed_methods=["HEAD", "GET", "OPTIONS"],
        )
        adapter = HTTPAdapter(max_retries=retry_strategy, pool_connections=100, pool_maxsize=100)
        self.session.mount("https://", adapter)
        self.session.mount("http://", adapter)

    def fetch(self, url: str) -> str:
        response = self.session.get(url, timeout=self.timeout)
        response.raise_for_status()
        if self.delay > 0:
            time.sleep(self.delay)
        response.encoding = response.apparent_encoding or response.encoding
        return response.text

    def parse_category_links(self, catalog_url: str = DEFAULT_CATALOG_URL, include_index_page: bool = True) -> list[CategoryInfo]:
        source_urls = [catalog_url]
        if include_index_page and DEFAULT_CATEGORY_INDEX_URL not in source_urls:
            source_urls.append(DEFAULT_CATEGORY_INDEX_URL)

        categories: list[CategoryInfo] = []
        seen: set[str] = set()
        for source_url in source_urls:
            try:
                page_html = self.fetch(source_url)
            except requests.RequestException:
                continue
            for category in self.extract_categories_from_html(page_html):
                if category.url in seen:
                    continue
                seen.add(category.url)
                categories.append(category)

        return categories

    def extract_categories_from_html(self, raw_html: str) -> list[CategoryInfo]:
        soup = BeautifulSoup(raw_html, "html.parser")
        categories: list[CategoryInfo] = []

        for anchor in soup.find_all("a", href=True):
            href = attr_to_str(anchor.get("href"))
            if not href.startswith("/category/") and not href.startswith(f"{BASE_URL}/category/"):
                continue
            name = clean_text(anchor.get_text(" "))
            if not name:
                continue
            url = urljoin(BASE_URL, href)
            slug = Path(urlparse(url).path).name
            if not slug or slug == "category":
                continue
            categories.append(CategoryInfo(name=name, url=url, slug=slug))

        return categories

    def find_category_url(self, value: str, known_categories: list[CategoryInfo] | None = None) -> str | None:
        if not value:
            return None
        value = value.strip()
        if value.startswith("/category/"):
            return urljoin(BASE_URL, value)
        if value.startswith("http://") or value.startswith("https://"):
            return value

        if known_categories:
            normalized_value = value.lower()
            for category in known_categories:
                if category.slug.lower() == normalized_value or category.name.lower() == normalized_value:
                    return category.url

        return f"{BASE_URL}/category/{value}"

    def collect_category_pages(self, category_url: str, max_pages: int = 0) -> list[tuple[str, str]]:
        category_url = normalize_url(category_url)
        visited_pages: set[str] = set()
        queued_pages: list[str] = [category_url]
        pages: list[tuple[str, str]] = []

        with ThreadPoolExecutor(max_workers=self.max_workers) as executor:
            while queued_pages and (max_pages <= 0 or len(visited_pages) < max_pages):
                batch_urls = []
                while queued_pages and len(batch_urls) < self.max_workers and (
                    max_pages <= 0 or len(visited_pages) + len(batch_urls) < max_pages
                ):
                    batch_urls.append(queued_pages.pop(0))

                futures = {executor.submit(self.fetch, page_url): page_url for page_url in batch_urls}
                for future in as_completed(futures):
                    page_url = futures[future]
                    try:
                        page_html = future.result()
                    except requests.RequestException as exc:
                        print(f"Failed fetch category page {page_url}: {exc}")
                        continue

                    page_url = normalize_url(page_url)
                    if page_url in visited_pages:
                        continue
                    visited_pages.add(page_url)
                    pages.append((page_url, page_html))

                    for next_page in extract_category_pages(page_html, page_url):
                        normalized_next_page = normalize_url(next_page)
                        if normalized_next_page not in visited_pages and normalized_next_page not in queued_pages:
                            queued_pages.append(normalized_next_page)

        return pages

    def fetch_bot_record(self, bot_url: str, category_name: str, listing_users: int | None) -> BotRecord:
        try:
            bot_html = self.fetch(bot_url)
            record = parse_bot_detail(bot_url, bot_html)
            if record.users is None:
                record.users = listing_users
            if category_name:
                record.category = category_name
                record.tags = category_name
            record.extra_links = extract_external_links(bot_html, record.telegram_url)
            self.check_telegram_record(record)
            return record
        except requests.RequestException as exc:
            return BotRecord(page_url=bot_url, status=f"fetch_error: {exc}")

    def check_telegram_record(self, record: BotRecord) -> None:
        if not record.telegram_url:
            if record.status:
                return
            record.status = "telegram_missing"
            return

        try:
            telegram_html = self.fetch(record.telegram_url)
        except requests.RequestException as exc:
            record.status = f"telegram_check_error: {exc}"
            return

        prepared = prepare_html(telegram_html)
        record.telegram_type = detect_telegram_type(record.telegram_url, prepared)
        record.min_members, record.max_members = extract_telegram_members(prepared)
        if not record.status:
            record.status = "telegram_checked"

    def parse_category(
        self,
        category_url: str,
        max_pages: int = 0,
        max_bots: int = 0,
    ) -> list[BotRecord]:
        category_pages = self.collect_category_pages(category_url, max_pages)
        bot_urls: list[str] = []
        category_names: dict[str, str] = {}
        user_hints: dict[str, int | None] = {}

        print(f"Discovered category pages: {len(category_pages)}")
        for page_url, page_html in category_pages:
            prepared = prepare_html(page_html)
            for listing in extract_bot_entries(page_html):
                if listing.url not in bot_urls:
                    bot_urls.append(listing.url)
                if listing.categories:
                    category_names[listing.url] = listing.categories
                else:
                    category_names.setdefault(listing.url, extract_categories_near_bot(prepared, listing.url))
                user_hints[listing.url] = listing.users

        if max_bots > 0:
            bot_urls = bot_urls[:max_bots]

        records: list[BotRecord] = []
        total = len(bot_urls)
        lock = threading.Lock()

        with ThreadPoolExecutor(max_workers=self.max_workers) as executor:
            futures = {
                executor.submit(self.fetch_bot_record, bot_url, category_names.get(bot_url, ""), user_hints.get(bot_url)): bot_url
                for bot_url in bot_urls
            }
            completed = 0
            for future in as_completed(futures):
                bot_url = futures[future]
                completed += 1
                with lock:
                    print(f"Fetch bot {completed}/{total}: {bot_url}")
                record = future.result()
                records.append(record)

        return records

    def parse_bot_lists(
        self,
        catalog_url: str = DEFAULT_CATALOG_URL,
        min_users: int = 1000,
        max_pages: int = 0,
    ) -> tuple[list[str], list[str]]:
        visited_pages: set[str] = set()
        queued_pages: list[str] = [catalog_url]
        all_bots: list[str] = []
        popular_bots: list[str] = []

        while queued_pages and (max_pages <= 0 or len(visited_pages) < max_pages):
            page_url = normalize_url(queued_pages.pop(0))
            if page_url in visited_pages:
                continue

            print(f"Fetch list page {len(visited_pages) + 1}: {page_url}")
            page_html = self.fetch(page_url)
            visited_pages.add(page_url)

            for listing in extract_bot_entries(page_html):
                username = username_from_bot_url(listing.url)
                if not username:
                    continue
                bot_handle = f"@{username}"
                add_unique(all_bots, bot_handle)
                if listing.users is not None and listing.users >= min_users:
                    add_unique(popular_bots, bot_handle)

            for next_page in extract_category_pages(page_html, page_url):
                normalized_next_page = normalize_url(next_page)
                if normalized_next_page not in visited_pages and normalized_next_page not in queued_pages:
                    queued_pages.append(normalized_next_page)

        return all_bots, popular_bots

    def download_avatars(self, records: Iterable[BotRecord], images_dir: Path) -> None:
        images_dir.mkdir(parents=True, exist_ok=True)
        for record in records:
            if not record.avatar or not record.username:
                continue
            extension = Path(urlparse(record.avatar).path).suffix or ".jpg"
            image_path = images_dir / f"{record.username}{extension}"
            if image_path.exists():
                continue
            try:
                response = self.session.get(record.avatar, timeout=self.timeout)
                response.raise_for_status()
                image_path.write_bytes(response.content)
            except requests.RequestException as exc:
                print(f"Skip avatar for {record.username}: {exc}")


def prepare_html(raw_html: str) -> str:
    return html.unescape(raw_html).replace('\\"', '"').replace("\\/", "/").replace("\\u0026", "&")


def normalize_url(url: str) -> str:
    prepared_url = prepare_html(url)
    parsed = urlparse(prepared_url)
    query = urlencode(sorted(parse_qs(parsed.query, keep_blank_values=True).items()), doseq=True)
    return urlunparse((parsed.scheme, parsed.netloc, parsed.path.rstrip("/") or parsed.path, "", query, ""))


def extract_bot_entries(raw_html: str) -> list[BotListing]:
    soup = BeautifulSoup(raw_html, "html.parser")
    entries: list[BotListing] = []

    for card in soup.select("div.card"):
        bot_url = ""
        for anchor in card.find_all("a", href=True):
            href = attr_to_str(anchor.get("href"))
            if BOT_LINK_RE.search(href) and "#comments" not in href:
                bot_url = urljoin(BASE_URL, href)
                break
        if not bot_url:
            continue

        categories: list[str] = []
        for anchor in card.find_all("a", href=True):
            href = attr_to_str(anchor.get("href"))
            if href.startswith("/category/") or href.startswith(f"{BASE_URL}/category/"):
                add_unique(categories, clean_text(anchor.get_text(" ")))
        add_unique_entry(entries, BotListing(bot_url, ", ".join(categories), extract_users_from_card(card)))

    if entries:
        return entries

    return [BotListing(bot_url) for bot_url in extract_bot_urls(raw_html)]


def extract_users_from_card(card: Tag) -> int | None:
    user_container = card.find(lambda tag: isinstance(tag, Tag) and tag.get("title") == "Активных пользователей в месяц")
    if user_container:
        value_holder = user_container.find("span", attrs={"title": "Активных пользователей в месяц"})
        if value_holder:
            return parse_int(value_holder.get_text(" "))
        value = parse_int(user_container.get_text(" "))
        if value is not None:
            return value

    text = card.get_text(" ", strip=True)
    match = re.search(r"🙍(?:‍♂️|‍♀️)?\s*([\d\s\xa0]+)", text)
    if match:
        return parse_int(match.group(1))
    return None


def extract_bot_urls(raw_html: str) -> list[str]:
    prepared = prepare_html(raw_html)
    urls: list[str] = []

    soup = BeautifulSoup(raw_html, "html.parser")
    for anchor in soup.find_all("a", href=True):
        href = attr_to_str(anchor.get("href"))
        if BOT_LINK_RE.search(href) and "#comments" not in href:
            add_unique(urls, urljoin(BASE_URL, href))

    for match in BOT_LINK_RE.finditer(prepared):
        add_unique(urls, urljoin(BASE_URL, match.group(0)))

    return urls


def extract_category_pages(raw_html: str, category_url: str) -> list[str]:
    prepared = prepare_html(raw_html)
    category_path = urlparse(category_url).path.rstrip("/")
    current_page = get_page_number(category_url)
    candidates: dict[int, str] = {}

    soup = BeautifulSoup(raw_html, "html.parser")
    for anchor in soup.find_all("a", href=True):
        href = attr_to_str(anchor.get("href"))
        absolute = urljoin(category_url, href)
        parsed = urlparse(absolute)
        if parsed.path.rstrip("/") == category_path and (parsed.query or normalize_url(absolute) != normalize_url(category_url)):
            page_number = get_page_number(absolute)
            if page_number > current_page:
                candidates[page_number] = normalize_url(absolute)

    for href in re.findall(r'"href"\s*:\s*"([^"]+)"', prepared):
        absolute = urljoin(BASE_URL, href)
        parsed = urlparse(absolute)
        if parsed.path.rstrip("/") == category_path and (parsed.query or normalize_url(absolute) != normalize_url(category_url)):
            page_number = get_page_number(absolute)
            if page_number > current_page:
                candidates[page_number] = normalize_url(absolute)

    if candidates:
        return [candidates[number] for number in sorted(candidates)]
    return []


def get_page_number(url: str) -> int:
    parsed = urlparse(prepare_html(url))
    page_values = parse_qs(parsed.query).get("page")
    if not page_values:
        return 1
    return parse_int(page_values[0]) or 1


def extract_categories_near_bot(prepared_html: str, bot_url: str) -> str:
    bot_path = urlparse(bot_url).path
    index = prepared_html.find(bot_path)
    if index < 0:
        return ""

    window = prepared_html[index : index + 2500]
    categories = []
    for name in re.findall(r'"href"\s*:\s*"/category/[^\"]+".*?"children"\s*:\s*"([^\"]+)"', window):
        add_unique(categories, clean_text(json_unescape(name)))

    if categories:
        return ", ".join(categories)
    return ""


def parse_bot_detail(page_url: str, raw_html: str) -> BotRecord:
    prepared = prepare_html(raw_html)
    soup = BeautifulSoup(raw_html, "html.parser")
    username = extract_username(page_url, prepared)

    record = BotRecord(
        id=extract_bot_id(prepared, username),
        title=extract_title(soup, prepared),
        username=username,
        telegram_url=extract_telegram_url(soup, prepared, username),
        page_url=page_url,
        description=extract_string_field(prepared, "description"),
        short_description=extract_string_field(prepared, "bio"),
        avatar=extract_avatar(soup, prepared, username),
        likes=extract_int_field(prepared, "auto_count_users_favorited"),
        comments=extract_int_field(prepared, "auto_count_comments"),
        users=extract_int_field(prepared, "bot_active_users"),
        update_date=extract_string_field(prepared, "tg_data_updated_at") or extract_string_field(prepared, "updatedAt"),
        commands=extract_commands(prepared),
        tags=extract_detail_categories(soup),
        status=extract_status(prepared),
    )

    if not record.title:
        record.title = record.short_description or record.username
    if not record.telegram_url and record.username:
        record.telegram_url = f"https://t.me/{record.username}?start=tgdyk_com"
    record.telegram_handle = extract_telegram_handle(record.telegram_url, record.username)
    return record


def extract_username(page_url: str, prepared_html: str) -> str:
    username = extract_string_field(prepared_html, "username")
    if username:
        return username
    return Path(urlparse(page_url).path).name


def extract_external_links(raw_html: str, telegram_url: str) -> str:
    urls: list[str] = []
    for anchor in BeautifulSoup(raw_html, "html.parser").find_all("a", href=True):
        href = attr_to_str(anchor.get("href"))
        if href and href not in {telegram_url, "#"} and not href.startswith("mailto:"):
            add_unique(urls, urljoin(BASE_URL, href) if href.startswith("/") else href)
    return ", ".join(urls)


def detect_telegram_type(telegram_url: str, prepared_html: str) -> str:
    if "/joinchat/" in telegram_url or "t.me/joinchat" in telegram_url:
        return "group"
    if "/channel/" in telegram_url or "telegram.me/s/" in telegram_url:
        return "channel"
    if re.search(r"t\.me/[A-Za-z0-9_]+", telegram_url):
        return "bot"
    if "group" in prepared_html.lower() or "channel" in prepared_html.lower():
        return "group"
    return "unknown"


def extract_telegram_members(prepared_html: str) -> tuple[int | None, int | None]:
    members = None
    match = re.search(r"([\d\s\xa0]+)\s*(members|subscribers|подписчик|участник)", prepared_html, re.I)
    if match:
        members = parse_int(match.group(1))
    return members, members


def extract_telegram_handle(telegram_url: str, username: str) -> str:
    if telegram_url:
        match = re.search(r"(?:t\.me|telegram\.me)/([A-Za-z0-9_]+)", telegram_url)
        if match:
            return f"@{match.group(1)}"
    if username:
        return f"@{username}"
    return ""


def username_from_bot_url(bot_url: str) -> str:
    username = Path(urlparse(bot_url).path).name.strip()
    if username and username != "bots":
        return username
    return ""


def extract_bot_id(prepared_html: str, username: str) -> str:
    if username:
        match = re.search(rf'"id"\s*:\s*(\d+)\s*,\s*"username"\s*:\s*"{re.escape(username)}"', prepared_html)
        if match:
            return match.group(1)
    return ""


def extract_title(soup: BeautifulSoup, prepared_html: str) -> str:
    heading = soup.find("h1")
    if heading:
        return clean_text(heading.get_text(" "))
    return extract_string_field(prepared_html, "first_name")


def extract_telegram_url(soup: BeautifulSoup, prepared_html: str, username: str) -> str:
    for anchor in soup.find_all("a", href=True):
        href = attr_to_str(anchor.get("href"))
        if "t.me/" in href and username and username.lower() in href.lower():
            return href

    match = re.search(rf'https://t\.me/{re.escape(username)}(?:\?start=[A-Za-z0-9_]+)?', prepared_html, re.I)
    if match:
        return match.group(0)
    return ""


def extract_avatar(soup: BeautifulSoup, prepared_html: str, username: str) -> str:
    if username:
        for image in soup.find_all("img", src=True):
            src = attr_to_str(image.get("src"))
            alt = attr_to_str(image.get("alt"))
            if username.lower() in src.lower() or username.lower() in alt.lower():
                return src

        match = re.search(rf'https://api\.tgdyk\.com/uploads/[^"\s]+{re.escape(username)}[^"\s]+', prepared_html, re.I)
        if match:
            return match.group(0)

    match = re.search(r'https://api\.tgdyk\.com/uploads/thumbnail_avatar_[^"\s]+', prepared_html)
    if match:
        return match.group(0)
    return ""


def extract_detail_categories(soup: BeautifulSoup) -> str:
    categories: list[str] = []
    for anchor in soup.find_all("a", href=True):
        href = attr_to_str(anchor.get("href"))
        if href.startswith("/category/") or href.startswith(f"{BASE_URL}/category/"):
            text = clean_text(anchor.get_text(" "))
            if text and len(text) < 80:
                add_unique(categories, text)
        if len(categories) >= 5:
            break
    return ", ".join(categories)


def extract_commands(prepared_html: str) -> str:
    match = re.search(r'"commands"\s*:\s*\[(.*?)\]', prepared_html, re.S)
    if not match:
        return ""

    commands: list[str] = []
    for command, description in re.findall(
        r'"command"\s*:\s*"((?:\\.|[^"\\])*)".*?"description"\s*:\s*"((?:\\.|[^"\\])*)"',
        match.group(1),
        re.S,
    ):
        command_text = "/" + json_unescape(command).lstrip("/")
        description_text = clean_text(json_unescape(description))
        add_unique(commands, f"{command_text} - {description_text}" if description_text else command_text)
    return "; ".join(commands)


def extract_status(prepared_html: str) -> str:
    status_parts: list[str] = []
    for name in ("is_checked", "is_scam", "auto_is_banned", "is_useless", "is_adult"):
        value = extract_bool_field(prepared_html, name)
        if value is not None:
            status_parts.append(f"{name}={str(value).lower()}")
    return "; ".join(status_parts)


def extract_string_field(prepared_html: str, field_name: str) -> str:
    match = re.search(rf'"{re.escape(field_name)}"\s*:\s*"((?:\\.|[^"\\])*)"', prepared_html)
    if not match:
        return ""
    return clean_text(json_unescape(match.group(1)))


def extract_int_field(prepared_html: str, field_name: str) -> int | None:
    string_value = extract_string_field(prepared_html, field_name)
    if string_value:
        return parse_int(string_value)

    match = re.search(rf'"{re.escape(field_name)}"\s*:\s*(\d+)', prepared_html)
    if match:
        return parse_int(match.group(1))
    return None


def extract_bool_field(prepared_html: str, field_name: str) -> bool | None:
    match = re.search(rf'"{re.escape(field_name)}"\s*:\s*(true|false|null)', prepared_html)
    if not match or match.group(1) == "null":
        return None
    return match.group(1) == "true"


def json_unescape(value: str) -> str:
    try:
        return json.loads(f'"{value}"')
    except json.JSONDecodeError:
        return value.replace("\\n", "\n").replace("\\t", "\t")


def clean_text(value: str) -> str:
    return re.sub(r"\s+", " ", value).strip()


def parse_int(value: str) -> int | None:
    digits = re.sub(r"\D+", "", str(value))
    return int(digits) if digits else None


def add_unique(items: list[str], value: str) -> None:
    if value and value not in items:
        items.append(value)


def add_unique_entry(items: list[BotListing], listing: BotListing) -> None:
    if not any(existing.url == listing.url for existing in items):
        items.append(listing)


def attr_to_str(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, list):
        return " ".join(str(item) for item in value)
    return str(value)


def init_database(db_path: str) -> sqlite3.Connection:
    db_file = Path(db_path)
    db_file.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(db_file), timeout=30)
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS tgdyk_records (
            page_url TEXT PRIMARY KEY,
            id TEXT,
            category TEXT,
            title TEXT,
            username TEXT,
            telegram_url TEXT,
            telegram_handle TEXT,
            telegram_type TEXT,
            description TEXT,
            short_description TEXT,
            avatar TEXT,
            extra_links TEXT,
            likes INTEGER,
            comments INTEGER,
            users INTEGER,
            min_members INTEGER,
            max_members INTEGER,
            update_date TEXT,
            commands TEXT,
            tags TEXT,
            status TEXT,
            last_updated TEXT
        )
        """
    )
    conn.commit()
    return conn


def save_records_to_db(records: list[BotRecord], db_path: str) -> None:
    if not records:
        return
    conn = init_database(db_path)
    insert_sql = """
        INSERT INTO tgdyk_records (
            page_url, id, category, title, username, telegram_url, telegram_handle,
            telegram_type, description, short_description, avatar, extra_links,
            likes, comments, users, min_members, max_members, update_date,
            commands, tags, status, last_updated
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(page_url) DO UPDATE SET
            id=excluded.id,
            category=excluded.category,
            title=excluded.title,
            username=excluded.username,
            telegram_url=excluded.telegram_url,
            telegram_handle=excluded.telegram_handle,
            telegram_type=excluded.telegram_type,
            description=excluded.description,
            short_description=excluded.short_description,
            avatar=excluded.avatar,
            extra_links=excluded.extra_links,
            likes=excluded.likes,
            comments=excluded.comments,
            users=excluded.users,
            min_members=excluded.min_members,
            max_members=excluded.max_members,
            update_date=excluded.update_date,
            commands=excluded.commands,
            tags=excluded.tags,
            status=excluded.status,
            last_updated=excluded.last_updated
    """
    now = datetime.utcnow().isoformat()
    values = [
        (
            record.page_url,
            record.id,
            record.category,
            record.title,
            record.username,
            record.telegram_url,
            record.telegram_handle,
            record.telegram_type,
            record.description,
            record.short_description,
            record.avatar,
            record.extra_links,
            record.likes,
            record.comments,
            record.users,
            record.min_members,
            record.max_members,
            record.update_date,
            record.commands,
            record.tags,
            record.status,
            now,
        )
        for record in records
    ]
    conn.executemany(insert_sql, values)
    conn.commit()
    conn.close()


def is_majority_russian_text(text: str, threshold: float = 0.5) -> bool:
    if not text:
        return False
    letters = re.findall(r"[A-Za-zА-Яа-яЁё]", text)
    if not letters:
        return False
    russian_letters = sum(1 for ch in letters if re.match(r"[А-Яа-яЁё]", ch))
    return russian_letters / len(letters) >= threshold


def has_russian_description(record: BotRecord, threshold: float = 0.5) -> bool:
    text = record.description or record.short_description or record.title
    return is_majority_russian_text(text, threshold)


def record_matches_filters(record: BotRecord, args: argparse.Namespace) -> bool:
    if not has_russian_description(record):
        return False

    type_filters = args.include_bots or args.include_groups or args.include_channels
    if type_filters and record.telegram_type:
        if record.telegram_type == "bot" and not args.include_bots:
            return False
        if record.telegram_type == "group" and not args.include_groups:
            return False
        if record.telegram_type == "channel" and not args.include_channels:
            return False

    if args.min_users and record.users is not None and record.users < args.min_users:
        return False
    if args.max_users and record.users is not None and record.users > args.max_users:
        return False
    if args.min_members and record.min_members is not None and record.min_members < args.min_members:
        return False
    if args.max_members and record.max_members is not None and record.max_members > args.max_members:
        return False
    if args.min_subscribers and record.telegram_type == "channel" and record.min_members is not None and record.min_members < args.min_subscribers:
        return False
    if args.max_subscribers and record.telegram_type == "channel" and record.max_members is not None and record.max_members > args.max_subscribers:
        return False

    return True


def filter_records(records: list[BotRecord], args: argparse.Namespace) -> list[BotRecord]:
    filtered = [record for record in records if record_matches_filters(record, args)]
    if args.target_count > 0:
        return filtered[: args.target_count]
    return filtered


def rank_records(records: list[BotRecord]) -> list[BotRecord]:
    ranked_records = sorted(records, key=lambda record: record.users or 0, reverse=True)
    for rank, record in enumerate(ranked_records, start=1):
        record.rank = rank
    return ranked_records


def save_records(records: list[BotRecord], output_dir: Path) -> tuple[Path, Path]:
    output_dir.mkdir(parents=True, exist_ok=True)
    rows: list[dict[str, object]] = []
    for record in records:
        row = asdict(record)
        row["telegram_handle"] = f"@{record.username}" if record.username else ""
        rows.append(row)

    dataframe = pd.DataFrame(rows)
    csv_path = output_dir / "tgdyk_bots.csv"
    xlsx_path = output_dir / "tgdyk_bots.xlsx"
    dataframe.to_csv(csv_path, index=False, encoding="utf-8-sig")
    dataframe.to_excel(xlsx_path, index=False)
    style_excel(xlsx_path)
    return csv_path, xlsx_path


def save_compact_bot_lists(all_bots: list[str], popular_bots: list[str], output_dir: Path) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    xlsx_path = output_dir / "tgdyk_bot_lists.xlsx"

    workbook = Workbook()
    all_sheet = cast(Worksheet, workbook.active)
    all_sheet.title = "all_bots"
    popular_sheet = cast(Worksheet, workbook.create_sheet("users_1000_plus"))

    fill_username_sheet(all_sheet, all_bots, "AllBotsTable")
    fill_username_sheet(popular_sheet, popular_bots, "Users1000PlusTable")

    workbook.save(xlsx_path)
    return xlsx_path


def fill_username_sheet(worksheet: Worksheet, bot_handles: list[str], table_name: str) -> None:
    worksheet.append(["bot"])
    for bot_handle in bot_handles:
        worksheet.append([bot_handle])

    worksheet.freeze_panes = "A2"
    worksheet.sheet_view.showGridLines = False
    worksheet.column_dimensions["A"].width = 28

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    for cell in worksheet["A"][1:]:
        cell.alignment = Alignment(horizontal="left")

    end_row = max(worksheet.max_row, 2)
    table = Table(displayName=table_name, ref=f"A1:A{end_row}")
    style = TableStyleInfo(name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=False)
    table.tableStyleInfo = style
    worksheet.add_table(table)


def style_excel(xlsx_path: Path) -> None:
    workbook = load_workbook(xlsx_path)
    worksheet = cast(Worksheet, workbook.active)
    worksheet.title = "TGDYK bots"
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(name="Arial", color="FFFFFF", bold=True)
    link_font = Font(name="Arial", color="0563C1", underline="single")
    body_font = Font(name="Arial", size=10)
    zebra_fill = PatternFill("solid", fgColor="F7FBFF")

    headers = [cell.value for cell in worksheet[1]]
    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    widths = {
        "rank": 8,
        "id": 10,
        "category": 34,
        "title": 34,
        "username": 24,
        "telegram_handle": 18,
        "telegram_url": 38,
        "page_url": 42,
        "description": 70,
        "short_description": 52,
        "avatar": 42,
        "likes": 10,
        "comments": 12,
        "users": 14,
        "update_date": 24,
        "commands": 54,
        "tags": 34,
        "status": 42,
    }

    for column_index, header in enumerate(headers, start=1):
        column_letter = get_column_letter(column_index)
        worksheet.column_dimensions[column_letter].width = widths.get(str(header), 18)

    table_ref = f"A1:{get_column_letter(worksheet.max_column)}{worksheet.max_row}"
    try:
        table = Table(displayName="TGDYKTable", ref=table_ref)
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium9",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        worksheet.add_table(table)
    except ValueError:
        pass

    for row_index, row in enumerate(worksheet.iter_rows(min_row=2), start=2):
        if row_index % 2 == 0:
            for cell in row:
                cell.fill = zebra_fill
        for cell in row:
            if not isinstance(cell, Cell):
                continue
            cell.font = body_font
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            header_name = headers[cell.column - 1]
            if header_name in {"telegram_url", "page_url", "avatar"} and cell.value:
                cell.hyperlink = Hyperlink(ref=cell.coordinate, target=str(cell.value))
                cell.font = link_font
            if header_name in {"users", "likes", "comments", "rank"}:
                cell.number_format = "#,##0"

    worksheet.sheet_view.showGridLines = False
    workbook.save(xlsx_path)


def enable_utf8_output() -> None:
    if sys.platform.startswith("win"):
        for stream in (sys.stdout, sys.stderr):
            if hasattr(stream, "reconfigure"):
                try:
                    cast(Any, stream).reconfigure(encoding="utf-8", errors="replace")
                except Exception:
                    pass


def run() -> None:
    enable_utf8_output()
    args = build_parser().parse_args()
    output_dir = Path(args.output_dir)
    parser = TGDYKParser(timeout=args.timeout, delay=args.delay, max_workers=args.workers)

    categories = parser.parse_category_links(DEFAULT_CATALOG_URL)
    if args.list_categories:
        for index, category in enumerate(categories, start=1):
            print(f"{index:>2}. {category.name} ({category.slug}) -> {category.url}")
        return

    if args.choose_category:
        print("Available categories:")
        for index, category in enumerate(categories, start=1):
            print(f"{index:>2}. {category.name} ({category.slug})")
        choice = input("Enter category number or slug: ").strip()
        if choice.isdigit():
            selected = categories[int(choice) - 1] if 1 <= int(choice) <= len(categories) else None
        else:
            selected = next((category for category in categories if category.slug.lower() == choice.lower() or category.name.lower() == choice.lower()), None)
        if not selected:
            raise SystemExit("Unknown category selection.")
        args.category_url = selected.url

    if args.category:
        selected_url = parser.find_category_url(args.category, categories)
        if not selected_url:
            raise SystemExit(f"Category not found: {args.category}")
        args.category_url = selected_url

    args.category_url = parser.find_category_url(args.category_url, categories) or args.category_url

    if args.compact_lists:
        all_bots, popular_bots = parser.parse_bot_lists(
            catalog_url=args.category_url,
            min_users=args.min_users or 1000,
            max_pages=args.max_pages,
        )
        xlsx_path = save_compact_bot_lists(all_bots, popular_bots, output_dir)
        print(f"Saved {len(all_bots)} all bots")
        print(f"Saved {len(popular_bots)} bots with {args.min_users or 1000}+ users")
        print(f"Excel: {xlsx_path}")
        return

    records = parser.parse_category(
        args.category_url,
        max_pages=args.max_pages,
        max_bots=args.max_bots,
    )

    save_records_to_db(records, args.db_path)
    exported_records = filter_records(records, args)
    csv_path, xlsx_path = save_records(exported_records, output_dir)

    if args.download_images:
        parser.download_avatars(records, output_dir / "images")

    print(f"Saved {len(records)} records")
    print(f"CSV: {csv_path}")
    print(f"Excel: {xlsx_path}")
