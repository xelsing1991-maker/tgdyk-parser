from __future__ import annotations

from dataclasses import dataclass
from typing import Any


@dataclass
class LauncherOption:
    name: str
    help: str
    prompt: str
    flag: str | None = None
    cast: type = str
    default: Any = None
    optional: bool = True


LAUNCHER_OPTIONS = [
    LauncherOption(
        name="category",
        help="Category slug or name to parse (e.g. games, chatting).",
        prompt="Enter category slug or name (leave empty for default): ",
        flag="--category",
        optional=True,
    ),
    LauncherOption(
        name="category_url",
        help="Category URL to parse directly.",
        prompt="Enter category URL (leave empty to use category/slug instead): ",
        flag="--category-url",
        optional=True,
    ),
    LauncherOption(
        name="min_users",
        help="Minimum active users required for a bot.",
        prompt="Enter minimum users (0 = no filter): ",
        flag="--min-users",
        cast=int,
        default=0,
        optional=True,
    ),
    LauncherOption(
        name="target_count",
        help="Count of bots to collect before stopping.",
        prompt="Enter target count (0 = no limit): ",
        flag="--target-count",
        cast=int,
        default=0,
        optional=True,
    ),
    LauncherOption(
        name="max_pages",
        help="Maximum number of pages to scan.",
        prompt="Enter max pages (0 = all pages): ",
        flag="--max-pages",
        cast=int,
        default=0,
        optional=True,
    ),
    LauncherOption(
        name="max_bots",
        help="Maximum number of bot detail pages to load.",
        prompt="Enter max bots (0 = no limit): ",
        flag="--max-bots",
        cast=int,
        default=0,
        optional=True,
    ),
    LauncherOption(
        name="download_images",
        help="Download bot avatars.",
        prompt="Download avatars? (y/N): ",
        flag="--download-images",
        cast=bool,
        default=False,
        optional=True,
    ),
    LauncherOption(
        name="output_dir",
        help="Output directory for results.",
        prompt="Enter output directory (default output/interactive): ",
        flag="--output-dir",
        default="output/interactive",
        optional=True,
    ),
]
