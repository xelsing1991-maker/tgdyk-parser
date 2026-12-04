from __future__ import annotations

DEFAULT_CATEGORY_URL = "https://tgdyk.com/category/tg-chat-activities"
DEFAULT_CATALOG_URL = "https://tgdyk.com/bots"
DEFAULT_OUTPUT_DIR = "output"

PRESET_PROFILES = {
    "all_default": {
        "description": "Parse default category with no filters.",
        "args": [],
    },
    "list_categories": {
        "description": "List available categories from TGDYK.",
        "args": ["--list-categories"],
    },
    "choose_category": {
        "description": "Choose category interactively from catalog.",
        "args": ["--choose-category"],
    },
    "top_1000_plus": {
        "description": "Parse bots from catalog with 1000+ users, limit 100 bots.",
        "args": ["--category-url", DEFAULT_CATALOG_URL, "--min-users", "1000", "--target-count", "100", "--output-dir", f"{DEFAULT_OUTPUT_DIR}/bots_1000_plus"],
    },
    "all_1000_plus": {
        "description": "Parse all bots from catalog with 1000+ users.",
        "args": ["--category-url", DEFAULT_CATALOG_URL, "--min-users", "1000", "--output-dir", f"{DEFAULT_OUTPUT_DIR}/bots_1000_plus_all"],
    },
    "games_category": {
        "description": "Parse bots from the games category.",
        "args": ["--category", "games", "--output-dir", f"{DEFAULT_OUTPUT_DIR}/games"],
    },
    "chatting_category": {
        "description": "Parse chatting category bots with minimum 500 users.",
        "args": ["--category", "chatting", "--min-users", "500", "--output-dir", f"{DEFAULT_OUTPUT_DIR}/chatting_500_plus"],
    },
    "compact_list": {
        "description": "Create compact Excel with @bot lists from catalog.",
        "args": ["--compact-lists", "--category-url", DEFAULT_CATALOG_URL, "--output-dir", f"{DEFAULT_OUTPUT_DIR}/compact_bot_lists"],
    },
    "limited_scan": {
        "description": "Parse 20 bots from default category for a quick check.",
        "args": ["--max-pages", "1", "--max-bots", "20", "--output-dir", f"{DEFAULT_OUTPUT_DIR}/test_run"],
    },
    "download_images": {
        "description": "Parse the default category and download avatars.",
        "args": ["--download-images", "--output-dir", f"{DEFAULT_OUTPUT_DIR}/with_images"],
    },
    "custom_manual": {
        "description": "Run main.py with a custom set of manual arguments.",
        "args": [],
    },
}
