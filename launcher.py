from __future__ import annotations

import argparse
import csv
import re
import pandas as pd
import subprocess
import sys
from pathlib import Path

from launcher_helpers import LAUNCHER_OPTIONS
from launcher_profiles import DEFAULT_CATALOG_URL, PRESET_PROFILES


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Запуск парсера TGDYK с профилями и интерактивным меню.")
    parser.add_argument("profile", nargs="?", default="interactive", help="Имя профиля запуска.")
    parser.add_argument("--list", action="store_true", help="Показать доступные профили.")
    parser.add_argument("--interactive", action="store_true", help="Запустить интерактивный режим.")
    parser.add_argument("--category", help="Слаг или название категории для парсинга.")
    parser.add_argument("--category-url", help="URL категории для парсинга.")
    parser.add_argument("--min-users", type=int, default=0, help="Минимальное число пользователей.")
    parser.add_argument("--max-users", type=int, default=0, help="Максимальное число пользователей.")
    parser.add_argument("--min-members", type=int, default=0, help="Минимальное число участников группы/канала.")
    parser.add_argument("--max-members", type=int, default=0, help="Максимальное число участников группы/канала.")
    parser.add_argument("--min-subscribers", type=int, default=0, help="Минимальное число подписчиков канала.")
    parser.add_argument("--max-subscribers", type=int, default=0, help="Максимальное число подписчиков канала.")
    parser.add_argument("--include-bots", action="store_true", help="Включать ботов в результат.")
    parser.add_argument("--include-groups", action="store_true", help="Включать группы в результат.")
    parser.add_argument("--include-channels", action="store_true", help="Включать каналы в результат.")
    parser.add_argument("--workers", type=int, default=10, help="Количество параллельных потоков.")
    parser.add_argument("--db-path", default="output/interactive/tgdyk_records.db", help="Путь до sqlite базы данных.")
    parser.add_argument("--target-count", type=int, default=0, help="Целевое число ботов для парсинга.")
    parser.add_argument("--max-pages", type=int, default=0, help="Максимум страниц для сканирования.")
    parser.add_argument("--max-bots", type=int, default=0, help="Максимум страниц ботов для загрузки.")
    parser.add_argument("--download-images", action="store_true", help="Скачать аватарки.")
    parser.add_argument("--output-dir", default="output/interactive", help="Папка для результатов.")
    parser.add_argument("--compact-lists", action="store_true", help="Создать компактный Excel со списком @ботов.")
    parser.add_argument("--category-index", action="store_true", help="Парсить категории прямо со страницы /category.")
    parser.add_argument("--manual", nargs=argparse.REMAINDER, help="Передать любые аргументы main.py после этого флага.")
    return parser


def render_profile_list() -> None:
    print("Доступные профили запуска:")
    for name, config in PRESET_PROFILES.items():
        print(f"{name}: {config['description']}")


def build_command_from_args(args: argparse.Namespace) -> list[str]:
    command = [sys.executable, "main.py"]
    if args.category_url:
        command.extend(["--category-url", args.category_url])
    elif args.category:
        command.extend(["--category", args.category])
    if args.min_users:
        command.extend(["--min-users", str(args.min_users)])
    if args.max_users:
        command.extend(["--max-users", str(args.max_users)])
    if args.min_members:
        command.extend(["--min-members", str(args.min_members)])
    if args.max_members:
        command.extend(["--max-members", str(args.max_members)])
    if args.min_subscribers:
        command.extend(["--min-subscribers", str(args.min_subscribers)])
    if args.max_subscribers:
        command.extend(["--max-subscribers", str(args.max_subscribers)])
    if args.include_bots:
        command.append("--include-bots")
    if args.include_groups:
        command.append("--include-groups")
    if args.include_channels:
        command.append("--include-channels")
    if args.workers:
        command.extend(["--workers", str(args.workers)])
    if args.db_path:
        command.extend(["--db-path", args.db_path])
    if args.target_count:
        command.extend(["--target-count", str(args.target_count)])
    if args.max_pages:
        command.extend(["--max-pages", str(args.max_pages)])
    if args.max_bots:
        command.extend(["--max-bots", str(args.max_bots)])
    if args.download_images:
        command.append("--download-images")
    if args.compact_lists:
        command.append("--compact-lists")
    if args.category_index:
        command.extend(["--category-url", "https://tgdyk.com/category"])
    command.extend(["--output-dir", args.output_dir])
    return command


def run_command(command: list[str]) -> None:
    print("Запуск:", " ".join(command))
    subprocess.run(command, check=False)


def run_profile(profile_name: str) -> None:
    profile = PRESET_PROFILES.get(profile_name)
    if not profile:
        print(f"Профиль не найден: {profile_name}")
        return
    command = [sys.executable, "main.py"] + profile["args"]
    run_command(command)


def parse_category_list(output: str) -> list[tuple[str, str, str]]:
    categories: list[tuple[str, str, str]] = []
    for line in output.splitlines():
        line = line.strip()
        if not line:
            continue
        match = re.match(r"^\d+\.\s*(.+?)\s*\(([^)]+)\)\s*->\s*(.+)$", line)
        if match:
            categories.append((match.group(1), match.group(2), match.group(3)))
    return categories


def load_site_categories() -> list[tuple[str, str, str]]:
    command = [sys.executable, "main.py", "--list-categories"]
    result = subprocess.run(
        command,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    if result.returncode != 0:
        print("Не удалось получить категории с сайта.")
        if result.stderr:
            print(result.stderr)
        return []
    if not result.stdout:
        print("Не удалось получить список категорий: пустой вывод.")
        return []
    return parse_category_list(result.stdout)


def choose_category_from_site() -> str | None:
    categories = load_site_categories()
    if not categories:
        return None
    print("Доступные категории:")
    for index, (name, slug, url) in enumerate(categories, start=1):
        print(f"{index}. {name} ({slug})")
    choice = input("Выберите номер категории или введите slug/URL: ").strip()
    if not choice:
        return None
    if choice.isdigit():
        index = int(choice) - 1
        if 0 <= index < len(categories):
            return categories[index][2]
    if choice.startswith("http"):
        return choice
    return choice


def is_majority_russian_text(text: str, threshold: float = 0.5) -> bool:
    if not text:
        return False
    letters = re.findall(r"[A-Za-zА-Яа-яЁё]", text)
    if not letters:
        return False
    russian_letters = sum(1 for ch in letters if re.match(r"[А-Яа-яЁё]", ch))
    return russian_letters / len(letters) >= threshold


def sanitize_folder_name(value: str) -> str:
    value = value.strip()
    if not value:
        return "unknown"
    sanitized = re.sub(r"[^0-9A-Za-zА-Яа-яЁё_\- ]+", "", value)
    sanitized = re.sub(r"\s+", "_", sanitized).strip("_ ")
    return sanitized or "unknown"


def split_csv_by_category(source_csv: Path, target_root: Path, chunk_size: int = 50) -> None:
    if not source_csv.exists():
        print(f"CSV-файл не найден: {source_csv}")
        return

    target_root.mkdir(parents=True, exist_ok=True)
    grouped: dict[str, list[dict[str, str]]] = {}

    if source_csv.is_dir():
        excel_candidate = source_csv / "tgdyk_bots.xlsx"
        csv_candidate = source_csv / "tgdyk_bots.csv"
        if excel_candidate.exists():
            source_csv = excel_candidate
        else:
            source_csv = csv_candidate
            if not source_csv.exists():
                print(f"Не найден файл tgdyk_bots.xlsx или tgdyk_bots.csv в папке: {source_csv.parent}")
                return

    if source_csv.suffix.lower() == ".xlsx":
        rows = pd.read_excel(source_csv, dtype=str).fillna("").to_dict(orient="records")
    else:
        with source_csv.open("r", encoding="utf-8-sig", newline="") as csv_file:
            reader = csv.DictReader(csv_file)
            rows = [row for row in reader]

    for row in rows:
        description = (row.get("description") or row.get("short_description") or "").strip()
        if not is_majority_russian_text(description):
            continue
        telegram_handle = (row.get("telegram_handle") or row.get("username") or "").strip()
        if not telegram_handle.startswith("@"):
            continue
        category = (row.get("category") or row.get("tags") or row.get("title") or "no_category").strip() or "no_category"
        if "," in category:
            category = category.split(",")[0].strip()
        grouped.setdefault(category, []).append({"@канал": telegram_handle, "description": description})

    for category, records in grouped.items():
        folder = target_root / sanitize_folder_name(category)
        folder.mkdir(parents=True, exist_ok=True)
        for idx in range(0, len(records), chunk_size):
            chunk = records[idx : idx + chunk_size]
            suffix = f"_{idx // chunk_size + 1}" if idx // chunk_size > 0 else ""
            filename = f"{sanitize_folder_name(category)}{suffix}.csv"
            file_path = folder / filename
            xlsx_path = folder / f"{sanitize_folder_name(category)}{suffix}.xlsx"
            chunk_df = pd.DataFrame(chunk)
            with file_path.open("w", encoding="utf-8-sig", newline="") as output_file:
                writer = csv.DictWriter(output_file, fieldnames=["@канал", "description"])
                writer.writeheader()
                writer.writerows(chunk)
            chunk_df.to_excel(xlsx_path, index=False)
            print(f"Создан файл: {file_path} ({len(chunk)} записей)")
            print(f"Создан файл: {xlsx_path} ({len(chunk)} записей)")

    print(f"Готово. Разбито по категориям в: {target_root}")


def ask_yes_no(prompt: str, default: bool = False) -> bool:
    default_letter = "Y" if default else "N"
    answer = input(f"{prompt} [{default_letter}/{'N' if default else 'Y'}]: ").strip().lower()
    if answer in {"y", "yes", "д", "да"}:
        return True
    if answer in {"n", "no", "н", "нет"}:
        return False
    return default


def ask_int(prompt: str, default: int = 0) -> int:
    answer = input(prompt).strip()
    if not answer:
        return default
    try:
        return int(answer)
    except ValueError:
        print("Введите число, пожалуйста.")
        return ask_int(prompt, default)


def interactive_launcher() -> list[str]:
    settings = {
        "category": "",
        "category_url": "",
        "min_users": 0,
        "max_users": 0,
        "min_members": 0,
        "max_members": 0,
        "min_subscribers": 0,
        "max_subscribers": 0,
        "target_count": 0,
        "max_pages": 0,
        "max_bots": 0,
        "download_images": False,
        "compact_lists": False,
        "category_index": False,
        "include_bots": False,
        "include_groups": False,
        "include_channels": False,
        "workers": 10,
        "db_path": "output/interactive/tgdyk_records.db",
        "output_dir": "output/interactive",
    }

    while True:
        print("\n=== Интерактивный лаунчер TGDYK ===")
        print("1. Выбор категории")
        print("2. Фильтры")
        print("3. Типы Telegram (боты / группы / каналы)")
        print("4. Режимы и вывод")
        print("5. Просмотреть текущие настройки")
        print("6. Запустить парсер")
        print("7. Парсить весь каталог 1000+ (русские описания)")
        print("9. Разбить CSV по категориям: по 50 каналов в файле, только русские descr")
        print("0. Выход")
        choice = input("Выберите пункт меню: ").strip()

        if choice == "0":
            return []
        if choice == "1":
            print("\n--- Выбор категории ---")
            print("1. Выбор категории по списку сайта")
            print("2. Ввести slug категории")
            print("3. Ввести URL категории")
            sub = input("Выберите опцию: ").strip()
            if sub == "1":
                selected = choose_category_from_site()
                if selected:
                    settings["category_url"] = selected
                    settings["category"] = ""
            elif sub == "2":
                settings["category"] = input("Введите slug или название категории: ").strip()
                settings["category_url"] = ""
            elif sub == "3":
                settings["category_url"] = input("Введите полный URL категории: ").strip()
                settings["category"] = ""
            continue
        if choice == "2":
            print("\n--- Фильтры ---")
            settings["min_users"] = ask_int("Минимум пользователей в группе (0 = без фильтра): ", settings["min_users"])
            settings["max_users"] = ask_int("Максимум пользователей в группе (0 = без фильтра): ", settings["max_users"])
            settings["min_members"] = ask_int("Минимум участников группы/канала (0 = без фильтра): ", settings.get("min_members", 0))
            settings["max_members"] = ask_int("Максимум участников группы/канала (0 = без фильтра): ", settings.get("max_members", 0))
            settings["min_subscribers"] = ask_int("Минимум подписчиков канала (0 = без фильтра): ", settings.get("min_subscribers", 0))
            settings["max_subscribers"] = ask_int("Максимум подписчиков канала (0 = без фильтра): ", settings.get("max_subscribers", 0))
            settings["target_count"] = ask_int("Целевое количество ботов (0 = без лимита): ", settings["target_count"])
            settings["max_pages"] = ask_int("Максимум страниц для сканирования (0 = все): ", settings["max_pages"])
            settings["max_bots"] = ask_int("Максимум ботов для подробного парсинга (0 = без лимита): ", settings["max_bots"])
            continue
        if choice == "3":
            print("\n--- Типы Telegram ---")
            settings["include_bots"] = ask_yes_no("Включать ботов?")
            settings["include_groups"] = ask_yes_no("Включать группы?")
            settings["include_channels"] = ask_yes_no("Включать каналы?")
            continue
        if choice == "4":
            print("\n--- Режимы и вывод ---")
            settings["download_images"] = ask_yes_no("Скачать аватарки?")
            settings["compact_lists"] = ask_yes_no("Создать компактный Excel со списком @ботов?")
            settings["category_index"] = ask_yes_no("Использовать страницу /category для парсинга категорий?")
            settings["workers"] = ask_int("Количество потоков для парсинга (по умолчанию 10): ", settings.get("workers", 10))
            settings["db_path"] = input(f"Путь до sqlite базы [{settings.get('db_path', 'output/interactive/tgdyk_records.db')}]: ").strip() or settings.get("db_path", "output/interactive/tgdyk_records.db")
            output_dir = input(f"Папка для результатов [{settings['output_dir']}]: ").strip()
            if output_dir:
                settings["output_dir"] = output_dir
            continue
        if choice == "5":
            print("\n--- Текущие настройки ---")
            print(f"Категория slug: {settings['category']}")
            print(f"Категория URL: {settings['category_url']}")
            print(f"Мин. пользователей: {settings['min_users']}")
            print(f"Макс. пользователей: {settings['max_users']}")
            print(f"Мин. участников: {settings['min_members']}")
            print(f"Макс. участников: {settings['max_members']}")
            print(f"Мин. подписчиков: {settings['min_subscribers']}")
            print(f"Макс. подписчиков: {settings['max_subscribers']}")
            print(f"Типы: боты={'Да' if settings['include_bots'] else 'Нет'}, группы={'Да' if settings['include_groups'] else 'Нет'}, каналы={'Да' if settings['include_channels'] else 'Нет'}")
            print(f"Целевое количество ботов: {settings['target_count']}")
            print(f"Макс. страниц: {settings['max_pages']}")
            print(f"Макс. ботов: {settings['max_bots']}")
            print(f"Скачать аватарки: {'Да' if settings['download_images'] else 'Нет'}")
            print(f"Компактный список: {'Да' if settings['compact_lists'] else 'Нет'}")
            print(f"Использовать /category: {'Да' if settings['category_index'] else 'Нет'}")
            print(f"Папка вывода: {settings['output_dir']}")
            continue
        if choice == "6":
            command = [sys.executable, "main.py"]
            if settings["category_url"]:
                command.extend(["--category-url", settings["category_url"]])
            elif settings["category"]:
                command.extend(["--category", settings["category"]])
            if settings["min_users"]:
                command.extend(["--min-users", str(settings["min_users"])])
            if settings["max_users"]:
                command.extend(["--max-users", str(settings["max_users"])])
            if settings.get("min_members"):
                command.extend(["--min-members", str(settings["min_members"])])
            if settings.get("max_members"):
                command.extend(["--max-members", str(settings["max_members"])])
            if settings.get("min_subscribers"):
                command.extend(["--min-subscribers", str(settings["min_subscribers"])])
            if settings.get("max_subscribers"):
                command.extend(["--max-subscribers", str(settings["max_subscribers"])])
            if settings.get("include_bots"):
                command.append("--include-bots")
            if settings.get("include_groups"):
                command.append("--include-groups")
            if settings.get("include_channels"):
                command.append("--include-channels")
            if settings.get("workers"):
                command.extend(["--workers", str(settings["workers"])])
            if settings.get("db_path"):
                command.extend(["--db-path", settings["db_path"]])
            if settings["target_count"]:
                command.extend(["--target-count", str(settings["target_count"])])
            if settings["max_pages"]:
                command.extend(["--max-pages", str(settings["max_pages"])])
            if settings["max_bots"]:
                command.extend(["--max-bots", str(settings["max_bots"])])
            if settings["download_images"]:
                command.append("--download-images")
            if settings["compact_lists"]:
                command.append("--compact-lists")
            if settings["category_index"]:
                command.extend(["--category-url", "https://tgdyk.com/category"])
            command.extend(["--output-dir", settings["output_dir"]])
            return command
        if choice == "7":
            command = [
                sys.executable,
                "main.py",
                "--category-url",
                DEFAULT_CATALOG_URL,
                "--min-users",
                "1000",
                "--include-bots",
                "--include-groups",
                "--include-channels",
                "--output-dir",
                "output/bots_1000_plus_all",
            ]
            print("\n--- Пункт 7: подробный отчет запуска ---")
            print(f"Категория для парсинга: {DEFAULT_CATALOG_URL}")
            print("Фильтр пользователей: min-users=1000")
            print("Типы данных: боты, группы, каналы")
            print("Формат вывода: CSV и Excel, база данных не используется напрямую")
            print(f"Папка вывода: output/bots_1000_plus_all")
            print("Команда будет выполнена как:")
            print(" ".join(command))
            print("Запуск парсера...\n")
            return command
        if choice == "9":
            print("\n--- Опция 9: Разбить CSV по категориям ---")
            default_source = Path(settings["output_dir"]) / "tgdyk_bots.csv"
            source_csv_input = input(f"Введите путь к исходному CSV или папке [{default_source}]: ").strip() or str(default_source)
            source_path = Path(source_csv_input)
            if source_path.is_dir() or (source_path.suffix == "" and not source_path.exists()):
                source_path = source_path / "tgdyk_bots.csv"
            default_target = Path(settings["output_dir"]) / "split_categories"
            target_root = input(f"Введите папку для разделённых CSV [{default_target}]: ").strip() or str(default_target)
            split_csv_by_category(source_path, Path(target_root))
            continue
        print("Неверный выбор. Введите число от 0 до 9.")


def main() -> None:
    parser = build_parser()
    args = parser.parse_args()

    if args.list:
        render_profile_list()
        return

    if args.profile != "interactive" and not args.interactive:
        run_profile(args.profile)
        return

    if args.manual is not None:
        command = [sys.executable, "main.py"] + args.manual
        run_command(command)
        return

    if args.interactive or args.profile == "interactive":
        command = interactive_launcher()
        if not command:
            print("Выход.")
            return
        run_command(command)
        return

    command = build_command_from_args(args)
    run_command(command)


if __name__ == "__main__":
    main()
