"""One action for the button "Занести результаты в базу и таблицу".

1. checks that result.xlsx can be written and keeps a copy of it;
2. loads every filled protocol of the selected season and tour into the DB
   (import_protocols_to_db.import_one_match);
3. writes the results of the season tour into result<N>.xlsx
   (export_results_from_db.main). Season standings are published separately.

Messages go to `log` in plain words; the return value is a summary.
"""

from contextlib import redirect_stdout
from datetime import datetime
from pathlib import Path
import io
import re
import shutil

import psycopg

from openpyxl import load_workbook

import export_results_from_db as export
import import_protocols_to_db as importer
import seeding

# Lines of the export worth showing to the user.
EXPORT_LINES = re.compile(
    r"КРУТИЛОВКА|РАВЕНСТВО|равенство|ПРОПУСК|сыграно матчей|Состав финала|"
    r"НЕ НАЙДЕНА|НЕОДНОЗНАЧНО|Обработано матчей"
)


def short_name(protocol_path):
    """'R1 Т1 TTF Shymkent - Хван Ман-гым' from the file path."""

    name = re.sub(r" Суперлига \d{4}$", "", protocol_path.stem)
    name = re.sub(r"\s*-\s*Протокол\s*", " ", name, count=1)

    return f"{protocol_path.parent.name} {name}"


def round_of(protocol_path):
    match = re.fullmatch(r"R(\d+)", protocol_path.parent.name)

    return int(match.group(1)) if match else None


def check_result_file(result_file):
    """The table must exist and must not be open in WPS / Excel."""

    if not Path(result_file).exists():
        raise FileNotFoundError(f"Не найдена итоговая таблица: {result_file}")

    try:
        with open(result_file, "r+b"):
            pass
    except PermissionError:
        raise PermissionError(
            "Итоговая таблица result.xlsx открыта. Закройте её и нажмите "
            "кнопку ещё раз."
        ) from None


def correct_match(protocol, output_dir, result_file, backup_dir, year, tour, reason, log, **callbacks):
    """Re-import exactly one match and stage the Excel files before committing."""
    protocol = Path(protocol).resolve()
    result_file = Path(result_file)
    number = round_of(protocol)
    if (protocol.parent.parent != Path(output_dir).resolve() or number not in seeding.ROUND_PAIRS
            or protocol.suffix.lower() != ".xlsx" or "протокол" not in protocol.stem.lower()
            or protocol.name.startswith("~$")):
        raise ValueError("Выберите протокол из папки R1–R8 выбранного тура.")
    if not reason.strip():
        raise ValueError("Укажите причину исправления.")
    application = importer.find_application_for_protocol(protocol)
    sources = (protocol, application, result_file)
    for path in sources:
        try:
            with path.open("r+b"):
                pass
        except PermissionError:
            raise PermissionError(f"Сохраните и закройте файл {path.name}.") from None
    backup = Path(backup_dir) / f"correction_{datetime.now():%Y%m%d_%H%M%S_%f}"
    stage = backup / "updated" / protocol.parent.name
    stage.mkdir(parents=True)
    for path in sources:
        shutil.copy2(path, backup / path.name)
        shutil.copy2(backup / path.name, stage / path.name)
    log(f"Резервная копия до импорта: {backup}")
    with psycopg.connect(**importer.DB_CONFIG, connect_timeout=12) as conn:
        # The importer uses a nested transaction. Keep the outer one open for the export.
        with conn.transaction():
            result = importer.import_one_match(
                conn, stage / protocol.name, year=year, season_tour=tour, round_number=number,
                correction_reason=reason, **callbacks
            )
            if result["status"] != "imported":
                raise ValueError("Исправленный протокол не загружен.")
            mid = result["match_id"]
            log(f"Матч № {mid}. Пересчёт таблицы тура…")
            output = io.StringIO()
            with redirect_stdout(output):
                export.main(tour, year=year, result_file=stage / result_file.name,
                            correction_conn=conn, corrected_match=mid)
            for path in sources:
                if path.read_bytes() != (backup / path.name).read_bytes():
                    raise ValueError(f"Файл изменился во время импорта: {path.name}. Повторите исправление.")
    try:
        # The application already has the same match ID. Keep its cached formulas.
        if result["wo_dq_games"]:
            (stage / protocol.name).replace(protocol)
        (stage / result_file.name).replace(result_file)
    except OSError as error:
        raise RuntimeError(f"Матч № {mid} исправлен в базе, но не все файлы обновились. "
                           f"Проверьте файлы в {stage}.") from error
    for line in output.getvalue().splitlines():
        if EXPORT_LINES.search(line):
            log(line)
    return mid


def enter_results(season_tour, log, output_dir, result_file, backup_dir,
                  use_tie_break=False,
                  tie_break_table=None, *, year, ask_card_reasons=None, ask_wo_reasons=None,
                  ask_dq_reasons=None, ask_bench_cards=None):
    """Loads the protocols and updates the tables; returns a summary dict."""

    summary = {
        "imported": [], "skipped": [], "empty": [], "errors": [],
        "ties": [], "notes": [], "backup": None,
        "tie_breaks": [], "tie_break_table": tie_break_table, "incomplete": [],
    }

    check_result_file(result_file)
    book = load_workbook(result_file)
    try:
        seeding.require_draw(book)
    finally:
        book.close()

    backup = Path(backup_dir) / f"result_{datetime.now():%Y-%m-%d_%H-%M-%S}.xlsx"
    backup.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(result_file, backup)
    summary["backup"] = backup

    output_dir = Path(output_dir)

    # No folder yet: nothing to load, the tables are still updated from the DB.
    protocols = importer.find_protocol_files(output_dir) if output_dir.exists() else []

    log(f"Протоколов найдено: {len(protocols)}")

    try:
        conn = psycopg.connect(**importer.DB_CONFIG)
    except psycopg.Error as error:
        raise ConnectionError(
            f"Не удалось подключиться к базе данных: {error}"
        ) from None

    with conn:

        for protocol in protocols:

            name = short_name(protocol)

            try:
                result = importer.import_one_match(
                    conn,
                    protocol,
                    year=year,
                    season_tour=season_tour,
                    round_number=round_of(protocol),
                    ask_card_reasons=ask_card_reasons,
                    ask_wo_reasons=ask_wo_reasons,
                    ask_dq_reasons=ask_dq_reasons,
                    ask_bench_cards=ask_bench_cards
                )

            except PermissionError:
                summary["errors"].append((name, "файл открыт, закройте его"))
                log(f"✗ {name}: файл открыт в WPS, закройте его")
                continue

            except Exception as error:  # noqa: BLE001 - every protocol is reported
                text = str(error).replace("\n", "\n      ")
                summary["errors"].append((name, str(error)))
                log(f"✗ {name}:\n      {text}")
                continue

            if result["status"] == "empty":
                summary["empty"].append(name)
                continue

            if result["status"] == "skipped":
                summary["skipped"].append(name)
                continue

            summary["imported"].append(name)

            if result["walkover_winner"]:
                details = f"неявка команды, победа: {result['walkover_winner']}"
            else:
                details = f"игр {result['games'] + result['doubles']}"
                if result["wo_dq_games"]:
                    details += f", из них WO/DQ {result['wo_dq_games']}"
                if result["cards"]:
                    details += f", карточек {result['cards']}"

            log(f"✓ {name}: загружен ({details})")

    log(
        f"В базе: новых {len(summary['imported'])}, "
        f"загружены раньше {len(summary['skipped'])}, "
        f"ещё не заполнены {len(summary['empty'])}, "
        f"с ошибками {len(summary['errors'])}"
    )

    # ---- result<N>.xlsx ----
    log(f"Запись в таблицу тура {Path(result_file).name}...")

    output = io.StringIO()

    with redirect_stdout(output):
        export.main(season_tour, use_tie_break, tie_break_table,
                    year=year, result_file=Path(result_file))

    for line in output.getvalue().splitlines():

        if not EXPORT_LINES.search(line):
            continue

        line = line.strip()

        # Keep the full tour in the log, but only the selected tables in the dialog.
        log(line)
        if "ПРОПУСК" in line or "НЕ НАЙДЕНА" in line or "НЕОДНОЗНАЧНО" in line:
            summary["notes"].append(line)
            continue
        if not export.table_selected(line.partition("] ")[0].removeprefix("["), tie_break_table):
            continue

        if "КРУТИЛОВКА" in line:
            summary["tie_breaks"].append(line)
        elif "РАВЕНСТВО" in line:
            summary["ties"].append(line)
        elif "сыграно матчей" in line or "Состав финала" in line:
            summary["incomplete"].append(line)

    log("Таблица тура обновлена.")

    return summary
