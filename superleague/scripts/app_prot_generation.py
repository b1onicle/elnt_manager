from builtins import getattr
from difflib import SequenceMatcher
import os
import re
import sys
import threading
import traceback
from concurrent.futures import Future
from datetime import datetime
from pathlib import Path
import shutil

import pandas as pd
import tkinter as tk
from tkinter import ttk, messagebox, simpledialog, filedialog
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Side

import tour_settings
from result_layout import place_column
import seeding
from seeding_dialog import EqualSeedsDialog, SeedingDialog

if getattr(sys, "frozen", False):
    # Программа запущена как EXE
    BASE_DIR = os.path.dirname(sys.executable)
else:
    # Программа запущена через Python
    BASE_DIR = os.path.dirname(
        os.path.dirname(os.path.abspath(__file__))
    )

# ============================================================
# НАСТРОЙКИ
# ============================================================

ROUND_PAIRS = seeding.ROUND_PAIRS
TOTAL_TOURS = len(ROUND_PAIRS)
FIRST_FINAL_TOUR = seeding.FIRST_FINAL_TOUR

PLAYERS_FILE = os.path.join(BASE_DIR, "data", "export_players.xlsx")
RANKING_FILE = os.path.join(BASE_DIR, "data", "ranking.xlsx")
RANKING_ALIASES_FILE = os.path.join(BASE_DIR, "data", "ranking_aliases.xlsx")

APPLICATION_TEMPLATE = os.path.join(
    BASE_DIR, "templates", "application.xlsx"
)

PROTOCOL_TEMPLATE = os.path.join(
    BASE_DIR, "templates", "protocol.xlsx"
)

TOUR_SETTINGS_FILE = os.path.join(BASE_DIR, "data", "tour_settings.json")
BACKUP_DIR = os.path.join(BASE_DIR, "backup")

# Each season directory holds result1.xlsx ... result4.xlsx and result_total.xlsx.
RESULT_TEMPLATE = os.path.join(BASE_DIR, "templates", "result.xlsx")
RESULT_SHEET = "res"
# Player filter for the original site export
PLAYERS_LEAGUE = 1
PLAYERS_TOUR_PREFIX = "Тур "
PLAYERS_TOUR_VALUE = "Да"
PLAYER_NAME_COLUMN = "Имя в заявку"

# Kazakhstan rating list: header row, rating column and place column
RANKING_HEADER_ROW = 6
RANKING_RATING_COLUMN = "Rж"
RANKING_WEIGHT_COLUMN = "N"
RANKING_PLACE_COLUMN = "Nж"
RANKING_NAME_COLUMN = "Ф.И.О."
RANKING_BIRTH_DATE_COLUMN = "Гр"

# Similar names (typos) are accepted only with the same birth date
FUZZY_MATCH_THRESHOLD = 0.85

# Manual name mapping: application name -> name in the rating list
ALIASES_PLAYER_COLUMN = "Имя в заявку"
ALIASES_RANKING_COLUMN = "Имя в рейтинге"
PLAYER_RATING_COLUMN = "Рейтинг"
PLAYER_PLACE_COLUMN = "Место в рейтинге"



# ============================================================
# ПУТИ К ФАЙЛАМ
# ============================================================

if getattr(sys, "frozen", False):
    # Если программа запущена как EXE
    BASE_DIR = os.path.dirname(sys.executable)
    RESOURCE_DIR = sys._MEIPASS
else:
    # Если программа запущена через Python
    BASE_DIR = os.path.dirname(
        os.path.dirname(os.path.abspath(__file__))
    )
    RESOURCE_DIR = BASE_DIR


def resource_path(relative_path):
    """Путь к файлам ресурсов, в том числе внутри EXE."""
    return os.path.join(RESOURCE_DIR, relative_path)


OUTPUT_DIR = os.path.join(BASE_DIR, "outputs")

os.makedirs(OUTPUT_DIR, exist_ok=True)


# ============================================================
# ДАТА И ВРЕМЯ ТУРА
# ============================================================

def load_tour_settings():
    """Saved tour settings; raises ValueError while they are missing or wrong."""

    settings = tour_settings.load(TOUR_SETTINGS_FILE)

    if settings is None:
        raise ValueError(
            "Не заданы дата и место проведения тура. "
            "Нажмите кнопку «Указать» справа."
        )

    problems = tour_settings.check(settings)

    if problems:
        raise ValueError(
            "Проверьте дату и место проведения:\n" + "\n".join(problems)
        )

    return settings


def get_tour_stage(tour_number):
    """Определяет этап соревнований."""

    if tour_number <= 5:
        return "Подгруппы"

    return "Финальные игры"


# ============================================================
# ЗАГРУЗКА ИГРОКОВ
# ============================================================

def make_application_name(last_name, first_name):
    """Builds the application name: 'SURNAME Name'."""

    last_name = " ".join(str(last_name).split()).upper()
    first_name = " ".join(str(first_name).split())

    return f"{last_name} {first_name}".strip()


KAZAKH_LETTERS = str.maketrans("әғқңөұүһі", "агкноуухи")
LATIN_LOOKALIKES = str.maketrans("aceopxykmtbh", "асеорхукмтвн")
CYRILLIC_LETTER = re.compile("[а-я]")


def normalize_name(name):
    """Key for matching names.

    Collapses spaces, ignores case, ё -> е, Kazakh letters -> Russian ones,
    Latin look-alike letters inside Cyrillic words -> Cyrillic.
    """

    name = " ".join(str(name).split()).casefold()
    name = name.replace("ё", "е").translate(KAZAKH_LETTERS)

    words = [
        word.translate(LATIN_LOOKALIKES)
        if CYRILLIC_LETTER.search(word) else word
        for word in name.split()
    ]

    return " ".join(words)


def parse_birth_date(value):
    """Returns a date or None. 01.01.1970 is a placeholder in the export."""

    date = pd.to_datetime(value, dayfirst=True, errors="coerce")

    if pd.isna(date) or (date.year, date.month, date.day) == (1970, 1, 1):
        return None

    return date.date()


def format_birth_date(date):
    return date.strftime("%d.%m.%Y") if date else "нет даты"


def load_ranking_aliases(log):
    """Returns {normalized application name: normalized rating name}."""

    if not os.path.exists(RANKING_ALIASES_FILE):
        return {}

    aliases = pd.read_excel(RANKING_ALIASES_FILE).dropna(
        subset=[ALIASES_PLAYER_COLUMN, ALIASES_RANKING_COLUMN]
    )

    result = {
        normalize_name(player_name): normalize_name(ranking_name)
        for player_name, ranking_name in zip(
            aliases[ALIASES_PLAYER_COLUMN],
            aliases[ALIASES_RANKING_COLUMN]
        )
    }

    log(f"Загружено ручных соответствий для рейтинга: {len(result)}")

    return result


def find_rating(name, birth_date, ranking, aliases, log):
    """Finds a player in the rating list. Returns a ranking entry or None.

    1. Manual alias from ranking_aliases.xlsx.
    2. Exact match of normalized names.
    3. Similar name with the same birth date. Similar names with another
       or unknown birth date are only reported for a manual check.
    """

    key = normalize_name(name)

    if key in aliases:
        entry = ranking.get(aliases[key])

        if entry is None:
            log(
                f"ВНИМАНИЕ: ручное соответствие для {name} указывает "
                f"на игрока, которого нет в рейтинге"
            )

        return entry

    if key in ranking:
        return ranking[key]

    candidates = []

    for ranking_key, entry in ranking.items():
        score = SequenceMatcher(None, key, ranking_key).ratio()

        if score >= FUZZY_MATCH_THRESHOLD:
            candidates.append((score, entry))

    candidates.sort(key=lambda item: item[0], reverse=True)

    confirmed = [
        entry for _, entry in candidates
        if birth_date is not None and entry["birth_date"] == birth_date
    ]

    if len(confirmed) == 1:
        entry = confirmed[0]

        log(
            f"Рейтинг по похожему имени и дате рождения: "
            f"{name} → {entry['name']} ({entry['rating']})"
        )

        return entry

    for score, entry in candidates:
        log(
            f"ПРОВЕРЬ ВРУЧНУЮ: {name} ({format_birth_date(birth_date)}) "
            f"похож на {entry['name']} "
            f"({format_birth_date(entry['birth_date'])}), "
            f"сходство {score:.0%}. Рейтинг не поставлен."
        )

    return None


def load_ranking(log):
    """Returns {normalized name: entry} from the rating list."""

    ranking = pd.read_excel(
        RANKING_FILE,
        header=RANKING_HEADER_ROW - 1
    )

    places = pd.to_numeric(
        ranking[RANKING_PLACE_COLUMN],
        errors="coerce"
    )

    ratings = pd.to_numeric(
        ranking[RANKING_RATING_COLUMN],
        errors="coerce"
    )

    # Rows below the list (judge signature, cards table) have no place.
    valid = places.notna() & ratings.notna() & ranking[RANKING_NAME_COLUMN].notna()

    result = {}

    weights = pd.to_numeric(ranking[RANKING_WEIGHT_COLUMN], errors="coerce").fillna(0)
    for name, rating, place, birth_date, weight in zip(
        ranking.loc[valid, RANKING_NAME_COLUMN],
        ratings[valid],
        places[valid],
        ranking.loc[valid, RANKING_BIRTH_DATE_COLUMN],
        weights[valid]
    ):
        key = normalize_name(name)

        if key in result:
            raise ValueError(
                f"Игрок дважды встречается в рейтинге: {name.strip()}"
            )

        result[key] = {
            "name": " ".join(str(name).split()),
            "rating": int(rating),
            "weight": weight,
            "place": int(place),
            "birth_date": parse_birth_date(birth_date),
        }

    log(f"Загружен рейтинг: {len(result)} игроков")

    return result


def load_players(log, season_tour=None, players=None):
    """Loads the original export and keeps league players marked for the tour."""

    if players is None:
        players = pd.read_excel(PLAYERS_FILE)

    tour_columns = [
        column for column in players.columns
        if str(column).startswith(PLAYERS_TOUR_PREFIX)
    ]

    if season_tour is not None:
        tour_column = f"{PLAYERS_TOUR_PREFIX}{season_tour}"
        if tour_column not in tour_columns:
            raise ValueError(
                f"В export_players.xlsx нет столбца «{tour_column}». "
                f"Доступны: {', '.join(tour_columns) or 'нет'}."
            )
    elif len(tour_columns) == 1:
        tour_column = tour_columns[0]
    else:
        raise ValueError(
            "В файле игроков должна быть ровно одна колонка тура "
            f"(«Тур N»), найдено: {tour_columns}"
        )

    players = players[
        (players["Лига"] == PLAYERS_LEAGUE)
        & (
            players[tour_column].astype(str).str.strip()
            == PLAYERS_TOUR_VALUE
        )
    ].copy()

    # The same player may be registered in a team several times. Duplicates
    # are removed only among the registrations marked for the tour, so a mark
    # on an older registration is not lost. The export lists registrations
    # oldest first, so the last marked row is the newest one.
    # Patronymic, city and birth date are not compared: they often differ
    # only by typos between registrations.
    duplicate_key = [
        normalize_name(make_application_name(last_name, first_name))
        for last_name, first_name in zip(
            players["Фамилия"].fillna(""),
            players["Имя"].fillna("")
        )
    ]

    duplicates = players.assign(_key=duplicate_key).duplicated(
        subset=["Название", "_key"],
        keep="last"
    )

    for _, row in players[duplicates].iterrows():
        log(
            f"Дубль убран (оставлена последняя регистрация): "
            f"{row['Название']} — {row['Фамилия']} {row['Имя']}"
        )

    players = players[~duplicates]

    players[PLAYER_NAME_COLUMN] = [
        make_application_name(last_name, first_name)
        for last_name, first_name in zip(
            players["Фамилия"].fillna(""),
            players["Имя"].fillna("")
        )
    ]

    log(
        f"Игроков в заявку (лига {PLAYERS_LEAGUE}, "
        f"«{tour_column}» = {PLAYERS_TOUR_VALUE}): {len(players)}"
    )

    # Rating: players are listed by rating (desc), unrated ones go last
    # in their original order.
    ranking = load_ranking(log)
    aliases = load_ranking_aliases(log)

    entries = [
        find_rating(
            name,
            parse_birth_date(birth_date),
            ranking,
            aliases,
            log
        )
        for name, birth_date in zip(
            players[PLAYER_NAME_COLUMN],
            players["Дата рождения"]
        )
    ]

    players[PLAYER_RATING_COLUMN] = [
        entry["rating"] if entry else None for entry in entries
    ]
    players[PLAYER_PLACE_COLUMN] = [
        entry["place"] if entry else None for entry in entries
    ]
    players["Вес"] = [entry["weight"] if entry else 0 for entry in entries]

    players = players.sort_values(
        by=[PLAYER_RATING_COLUMN, PLAYER_PLACE_COLUMN],
        ascending=[False, True],
        na_position="last",
        kind="mergesort"
    )

    rated = players[PLAYER_RATING_COLUMN].notna().sum()

    log(f"Найдено в рейтинге: {rated} из {len(players)}")

    return players


# ============================================================
# ГЕНЕРАЦИЯ ОДНОГО МАТЧА
# ============================================================

def result_file(settings):
    return os.path.join(BASE_DIR, "data", tour_settings.result_relative_path(settings))


def season_result_file(settings):
    return os.path.join(
        BASE_DIR, "data", tour_settings.season_folder_name(settings),
        tour_settings.SEASON_RESULT_FILE_NAME
    )


def tour_output_dir(settings):
    return os.path.join(OUTPUT_DIR, tour_settings.tour_folder_path(settings))


def prepare_seeding(settings, log):
    import import_protocols_to_db as importer

    tour = settings["season_tour"]
    players = pd.read_excel(PLAYERS_FILE)
    league = players[players["Лига"] == PLAYERS_LEAGUE]
    previous = None
    if tour > 1:
        previous = result_file(dict(settings, season_tour=tour - 1))
        if not os.path.isfile(previous):
            raise FileNotFoundError(f"Для посева нужна таблица предыдущего тура:\n{previous}")

    with importer.psycopg.connect(**importer.DB_CONFIG, connect_timeout=5) as conn:
        directory = conn.execute(
            """SELECT id, name, pseudonym, city, translit_name FROM teams
               WHERE league_id = %s AND deleted_at IS NULL""",
            (PLAYERS_LEAGUE,)
        ).fetchall()
    teams = seeding.team_list(league, directory)
    if previous:
        order = seeding.previous_order(teams, previous)
        try:
            selected = load_players(log, tour, league)
        except (OSError, ValueError, KeyError) as error:
            log(f"В seed.xlsx суммы Rж и N останутся пустыми. {error}")
        else:
            seeding.calculate_ratings(order, selected)
        return order
    ranked = seeding.rank_first_tour(teams, load_players(log, tour, league))
    for team in ranked:
        ratings = " + ".join(map(str, team.ratings))
        log(f"{team.short_name}: Rж {ratings} = {team.score}, сумма N = {team.weight}")
    return ranked


def ensure_result_file(settings):
    """Creates the season's result<N>.xlsx from the template when missing and
    writes the city and dates into its header. Returns (path, created)."""

    path = result_file(settings)
    created = False

    if not os.path.exists(path):

        if not os.path.exists(RESULT_TEMPLATE):
            raise FileNotFoundError(
                f"Нет шаблона итоговой таблицы: {RESULT_TEMPLATE}"
            )

        os.makedirs(os.path.dirname(path), exist_ok=True)
        shutil.copyfile(RESULT_TEMPLATE, path)
        created = True

    tour_settings.update_result_header(path, settings)

    return path, created


def round_matches(draw, tour_number):
    """Keep side order identical in the table dialog and both documents."""
    matches = []
    for group in draw:
        for left, right in ROUND_PAIRS[tour_number]:
            first, second = group[left], group[right]
            matches.append((first.name, second.name, first.short_name, second.short_name))
    return matches


def generate_match(teams, table_number, players, tour_number, output_dir, log, settings):
    team_1, team_2, team_1_pseudonym, team_2_pseudonym = teams

    # --------------------------------------------------------
    # Создание заявки
    # --------------------------------------------------------

    application = load_workbook(APPLICATION_TEMPLATE)

    app = application["app"]

    # Номер тура
    app["D5"] = f"{tour_number} тур"

    # Этап соревнований
    app["D6"] = get_tour_stage(tour_number)

    # Дата проведения тура
    app["O5"] = tour_settings.round_date(settings, tour_number)

    # Город и сроки тура в шапке
    app["B1"] = tour_settings.place_line(app["B1"].value, settings)

    # Время проведения тура
    app["O6"] = tour_settings.round_time(tour_number)

    # --------------------------------------------------------
    # Заполнение команд
    # --------------------------------------------------------

    app["T5"] = table_number
    app["AO5"] = table_number
    table_prefix = f"Т{table_number}"

    app["C8"] = team_1
    app["X8"] = team_1

    app["M8"] = team_2
    app["AH8"] = team_2

    # --------------------------------------------------------
    # Игроки первой команды
    # --------------------------------------------------------

    team_1_players = (
        players[
            players["Название"] == team_1
        ][["Имя в заявку", PLAYER_RATING_COLUMN]]
        .dropna(subset=["Имя в заявку"])
        .itertuples(index=False)
    )

    application_start = 10

    for player, rating in team_1_players:
        app[f"D{application_start}"] = player
        app[f"Y{application_start}"] = player

        if pd.notna(rating):
            app[f"C{application_start}"] = int(rating)

        application_start += 1

    # --------------------------------------------------------
    # Игроки второй команды
    # --------------------------------------------------------

    team_2_players = (
        players[
            players["Название"] == team_2
        ][["Имя в заявку", PLAYER_RATING_COLUMN]]
        .dropna(subset=["Имя в заявку"])
        .itertuples(index=False)
    )

    application_start = 10

    for player, rating in team_2_players:
        app[f"N{application_start}"] = player
        app[f"AI{application_start}"] = player

        if pd.notna(rating):
            app[f"M{application_start}"] = int(rating)

        application_start += 1

    # --------------------------------------------------------
    # Названия команд для файлов
    # --------------------------------------------------------

    year = tour_settings.season_year(settings)
    application_filename = (
        f"{table_prefix} - Заявка на матч "
        f"{team_1_pseudonym} - {team_2_pseudonym} "
        f"Суперлига {year}.xlsx"
    )

    application_path = os.path.join(
        output_dir,
        application_filename
    )

    application.save(application_path)

    # --------------------------------------------------------
    # Создание протокола
    # --------------------------------------------------------

    protocol_filename = (
        f"{table_prefix} - Протокол "
        f"{team_1_pseudonym} - {team_2_pseudonym} "
        f"Суперлига {year}.xlsx"
    )

    protocol_path = os.path.join(
        output_dir,
        protocol_filename
    )

    protocol = load_workbook(PROTOCOL_TEMPLATE)

    protocol.save(protocol_path)

    # --------------------------------------------------------
    # Заполнение формул протокола
    # --------------------------------------------------------

    protocol2 = load_workbook(protocol_path)

    prot2 = protocol2["prot"]
    edge = Side(style="thin")
    for mark in ("B47", "X47"):
        prot2[mark].border = Border(left=edge, right=edge, top=edge, bottom=edge)
        prot2[mark].alignment = Alignment(horizontal="center", vertical="center")

    # Город и сроки тура в шапке
    prot2["Q1"] = tour_settings.place_line(prot2["Q1"].value, settings)

    source_file = application_filename

    # Верхняя часть протокола
    prot2["B2"] = f"='[{source_file}]app'!B4"

    prot2["D3"] = f"='[{source_file}]app'!D5"
    prot2["M3"] = f"='[{source_file}]app'!D6"

    prot2["S3"] = f"='[{source_file}]app'!O5"
    prot2["U3"] = f"='[{source_file}]app'!O6"

    prot2["W3"] = f"TABLE {table_number}"

    prot2["D4"] = f"='[{source_file}]app'!E17"
    prot2["N4"] = f"='[{source_file}]app'!Z17"

    prot2["D5"] = f"='[{source_file}]app'!O17"
    prot2["N5"] = f"='[{source_file}]app'!AJ17"

    prot2["E7"] = f"='[{source_file}]app'!D25"
    prot2["N7"] = f"='[{source_file}]app'!Y25"

    # Игры
    prot2["C11"] = f"='[{source_file}]app'!F19"
    prot2["S11"] = f"='[{source_file}]app'!AA19"

    prot2["C18"] = f"='[{source_file}]app'!F20"
    prot2["S18"] = f"='[{source_file}]app'!AA20"

    prot2["D22"] = f"='[{source_file}]app'!F23"
    prot2["D23"] = f"='[{source_file}]app'!F24"

    prot2["Q22"] = f"='[{source_file}]app'!AA23"
    prot2["Q23"] = f"='[{source_file}]app'!AA24"

    # Формулы счета
    prot2["C26"] = (
        f'=IF(D25="+",'
        f'IF(J22="+",D22,'
        f'IF(J23="+",D23,\'[{source_file}]app\'!F21)),'
        f'\'[{source_file}]app\'!F21)'
    )

    prot2["S26"] = (
        f'=IF(V25="+",'
        f'IF(P22="+",Q22,'
        f'IF(P23="+",Q23,\'[{source_file}]app\'!AA21)),'
        f'\'[{source_file}]app\'!AA21)'
    )

    prot2["C33"] = (
        '=IF(D32="+",'
        'IF(J22="+",D22,'
        'IF(J23="+",D23,C11)),C11)'
    )

    prot2["S33"] = (
        '=IF(V32="+",'
        'IF(P22="+",Q22,'
        'IF(P23="+",Q23,S18)),S18)'
    )

    prot2["C40"] = (
        '=IF(D39="+",'
        'IF(J22="+",D22,'
        'IF(J23="+",D23,C18)),C18)'
    )

    prot2["S40"] = (
        '=IF(V39="+",'
        'IF(P22="+",Q22,'
        'IF(P23="+",Q23,S11)),S11)'
    )

    prot2["C41"] = (
        f'=IF(D39="++",'
        f'IF(J22="+",D22,'
        f'IF(J23="+",D23,'
        f'IF(\'[{source_file}]app\'!D22="",C26,'
        f'\'[{source_file}]app\'!F22))),'
        f'IF(\'[{source_file}]app\'!D22="",C26,'
        f'\'[{source_file}]app\'!F22))'
    )

    prot2["S41"] = (
        f'=IF(V39="++",'
        f'IF(P22="+",Q22,'
        f'IF(P23="+",Q23,'
        f'IF(\'[{source_file}]app\'!Y22="",S26,'
        f'\'[{source_file}]app\'!AA22))),'
        f'IF(\'[{source_file}]app\'!Y22="",S26,'
        f'\'[{source_file}]app\'!AA22))'
    )

    # Замена формул
    prot2["D22"] = f"='[{source_file}]app'!F23"
    prot2["D23"] = f"='[{source_file}]app'!F24"

    prot2["Q22"] = f"='[{source_file}]app'!AA23"
    prot2["Q23"] = f"='[{source_file}]app'!AA24"

    # Нижняя часть протокола
    prot2["C46"] = f"='[{source_file}]app'!E17"
    prot2["O46"] = f"='[{source_file}]app'!Z17"

    prot2["F54"] = f"='[{source_file}]app'!N20"
    prot2["F55"] = f"='[{source_file}]app'!N25"

    # --------------------------------------------------------
    # Сохранение протокола
    # --------------------------------------------------------

    protocol2.save(protocol_path)

    log(
        f"Созданы документы: "
        f"{team_1_pseudonym} — {team_2_pseudonym}"
    )


# ============================================================
# ГЕНЕРАЦИЯ ВСЕХ МАТЧЕЙ ТУРА
# ============================================================

def generate_documents(tour_number, log, settings=None, *, ask_table_numbers, backup_existing=False):
    """Генерирует документы для выбранного тура."""

    if settings is None:
        settings = load_tour_settings()

    log(
        f"Дата: {tour_settings.round_date(settings, tour_number):%d.%m.%Y}, "
        f"начало в {tour_settings.round_time(tour_number)}"
    )

    if tour_number not in ROUND_PAIRS:
        raise ValueError(f"Некорректный номер тура: {tour_number}")

    table = result_file(settings)
    if not os.path.isfile(table):
        raise ValueError(seeding.MISSING_DRAW)
    book = load_workbook(table)
    try:
        draw = seeding.match_slots(book, tour_number >= FIRST_FINAL_TOUR)
    finally:
        book.close()

    log(f"Команды из посева {os.path.basename(table)}")
    aliases = {t.export_name: t.name for group in draw for t in group.values()}
    matches = round_matches(draw, tour_number)
    labels = [f"{team_1} — {team_2}" for team_1, team_2, _, _ in matches]
    table_numbers = ask_table_numbers(tour_number, labels)
    if table_numbers is None:
        return False
    if len(table_numbers) != len(matches):
        raise ValueError("Укажите номер стола для каждого матча.")

    log("Загрузка списка игроков...")
    players = load_players(log, settings["season_tour"])
    players["Название"] = players["Название"].replace(aliases)

    if backup_existing:
        try:
            moved_to = move_tour_to_backup(settings, tour_number)
        except OSError as error:
            raise OSError(
                "Не удалось перенести старые файлы. Закройте файлы этого раунда "
                f"в WPS и попробуйте ещё раз.\n\n{error}"
            ) from error
        log(f"Старые документы перенесены: {moved_to}")

    round_output_dir = os.path.join(
        tour_output_dir(settings),
        f"R{tour_number}"
    )
    os.makedirs(round_output_dir, exist_ok=True)

    log(f"Папка сохранения: {round_output_dir}")
    log(f"Начинается генерация {tour_number}-го тура.")

    total_matches = len(matches)

    for index, (teams, table_number) in enumerate(zip(matches, table_numbers), start=1):
        log(f"Матч {index}/{total_matches}: стол № {table_number}")

        generate_match(
            teams=teams,
            table_number=table_number,
            players=players,
            tour_number=tour_number,
            output_dir=round_output_dir,
            log=log,
            settings=settings
        )

    log(
        f"Генерация {tour_number}-го тура завершена."
    )
    return True


# ============================================================
# ЗАЩИТА СОЗДАННЫХ ДОКУМЕНТОВ
# ============================================================

def existing_tour_files(settings, tour_number):
    """Returns (all documents of the round, protocols with data in them)."""

    tour_dir = Path(tour_output_dir(settings)) / f"R{tour_number}"

    files = [
        path for path in tour_dir.glob("*.xlsx")
        if not path.name.startswith("~$")
    ] if tour_dir.exists() else []

    filled = []

    for path in files:

        if "протокол" not in path.name.casefold():
            continue

        # Match id, set scores, team walkover and WO / DQ marks. Rows 10, 17,
        # ... of columns A / Y hold the "WO ..." labels, not marks.
        game_starts = (10, 17, 25, 32, 39)
        coordinates = (
            ["U2", "A5", "Y5"]
            + [f"{c}{s + i}" for s in game_starts for i in range(5) for c in "LN"]
            + [f"{c}{s + i}" for s in game_starts for i in (1, 4) for c in "AY"]
        )

        try:
            workbook = load_workbook(path, read_only=True)
            try:
                # Scan each protocol once when checking all eight rounds before a draw.
                wanted = set(coordinates)
                cells = [
                    cell.value for row in workbook["prot"].iter_rows(max_row=43, max_col=25)
                    for cell in row if cell.value is not None and cell.coordinate in wanted
                ]
            finally:
                workbook.close()
        except Exception:
            cells = [True]

        if any(value not in (None, "") for value in cells):
            filled.append(path)

    return files, filled


def move_tour_to_backup(settings, tour_number):
    """Back up the round under the same season and tour."""

    folder = tour_settings.tour_folder_path(settings)
    source = Path(tour_output_dir(settings)) / f"R{tour_number}"
    target = (
        Path(BACKUP_DIR) / folder
        / f"R{tour_number}_{datetime.now():%Y-%m-%d_%H-%M-%S}"
    )

    target.parent.mkdir(parents=True, exist_ok=True)

    # One rename: it fails as a whole while any file of the folder is open,
    # so the documents are never left half moved. A copy is used only when
    # backup is on another disk, and only after checking no file is open.
    try:
        source.rename(target)
    except OSError:
        if source.drive.casefold() == target.drive.casefold():
            raise
        for path in source.rglob("*"):
            if path.is_file():
                with open(path, "r+b"):
                    pass
        shutil.move(str(source), str(target))

    return target


# ============================================================
# ОКНО «ДАТА И МЕСТО ПРОВЕДЕНИЯ»
# ============================================================

class TourSettingsDialog:

    def __init__(self, parent, on_saved):

        self.on_saved = on_saved
        self.days_edited = False

        settings = tour_settings.suggest(tour_settings.load(TOUR_SETTINGS_FILE))

        self.window = tk.Toplevel(parent)
        self.window.title("Дата и место проведения")
        self.window.resizable(False, False)
        self.window.transient(parent)
        self.window.grab_set()

        frame = ttk.Frame(self.window, padding=15)
        frame.pack(fill="both", expand=True)

        self.city = tk.StringVar(value=settings["city"])
        self.season_tour = tk.StringVar(value=str(settings["season_tour"]))
        self.start = tk.StringVar(value=settings["start"])
        self.end = tk.StringVar(value=settings["end"])
        self.days = [tk.StringVar(value=day) for day in settings["game_days"]]

        row = 0

        def label(text, column=0, **options):
            ttk.Label(frame, text=text, **options).grid(
                row=row, column=column, sticky="w", pady=4, padx=(0, 10)
            )

        label("Город:")
        city_entry = ttk.Entry(frame, textvariable=self.city, width=32)
        city_entry.grid(row=row, column=1, columnspan=2, sticky="we")
        row += 1

        label("Тур сезона:")
        ttk.Spinbox(
            frame, from_=1, to=tour_settings.SEASON_TOURS,
            textvariable=self.season_tour, width=6, state="readonly"
        ).grid(row=row, column=1, sticky="w")
        row += 1

        label("Начало тура:")
        start_entry = ttk.Entry(frame, textvariable=self.start, width=12)
        start_entry.grid(row=row, column=1, sticky="w")
        label("ДД.ММ.ГГГГ", column=2, foreground="gray")
        row += 1

        label("Окончание тура:")
        end_entry = ttk.Entry(frame, textvariable=self.end, width=12)
        end_entry.grid(row=row, column=1, sticky="w")
        row += 1

        ttk.Separator(frame).grid(row=row, column=0, columnspan=3, sticky="we", pady=8)
        row += 1

        label("Игровые дни (два раунда в день, 10:00 и 16:00):")
        row += 1

        for number, variable in enumerate(self.days, start=1):
            first = (number - 1) * tour_settings.ROUNDS_PER_DAY + 1
            label(f"День {number}, раунды {first} и {first + 1}:")
            entry = ttk.Entry(frame, textvariable=variable, width=12)
            entry.grid(row=row, column=1, sticky="w")
            entry.bind("<Key>", self.mark_days_edited)
            row += 1

        ttk.Button(
            frame,
            text="Заполнить игровые дни по срокам тура",
            command=lambda: self.fill_days(force=True)
        ).grid(row=row, column=0, columnspan=3, sticky="we", pady=(8, 0))
        row += 1

        buttons = ttk.Frame(frame)
        buttons.grid(row=row, column=0, columnspan=3, sticky="e", pady=(15, 0))

        ttk.Button(buttons, text="Отмена", command=self.window.destroy).pack(side="right")
        ttk.Button(buttons, text="Сохранить", command=self.save).pack(side="right", padx=(0, 8))

        for entry in (start_entry, end_entry):
            entry.bind("<FocusOut>", lambda event: self.fill_days())
            entry.bind("<Return>", lambda event: self.fill_days())

        self.window.bind("<Escape>", lambda event: self.window.destroy())
        city_entry.focus_set()

    def mark_days_edited(self, event):
        if event.keysym not in ("Tab", "ISO_Left_Tab", "Return", "Escape"):
            self.days_edited = True

    def fill_days(self, force=False):
        """Game days from the tour dates, unless they were typed by hand."""

        if self.days_edited and not force:
            return

        try:
            start = tour_settings.parse_date(self.start.get())
            end = tour_settings.parse_date(self.end.get())
        except ValueError:
            return

        for variable, day in zip(self.days, tour_settings.default_game_days(start, end)):
            variable.set(tour_settings.format_date(day))

        if force:
            self.days_edited = False

    def save(self):

        settings = {
            "city": self.city.get(),
            "season_tour": self.season_tour.get(),
            "start": self.start.get().strip(),
            "end": self.end.get().strip(),
            "game_days": [variable.get().strip() for variable in self.days],
        }

        try:
            settings = tour_settings.save(TOUR_SETTINGS_FILE, settings)
        except ValueError as error:
            messagebox.showerror("Проверьте данные", str(error), parent=self.window)
            return

        table_name = tour_settings.result_relative_path(settings)

        try:
            path, created = ensure_result_file(settings)
            note = (
                f"{'Создана' if created else 'Обновлена'} таблица тура "
                f"{os.path.join('data', table_name)}."
            )
        except PermissionError:
            note = (
                f"Шапка таблицы тура НЕ обновлена: файл {table_name} открыт. "
                "Закройте его и сохраните настройки ещё раз."
            )
        except FileNotFoundError as error:
            note = f"Таблица тура НЕ создана: {error}"

        self.window.destroy()
        self.on_saved()

        messagebox.showinfo("Сохранено", f"Настройки тура сохранены.\n\n{note}")


# ============================================================
# ГРАФИЧЕСКИЙ ИНТЕРФЕЙС
# ============================================================

class TableNumbersDialog(simpledialog.Dialog):
    """Collect one distinct table number for each simultaneous match."""

    def __init__(self, parent, tour_number, labels):
        self.labels = labels
        self.entries = []
        super().__init__(parent, f"Номера столов — раунд {tour_number}")

    def body(self, master):
        frame = ttk.Frame(master, padding=10)
        frame.pack(fill="both", expand=True)
        frame.columnconfigure(0, weight=1)
        ttk.Label(frame, text="Матч").grid(row=0, column=0, sticky="w")
        ttk.Label(frame, text="№ стола").grid(row=0, column=1)
        for row, label in enumerate(self.labels, start=1):
            ttk.Label(frame, text=label, wraplength=460).grid(
                row=row, column=0, sticky="w", padx=(0, 20), pady=5
            )
            entry = ttk.Entry(frame, width=8, justify="center")
            entry.grid(row=row, column=1, pady=5)
            self.entries.append(entry)
        self.hint = ttk.Label(frame, foreground="#A62717")
        return self.entries[0]

    def buttonbox(self):
        buttons = ttk.Frame(self, padding=(15, 0, 15, 12))
        buttons.pack(fill="x")
        ttk.Button(buttons, text="Отмена", command=self.cancel).pack(side="right")
        ttk.Button(buttons, text="Создать документы", command=self.ok).pack(side="right", padx=8)
        self.bind("<Return>", self.ok)
        self.bind("<Escape>", self.cancel)

    def validate(self):
        numbers = []
        for entry in self.entries:
            value = entry.get().strip()
            number = int(value) if value.isdecimal() else 0
            if number < 1:
                error = "Укажите целое число больше нуля для каждого матча."
            elif number in numbers:
                error = f"Стол № {number} уже назначен другому матчу."
            else:
                numbers.append(number)
                continue
            self.hint.configure(text=error)
            self.hint.grid(row=len(self.entries) + 1, columnspan=2, sticky="w", pady=(8, 0))
            self.initial_focus = entry
            entry.selection_range(0, "end")
            return False
        self.result = numbers
        return True


class ReasonsDialog(simpledialog.Dialog):
    """Collect one reason per marked event in a match."""

    def __init__(self, parent, match_name, labels, *, kind="cards"):
        from game_status import WO_REASONS
        from import_protocols_to_db import DoublesCard, YELLOW_CARD_REASONS

        title, self.subject, self.heading, self.options = {
            "bench": ("Красные карточки скамейки", "Команда и карточка", "Причина", None),
            "cards": ("Карточки", "Игрок, карточка и встреча", "Причина карточки", YELLOW_CARD_REASONS),
            "wo": ("Причины WO", "Встреча и сторона с отметкой WO", "Причина WO", tuple(WO_REASONS.values())),
            "dq": ("Дисквалификация", "Встреча и сторона с отметкой DQ", "Причина дисквалификации", None),
        }[kind]
        self.match_name = match_name
        self.labels = labels
        self.entries = {}
        self.bench = kind == "bench"
        self.doubles = {key: card for key, card in labels.items() if isinstance(card, DoublesCard)}
        self.player_boxes = {}
        super().__init__(parent, title)

    def body(self, master):
        frame = ttk.Frame(master, padding=10)
        frame.pack(fill="both", expand=True)
        reason_col = 2 if self.doubles or self.bench else 1
        frame.columnconfigure(reason_col, weight=1)
        ttk.Label(frame, text=self.match_name, wraplength=620, font=("Arial", 11, "bold")).grid(
            row=0, columnspan=reason_col + 1, sticky="w", pady=(0, 10)
        )
        ttk.Label(frame, text=self.subject).grid(row=1, column=0, sticky="w")
        if self.doubles or self.bench:
            ttk.Label(frame, text="Кому выдана" if self.bench else "Игрок пары").grid(row=1, column=1, sticky="w")
        ttk.Label(frame, text=self.heading).grid(row=1, column=reason_col, sticky="w")
        for row, (key, label) in enumerate(self.labels.items(), start=2):
            if key in self.doubles:
                card = self.doubles[key]
                label = card.label
                box = ttk.Combobox(frame, values=list(card.players.values()), state="readonly", width=28)
                box.grid(row=row, column=1, sticky="ew", padx=(0, 12), pady=5)
                box.bind("<<ComboboxSelected>>", lambda event, k=key: self.player_changed(k))
                self.player_boxes[key] = box
            if self.bench:
                box = ttk.Entry(frame, width=28)
                box.grid(row=row, column=1, sticky="ew", padx=(0, 12), pady=5)
                self.player_boxes[key] = box
            ttk.Label(frame, text=label, wraplength=330).grid(
                row=row, column=0, columnspan=1 if self.bench or key in self.doubles else reason_col,
                sticky="w", padx=(0, 14), pady=5
            )
            if self.options is None:
                entry = ttk.Entry(frame, width=50)
            else:
                entry = ttk.Combobox(
                    frame, values=self.options, state="readonly", width=44, height=12
                )
            entry.grid(row=row, column=reason_col, sticky="ew", pady=5)
            self.entries[key] = entry
        self.hint = ttk.Label(frame, text="При отмене этот матч не будет загружен.")
        self.hint.grid(row=len(self.entries) + 2, columnspan=reason_col + 1, sticky="w", pady=(8, 0))
        first = next(iter(self.entries))
        return self.player_boxes.get(first, self.entries[first])

    def player_id(self, key):
        index = self.player_boxes[key].current()
        return tuple(self.doubles[key].players)[index] if index >= 0 else None

    def player_changed(self, key):
        entry = self.entries[key]
        if self.player_id(key) in self.doubles[key].carried:
            entry.set("Уже учтена в одиночной встрече")
            entry.configure(state="disabled")
        elif entry.instate(["disabled"]):
            entry.configure(state="readonly")
            entry.set("")

    def buttonbox(self):
        buttons = ttk.Frame(self, padding=(15, 0, 15, 12))
        buttons.pack(fill="x")
        ttk.Button(buttons, text="Отмена", command=self.cancel).pack(side="right")
        ttk.Button(buttons, text="Сохранить", command=self.ok).pack(side="right", padx=8)
        self.bind("<Return>", self.ok)
        self.bind("<Escape>", self.cancel)

    def validate(self):
        assigned = set()
        for key, entry in self.entries.items():
            if key in self.doubles:
                card = self.doubles[key]
                player_id = self.player_id(key)
                if player_id is None or (player_id, card.card_type) in assigned:
                    message = ("Выберите игрока пары." if player_id is None else
                               "Эта карточка уже отмечена у выбранного игрока.")
                    self.hint.configure(text=message, foreground="#A62717")
                    self.initial_focus = self.player_boxes[key]
                    return False
                assigned.add((player_id, card.card_type))
                if player_id in card.carried:
                    continue
            if self.bench and not self.player_boxes[key].get().strip():
                self.hint.configure(text="Укажите, кому выдана карточка.", foreground="#A62717")
                self.initial_focus = self.player_boxes[key]
                return False
            if not entry.get().strip():
                message = ("Впишите причину каждой карточки." if self.bench else
                           "Впишите причину каждой дисквалификации." if self.options is None
                           else "Выберите причину из списка для каждой строки.")
                self.hint.configure(text=message, foreground="#A62717")
                self.initial_focus = entry
                return False
        return True

    def apply(self):
        self.result = {key: entry.get().strip() for key, entry in self.entries.items()}
        if self.bench:
            self.result = {key: (box.get().strip(), self.result[key])
                           for key, box in self.player_boxes.items()}
        for key, card in self.doubles.items():
            player_id = self.player_id(key)
            self.result[key] = (player_id, "" if player_id in card.carried else self.result[key])


class TieBreakDialog(simpledialog.Dialog):
    """Select one or more tables, or return None on cancel."""

    def body(self, master):
        from export_results_from_db import GROUPS, FINALS

        self.selection = {}
        frame = ttk.Frame(master, padding=10)
        frame.pack(fill="both")
        ttk.Label(frame, text="Где распределить места при равенстве очков?").pack(
            anchor="w", pady=(0, 8)
        )
        titles = [f"Группа № {group}" for group in GROUPS] + list(FINALS)
        for title in titles:
            variable = tk.BooleanVar(master, value=False)
            self.selection[title] = variable
            label = f"Финал {title.lower()}" if title in FINALS else title
            ttk.Checkbutton(frame, text=label, variable=variable,
                            command=self.update_button).pack(anchor="w", pady=3)
        self.resizable(False, False)

    def buttonbox(self):
        buttons = ttk.Frame(self, padding=(15, 0, 15, 15))
        buttons.pack(fill="x")
        ttk.Button(buttons, text="Отмена", command=self.cancel).pack(side="right")
        self.calculate = ttk.Button(buttons, text="Рассчитать", command=self.ok, state="disabled")
        self.calculate.pack(side="right", padx=(0, 8))
        self.bind("<Return>", self.ok)
        self.bind("<Escape>", self.cancel)

    def selected_tables(self):
        return tuple(title for title, var in self.selection.items() if var.get())

    def update_button(self):
        self.calculate.configure(state="normal" if self.selected_tables() else "disabled")

    def validate(self):
        return bool(self.selected_tables())

    def apply(self):
        self.result = self.selected_tables()


class SuperLeagueApp:

    def __init__(self, root):

        self.root = root

        self.root.geometry("700x555")
        self.root.minsize(620, 495)

        self.root.protocol(
            "WM_DELETE_WINDOW",
            self.on_close
        )

        self.is_generating = False

        self.setup_ui()

    # --------------------------------------------------------
    # Интерфейс
    # --------------------------------------------------------

    def setup_ui(self):

        main_frame = ttk.Frame(
            self.root,
            padding=15
        )

        main_frame.pack(
            fill="both",
            expand=True
        )

        # Дата и место проведения
        settings_frame = ttk.LabelFrame(
            main_frame,
            text="Дата и место проведения",
            padding=10
        )

        settings_frame.pack(
            fill="x",
            pady=(0, 10)
        )

        self.settings_label = ttk.Label(
            settings_frame,
            text="",
            wraplength=480,
            justify="left"
        )

        self.settings_label.pack(
            side="left",
            fill="x",
            expand=True
        )

        self.settings_button = ttk.Button(
            settings_frame,
            text="Изменить",
            command=self.open_settings
        )

        self.settings_button.pack(
            side="right"
        )

        # Выбор тура
        tour_frame = ttk.Frame(main_frame)

        tour_frame.pack(
            fill="x",
            pady=(0, 10)
        )

        tour_label = ttk.Label(
            tour_frame,
            text="Выберите раунд:",
            font=("Arial", 11)
        )

        tour_label.pack(
            side="left",
            padx=(0, 10)
        )

        self.tour_combobox = ttk.Combobox(
            tour_frame,
            values=list(range(1, TOTAL_TOURS + 1)),
            state="readonly",
            width=10,
        )

        self.tour_combobox.current(0)

        self.tour_combobox.pack(
            side="left"
        )

        self.seed_button = ttk.Button(
            tour_frame, text="Посев команд", command=self.start_seeding
        )
        self.seed_button.pack(side="right")

        # Кнопка генерации
        self.generate_button = ttk.Button(
            main_frame,
            text="Сгенерировать документы",
            command=self.start_generation
        )

        self.generate_button.pack(
            fill="x",
            pady=(0, 6)
        )

        # Кнопка загрузки результатов
        self.results_button = ttk.Button(
            main_frame,
            text="Занести результаты в базу и таблицу",
            command=self.start_results
        )

        self.results_button.pack(fill="x", pady=(0, 6))

        # Крутиловка: места при равенстве очков
        self.tie_button = ttk.Button(
            main_frame,
            text="Распределить места при равенстве очков",
            command=lambda: self.start_results(use_tie_break=True)
        )

        self.tie_button.pack(
            fill="x",
            pady=(0, 6)
        )

        self.finish_button = ttk.Button(
            main_frame, text="Завершить тур", command=self.start_finish_tour
        )
        self.finish_button.pack(fill="x", pady=(0, 6))

        self.best_player_button = ttk.Button(
            main_frame, text="Лучший игрок сезона", command=self.start_best_player
        )
        self.best_player_button.pack(
            fill="x",
            pady=(0, 10)
        )

        # Лог
        log_label = ttk.Label(
            main_frame,
            text="Журнал выполнения:",
            font=("Arial", 10)
        )

        log_label.pack(
            anchor="w",
            pady=(0, 5)
        )

        log_frame = ttk.Frame(main_frame)

        log_frame.pack(
            fill="both",
            expand=True
        )

        self.log_text = tk.Text(
            log_frame,
            height=15,
            wrap="word",
            state="disabled",
            font=("Consolas", 9)
        )

        scrollbar = ttk.Scrollbar(
            log_frame,
            orient="vertical",
            command=self.log_text.yview
        )

        self.log_text.configure(
            yscrollcommand=scrollbar.set
        )

        self.log_text.pack(
            side="left",
            fill="both",
            expand=True
        )

        scrollbar.pack(
            side="right",
            fill="y"
        )

        # Статус
        self.status_label = ttk.Label(
            main_frame,
            text="Готов к работе",
            anchor="w"
        )

        self.status_label.pack(
            fill="x",
            pady=(10, 0)
        )

        self.update_settings_view()

    # --------------------------------------------------------
    # Дата и место проведения
    # --------------------------------------------------------

    def update_settings_view(self):
        """Shows the saved settings; without them documents are not made."""

        try:
            settings = load_tour_settings()
        except (ValueError, OSError) as error:
            self.root.title("ELNT Manager — Суперлига")
            self.settings_ready = False
            self.settings_label.configure(
                text=str(error),
                foreground="red"
            )
            self.settings_button.configure(text="Указать")
        else:
            self.root.title(f"ELNT Manager — Суперлига {tour_settings.season_year(settings)}")
            self.settings_ready = True
            self.settings_label.configure(
                text=tour_settings.summary(settings),
                foreground=""
            )
            self.settings_button.configure(text="Изменить")

        if not self.is_generating:
            state = "normal" if self.settings_ready else "disabled"
            self.generate_button.configure(state=state)
            self.results_button.configure(state=state)
            self.tie_button.configure(state=state)
            self.finish_button.configure(state=state)
            self.best_player_button.configure(state=state)
            self.seed_button.configure(state=state)

    def open_settings(self):

        if self.is_generating:
            return

        TourSettingsDialog(self.root, self.update_settings_view)

    def start_seeding(self):
        if self.is_generating or not self.settings_ready:
            return
        settings = load_tour_settings()
        self.is_generating = True
        self.set_buttons_busy()
        self.status_label.configure(text="Подготовка посева...")
        threading.Thread(target=self.run_seeding, args=(settings,), daemon=True).start()

    def run_seeding(self, settings):
        try:
            order = prepare_seeding(settings, self.log)
            saved, swaps = {}, set()
            table = result_file(settings)
            if os.path.isfile(table):
                book = load_workbook(table)
                try:
                    if seeding.has_results(book[RESULT_SHEET]):
                        raise ValueError("В таблице тура уже есть результаты. Менять посев нельзя.")
                    saved, swaps = seeding.saved_choices(book, order)
                finally:
                    book.close()
            self.root.after(0, self.show_seeding, settings, order, saved, swaps)
        except Exception as error:
            self.root.after(0, self.seeding_failed, str(error))

    def seeding_failed(self, message):
        self.set_buttons_ready()
        self.status_label.configure(text="Посев не сохранён.")
        messagebox.showerror("Посев команд", message, parent=self.root)

    def show_seeding(self, settings, order, saved, swaps):
        self.set_buttons_ready()
        self.status_label.configure(text="Готов к работе")
        tour = settings["season_tour"]
        if tour == 1 and seeding.equal_seeds(order):
            order = EqualSeedsDialog(self.root, order, saved).result
            if order is None:
                return
        if any(saved.get(team.team_id) != seed for seed, team in enumerate(order, 1)):
            swaps = set()
        selected = SeedingDialog(self.root, order, tour, swaps).result
        if selected is None:
            return
        try:
            rounds = []
            for number in ROUND_PAIRS:
                files, filled = existing_tour_files(settings, number)
                if filled:
                    raise ValueError(f"В раунде {number} есть заполненные протоколы. Менять посев нельзя.")
                if files:
                    rounds.append(str(number))
            if rounds and not messagebox.askyesno(
                "Документы уже созданы",
                f"После смены посева заново создайте документы раундов {', '.join(rounds)}. "
                "Сохранить посев?", parent=self.root, default="no"
            ):
                return
            report = Path(tour_output_dir(settings)) / "seed.xlsx"
            report.parent.mkdir(parents=True, exist_ok=True)
            if report.exists():
                try:
                    with report.open("r+b"):
                        pass
                except PermissionError:
                    raise PermissionError("Закройте seed.xlsx и повторите сохранение посева.") from None
            path, _ = ensure_result_file(settings)
            book = load_workbook(path)
            try:
                seeding.write_draw(book, order, selected, tour=tour)
                book.save(path)
            finally:
                book.close()
        except Exception as error:
            self.seeding_failed(str(error))
            return
        try:
            seeding.write_seed_report(report, order, tour_settings.season_year(settings), tour)
        except Exception as error:
            self.status_label.configure(text="Посев сохранён, но seed.xlsx не обновлён.")
            messagebox.showwarning(
                "Посев команд", f"Посев сохранён в {path}. Не удалось записать {report}.\n{error}",
                parent=self.root
            )
            return
        self.status_label.configure(text=f"Посев сохранён в {os.path.basename(path)} и seed.xlsx.")
        self.log(f"Посев команд сохранён в {path}")
        self.log(f"Список команд по посеву: {report}")
        for number, group in enumerate(seeding.groups(order, selected), 1):
            self.log(f"Группа № {number}: " + ", ".join(team.short_name for team in group))
        if rounds:
            self.log(f"Обновите документы раундов {', '.join(rounds)} перед заполнением.")

    # --------------------------------------------------------
    # Вывод логов
    # --------------------------------------------------------

    def log(self, message):

        def write_message():

            self.log_text.configure(
                state="normal"
            )

            self.log_text.insert(
                "end",
                message + "\n"
            )

            self.log_text.see("end")

            self.log_text.configure(
                state="disabled"
            )

        try:
            self.root.after(
                0,
                write_message
            )
        except RuntimeError:
            pass

    # --------------------------------------------------------
    # Запуск генерации
    # --------------------------------------------------------

    def start_generation(self):

        if self.is_generating:
            return

        selected_tour = self.tour_combobox.get()

        if not selected_tour:
            messagebox.showwarning(
                "Внимание",
                "Выберите тур."
            )

            return

        tour_number = int(selected_tour)

        if not self.settings_ready:
            self.open_settings()
            return

        settings = load_tour_settings()
        folder = tour_settings.tour_folder_path(settings)

        files, filled = existing_tour_files(settings, tour_number)

        if files:

            text = (
                f"Документы {tour_number}-го раунда уже созданы: "
                f"{len(files)} файлов в папке outputs\\{folder}\\R{tour_number}."
            )

            if filled:
                text += (
                    f"\n\nВ {len(filled)} протоколах уже есть результаты "
                    f"или они загружены в базу."
                )

            text += (
                "\n\nСоздать документы заново? Старые файлы не удалятся: "
                "они будут перенесены в папку backup."
            )

            if not messagebox.askyesno(
                "Раунд уже создан",
                text,
                icon="warning",
                default="no"
            ):
                return

        self.current_round_dir = os.path.join(tour_output_dir(settings), f"R{tour_number}")
        self.is_generating = True

        self.set_buttons_busy()

        self.status_label.configure(
            text=f"Создание документов {tour_number}-го раунда..."
        )

        self.log_text.configure(
            state="normal"
        )

        self.log_text.delete(
            "1.0",
            "end"
        )

        self.log_text.configure(
            state="disabled"
        )

        thread = threading.Thread(
            target=self.run_generation,
            args=(tour_number, settings, bool(files)),
            daemon=True
        )

        thread.start()

    # --------------------------------------------------------
    # Выполнение в отдельном потоке
    # --------------------------------------------------------

    def ask_table_numbers(self, tour_number, labels):
        answer = Future()

        def prompt():
            try:
                answer.set_result(TableNumbersDialog(self.root, tour_number, labels).result)
            except Exception as error:
                answer.set_exception(error)

        self.root.after(0, prompt)
        return answer.result()

    def generation_cancelled(self):
        self.set_buttons_ready()
        self.status_label.configure(text="Создание документов отменено.")

    def run_generation(self, tour_number, settings, backup_existing):

        try:

            created = generate_documents(
                tour_number,
                self.log,
                settings,
                ask_table_numbers=self.ask_table_numbers,
                backup_existing=backup_existing
            )

            self.root.after(
                0,
                self.generation_success if created else self.generation_cancelled
            )

        except Exception as error:

            error_traceback = traceback.format_exc()

            self.log(
                f"ОШИБКА: {error}\n\nПодробности:\n{error_traceback}"
            )

            self.root.after(
                0,
                self.generation_error,
                str(error),
                error_traceback
            )

    # --------------------------------------------------------
    # Успешное завершение
    # --------------------------------------------------------

    def generation_success(self):

        self.is_generating = False

        self.settings_button.configure(
            state="normal"
        )

        self.tour_combobox.configure(
            state="readonly"
        )

        self.update_settings_view()

        self.status_label.configure(
            text="Генерация завершена успешно."
        )

        messagebox.showinfo(
            "Готово",
            "Документы созданы: 6 заявок и 6 протоколов.\n\n"
            f"Папка:\n{self.current_round_dir}"
        )

    # --------------------------------------------------------
    # Ошибка генерации
    # --------------------------------------------------------

    def generation_error(
        self,
        error_message,
        error_traceback
    ):

        self.is_generating = False

        self.settings_button.configure(
            state="normal"
        )

        self.tour_combobox.configure(
            state="readonly"
        )

        self.update_settings_view()

        self.status_label.configure(
            text="Ошибка при генерации документов."
        )

        messagebox.showerror(
            "Ошибка",
            "Во время генерации произошла ошибка:\n\n"
            f"{error_message}\n\n"
            "Подробности в журнале выполнения."
        )

    # --------------------------------------------------------
    # Занести результаты в базу и таблицу
    # --------------------------------------------------------

    def set_buttons_busy(self):

        for widget in (
            self.seed_button,
            self.generate_button,
            self.results_button,
            self.tie_button,
            self.finish_button,
            self.best_player_button,
            self.settings_button,
            self.tour_combobox,
        ):
            widget.configure(state="disabled")

    def set_buttons_ready(self):

        self.is_generating = False

        self.settings_button.configure(state="normal")
        self.tour_combobox.configure(state="readonly")

        self.update_settings_view()

    def start_finish_tour(self):
        if self.is_generating or not self.settings_ready:
            return
        settings = load_tour_settings()
        year = tour_settings.season_year(settings)
        tour = settings["season_tour"]
        if not messagebox.askyesno(
            "Завершить тур",
            f"Сезон {year}, тур {tour}. Проверить результаты и зафиксировать 12 мест "
            "в итогах сезона?\n\nСохраните таблицу тура и закройте файл итогов сезона. "
            "Для уже завершённого тура обновится только файл итогов.",
            parent=self.root, default="no"
        ):
            return
        self.is_generating = True
        self.set_buttons_busy()
        self.status_label.configure(text=f"Проверка матчей и мест тура {tour}…")
        threading.Thread(target=self.run_finish_tour, args=(settings,), daemon=True).start()

    def run_finish_tour(self, settings):
        import tour_completion

        year = tour_settings.season_year(settings)
        tour = settings["season_tour"]
        title = f"Сезон {year} · Тур {tour}"
        try:
            closed, warnings, backup = tour_completion.finish_tour(
                year, tour, result_file(settings), season_result_file(settings),
                os.path.join(BACKUP_DIR, tour_settings.season_folder_name(settings))
            )
            if backup:
                self.log(f"Предыдущие итоги сохранены: {backup}")
            message = ("Тур уже завершён. Места в базе не менялись." if closed else
                       "Тур завершён. Проверено 48 матчей, сохранены все 12 мест.")
            message += "\nОбновлена итоговая таблица сезона."
            if warnings:
                message += "\n\n" + "\n".join(warnings)
            kind = "warning" if warnings else "info"
        except Exception as error:
            message, kind = str(error), "error"
        self.root.after(0, self.finish_tour_done, title, message, kind)

    def finish_tour_done(self, title, message, kind):
        self.set_buttons_ready()
        self.status_label.configure(text="Проверьте результаты тура." if kind == "error"
                                    else "Итоги сезона обновлены.")
        self.log(f"{title}. {message}")
        show = {"error": messagebox.showerror, "warning": messagebox.showwarning,
                "info": messagebox.showinfo}[kind]
        show(title, message, parent=self.root)

    def start_best_player(self):
        if self.is_generating or not self.settings_ready:
            return
        year = tour_settings.season_year(load_tour_settings())
        self.is_generating = True
        self.set_buttons_busy()
        self.status_label.configure(text=f"Расчёт статистики игроков за {year} год…")
        threading.Thread(target=self.run_best_player, args=(year,), daemon=True).start()

    def run_best_player(self, year):
        try:
            import best_player
            import import_protocols_to_db as importer

            with importer.psycopg.connect(**importer.DB_CONFIG, connect_timeout=5) as conn:
                rows = best_player.top_ten(conn, year, importer.SUPERLEAGUE_ID)
            self.root.after(0, self.show_best_player, year, rows)
        except Exception as error:
            self.root.after(0, self.show_best_player, year, [], str(error))

    def show_best_player(self, year, rows, error=None):
        self.set_buttons_ready()
        self.status_label.configure(text="Готов к работе")
        title = f"Лучший игрок сезона {year}"
        if error:
            messagebox.showerror(title, error, parent=self.root)
        elif not rows:
            messagebox.showinfo(title, f"За {year} год пока нет игроков с участием в 50% матчей.", parent=self.root)
        else:
            import best_player
            best_player.show_table(self.root, title, rows)

    def start_correction(self):
        if self.is_generating or not self.settings_ready:
            return
        settings = load_tour_settings()
        folder = Path(tour_output_dir(settings))
        title = "Исправить результат матча"
        if not folder.is_dir():
            messagebox.showwarning(title, f"Нет папки выбранного тура: {folder}", parent=self.root)
            return
        selected = filedialog.askopenfilename(
            parent=self.root, title="Выберите исправленный и сохранённый протокол",
            initialdir=str(folder), filetypes=[("Протоколы", "*Протокол*.xlsx")]
        )
        if not selected:
            return
        protocol = Path(selected)
        if protocol.parent.parent.resolve() != folder.resolve():
            messagebox.showwarning(title, "Выберите протокол текущего тура.", parent=self.root)
            return
        match = f"{folder.parent.name}, {folder.name}, {protocol.parent.name}\n{protocol.stem}"
        reason = simpledialog.askstring(title, f"{match}\n\nПричина исправления:", parent=self.root)
        if reason is None:
            return
        if not reason.strip():
            messagebox.showwarning(title, "Укажите причину исправления.", parent=self.root)
            return
        if not messagebox.askyesno(
            title, f"{match}\n\nЗаменить результат по этому протоколу?\n"
            "Встречи, партии и карточки матча будут загружены заново. "
            "Прежний результат сохранится в истории. Затронутые крутиловки потребуется решить заново.",
            parent=self.root, default="no"
        ):
            return
        self.is_generating = True
        self.set_buttons_busy()
        self.status_label.configure(text="Проверка исправленного протокола…")
        threading.Thread(target=self.run_correction, args=(settings, protocol, reason), daemon=True).start()

    def run_correction(self, settings, protocol, reason):
        try:
            import enter_results
            mid = enter_results.correct_match(
                protocol, tour_output_dir(settings), result_file(settings),
                Path(BACKUP_DIR) / tour_settings.season_folder_name(settings),
                tour_settings.season_year(settings), settings["season_tour"], reason, self.log,
                ask_card_reasons=self.ask_reasons,
                ask_wo_reasons=lambda name, labels: self.ask_reasons(name, labels, kind="wo"),
                ask_bench_cards=lambda name, labels: self.ask_reasons(name, labels, kind="bench"),
                ask_dq_reasons=lambda name, labels: self.ask_reasons(name, labels, kind="dq")
            )
            message = (f"Матч № {mid} исправлен. Таблица тура обновлена.\n"
                       "Если есть равенство очков, заново распределите места. "
                       "При изменении мест в группах проверьте состав финалов.")
            self.root.after(0, self.correction_done, message, True)
        except Exception as error:
            self.root.after(0, self.correction_done, str(error), False)

    def correction_done(self, message, success):
        self.set_buttons_ready()
        self.log(message)
        self.status_label.configure(text="Матч исправлен." if success else "Проверьте исправление матча.")
        show = messagebox.showinfo if success else messagebox.showerror
        show("Исправить результат матча", message, parent=self.root)

    def start_results(self, use_tie_break=False):

        if self.is_generating:
            return

        if not self.settings_ready:
            self.open_settings()
            return

        settings = load_tour_settings()
        season_tour = settings["season_tour"]

        tie_break_table = None
        if use_tie_break:
            dialog = TieBreakDialog(self.root, f"Распределение мест — тур {season_tour}")
            choice = dialog.result
            if not choice:
                return
            tie_break_table = choice

        self.is_generating = True
        self.set_buttons_busy()

        self.status_label.configure(
            text="Распределение мест при равенстве очков..." if use_tie_break
            else "Загрузка результатов в базу и таблицу..."
        )

        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

        threading.Thread(
            target=self.run_results,
            args=(settings, use_tie_break, tie_break_table),
            daemon=True
        ).start()

    def ask_reasons(self, match_name, labels, *, kind="cards"):
        """Wait on the import thread while Tk handles the dialog on its main thread."""
        answer = Future()

        def prompt():
            try:
                answer.set_result(ReasonsDialog(self.root, match_name, labels, kind=kind).result)
            except Exception as error:
                answer.set_exception(error)

        self.root.after(0, prompt)
        return answer.result()

    def run_results(self, settings, use_tie_break=False, tie_break_table=None):

        try:

            import enter_results

            table, created = ensure_result_file(settings)

            if created:
                self.log(f"Создана таблица тура: {table}")

            summary = enter_results.enter_results(
                settings["season_tour"],
                self.log,
                tour_output_dir(settings),
                table,
                os.path.join(BACKUP_DIR, tour_settings.season_folder_name(settings)),
                use_tie_break,
                tie_break_table,
                year=tour_settings.season_year(settings),
                ask_card_reasons=self.ask_reasons,
                ask_wo_reasons=lambda name, labels: self.ask_reasons(name, labels, kind="wo"),
                ask_bench_cards=lambda name, labels: self.ask_reasons(name, labels, kind="bench"),
                ask_dq_reasons=lambda name, labels: self.ask_reasons(name, labels, kind="dq")
            )

            self.root.after(0, self.results_done, summary, use_tie_break)

        except Exception as error:

            self.log(
                f"ОШИБКА: {error}\n\nПодробности:\n{traceback.format_exc()}"
            )

            self.root.after(0, self.results_failed, str(error))

    def results_done(self, summary, use_tie_break=False):

        self.set_buttons_ready()

        if use_tie_break:
            self.tie_break_done(summary)
            return

        imported = len(summary["imported"])
        errors = summary["errors"]

        lines = [
            f"Загружено новых матчей: {imported}",
            f"Уже были в базе: {len(summary['skipped'])}",
            f"Ещё не заполнены: {len(summary['empty'])}",
            f"С ошибками: {len(errors)}",
        ]

        if errors:
            lines.append(
                "\nПротоколы с ошибками не загружены. Исправьте их и "
                "нажмите кнопку ещё раз. Что не так, написано в журнале."
            )

        if summary["ties"]:
            lines.append(
                "\nЕсть команды с равными очками, их места не определены. "
                "Подробности в журнале."
            )

        lines.append("\nОбновлена таблица тура. Для переноса мест в итоги сезона нажмите «Завершить тур».")

        self.status_label.configure(
            text="Результаты занесены." if not errors
            else "Результаты занесены, есть протоколы с ошибками."
        )

        show = messagebox.showwarning if errors else messagebox.showinfo

        show("Результаты", "\n".join(lines))

    def tie_break_done(self, summary):
        """Explains how the places of equal teams were decided."""

        lines = []

        for line in summary["tie_breaks"]:
            # "[Группа № 2] КРУТИЛОВКА (8 очк.): A, B, C. <почему>. Места: ..."
            title, _, rest = line.partition("] КРУТИЛОВКА ")
            lines.append(f"{title.lstrip('[')} {rest}")

        for line in summary["ties"]:
            title, _, rest = line.partition("] ")
            lines.append(f"{title.lstrip('[')}: {rest}")

        lines.extend(summary["incomplete"])
        if not lines:
            lines.append("Команд с равным количеством очков нет.")

        lines.append("Обновлена таблица тура. Итоги сезона не изменены.")

        if summary["errors"]:
            lines.append(f"Не загружено протоколов: {len(summary['errors'])}. Подробности в журнале.")

        selected = summary["tie_break_table"]
        table = selected if isinstance(selected, str) else ", ".join(selected or ())
        self.status_label.configure(text=f"{table} — проверка завершена.")

        messagebox.showinfo(f"Распределение мест — {table}", "\n\n".join(lines))

    def results_failed(self, error_message):

        self.set_buttons_ready()

        self.status_label.configure(text="Результаты не занесены.")

        messagebox.showerror(
            "Результаты не занесены",
            f"{error_message}\n\n"
            "Подробности в журнале выполнения."
        )

    # --------------------------------------------------------
    # Закрытие приложения
    # --------------------------------------------------------

    def on_close(self):

        if self.is_generating:

            result = messagebox.askyesno(
                "Генерация выполняется",
                "Документы еще генерируются.\n"
                "Вы действительно хотите закрыть программу?"
            )

            if not result:
                return

        self.root.destroy()


# ============================================================
# ЗАПУСК ПРОГРАММЫ
# ============================================================

def main():

    root = tk.Tk()

    app = SuperLeagueApp(root)

    root.mainloop()


if __name__ == "__main__":

    try:
        main()

    except Exception:

        error_traceback = traceback.format_exc()

        try:

            messagebox.showerror(
                "Критическая ошибка",
                "Не удалось запустить приложение.\n\n"
                + "\n".join(error_traceback.strip().splitlines()[-6:])
            )

        except Exception:
            pass
