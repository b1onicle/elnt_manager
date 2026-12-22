"""Tour settings: city, dates and season tour number.

Stored in data/tour_settings.json, so they survive a restart and travel with
the project. The generator takes the date of every round from here, the
header of result.xlsx is written from here.
"""

from datetime import date, datetime, timedelta
import json
import os
import re

ROUNDS_PER_DAY = 2
ROUND_TIMES = ["10:00", "16:00"]
TOTAL_ROUNDS = 8
GAME_DAYS = TOTAL_ROUNDS // ROUNDS_PER_DAY

DATE_FORMAT = "%d.%m.%Y"

# Regulation 5.1: the season has 4 tours.
SEASON_TOURS = 4


def season_year(settings):
    """Keep all rounds of a tour in the year it starts."""
    return parse_date(settings["start"]).year


def season_folder_name(settings):
    return f"Сезон {season_year(settings)}"


def tour_folder_path(settings):
    """Relative path shared by generated documents and round backups."""
    return os.path.join(season_folder_name(settings), f"Тур {settings['season_tour']}")


def result_file_name(season_tour):
    """File name within the season directory."""
    return f"result{season_tour}.xlsx"


def result_relative_path(settings):
    return os.path.join(season_folder_name(settings), result_file_name(settings["season_tour"]))


SEASON_RESULT_FILE_NAME = "result_total.xlsx"

MONTHS_GENITIVE = [
    "января", "февраля", "марта", "апреля", "мая", "июня",
    "июля", "августа", "сентября", "октября", "ноября", "декабря",
]

RESULT_SHEET = "res"
RESULT_PLACE_CELL = "A2"
RESULT_TITLE_CELL = "A3"


def parse_date(text):
    """'25.03.2026' -> date; raises ValueError with a readable message."""

    text = str(text or "").strip()

    try:
        return datetime.strptime(text, DATE_FORMAT).date()
    except ValueError:
        raise ValueError(
            f"Дата «{text}» не распознана. Нужен вид ДД.ММ.ГГГГ, "
            f"например 25.03.2026"
        ) from None


def format_date(value):
    return value.strftime(DATE_FORMAT)


def clean_city(city):
    """'г. Павлодар', 'г.Павлодар' and 'Павлодар' -> 'Павлодар'."""

    city = " ".join(str(city or "").split())

    return re.sub(r"^г\.\s*", "", city, flags=re.IGNORECASE)


def default_game_days(start, end):
    """Game days of a tour: the first day is the arrival day when the tour
    is long enough, otherwise the games start on the first day."""

    first = start + timedelta(days=1) if (end - start).days >= GAME_DAYS else start

    return [first + timedelta(days=i) for i in range(GAME_DAYS)]


def check(settings):
    """Returns a list of problems; an empty list means the settings are fine."""

    problems = []

    if not clean_city(settings.get("city")):
        problems.append("Не указан город.")

    try:
        season_tour = int(settings.get("season_tour"))
        if not 1 <= season_tour <= SEASON_TOURS:
            raise ValueError
    except (TypeError, ValueError):
        problems.append(
            f"Номер тура сезона должен быть от 1 до {SEASON_TOURS}."
        )

    try:
        start = parse_date(settings.get("start"))
        end = parse_date(settings.get("end"))
    except ValueError as error:
        problems.append(str(error))
        return problems

    if end < start:
        problems.append("Дата окончания раньше даты начала.")
        return problems

    days = settings.get("game_days") or []

    if len(days) != GAME_DAYS:
        problems.append(f"Нужно {GAME_DAYS} игровых дня.")
        return problems

    try:
        days = [parse_date(day) for day in days]
    except ValueError as error:
        problems.append(str(error))
        return problems

    for number, day in enumerate(days, start=1):
        if not start <= day <= end:
            problems.append(
                f"Игровой день {number} ({format_date(day)}) "
                f"не попадает в сроки тура."
            )

    if any(later < earlier for earlier, later in zip(days, days[1:])):
        problems.append("Игровые дни должны идти по порядку.")

    return problems


def load(path):
    """Returns the saved settings or None when they were never saved."""

    if not os.path.exists(path):
        return None

    with open(path, encoding="utf-8") as file:
        return json.load(file)


def save(path, settings):

    problems = check(settings)

    if problems:
        raise ValueError("\n".join(problems))

    data = {
        "city": clean_city(settings["city"]),
        "season_tour": int(settings["season_tour"]),
        "start": settings["start"],
        "end": settings["end"],
        "game_days": list(settings["game_days"]),
    }

    temp_path = path + ".tmp"

    with open(temp_path, "w", encoding="utf-8") as file:
        json.dump(data, file, ensure_ascii=False, indent=2)

    os.replace(temp_path, path)

    return data


def round_day_number(round_number):
    return (round_number - 1) // ROUNDS_PER_DAY + 1


def round_date(settings, round_number):
    """Date of a round as a datetime (Excel shows it in the template format)."""

    day = parse_date(settings["game_days"][round_day_number(round_number) - 1])

    return datetime(day.year, day.month, day.day)


def round_time(round_number):
    return ROUND_TIMES[(round_number - 1) % ROUNDS_PER_DAY]


def place_line(text, settings):
    """Replaces 'г. <city><spaces><dates>' at the end of a header text.

    The text before it, the spaces and the dash between the days (each
    document has its own: '-', '–' or '—') stay as they are.
    """

    text = str(text or "")
    match = re.search(r"г\.\s*\S.*?(\s{2,})(\d{1,2})\s*([-–—])", text)

    if match is None:
        return text

    start, end = parse_date(settings["start"]), parse_date(settings["end"])

    return (
        text[:match.start()]
        + f"г. {settings['city']}{match.group(1)}"
        + period_text(start, end, dash=match.group(3))
    )


def period_text(start, end, dash="—"):
    """'25—29 марта 2026 г.' as in the header of result.xlsx."""

    def day_month(value):
        return f"{value.day} {MONTHS_GENITIVE[value.month - 1]}"

    if start == end:
        return f"{day_month(start)} {start.year} г."

    if start.year != end.year:
        return f"{day_month(start)} {start.year}{dash}{day_month(end)} {end.year} г."

    if start.month != end.month:
        return f"{day_month(start)}{dash}{day_month(end)} {end.year} г."

    return (
        f"{start.day}{dash}{end.day} {MONTHS_GENITIVE[start.month - 1]} "
        f"{start.year} г."
    )


def summary(settings):
    """One line for the main window."""

    start, end = parse_date(settings["start"]), parse_date(settings["end"])
    days = [parse_date(day) for day in settings["game_days"]]

    return (
        f"г. {settings['city']}, {period_text(start, end)}, "
        f"{season_folder_name(settings)}, тур {settings['season_tour']}\n"
        f"Игровые дни: {', '.join(f'{d.day:02}.{d.month:02}' for d in days)} "
        f"(раунды в {' и '.join(ROUND_TIMES)})"
    )


def header_texts(settings, old_place, old_title):
    """New texts of the place / date line and the title line of result.xlsx.

    The spaces between the city and the dates and the layout of the title
    stay as they are in the file.
    """

    start, end = parse_date(settings["start"]), parse_date(settings["end"])

    match = re.match(r"^\s*(.*?)(\s{2,})(\S.*)$", str(old_place or ""))
    gap = match.group(2) if match else " " * 52

    place = f"г. {settings['city']}{gap}{period_text(start, end)}"

    old_title = str(old_title or "")

    if re.search(r"\d+", old_title):
        title = re.sub(r"\d+", str(settings["season_tour"]), old_title, count=1)
    else:
        title = f"СУПЕРЛИГА     {settings['season_tour']}  ТУР"

    return place, title


def update_result_header(result_path, settings):
    """Writes the city, dates and season tour into result.xlsx."""

    from openpyxl import load_workbook
    from result_layout import ensure_result_layout

    workbook = load_workbook(result_path)

    try:
        ws = workbook[RESULT_SHEET]
        ensure_result_layout(ws)

        place, title = header_texts(
            settings,
            ws[RESULT_PLACE_CELL].value,
            ws[RESULT_TITLE_CELL].value,
        )

        ws[RESULT_PLACE_CELL] = place
        ws[RESULT_TITLE_CELL] = title

        workbook.calculation.fullCalcOnLoad = True

        workbook.save(result_path)

    finally:
        workbook.close()

    return place, title


def suggest(settings):
    """Values for the empty settings window."""

    if settings:
        return settings

    today = date.today()

    return {
        "city": "",
        "season_tour": 1,
        "start": format_date(today),
        "end": format_date(today + timedelta(days=GAME_DAYS)),
        "game_days": [
            format_date(day)
            for day in default_game_days(today, today + timedelta(days=GAME_DAYS))
        ],
    }
