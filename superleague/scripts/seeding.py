"""Superleague draw, previous tour standings and result workbook slots."""

from dataclasses import dataclass
from itertools import combinations, groupby
from pathlib import Path
from urllib.parse import unquote, urlsplit

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from result_layout import place_column


# Ordered slot pairs, applied first to group A and then to group B.
ROUND_PAIRS = {
    1: ((2, 4), (1, 5), (3, 6)),
    2: ((4, 1), (6, 2), (5, 3)),
    3: ((1, 3), (2, 5), (4, 6)),
    4: ((3, 2), (6, 1), (5, 4)),
    5: ((1, 2), (3, 4), (5, 6)),
    6: ((6, 1), (2, 5), (3, 4)),
    7: ((1, 5), (2, 4), (3, 6)),
    8: ((4, 1), (6, 2), (5, 3)),
}

FIRST_FINAL_TOUR = 6

GROUP_ROWS = {1: [7, 9, 11, 13, 15, 17], 2: [22, 24, 26, 28, 30, 32]}
GROUP_SEEDS = ((1, 4, 5, 8, 9, 12), (2, 3, 6, 7, 10, 11))
FINAL_ROWS = (37, 39, 41, 43, 45, 47, 52, 54, 56, 58, 60, 62)
SHEET = "Посев"
MISSING_DRAW = "Сначала выполните посев команд."


@dataclass
class Team:
    team_id: int
    name: str
    short_name: str
    export_name: str
    city: str
    ratings: tuple = ()
    weight: int = 0
    previous_place: int | None = None

    @property
    def score(self):
        return sum(self.ratings)


def key(value):
    return " ".join(str(value or "").split()).casefold().replace("–", "-").replace("ё", "е")


def team_list(players, directory):
    """Use the export for membership and the team directory for identity."""
    teams = {}
    for name, rows in players.groupby("Название", sort=False):
        slugs = set()
        if "Страница команды" in rows:
            for url in rows["Страница команды"].dropna():
                slugs.add(key(unquote(urlsplit(url).path.rstrip("/").split("/")[-1])))
        matches = [row for row in directory if row[4] and key(row[4]) in slugs]
        if not matches:
            matches = [row for row in directory if key(name) in (key(row[1]), key(row[2]))]
        if len(matches) != 1:
            raise ValueError(f"Проверьте команду «{name}» в БД. Найдено совпадений: {len(matches)}.")
        team_id, full, short, city, _ = matches[0]
        if team_id in teams:
            raise ValueError(f"Команда «{full}» указана в выгрузке под разными названиями.")
        if not city or not city.strip():
            raise ValueError(f"В БД не указан город команды «{full}».")
        teams[team_id] = Team(team_id, full, short or full, name, city.strip())
    if len(teams) != 12:
        raise ValueError(f"В Суперлиге должно быть 12 команд. В выгрузке найдено {len(teams)}.")
    return list(teams.values())


def calculate_ratings(teams, players):
    for team in teams:
        values = players.loc[players["Название"] == team.export_name, ["Рейтинг", "Вес"]]
        if values.empty:
            continue
        best = values.fillna(0).sort_values(["Рейтинг", "Вес"], ascending=False).head(3)
        top = list(map(int, best["Рейтинг"]))
        team.ratings = tuple(top + [0] * (3 - len(top)))
        team.weight = int(best["Вес"].sum())


def rank_first_tour(teams, players):
    calculate_ratings(teams, players)
    return sorted(teams, key=lambda team: (-team.score, -team.weight))


def equal_seeds(order):
    """Allowed manual seeds for teams tied on both rating and weight."""
    allowed = {}
    first = 1
    for _, block in groupby(order, key=lambda team: (team.score, team.weight)):
        tied = list(block)
        if len(tied) > 1:
            for team in tied:
                allowed[team.team_id] = range(first, first + len(tied))
        first += len(tied)
    return allowed


def manual_order(order, choices):
    allowed = equal_seeds(order)
    result = list(order)
    used = set()
    for team in order:
        if team.team_id not in allowed:
            continue
        place = choices.get(team.team_id)
        if place not in allowed[team.team_id] or place in used:
            raise ValueError(f"Укажите разные номера посева в допустимых пределах для «{team.short_name}».")
        used.add(place)
        result[place - 1] = team
    return result


def final_slots(ws):
    """Resolve the final INDEX/MATCH formulas without relying on cached values."""
    slots = {}
    for group, rows in GROUP_ROWS.items():
        places = [ws.cell(row, place_column(ws)).value for row in rows]
        if set(places) != set(range(1, 7)):
            raise ValueError(f"В группе № {group} нужны места с 1 по 6 в столбце «М».")
        for row, place in zip(rows, places):
            slots[group, place] = row
    return [slots[group, place] for start in (1, 4) for group in GROUP_ROWS
            for place in range(start, start + 3)]


def previous_order(teams, path):
    path = Path(path)
    if not path.is_file():
        raise FileNotFoundError(f"Для посева нужна таблица предыдущего тура:\n{path}")
    book = load_workbook(path)
    try:
        ws = book["res"]
        saved = read_draw(book)
        result = {}
        group_rows = None
        for index, row in enumerate(FINAL_ROWS):
            place_cell = ws.cell(row, place_column(ws))
            place = place_cell.value
            allowed = range(1, 7) if index < 6 else range(7, 13)
            if place not in allowed or place in result:
                raise ValueError(f"{path.name}: проверьте итоговые места 1–12. Ошибка в {place_cell.coordinate}.")
            name = ws[f"C{row}"].value
            if ws[f"C{row}"].data_type == "f":
                if group_rows is None:
                    group_rows = final_slots(ws)
                source = group_rows[index]
                name = ws[f"C{source}"].value
                if saved:
                    result[place] = saved[source].team_id
                    continue
            matches = [team for team in teams if key(name) in
                       (key(team.name), key(team.short_name), key(team.export_name))]
            if len(matches) != 1:
                raise ValueError(f"{path.name}: не удалось сопоставить команду «{name}» с выгрузкой.")
            result[place] = matches[0].team_id
        by_id = {team.team_id: team for team in teams}
        if set(result.values()) != set(by_id):
            missing = ", ".join(team.short_name for team in teams if team.team_id not in result.values())
            raise ValueError(f"Состав команд изменился. Нет места в прошлом туре для: {missing}.")
        order = []
        for place, team_id in sorted(result.items()):
            team = by_id[team_id]
            team.previous_place = place
            order.append(team)
        return order
    finally:
        book.close()


def groups(order, swaps):
    """Each row can only exchange the two adjacent seeds assigned to it."""
    draw = [[order[seed - 1] for seed in seeds] for seeds in GROUP_SEEDS]
    for i in swaps:
        draw[0][i], draw[1][i] = draw[1][i], draw[0][i]
    return draw


def write_seed_report(path, order, year, tour):
    """Export the approved seed order independently of group exchanges."""
    book = Workbook()
    ws = book.active
    ws.title = SHEET
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:F1")
    ws["A1"] = f"Суперлига {year}   /   Тур {tour}   /   Посев команд"
    ws["A1"].font = Font(name="Calibri", size=15, bold=True, color="183249")
    ws.row_dimensions[1].height = 32
    ws.append(["Посев", "Команда", "Город", "Место в прошлом туре", "Сумма Rж", "Сумма N"])
    for seed, team in enumerate(order, 1):
        ws.append([seed, team.name, team.city, team.previous_place,
                   team.score if team.ratings else None, team.weight if team.ratings else None])

    for col, width in zip("ABCDEF", (10, 52, 23, 17, 14, 14)):
        ws.column_dimensions[col].width = width
    for row in ws.iter_rows(min_row=2):
        number = row[0].row
        header = number == 2
        ws.row_dimensions[number].height = 34 if header else 29
        for cell in row:
            cell.font = Font(name="Calibri", size=11, bold=header or cell.column == 1,
                             color="FFFFFF" if header else "183249")
            cell.fill = PatternFill("solid", fgColor="20516C" if header else
                                    ("ECF4F7" if number % 2 == 0 else "FFFFFF"))
            cell.alignment = Alignment(
                horizontal="left" if not header and cell.column in (2, 3) else "center",
                vertical="center", wrap_text=True
            )
    ws.freeze_panes = "A3"
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = ws.page_setup.fitToHeight = 1
    book.save(path)


def conflicts(group):
    cities = [key(team.city) for team in group]
    return {city for city in cities if city and cities.count(city) > 1}


def suggest_swaps(order, current):
    """Try all 64 legal draws, starting with the fewest changes."""
    for count in range(7):
        for change in combinations(range(6), count):
            candidate = current.symmetric_difference(change)
            if not any(conflicts(group) for group in groups(order, candidate)):
                return candidate
    return None


def saved_choices(book, order):
    """Keep previous manual choices when the same seeds are still available."""
    saved = read_draw(book)
    if not saved:
        return {}, set()
    choices = {team_id: seed for _, seed, team_id in book[SHEET].iter_rows(
        min_row=2, max_row=13, max_col=3, values_only=True)}
    swaps = {i for i, row in enumerate(GROUP_ROWS[1])
             if choices[saved[row].team_id] == GROUP_SEEDS[1][i]}
    if {team.team_id for team in order} != set(choices):
        return {}, set()
    return choices, swaps


def read_draw(book):
    """The result file also stores the full names needed in match applications."""
    if SHEET not in book.sheetnames:
        return {}
    saved = {}
    for row, seed, team_id, name, short, export, city in book[SHEET].iter_rows(
            min_row=2, max_col=7, values_only=True):
        if not row:
            continue
        if book["res"][f"C{row}"].value != short:
            raise ValueError(f"Название в C{row} не совпадает с сохранённым посевом.")
        saved[row] = Team(team_id, name, short, export, city)
    if set(saved) != set(GROUP_ROWS[1] + GROUP_ROWS[2]) or len({t.team_id for t in saved.values()}) != 12:
        raise ValueError("Проверьте сохранённый посев. Нужны 12 разных команд.")
    return saved


def has_results(ws):
    for row in (*GROUP_ROWS[1], *GROUP_ROWS[2], *FINAL_ROWS):
        if any(ws.cell(row, col).value is not None for col in (5, 8, 11, 14, 17, 20, place_column(ws))):
            return True
    return False


def write_draw(book, order, swaps, *, tour=1):
    if len(order) != 12 or len({team.team_id for team in order}) != 12:
        raise ValueError("Для посева нужны 12 разных команд.")
    draw = groups(order, swaps if tour == 1 else ())
    if tour == 1 and any(conflicts(group) for group in draw):
        raise ValueError("Разведите команды из одного города по разным группам.")
    ws = book["res"]
    if has_results(ws):
        raise ValueError("В таблице уже есть результаты. Менять посев нельзя.")
    meta = book[SHEET] if SHEET in book.sheetnames else book.create_sheet(SHEET)
    meta.sheet_state = "hidden"
    headings = ("Строка", "Посев", "ID", "Команда", "Сокращение", "Выгрузка", "Город")
    for col, heading in enumerate(headings, 1):
        meta.cell(1, col).value = heading
    for side, group in enumerate(draw):
        for index, team in enumerate(group):
            row = GROUP_ROWS[side + 1][index]
            ws[f"C{row}"] = team.short_name
            ws[f"C{row + 1}"] = team.city
            values = (row, order.index(team) + 1, team.team_id, team.name,
                      team.short_name, team.export_name, team.city)
            for col, value in enumerate(values, 1):
                meta.cell(2 + side * 6 + index, col).value = value
    book.calculation.fullCalcOnLoad = True


def require_draw(book):
    saved = read_draw(book)
    if not saved:
        raise ValueError(MISSING_DRAW)
    return saved


def match_slots(book, finals):
    saved = require_draw(book)
    rows = final_slots(book["res"]) if finals else GROUP_ROWS[1] + GROUP_ROWS[2]
    return [dict(enumerate((saved[row] for row in rows[i:i + 6]), 1)) for i in (0, 6)]
