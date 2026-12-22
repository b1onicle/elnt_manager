"""Per-season result_total.xlsx: the standings of the whole season.

Regulation (Положение ЕЛНТ 2026):
5.3   the season place is decided by the smallest sum of the places taken in
      the four tours;
5.3.1-5.3.5 compare head-to-head games, sets and points, then best place,
      season penalties and finally the recorded draw of lots;
5.3.6 a team that missed at least one tour automatically takes the lowest
      possible place;
Teams are listed in alphabetical order. Only explicitly finalized tours count:
during the season the table shows the standings so far.
"""

from collections import defaultdict
from itertools import groupby
from pathlib import Path
import os

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter

import export_results_from_db as export
import tie_break
import tour_settings

TITLE = "ЕВРАЗИЙСКАЯ ЛИГА НАСТОЛЬНОГО ТЕННИСА"
SUBTITLE = "СУПЕРЛИГА — ИТОГИ СЕЗОНА"
HEADER_ROW = 4
FIRST_ROW = HEADER_ROW + 1
COLUMNS = (
    ["Команда"]
    + [f"{n} тур" for n in range(1, tour_settings.SEASON_TOURS + 1)]
    + ["С", "М"]
)
SUM_COLUMN = len(COLUMNS) - 1
PLACE_COLUMN = len(COLUMNS)
MISSED_MARK = "—"
MANUAL = "Жребий"
RATIOS = ["Встречи", "Партии", "Игровые очки"]
CRITERIA = RATIOS + ["Лучшее место", "Штрафные очки"]
COLUMNS += ["Св", "Сп", "Со", CRITERIA[3], "Карточки"]
VISIBLE_COLUMNS = len(COLUMNS)
COLUMNS += ["Решение", "Жёлтые", "Прочие красные"]
RED_COLUMN = len(COLUMNS)
COLUMNS += ["DQ (из базы)", "Скамейка (из базы)", "Прочие жёлтые"]
RED_POINTS = 3


def load_standings(cur, year):
    """{team_id: {"name", "places": {season_tour: place}}} from the DB."""

    cur.execute("""
        SELECT ts.season_tour, ts.team_id, ts.place,
               COALESCE(NULLIF(t.pseudonym, ''), t.name)
        FROM tour_standings ts
        JOIN teams t ON t.id = ts.team_id
        WHERE ts.year = %s AND ts.finalized_at IS NOT NULL
          AND ts.season_tour IN (
              SELECT season_tour FROM tour_standings
              WHERE year = ts.year
              GROUP BY season_tour
              HAVING count(*) = 12 AND count(finalized_at) = 12
                 AND min(place) = 1 AND max(place) = 12
          )
        ORDER BY ts.season_tour, ts.place
    """, (year,))

    teams = {}

    for season_tour, team_id, place, name in cur.fetchall():
        team = teams.setdefault(team_id, {"name": name, "places": {}})
        team["places"][season_tour] = place

    return teams


def load_stats(cur, year, tours):
    """Read the matches of the teams in the published standings."""
    cur.execute("""
        SELECT m.id, m.team_1_id, m.team_2_id, m.status, m.winner_team_id,
               COALESCE(to_jsonb(m)->'bench_red_cards', '[]'::jsonb)
        FROM matches m
        JOIN tour_standings a ON a.year=m.year AND a.season_tour=m.season_tour
            AND a.team_id=m.team_1_id AND a.finalized_at IS NOT NULL
        JOIN tour_standings b ON b.year=m.year AND b.season_tour=m.season_tour
            AND b.team_id=m.team_2_id AND b.finalized_at IS NOT NULL
        WHERE m.year=%s AND m.season_tour=ANY(%s)
    """, (year, tours))
    matches = cur.fetchall()
    ids = [row[0] for row in matches]
    games = defaultdict(list)
    disqualifications = defaultdict(int)
    for mid, paired, gid, status, _, _, sides, winner, scores in export.fetch_game_rows(cur, ids):
        if status == "dq":
            # The first two entries represent opposite sides, also in doubles.
            loser = sides[1] if winner == 1 else sides[0]
            disqualifications[loser] += 1
        games[mid].append(((paired, gid), sides[0], sides[1], sides[winner - 1],
                           [(a, b) for _, a, b in scores]))

    results = []
    bench = defaultdict(int)
    for mid, a, b, status, winner, entries in matches:
        for card in entries:
            bench[card["team_id"]] += 1
        stats = export.stats_from_games(a, b, status, winner, games[mid])
        if max(stats[a][:2]) != export.WINS_TO_WIN:
            raise ValueError(f"Матч № {mid}: проверьте данные завершённого тура.")
        results.append(stats)

    cur.execute("""
        SELECT p.team_id, count(*)
        FROM cards c JOIN players p ON p.id=c.player_id
        WHERE c.match_id=ANY(%s) AND c.card_type IN ('Y','YR1','YR2')
        GROUP BY p.team_id
    """, (ids,))
    return results, dict(cur.fetchall()), disqualifications, bench


def typed_places(path, year, teams, tours):
    """Accept manual entries only for the same published tour results."""
    if not os.path.exists(path):
        return {}
    workbook = load_workbook(path, read_only=True)
    try:
        ws = workbook["Итоги"]
        if str(ws["A2"].value).strip() != f"{SUBTITLE} {year}":
            return {}
        by_name = {team["name"]: team for team in teams.values()}
        result = {}
        headers = [cell.value for cell in ws[HEADER_ROW]]
        red_titles = ("Прямые красные", "Красные без DQ", "Прочие красные")
        red_title = next((name for name in red_titles if name in headers), None)
        for row in ws.iter_rows(min_row=FIRST_ROW, values_only=True):
            team = by_name.get(row[0])
            if team is None:
                continue
            fields = dict(zip(headers, row))
            for key, title in (("red", red_title), ("extra_yellow", "Прочие жёлтые")):
                value = fields.get(title) if title else None
                if value is not None and (type(value) is not int or value < 0):
                    raise ValueError(f"{row[0]} — в «{title}» введите целое число от нуля.")
                team[key] = value
            team["legacy_red"] = bool(team["red"]) and red_title != "Прочие красные"
            if (fields.get("Решение") in (MANUAL, "Вручную")
                    and list(row[1:SUM_COLUMN - 1]) == tour_values(team, tours)):
                result[row[0]] = row[PLACE_COLUMN - 1]
        return result
    finally:
        workbook.close()


def tour_values(team, tours):
    return [team["places"].get(n, MISSED_MARK if n in tours else None)
            for n in range(1, tour_settings.SEASON_TOURS + 1)]


def totals(block, results):
    """Sum the head-to-head results within the remaining tied group."""
    values = {team: [0] * 6 for team in block}
    for match in results:
        if not match.keys() <= values.keys():
            continue
        for team, stats in match.items():
            for index, value in enumerate(stats):
                values[team][index] += value
    return values


def resolve(block, teams, results, cards, disqualifications, bench):
    scores = totals(block, results)
    # Rule 4.2.3: restart head-to-head comparisons after a partial split.
    for tid in block:
        teams[tid]["details"].clear()
    if all(sum(row[:2]) for row in scores.values()):
        for index, title in enumerate(RATIOS):
            keys = {}
            for tid in block:
                won, lost = scores[tid][index * 2:index * 2 + 2]
                teams[tid]["details"][title] = tie_break.ratio_text(won, lost)
                keys[tid] = tie_break.ratio(won, lost)
            if len(set(keys.values())) > 1:
                groups = []
                for _, members in groupby(sorted(block, key=keys.get, reverse=True), keys.get):
                    group = list(members)
                    if len(group) == 1:
                        groups.append(group)
                    else:
                        groups.extend(resolve(group, teams, results, cards, disqualifications, bench))
                return groups

    groups = [block]
    for title in CRITERIA[len(RATIOS):]:
        next_groups = []
        for group in groups:
            if len(group) == 1:
                next_groups.append(group)
                continue
            keys = {}
            for tid in group:
                team = teams[tid]
                if title == "Лучшее место":
                    keys[tid] = min(team["places"].values())
                else:
                    team["yellow"] = cards.get(tid, 0)
                    team["dq"] = disqualifications.get(tid, 0)
                    team["bench"] = bench.get(tid, 0)
                    red = team["dq"] + team["bench"] + (team.get("red") or 0)
                    keys[tid] = team["yellow"] + (team.get("extra_yellow") or 0) + RED_POINTS * red
                team["details"][title] = keys[tid]
            ordered = sorted(group, key=keys.get)
            next_groups.extend(list(items) for _, items in groupby(ordered, keys.get))
        groups = next_groups
    return groups


def rank(teams, tours, typed, load):
    """Break ties only within the same participation and place-sum group."""
    def key(tid):
        team = teams[tid]
        return team["missed"], team["sum"]

    for team in teams.values():
        team["missed"] = sum(tour not in team["places"] for tour in tours)
        team["sum"] = sum(team["places"].values())
        team["details"] = {}
        team["manual"] = False
        team["yellow"] = None
        team["dq"] = None
        team["bench"] = None

    messages = []
    data = None
    position = 1
    for _, members in groupby(sorted(teams, key=key), key):
        block = list(members)
        groups = [block]
        if len(block) > 1:
            if data is None:
                data = load()
            groups = resolve(block, teams, *data)
        for group in groups:
            allowed = list(range(position, position + len(group)))
            if len(group) == 1:
                teams[group[0]]["place"] = position
            else:
                names = [teams[tid]["name"] for tid in group]
                given = [typed.get(name) for name in names]
                valid = all(type(p) is int for p in given) and sorted(given) == allowed
                for tid, place in zip(group, given):
                    teams[tid]["manual"] = True
                    teams[tid]["place"] = place if valid else None
                if not valid:
                    messages.append(
                        f"{', '.join(names)} — все показатели равны. Проведите жеребьёвку. Впишите в столбец «М» "
                        f"места {', '.join(map(str, allowed))} и сохраните файл."
                    )
            position += len(group)
    legacy = [t["name"] for t in teams.values() if t.get("legacy_red")]
    if legacy:
        messages.append("Проверьте перенесённые красные у команд " + ", ".join(legacy)
                        + ". В «Прочие красные» оставьте только карточки, которых нет в базе.")
    if legacy or any(t["yellow"] is not None for t in teams.values()):
        messages.insert(0, "DQ и красные скамейки из базы уже учтены по 3 очка. "
                        "Откройте скрытые столбцы M–R. В «Прочие жёлтые» и «Прочие красные» внесите только карточки, "
                        "которых нет в базе. После правки повторите завершение тура.")
    return messages


def write_table(path, teams, tours, year):

    workbook = Workbook()
    ws = workbook.active
    ws.title = "Итоги"

    thin = Side(style="thin")
    thick = Side(style="medium")
    center = Alignment(horizontal="center", vertical="center")
    hidden = Alignment(horizontal="left", vertical="center", wrap_text=True)

    heading = Font(name="Cambria", bold=True, size=11)
    regular = Font(name="Calibri", size=12)
    detail = Font(name="Cambria", size=12)
    ws.cell(1, 1, TITLE).font = Font(name="Cambria", bold=True, size=13)
    ws.cell(2, 1, f"{SUBTITLE} {year}" if year else SUBTITLE).font = Font(name="Cambria", bold=True, size=12)
    for row in (1, 2):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=VISIBLE_COLUMNS)
        ws.cell(row, 1).alignment = center

    for column, title in enumerate(COLUMNS, start=1):
        cell = ws.cell(HEADER_ROW, column, title)
        cell.font = heading
        cell.alignment = center if column <= VISIBLE_COLUMNS else hidden
        cell.border = Border(top=thick, bottom=thick, left=thick if column == 1 else thin,
                             right=thick if column == len(COLUMNS) else thin)

    rows = sorted(teams.values(), key=lambda t: t["name"].casefold())

    for index, team in enumerate(rows):

        row = FIRST_ROW + index
        last = index == len(rows) - 1
        values = [team["name"], *tour_values(team, tours), team["sum"], team["place"]]
        values.extend(team["details"].get(title) for title in CRITERIA)
        reason = next(reversed(team["details"]), "Пропуски" if team["missed"] else "Сумма мест")
        values.extend([MANUAL if team["manual"] else reason, team["yellow"], team.get("red"), team["dq"],
                       team["bench"], team.get("extra_yellow")])

        for column, value in enumerate(values, start=1):
            cell = ws.cell(row, column, value)
            cell.alignment = center if column > 1 else Alignment(vertical="center")
            if column > VISIBLE_COLUMNS:
                cell.alignment = hidden
            cell.border = Border(
                left=thick if column in (1, 2, SUM_COLUMN, PLACE_COLUMN) else thin,
                right=thick if column == len(COLUMNS) else thin,
                top=thin,
                bottom=thick if last else thin,
            )
            if column < SUM_COLUMN:
                cell.font = regular
            elif column <= PLACE_COLUMN:
                cell.font = heading
            else:
                cell.font = detail

    ws.column_dimensions["A"].width = 32
    for column in range(2, len(COLUMNS) + 1):
        ws.column_dimensions[get_column_letter(column)].width = 9 if column <= PLACE_COLUMN else 23
        ws.column_dimensions[get_column_letter(column)].hidden = column > VISIBLE_COLUMNS
    ws.row_dimensions[1].height = 16.15
    ws.row_dimensions[2].height = 15
    for row in range(HEADER_ROW, FIRST_ROW + len(rows)):
        ws.row_dimensions[row].height = 21.75

    for column in (RED_COLUMN, len(COLUMNS)):
        ws.cell(HEADER_ROW, column).font = Font(bold=True, color="175BA6")
    ws.print_area = f"A1:{get_column_letter(VISIBLE_COLUMNS)}{HEADER_ROW + len(rows)}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.freeze_panes = ws.cell(FIRST_ROW, 2)
    workbook.save(path)


def build(cur, path, year, *, destination=None):
    """Writes the season table; returns a list of messages about ties."""

    path = Path(path)

    if path.exists():
        try:
            with open(path, "r+b"):
                pass
        except PermissionError:
            raise PermissionError(
                f"Таблица сезона {path.name} открыта. Закройте её и нажмите "
                f"кнопку ещё раз."
            ) from None

    teams = load_standings(cur, year)
    tours = sorted({tour for team in teams.values() for tour in team["places"]})
    typed = typed_places(path, year, teams, tours) if teams else {}
    ties = rank(teams, tours, typed, lambda: load_stats(cur, year, tours))

    write_table(destination if destination is not None else path, teams, tours, year)

    return ties, tours, teams
