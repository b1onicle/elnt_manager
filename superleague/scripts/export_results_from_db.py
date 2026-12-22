
from contextlib import nullcontext
from pathlib import Path
from copy import copy
from itertools import combinations

import seeding
import tie_break
import tour_settings
from database_config import DB_CONFIG
from result_layout import PLACE_COLUMN, RATIO_COLUMNS, ensure_result_layout
from game_status import FORFEIT_STATUSES, SET_TARGETS, WINS_TO_WIN, awarded_sets

import psycopg
import openpyxl
from openpyxl.utils import get_column_letter


# =====================================================
# НАСТРОЙКИ
# =====================================================

BASE_DIR = Path(__file__).resolve().parent.parent
LEAGUE_ID = 1
GROUPS = seeding.GROUP_ROWS

# Final tables. Slots 1-3 are the given places of group 1, slots 4-6 the same
# places of group 2. first_place is the best place of the final.
FINALS = {
    "За 1-6 места": {
        "rows": [37, 39, 41, 43, 45, 47],
        "group_places": [1, 2, 3],
        "first_place": 1,
    },
    "За 7-12 места": {
        "rows": [52, 54, 56, 58, 60, 62],
        "group_places": [4, 5, 6],
        "first_place": 7,
    },
}

POINTS_COLUMN = 22  # "О": sum of the points of the row

# Short team names from result.xlsx that cannot be found in the DB by
# ILIKE (different spelling or ambiguous) -> exact team name in the DB.
TEAM_ALIASES = {
    "ttc karaganda-1": "TT CLUB Karaganda-1",
    "ttc karaganda-2": "TT CLUB Karaganda-2",
    "nomad pro": "Nomad Table Tennis Academy Pro",
    "altay": 'ВКО "Altay"',
}

# Team walkover: the team that did not show gets 0 points instead of the
# usual 1 for a loss. Keep the walkover marks in the tour table.
WALKOVER_LOSS_POINTS = 0
WALKOVER_TEXT = "WO"


# =====================================================
# НОРМАЛИЗАЦИЯ И ПОИСК КОМАНД
# =====================================================

def normalize_name(name):
    if not name:
        return ""

    # "TTC Karaganda–1" may be written with a hyphen or with an en dash.
    return " ".join(str(name).split()).replace("–", "-").casefold()


def find_team_id(cur, excel_name):
    """
    Ищет команду в PostgreSQL через ILIKE.

    Сначала проверяет полное совпадение без учёта регистра.
    Если его нет — ищет название как подстроку.

    Если найдено несколько вариантов, не выбирает случайный.
    """

    # 0. Exact pseudonym (the names in result.xlsx are pseudonyms)
    cur.execute("""
        SELECT id, name, pseudonym
        FROM teams
        WHERE pseudonym IS NOT NULL
          AND league_id = %s
          AND deleted_at IS NULL
    """, (LEAGUE_ID,))

    results = [
        (team_id, db_name)
        for team_id, db_name, pseudonym in cur.fetchall()
        if normalize_name(pseudonym) == normalize_name(excel_name)
    ]

    if len(results) == 1:
        team_id, db_name = results[0]

        print(
            f"[НАЙДЕНА] {excel_name} -> "
            f"{db_name} (ID: {team_id})"
        )

        return team_id

    alias = TEAM_ALIASES.get(normalize_name(excel_name))

    if alias:
        excel_name = alias

    # 1. Полное совпадение без учёта регистра
    cur.execute("""
        SELECT id, name
        FROM teams
        WHERE name ILIKE %s
          AND league_id = %s
          AND deleted_at IS NULL
    """, (excel_name, LEAGUE_ID))

    results = cur.fetchall()

    if len(results) == 1:
        team_id, db_name = results[0]

        print(
            f"[НАЙДЕНА] {excel_name} -> "
            f"{db_name} (ID: {team_id})"
        )

        return team_id

    if len(results) > 1:
        print(
            f"[НЕОДНОЗНАЧНО] {excel_name}: "
            f"найдено {len(results)} совпадений"
        )

        for team_id, db_name in results:
            print(f"    ID {team_id}: {db_name}")

        return None

    # 2. Частичное совпадение через ILIKE
    cur.execute("""
        SELECT id, name
        FROM teams
        WHERE name ILIKE %s
          AND league_id = %s
          AND deleted_at IS NULL
    """, (f"%{excel_name}%", LEAGUE_ID))

    results = cur.fetchall()

    if len(results) == 1:
        team_id, db_name = results[0]

        print(
            f"[НАЙДЕНА ILIKE] {excel_name} -> "
            f"{db_name} (ID: {team_id})"
        )

        return team_id

    if len(results) == 0:
        print(
            f"[НЕ НАЙДЕНА] Команда: {excel_name}"
        )

    else:
        print(
            f"[НЕОДНОЗНАЧНО] {excel_name}: "
            f"найдено {len(results)} совпадений"
        )

        for team_id, db_name in results:
            print(f"    ID {team_id}: {db_name}")

    return None


# =====================================================
# ПОЛУЧЕНИЕ КОМАНД ИЗ EXCEL
# =====================================================

def get_team_positions(ws):
    """
    Получает названия команд из столбца C.

    Возвращает:
    название -> группа, строка, позиция.
    """

    positions = {}
    saved = seeding.require_draw(ws.parent)

    for group, rows in GROUPS.items():

        for index, row in enumerate(rows):

            team_name = saved[row].short_name
            key = normalize_name(team_name)

            if key in positions:
                raise ValueError(
                    f"Команда повторяется в шаблоне: {team_name}"
                )

            positions[key] = {
                "name": team_name,
                "group": group,
                "row": row,
                "index": index,
            }

    return positions


# =====================================================
# ПОДГОТОВКА EXCEL
# =====================================================

def unmerge_block(ws, row, first_col):
    """
    Разъединяет блок 3x2, сохраняя оформление ячеек.
    """

    start = f"{get_column_letter(first_col)}{row}"
    end = f"{get_column_letter(first_col + 2)}{row + 1}"

    target_range = f"{start}:{end}"

    merged_ranges = {
        str(rng) for rng in ws.merged_cells.ranges
    }

    if target_range not in merged_ranges:
        return

    styles = {}

    for r in range(row, row + 2):
        for c in range(first_col, first_col + 3):
            styles[(r, c)] = copy(ws.cell(r, c)._style)

    ws.unmerge_cells(target_range)

    for (r, c), style in styles.items():
        ws.cell(r, c)._style = style


def prepare_excel(ws):
    """
    Подготавливает матрицу результатов.
    Удаляет предыдущие результаты.
    """

    all_rows = [
        *GROUPS.values(),
        *(final["rows"] for final in FINALS.values()),
    ]

    for rows in all_rows:

        for team_index, team_row in enumerate(rows):

            for opponent_index in range(6):

                if team_index == opponent_index:
                    continue

                first_col = 4 + opponent_index * 3

                unmerge_block(
                    ws,
                    team_row,
                    first_col
                )

                # Очищаем очки матча
                ws.cell(
                    row=team_row,
                    column=first_col + 1
                ).value = None

                # Очищаем счёт игр
                ws.cell(
                    row=team_row + 1,
                    column=first_col
                ).value = None

# =====================================================
# ЗАПИСЬ РЕЗУЛЬТАТОВ В EXCEL
# =====================================================

def write_result(
    ws,
    team_row,
    opponent_index,
    match_points,
    score_text
):
    first_col = 4 + opponent_index * 3

    # Очки за матч
    ws.cell(
        row=team_row,
        column=first_col + 1
    ).value = match_points

    # Победителю — коды игр, проигравшему — счёт командной встречи
    ws.cell(
        row=team_row + 1,
        column=first_col
    ).value = score_text


# =====================================================
# ПОЛУЧЕНИЕ МАТЧЕЙ ИЗ POSTGRESQL
# =====================================================

def get_matches(cur, team_ids, season_tour, year):
    """Matches of these teams in one tour of one season."""

    if not team_ids:
        return []

    cur.execute("""
        SELECT
            m.id,
            m.team_1_id,
            t1.name,
            m.team_2_id,
            t2.name
        FROM matches m
        JOIN teams t1 ON t1.id = m.team_1_id
        JOIN teams t2 ON t2.id = m.team_2_id
        WHERE m.team_1_id = ANY(%s)
          AND m.team_2_id = ANY(%s)
          AND t1.league_id = %s
          AND t2.league_id = %s
          AND t1.deleted_at IS NULL
          AND t2.deleted_at IS NULL
          AND m.year = %s AND m.season_tour = %s
        ORDER BY m.id
    """, (
        team_ids,
        team_ids,
        LEAGUE_ID,
        LEAGUE_ID,
        year,
        season_tour
    ))

    return cur.fetchall()


# =====================================================
# РАСЧЁТ РЕЗУЛЬТАТОВ МАТЧА
# =====================================================

def scored_games(cur, match_id):
    """Use the same set scores for the result sheet and tie-breaks."""
    cur.execute("""
        SELECT 0 AS kind, g.id, p1.team_id, p2.team_id, w.team_id, g.status,
               coalesce(array_agg(ARRAY[s.player_1_score, s.player_2_score]
                        ORDER BY s.set_number) FILTER (WHERE s.id IS NOT NULL), '{}')
        FROM games g
        JOIN players p1 ON p1.id = g.player_1_id
        JOIN players p2 ON p2.id = g.player_2_id
        LEFT JOIN players w ON w.id = g.winner_id
        LEFT JOIN sets s ON s.game_id = g.id
        WHERE g.match_id = %s
        GROUP BY g.id, p1.team_id, p2.team_id, w.team_id, g.status
        UNION ALL
        SELECT 1, dg.id, p1.team_id, p2.team_id,
               CASE dg.winner_pair WHEN 1 THEN p1.team_id WHEN 2 THEN p2.team_id END,
               dg.status,
               coalesce(array_agg(ARRAY[s.pair_1_score, s.pair_2_score]
                        ORDER BY s.set_number) FILTER (WHERE s.id IS NOT NULL), '{}')
        FROM doubles_games dg
        JOIN players p1 ON p1.id = dg.pair_1_player_1_id
        JOIN players p2 ON p2.id = dg.pair_2_player_1_id
        LEFT JOIN doubles_sets s ON s.doubles_game_id = dg.id
        WHERE dg.match_id = %s
        GROUP BY dg.id, p1.team_id, p2.team_id, dg.winner_pair, dg.status
        ORDER BY kind, id
    """, (match_id, match_id))

    for kind, game_id, first, second, winner, status, sets in cur.fetchall():
        if status in FORFEIT_STATUSES:
            if winner not in (first, second):
                raise ValueError(f"Не указан победитель игры {(kind, game_id)}")
            sets = awarded_sets(sets, winner == first)
        yield (kind, game_id), first, second, winner, sets


def match_stats(cur, match_id, team_1_id, team_2_id):
    """Games, sets and points of both teams in one match, for tie-breaks.

    Returns {team_id: (games won, games lost, sets won, sets lost,
    points won, points lost)}.

    A team walkover counts as 3:0 in games, 9:0 in sets and 99:0 in points.
    Individual forfeits use the completed scores returned by scored_games.
    """

    cur.execute(
        "SELECT status, winner_team_id FROM matches WHERE id = %s",
        (match_id,)
    )
    status, winner_team_id = cur.fetchone()

    return stats_from_games(team_1_id, team_2_id, status, winner_team_id, scored_games(cur, match_id))


def fetch_game_rows(cur, ids):
    """Fetch all games and sets in one round trip, in protocol order."""
    cur.execute("""
        SELECT g.match_id, 0 AS paired, g.id, g.status, g.dq_reason,
               ARRAY[g.player_1_id, g.player_2_id], ARRAY[a.team_id, b.team_id],
               CASE WHEN g.winner_id=g.player_1_id AND g.loser_id=g.player_2_id THEN 1
                    WHEN g.winner_id=g.player_2_id AND g.loser_id=g.player_1_id THEN 2 END,
               ARRAY(SELECT ARRAY[s.set_number, s.player_1_score, s.player_2_score]
                     FROM sets s WHERE s.game_id=g.id ORDER BY s.set_number)
        FROM games g
        JOIN players a ON a.id=g.player_1_id JOIN players b ON b.id=g.player_2_id
        WHERE g.match_id=ANY(%s)
        UNION ALL
        SELECT d.match_id, 1, d.id, d.status, d.dq_reason,
               ARRAY[a.id, b.id, c.id, e.id], ARRAY[a.team_id, b.team_id, c.team_id, e.team_id],
               d.winner_pair,
               ARRAY(SELECT ARRAY[s.set_number, s.pair_1_score, s.pair_2_score]
                     FROM doubles_sets s WHERE s.doubles_game_id=d.id ORDER BY s.set_number)
        FROM doubles_games d
        JOIN players a ON a.id=d.pair_1_player_1_id JOIN players b ON b.id=d.pair_2_player_1_id
        JOIN players c ON c.id=d.pair_1_player_2_id JOIN players e ON e.id=d.pair_2_player_2_id
        WHERE d.match_id=ANY(%s)
        ORDER BY 1, 2, 3
    """, (ids, ids))
    return cur.fetchall()


def stats_from_games(team_1_id, team_2_id, status, winner_team_id, games):
    stats = {team_1_id: [0] * 6, team_2_id: [0] * 6}

    def add(team, games, sets, points):
        other = team_2_id if team == team_1_id else team_1_id
        stats[team][0] += games[0]
        stats[team][1] += games[1]
        stats[team][2] += sets[0]
        stats[team][3] += sets[1]
        stats[team][4] += points[0]
        stats[team][5] += points[1]
        stats[other][0] += games[1]
        stats[other][1] += games[0]
        stats[other][2] += sets[1]
        stats[other][3] += sets[0]
        stats[other][4] += points[1]
        stats[other][5] += points[0]

    if status == "wo":
        sets_won = WINS_TO_WIN * WINS_TO_WIN
        points_won = WINS_TO_WIN * sum(SET_TARGETS[:WINS_TO_WIN])
        add(winner_team_id, (WINS_TO_WIN, 0), (sets_won, 0), (points_won, 0))
        return {team: tuple(values) for team, values in stats.items()}

    for _, first_team, second_team, winner, sets in games:
        won = {first_team: 0, second_team: 0}
        points = {first_team: 0, second_team: 0}

        for first_score, second_score in sets:
            points[first_team] += first_score
            points[second_team] += second_score
            won[first_team if first_score > second_score else second_team] += 1

        if winner is None:
            winner = first_team if won[first_team] > won[second_team] else second_team

        loser = second_team if winner == first_team else first_team

        add(
            winner,
            (1, 0),
            (won[winner], won[loser]),
            (points[winner], points[loser])
        )

    return {team: tuple(values) for team, values in stats.items()}


def get_match_result(
    cur,
    match_id,
    team_1_id,
    team_2_id
):

    cur.execute("""
        SELECT status, winner_team_id
        FROM matches
        WHERE id = %s
    """, (match_id,))

    match_status, winner_team_id = cur.fetchone()

    games = [] if match_status == "wo" else list(scored_games(cur, match_id))
    return result_from_games(team_1_id, team_2_id, match_status, winner_team_id, games)


def result_from_games(team_1_id, team_2_id, match_status, winner_team_id, games):
    if match_status == "wo":
        team_1_won = winner_team_id == team_1_id

        return {
            "walkover": True,
            "team_1_wins": WINS_TO_WIN if team_1_won else 0,
            "team_2_wins": 0 if team_1_won else WINS_TO_WIN,
            "points_1": 2 if team_1_won else WALKOVER_LOSS_POINTS,
            "points_2": WALKOVER_LOSS_POINTS if team_1_won else 2,
            "scores_1": WALKOVER_TEXT,
            "scores_2": WALKOVER_TEXT,
        }

    if not games:
        return None

    team_1_wins = 0
    team_2_wins = 0

    # Game codes for the winner's cell: the number of sets the loser of the
    # game took, "+" if the team won the game, "-" if it lost (3:0 and 0:3
    # are both 0). Example: lost 2:3 -> -2, won 3:2 -> 2, won 3:1 -> 1.
    codes_team_1 = []
    codes_team_2 = []

    for game_id, player_1_team, player_2_team, winner_team, sets in games:
        player_1_sets = sum(a > b for a, b in sets)
        player_2_sets = sum(b > a for a, b in sets)
        equal_sets = len(sets) - player_1_sets - player_2_sets

        if {
            player_1_team,
            player_2_team
        } != {
            team_1_id,
            team_2_id
        }:
            raise ValueError(
                f"Неверные команды игроков в игре {game_id}"
            )

        if equal_sets:
            raise ValueError(
                f"Ничья в сете, игра {game_id}"
            )

        if player_1_team == team_1_id:
            sets_1 = player_1_sets
            sets_2 = player_2_sets

        else:
            sets_1 = player_2_sets
            sets_2 = player_1_sets

        # A game without a stored winner: the winner is taken from the sets.
        if winner_team is None:

            # Игра должна иметь определённого победителя
            if sets_1 == sets_2:
                raise ValueError(
                    f"Игра {game_id} не завершена: "
                    f"{sets_1}:{sets_2}"
                )

            winner_team = team_1_id if sets_1 > sets_2 else team_2_id

        if winner_team == team_1_id:
            team_1_wins += 1
            codes_team_1.append(sets_2)
            codes_team_2.append(-sets_2)

        else:
            team_2_wins += 1
            codes_team_1.append(-sets_1)
            codes_team_2.append(sets_1)

    if team_1_wins > team_2_wins:
        points_1 = 2
        points_2 = 1

    elif team_2_wins > team_1_wins:
        points_1 = 1
        points_2 = 2

    else:
        points_1 = 1
        points_2 = 1

    # Winner: game codes; loser: team match score from its own side ("2:3").
    codes_text_1 = ", ".join(str(code) for code in codes_team_1)
    codes_text_2 = ", ".join(str(code) for code in codes_team_2)
    match_score_1 = f"{team_1_wins}:{team_2_wins}"
    match_score_2 = f"{team_2_wins}:{team_1_wins}"

    if team_1_wins > team_2_wins:
        scores_1, scores_2 = codes_text_1, match_score_2

    elif team_2_wins > team_1_wins:
        scores_1, scores_2 = match_score_1, codes_text_2

    else:
        scores_1, scores_2 = match_score_1, match_score_2

    return {
        "walkover": False,
        "team_1_wins": team_1_wins,
        "team_2_wins": team_2_wins,
        "points_1": points_1,
        "points_2": points_2,
        "scores_1": scores_1,
        "scores_2": scores_2,
    }


# =====================================================
# МЕСТА И ФИНАЛЬНЫЕ ТАБЛИЦЫ
# =====================================================

def fill_places(ws, title, rows, teams, results, first_place, names,
                stats=None, use_tie_break=False):
    """Fills the place column of one table; returns {team_id: place}.

    teams: team ids in the order of rows (None - team not known yet).
    results: {frozenset of two team ids: {team_id: (points, score text)}}.

    Places are set only when all matches of the table are played. Teams with
    equal points keep the places typed by the user in the place column; until
    they are typed, these teams have no place. Only an explicit tie-break
    refreshes the ratios of a completed table.
    """

    cells = [ws.cell(row, PLACE_COLUMN) for row in rows]
    pairs = [frozenset(pair) for pair in combinations(teams, 2)]
    played = [pair for pair in pairs if pair in results]
    incomplete = None in teams or len(played) < len(pairs)

    if use_tie_break or incomplete:
        for row in rows:
            for column in RATIO_COLUMNS:
                ws.cell(row, column).value = None

    if incomplete:

        for cell in cells:
            cell.value = None

        if None in teams and title in FINALS:
            print(f"[{title}] Состав финала не определён. Сначала определите места в группах.")
        else:
            print(
                f"[{title}] сыграно матчей: {len(played)} из {len(pairs)}, "
                f"места не определены"
            )

        return {}

    points = {
        team_id: sum(
            results[pair][team_id][0] for pair in pairs if team_id in pair
        )
        for team_id in teams
    }

    places = {}

    for value in sorted(set(points.values()), reverse=True):

        tied = [i for i, team_id in enumerate(teams) if points[team_id] == value]
        best = first_place + sum(other > value for other in points.values())
        allowed = list(range(best, best + len(tied)))

        if len(tied) == 1:
            cells[tied[0]].value = best
            places[teams[tied[0]]] = best
            continue

        tied_names = ", ".join(names[teams[i]] for i in tied)
        if use_tie_break and stats:
            block = [teams[i] for i in tied]
            ranking, explanation, sums = tie_break.resolve(block, stats, names)
            for team, totals in sums.items():
                row = rows[teams.index(team)]
                for column, ratio in zip(RATIO_COLUMNS, tie_break.ratio_values(totals)):
                    ws.cell(row, column).value = ratio

            place = best
            unresolved = []

            for group in ranking:
                if len(group) == 1:
                    index = teams.index(group[0])
                    cells[index].value = place
                    places[group[0]] = place
                else:
                    group_places = list(range(place, place + len(group)))
                    typed = [cells[teams.index(team)].value for team in group]
                    if sorted(typed, key=str) == sorted(group_places, key=str):
                        for team in group:
                            places[team] = cells[teams.index(team)].value
                    else:
                        unresolved.append((group, group_places))
                        for team in group:
                            cells[teams.index(team)].value = None
                place += len(group)

            result_text = ", ".join(
                f"{names[team]} — {places[team]}"
                for group in ranking for team in group if team in places
            )

            print(
                f"[{title}] КРУТИЛОВКА ({value} очк.): {tied_names}. "
                f"{explanation}. Места: {result_text}"
            )

            for group, group_places in unresolved:
                print(
                    f"[{title}] РАВЕНСТВО ОЧКОВ ({value}): "
                    f"{', '.join(names[t] for t in group)} равны по всем "
                    f"показателям. Впишите в столбец «М» места "
                    f"{', '.join(map(str, group_places))}"
                )

            continue

        typed = [cells[i].value for i in tied]

        if sorted(typed, key=str) == sorted(allowed, key=str):

            for i in tied:
                places[teams[i]] = cells[i].value

            print(
                f"[{title}] равенство очков ({value}): {tied_names}. "
                f"Места взяты из столбца «М», проверьте их"
            )

            continue

        # Places left from an earlier table must not show wrong teams.
        for i in tied:
            if cells[i].value not in allowed:
                cells[i].value = None

        print(
            f"[{title}] РАВЕНСТВО ОЧКОВ ({value}): {tied_names}. "
            f"Впишите в столбец «М» места "
            f"{', '.join(map(str, allowed))}, сохраните таблицу и нажмите "
            f"«Занести результаты» ещё раз"
        )

    return places


def fill_final(ws, final, teams, results):
    """Writes the known results of one final; returns the written pairs."""

    written = set()

    for index_1, index_2 in combinations(range(len(teams)), 2):

        pair = frozenset((teams[index_1], teams[index_2]))

        if pair not in results:
            continue

        for index, opponent in ((index_1, index_2), (index_2, index_1)):

            points, score_text = results[pair][teams[index]]

            write_result(
                ws,
                final["rows"][index],
                opponent,
                points,
                score_text
            )

        written.add(pair)

    return written


def table_selected(title, selection):
    if selection is None:
        return True
    return title == selection if isinstance(selection, str) else title in selection


def fill_places_and_finals(ws, db_to_excel, results, stats=None,
                           use_tie_break=False, tie_break_table=None):
    """Fills the places of the groups and the final tables.

    results: {frozenset of two team ids: {team_id: (points, score text)}}.
    Returns the pairs of teams written into the final tables.
    """

    print("\nМЕСТА И ФИНАЛЫ")
    print("-" * 55)

    names = {
        team_id: position["name"]
        for team_id, position in db_to_excel.items()
    }

    team_by_row = {
        position["row"]: team_id
        for team_id, position in db_to_excel.items()
    }

    team_by_group_place = {}

    def should_resolve(title):
        return use_tie_break and table_selected(title, tie_break_table)

    for group, rows in GROUPS.items():

        title = f"Группа № {group}"
        places = fill_places(
            ws,
            title,
            rows,
            [team_by_row.get(row) for row in rows],
            results,
            1,
            names,
            stats,
            should_resolve(title)
        )

        for team_id, place in places.items():
            team_by_group_place[group, place] = team_id

    written = set()
    final_places = {}

    for title, final in FINALS.items():

        teams = [
            team_by_group_place.get((group, place))
            for group in GROUPS
            for place in final["group_places"]
        ]

        written |= fill_final(ws, final, teams, results)

        final_places.update(fill_places(
            ws,
            title,
            final["rows"],
            teams,
            results,
            final["first_place"],
            names,
            stats,
            should_resolve(title)
        ))

    return written, final_places


def write_points_totals(ws):
    """Writes the sum of points of every team into the column "О".

    A number, not a formula: openpyxl does not calculate formulas, so a
    formula would show nothing in viewers that do not recalculate (phones,
    previews) until the file is opened and saved in WPS / Excel.
    """

    tables = [*GROUPS.values(), *(final["rows"] for final in FINALS.values())]

    for rows in tables:
        for index, row in enumerate(rows):
            points = [
                ws.cell(row, 4 + opponent * 3 + 1).value
                for opponent in range(len(rows))
                if opponent != index
            ]
            numbers = [p for p in points if isinstance(p, (int, float))]
            ws.cell(row, POINTS_COLUMN).value = sum(numbers) if numbers else None


# =====================================================
# ОСНОВНАЯ ПРОГРАММА
# =====================================================

def main(season_tour, use_tie_break=False, tie_break_table=None, *, year, result_file,
         correction_conn=None, corrected_match=None):

    if not DB_CONFIG["password"]:
        raise ValueError(
            "Укажи пароль подключения в superleague/.env (ELNT_DB_PASSWORD для Supabase или DB_PASSWORD для локальной базы)"
        )

    if not result_file.exists():
        raise FileNotFoundError(
            f"Файл не найден: {result_file}"
        )

    print("=" * 55)
    print("ОБНОВЛЕНИЕ ИТОГОВОЙ ТАБЛИЦЫ")
    print("=" * 55)

    wb = openpyxl.load_workbook(result_file)
    ws = wb["res"]
    ensure_result_layout(ws)

    team_positions = get_team_positions(ws)

    print(f"\nКоманд в Excel: {len(team_positions)}")

    processed = 0
    skipped = 0

    try:

        connection = nullcontext(correction_conn) if correction_conn is not None else psycopg.connect(**DB_CONFIG)
        with connection as conn:

            with conn.cursor() as cur:

                # -------------------------------------
                # Сопоставляем Excel-команды с БД
                # -------------------------------------

                print("\nПОИСК КОМАНД")
                print("-" * 55)

                excel_to_db = {}
                db_to_excel = {}

                for key, position in team_positions.items():

                    team_name = position["name"]

                    team_id = find_team_id(
                        cur,
                        team_name
                    )

                    if team_id is None:
                        skipped += 1
                        continue

                    if team_id in db_to_excel:
                        raise ValueError(
                            f"Две команды Excel соответствуют "
                            f"одной команде PostgreSQL: "
                            f"{db_to_excel[team_id]} и {team_name}"
                        )

                    excel_to_db[key] = team_id
                    db_to_excel[team_id] = position

                team_ids = list(db_to_excel.keys())

                print(
                    f"\nУспешно сопоставлено: "
                    f"{len(excel_to_db)} из {len(team_positions)}"
                )

                if not team_ids:
                    raise ValueError(
                        "Не удалось сопоставить ни одной команды"
                    )

                # -------------------------------------
                # Получаем матчи
                # -------------------------------------

                matches = get_matches(
                    cur,
                    team_ids,
                    season_tour,
                    year
                )

                print(f"\nМатчей в базе: {len(matches)}")

                if corrected_match is not None:
                    selected = next((m for m in matches if m[0] == corrected_match), None)
                    if not selected or len(db_to_excel) != 12:
                        raise ValueError("Матч или команды не соответствуют посеву тура.")
                    left, right = db_to_excel[selected[1]], db_to_excel[selected[3]]
                    if left["group"] == right["group"]:
                        affected = [GROUPS[left["group"]], *(f["rows"] for f in FINALS.values())]
                    else:
                        slots = seeding.final_slots(ws)
                        affected = [f["rows"] for i, f in enumerate(FINALS.values())
                                    if {left["row"], right["row"]} <= set(slots[6*i:6*i+6])]
                        if not affected:
                            raise ValueError("Команды не попали в один финал. Проверьте места групп.")
                    for rows in affected:
                        for row in rows:
                            for col in (*RATIO_COLUMNS, PLACE_COLUMN):
                                ws.cell(row, col).value = None

                # -------------------------------------
                # Подготавливаем Excel
                # -------------------------------------

                prepare_excel(ws)

                # -------------------------------------
                # Обрабатываем матчи
                # -------------------------------------

                print("\nОБРАБОТКА МАТЧЕЙ")
                print("-" * 55)

                # Pair of team ids -> {team id: (points, score text)}
                results = {}
                # Pair of team ids -> {team id: games, sets, points}
                stats = {}
                cross_group = {}

                for match in matches:

                    (
                        match_id,
                        team_1_id,
                        team_1_name,
                        team_2_id,
                        team_2_name
                    ) = match

                    pos_1 = db_to_excel.get(team_1_id)
                    pos_2 = db_to_excel.get(team_2_id)

                    if pos_1 is None or pos_2 is None:
                        skipped += 1
                        continue

                    pair = frozenset((team_1_id, team_2_id))

                    if pair in results:
                        raise ValueError(
                            f"Несколько матчей между "
                            f"{pos_1['name']} и {pos_2['name']}. "
                            f"Нельзя однозначно определить, "
                            f"какой результат записывать."
                        )

                    result = get_match_result(
                        cur,
                        match_id,
                        team_1_id,
                        team_2_id
                    )

                    if result is None:
                        print(
                            f"[ПРОПУСК {match_id}] "
                            f"Нет результатов сетов"
                        )
                        skipped += 1
                        continue

                    results[pair] = {
                        team_1_id: (result["points_1"], result["scores_1"]),
                        team_2_id: (result["points_2"], result["scores_2"]),
                    }

                    if use_tie_break:
                        stats[pair] = match_stats(cur, match_id, team_1_id, team_2_id)

                    # Матчи команд из разных групп идут только в финал.
                    if pos_1["group"] != pos_2["group"]:

                        cross_group[pair] = match_id

                    else:

                        # Результат первой команды
                        write_result(
                            ws,
                            pos_1["row"],
                            pos_2["index"],
                            result["points_1"],
                            result["scores_1"]
                        )

                        # Результат второй команды
                        write_result(
                            ws,
                            pos_2["row"],
                            pos_1["index"],
                            result["points_2"],
                            result["scores_2"]
                        )

                    processed += 1

                    if result["walkover"]:
                        print(
                            f"[OK {match_id}] "
                            f"{pos_1['name']} "
                            f"{result['scores_1']} "
                            f"{pos_2['name']} (неявка команды)"
                        )
                        continue

                    print(
                        f"[OK {match_id}] "
                        f"{pos_1['name']} "
                        f"{result['team_1_wins']}:"
                        f"{result['team_2_wins']} "
                        f"{pos_2['name']}"
                    )

                # -------------------------------------
                # Места и финальные таблицы
                # -------------------------------------

                final_pairs, final_places = fill_places_and_finals(
                    ws,
                    db_to_excel,
                    results,
                    stats,
                    use_tie_break,
                    tie_break_table
                )

                write_points_totals(ws)

                for pair, match_id in cross_group.items():

                    if pair not in final_pairs:

                        print(
                            f"[ПРОПУСК {match_id}] Команды из разных групп "
                            f"не попали в один финал"
                        )

                        processed -= 1
                        skipped += 1

        # ---------------------------------------------
        # Сохранение
        # ---------------------------------------------

        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
        wb.calculation.calcMode = "auto"

        wb.save(result_file)

    finally:
        wb.close()

    print("\n" + "=" * 55)
    print("ОБРАБОТКА ЗАВЕРШЕНА")
    print("=" * 55)

    print(f"Обработано матчей: {processed}")
    print(f"Пропущено: {skipped}")
    print(f"Обновлён файл: {result_file}")

    return {"final_places": final_places}


if __name__ == "__main__":
    settings = tour_settings.load(BASE_DIR / "data" / "tour_settings.json")
    if not settings or tour_settings.check(settings):
        raise ValueError("Сначала укажите настройки тура в ELNT Manager.")
    main(
        settings["season_tour"],
        year=tour_settings.season_year(settings),
        result_file=BASE_DIR / "data" / tour_settings.result_relative_path(settings)
    )
