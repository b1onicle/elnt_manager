"""Validate a saved tour against its match records before publishing standings."""

from collections import defaultdict
from datetime import datetime
from pathlib import Path
import shutil

import psycopg
from openpyxl import load_workbook

import export_results_from_db as export
import season_total
import seeding
import tie_break
from database_config import DB_CONFIG
from game_status import SET_TARGETS, WINS_TO_WIN
from result_layout import place_column


# Exact (doubles game, card) pairs imported before the protocol recorded sets.
LEGACY_CARDS = {
    (game, card)
    for game, cards in (
        (343, [157, 158, 159, 160]), (346, [168, 169, 170]), (348, [172]),
        (351, [179]), (355, [190, 191, 192, 193]), (357, [200, 201, 202, 203, 204]),
        (358, [210, 211]), (359, [219, 220, 221, 222, 223, 224]),
    )
    for card in cards
}
# Match, singles/doubles flag, game ID. No exemptions for newly imported games.
LEGACY_DQ = {
    (933, 0, 2704), (939, 0, 2726), (942, 0, 2737), (949, 0, 2764),
    (936, 1, 348), (944, 1, 351),
}


def check_sets(scores, winner, game):
    wins = [0, 0]
    for index, (number, left, right) in enumerate(scores):
        if (number != index + 1 or index >= len(SET_TARGETS) or max(wins) == WINS_TO_WIN
                or max(left, right) != SET_TARGETS[index] or min(left, right) < 0 or left == right):
            raise ValueError(f"{game}: проверьте счёт и порядок партий (партия {number}).")
        wins[int(right > left)] += 1
    if winner not in (1, 2) or wins[winner - 1] != WINS_TO_WIN:
        raise ValueError(f"{game}: встреча не завершена или неверно указан победитель.")


def read_games(cur, ids, legacy, warnings):
    games = defaultdict(list)
    participants = {}
    old_dq = 0
    for match, paired, gid, status, reason, players, teams, winner, scores in export.fetch_game_rows(cur, ids):
        label = f"Матч № {match}, встреча № {gid}"
        if len(set(players)) != len(players) or (paired and teams[:2] != teams[2:]):
            raise ValueError(f"{label}: проверьте состав участников.")
        if status == "dq" and not (reason or "").strip():
            if not legacy or (match, paired, gid) not in LEGACY_DQ:
                raise ValueError(f"{label}: нет причины дисквалификации.")
            old_dq += 1
        check_sets(scores, winner, label)
        participants[match, paired, gid] = (players, len(scores))
        games[match].append(((paired, gid), teams[0], teams[1], teams[winner - 1],
                             [(a, b) for _, a, b in scores]))

    if old_dq:
        warnings.append(f"Старые дисквалификации без причины: {old_dq}.")
    cur.execute("""
        SELECT id, match_id, game_id, doubles_game_id, player_id, set_number, reason
        FROM cards WHERE match_id=ANY(%s)
    """, (ids,))
    missing = 0
    for cid, mid, single, double, player, number, reason in cur.fetchall():
        players, count = participants.get((mid, int(double is not None), double or single), ([], 0))
        if player not in players or not (reason or "").strip():
            raise ValueError(f"Матч № {mid}, карточка № {cid}: проверьте игрока и причину.")
        if number is None and legacy and (double, cid) in LEGACY_CARDS:
            missing += 1
        elif number is None or not 1 <= number <= count:
            raise ValueError(f"Матч № {mid}, карточка № {cid}: проверьте номер партии.")
    if missing:
        warnings.append(f"Старые карточки парной встречи без номера партии: {missing}.")
    return games


def check_match(match, first, second, status, winner, games):
    wins = {first: 0, second: 0}
    for index, ((paired, _), left, right, won, scores) in enumerate(games):
        if ((left, right) != (first, second) or won not in wins or paired != (index == 4)
                or max(wins.values()) >= WINS_TO_WIN):
            raise ValueError(f"Матч № {match}: неверный состав или порядок встреч.")
        wins[won] += 1
        if status == "wo":
            expected = (11, 0) if winner == first else (0, 11)
            if scores != [expected] * 3:
                raise ValueError(f"Матч № {match}: проверьте партии командной неявки.")
    if (max(wins.values()) != WINS_TO_WIN or (winner is not None and wins.get(winner) != WINS_TO_WIN)
            or (status == "wo" and (winner is None or len(games) != 3))):
        raise ValueError(f"Матч № {match}: матч не завершён или неверно указан победитель.")


def check_table(ws, title, rows, teams, start, results, stats, names):
    """Check places and matrix against the DB without changing the user's workbook."""
    places = {}
    by_points = defaultdict(list)
    for index, (row, team) in enumerate(zip(rows, teams)):
        cell = ws.cell(row, place_column(ws))
        if type(cell.value) is not int or cell.value not in range(start, start + 6):
            raise ValueError(f"{title}: у {names[team]} в {cell.coordinate} нужно место "
                             f"от {start} до {start + 5}. Сначала распределите места.")
        if cell.value in places.values():
            other = next(t for t in places if places[t] == cell.value)
            raise ValueError(f"{title}: место {cell.value} повторяется у {names[other]} и "
                             f"{names[team]} ({cell.coordinate}). Проверьте столбец «М».")
        places[team] = cell.value
        total = 0
        for pos, opponent in enumerate(teams):
            if pos == index:
                continue
            pair = frozenset((team, opponent))
            points, score = results[pair][team]
            total += points
            col = 4 + pos * 3
            if (ws.cell(row, col + 1).value != points
                    or str(ws.cell(row + 1, col).value) != str(score)):
                raise ValueError(f"{title}: результат {names[team]} — {names[opponent]} "
                                 "не совпадает с базой. Нажмите «Занести результаты».")
        if ws.cell(row, export.POINTS_COLUMN).value != total:
            raise ValueError(f"{title}: обновите сумму очков у {names[team]}.")
        by_points[total].append(team)

    position = start
    for points in sorted(by_points, reverse=True):
        block = by_points[points]
        groups = [block] if len(block) == 1 else tie_break.resolve(block, stats, names)[0]
        for group in groups:
            allowed = list(range(position, position + len(group)))
            if sorted(places[t] for t in group) != allowed:
                label = ", ".join(names[t] for t in group)
                raise ValueError(f"{title}: проверьте места команд {label}. "
                                 f"Допустимые места: {allowed}. Нажмите «Распределить места».")
            position += len(group)
    return places


def validate(cur, book, year, tour):
    saved = seeding.require_draw(book)
    ws = book["res"]
    names = {team.team_id: team.short_name for team in saved.values()}
    cur.execute("""
        SELECT m.id, m.round, m.team_1_id, m.team_2_id, m.status, m.winner_team_id
        FROM matches m JOIN teams a ON a.id=m.team_1_id JOIN teams b ON b.id=m.team_2_id
        WHERE m.year=%s AND m.season_tour=%s AND a.league_id=%s AND b.league_id=%s
        ORDER BY m.round, m.id
    """, (year, tour, export.LEAGUE_ID, export.LEAGUE_ID))
    matches = cur.fetchall()
    actual = {(r, frozenset((a, b))) for _, r, a, b, _, _ in matches}
    missing = []
    rows = seeding.GROUP_ROWS[1] + seeding.GROUP_ROWS[2]
    for r, pairs in seeding.ROUND_PAIRS.items():
        if r == seeding.FIRST_FINAL_TOUR:
            if missing:
                break
            rows = seeding.final_slots(ws)
        for offset in (0, 6):
            for left, right in pairs:
                a, b = (saved[rows[offset + i - 1]].team_id for i in (left, right))
                if (r, frozenset((a, b))) not in actual:
                    missing.append(f"R{r} {names[a]} — {names[b]}")
    if missing or len(matches) != 48 or len({pair for _, pair in actual}) != 48:
        details = "Не совпали с расписанием: " + ", ".join(missing[:4]) if missing else "Проверьте лишние матчи."
        raise ValueError(f"В базе матчей: {len(matches)} из 48. {details}")

    warnings = []
    games = read_games(cur, [m[0] for m in matches], (year, tour) == (2026, 1), warnings)
    results, stats = {}, {}
    for mid, _, first, second, status, winner in matches:
        args = (first, second, status, winner, games[mid])
        check_match(mid, *args)
        pair = frozenset((first, second))
        result = export.result_from_games(*args)
        results[pair] = {team: (result[f"points_{n}"], result[f"scores_{n}"])
                         for n, team in enumerate((first, second), 1)}
        stats[pair] = export.stats_from_games(*args)

    final_rows = rows
    for group, rows in seeding.GROUP_ROWS.items():
        teams = [saved[row].team_id for row in rows]
        check_table(ws, f"Группа № {group}", rows, teams, 1, results, stats, names)
    places = {}
    for offset, (title, final) in zip((0, 6), export.FINALS.items()):
        teams = [saved[row].team_id for row in final_rows[offset:offset + 6]]
        places.update(check_table(ws, title, final["rows"], teams, final["first_place"],
                                  results, stats, names))
    return places, warnings


def save_places(cur, year, tour, places):
    if len(places) != 12 or set(places.values()) != set(range(1, 13)):
        raise ValueError("Нужны 12 команд с разными местами от 1 до 12.")
    cur.execute("""
        DELETE FROM tour_standings
        WHERE year=%s AND season_tour=%s AND finalized_at IS NULL
    """, (year, tour))
    cur.executemany("""
        INSERT INTO tour_standings (year, season_tour, team_id, place, finalized_at)
        VALUES (%s, %s, %s, %s, CURRENT_TIMESTAMP)
    """, [(year, tour, team, place) for team, place in places.items()])


def stage_total(cur, year, total_file, backup_dir):
    """Prepare the complete file before committing. Preserve the previous workbook."""
    backup_dir = Path(backup_dir)
    backup_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    staged = backup_dir / f"pending_total_{stamp}.xlsx"
    ties, tours, _ = season_total.build(cur, total_file, year, destination=staged)
    backup = None
    if total_file.exists():
        backup = backup_dir / f"result_total_{stamp}.xlsx"
        shutil.copy2(total_file, backup)
    return staged, backup, ties, tours


def finish_tour(year, tour, result_file, total_file, backup_dir):
    """Close once. Repeating on another computer only refreshes its season workbook."""
    total_file = Path(total_file)
    total_file.parent.mkdir(parents=True, exist_ok=True)
    warnings = []
    with psycopg.connect(**DB_CONFIG, connect_timeout=12) as conn, conn.cursor() as cur:
        cur.execute("SELECT pg_advisory_xact_lock(%s, 0)", (year,))
        cur.execute("""
            SELECT count(*) FROM tour_standings
            WHERE year=%s AND season_tour=%s AND finalized_at IS NOT NULL
        """, (year, tour))
        already_closed = cur.fetchone()[0]
        if already_closed not in (0, 12):
            raise ValueError("В базе неполный набор подтверждённых мест. Итоги не изменены.")
        if not already_closed:
            if not Path(result_file).is_file():
                raise ValueError("Нет таблицы тура. Сначала выполните посев и занесите результаты.")
            book = load_workbook(result_file)
            try:
                places, warnings = validate(cur, book, year, tour)
            finally:
                book.close()
            save_places(cur, year, tour, places)
        staged, backup, ties, tours = stage_total(cur, year, total_file, backup_dir)
        if tour not in tours:
            raise ValueError("В базе нет полного набора из 12 подтверждённых мест.")

    try:
        staged.replace(total_file)
    except OSError as error:
        raise RuntimeError("Тур завершён в базе. Не удалось обновить файл итогов. "
                           "Закройте его и нажмите «Завершить тур» повторно.") from error
    return bool(already_closed), warnings + ties, backup
