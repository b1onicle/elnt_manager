
from dataclasses import dataclass
from pathlib import Path
import os
import re
import sys
import tempfile

import psycopg
from psycopg.types.json import Jsonb
from openpyxl import load_workbook

import tour_settings
from database_config import DB_CONFIG
from game_status import FORFEIT_STATUSES, RETIREMENTS, SET_TARGETS, WINS_TO_WIN, WO_REASONS, awarded_sets


# ============================================================
# НАСТРОЙКИ
# ============================================================

# Структура:
# project/
# ├── outputs/Сезон <year>/Тур <number>/
# │   ├── R1/
# │   └── R2/
# └── scripts/
#     └── import_protocols.py

SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_DIR = SCRIPT_DIR.parent
OUTPUT_DIR = PROJECT_DIR / "outputs"

SUPERLEAGUE_ID = 1

PLAYER_ROWS = [11, 18, 26, 33]
SET_START_ROWS = [10, 17, 25, 32]

# Doubles block "B+C/D — Y+Z/W": two partners per side, sets in L/N.
DOUBLES_PLAYER_ROWS = [40, 41]
DOUBLES_SET_START_ROW = 39

APPLICATION_SHEET = "app"
PROTOCOL_SHEET = "prot"

APPLICATION_MATCH_ID_CELL = "O4"
PROTOCOL_MATCH_ID_CELL = "U2"

TEAM_1_CELL = "C8"
TEAM_2_CELL = "M8"
ABC_TEAM_CELL = "D17"

# The marked side loses. Individual WO reasons are chosen at import.
ABC_MARK_COLUMN = "A"
XYZ_MARK_COLUMN = "Y"
TEAM_WO_ROW = 5      # A5 / Y5: the whole team
WO_MARK_OFFSET = 1   # WO mark row = first set row of the game + 1
DQ_MARK_OFFSET = 4   # DQ mark row = first set row of the game + 4

# Cards: the row of "+" always identifies the set. For doubles the judge
# selects a partner from the marked side during import.
# A card stays in force for the whole team match and is repeated in the
# player's later games; only its first appearance is saved.
CARD_MARK = "+"
ABC_CARD_COLUMNS = {"J": "Y", "I": "YR1", "H": "YR2"}
XYZ_CARD_COLUMNS = {"P": "Y", "Q": "YR1", "R": "YR2"}
YELLOW_CARD_TYPES = {
    "Y": "Жёлтая",
    "YR1": "Жёлтая с красной, первый раз",
    "YR2": "Жёлтая с красной, второй раз",
}
YELLOW_CARD_REASONS = (
    "Бросок ракетки на стол",
    "Удар по мячу ногой",
    "Нецензурная брань",
    "Удар ракеткой об ограждение",
    "Бросок ракетки в ограждение",
    "Удар по ограждению",
    "Выброс мяча за площадку",
    "Затяжка времени",
    "Неспортивное поведение",
    "Удар рукой по столу",
    "Бросок ракетки на пол",
    "Бросок ракетки в сетку",
    "Удар ракеткой по столу",
    "Удар ногой по столу",
    "Оголился на площадке",
    "Удар ракеткой по полу",
    "Удар ракеткой по ящику для полотенца",
    "Бросок ракетки за пределы площадки",
    "Удар ногой по ракетке",
    "Выброс мяча",
    "Повреждение мяча",
    "Разрушение мяча ногой",
)
SETS_PER_GAME = 5


# ============================================================
# ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
# ============================================================

def parse_optional_id(value, source):
    if value is None or str(value).strip() == "":
        return None

    try:
        return int(value)
    except (TypeError, ValueError):
        raise ValueError(
            f"Некорректный ID в {source}: {value!r}"
        )


def parse_score(value, cell_address):
    if value is None or str(value).strip() == "":
        return None

    try:
        return int(value)
    except (TypeError, ValueError):
        raise ValueError(
            f"Некорректный счёт в {cell_address}: {value!r}"
        )


def read_set_scores(prot_values, set_start_row):
    """Returns [(set_number, score_1, score_2), ...] for up to five sets."""

    scores = []

    for set_index in range(5):

        score_row = set_start_row + set_index

        score_1 = parse_score(
            prot_values[f"L{score_row}"].value,
            f"L{score_row}"
        )

        score_2 = parse_score(
            prot_values[f"N{score_row}"].value,
            f"N{score_row}"
        )

        if score_1 is None and score_2 is None:
            break

        if score_1 is None or score_2 is None:
            raise ValueError(
                f"Неполный счёт сета в строке {score_row}"
            )

        scores.append((set_index + 1, score_1, score_2))

    return scores


def write_awarded_sets(prot, start, scores, abc_won):
    """Write the official scores in protocol order and return the same rows for the DB."""
    played = [(abc, xyz) for _, abc, xyz in scores]
    result = []
    for number, (abc, xyz) in enumerate(awarded_sets(played, abc_won), 1):
        row = start + number - 1
        if number > len(played) or played[number - 1] != (abc, xyz):
            prot[f"L{row}"] = abc
            prot[f"N{row}"] = xyz
        result.append((number, abc, xyz))
    return result


def count_set_wins(set_scores, set_start_row):
    """Returns (sets won by ABC, sets won by XYZ); the game must have a winner."""

    abc_won = sum(1 for _, abc, xyz in set_scores if abc > xyz)
    xyz_won = sum(1 for _, abc, xyz in set_scores if xyz > abc)

    if abc_won == xyz_won:
        raise ValueError(
            f"Нельзя определить победителя игры со строки {set_start_row}: "
            f"партии {abc_won}:{xyz_won}"
        )

    return abc_won, xyz_won


def is_marked(value):
    return value is not None and str(value).strip() != ""


def read_side_marks(prot_values, row):
    """Returns (ABC side marked, XYZ side marked) for one row of marks."""

    abc = prot_values[f"{ABC_MARK_COLUMN}{row}"].value
    xyz = prot_values[f"{XYZ_MARK_COLUMN}{row}"].value
    if row == TEAM_WO_ROW:
        for value in (abc, xyz):
            if re.search(r"\b(?:dq|дисквал\w*)\b", str(value), re.IGNORECASE):
                raise ValueError(
                    "Командная дисквалификация не предусмотрена. "
                    "В A5 и Y5 отмечается только неявка команды. "
                    "Укажите DQ в конкретной встрече."
                )
    return is_marked(abc), is_marked(xyz)


def read_game_status(prot_values, set_start_row, wo_statuses=None):
    """Return the status and losing side, or ('finished', None)."""

    marks = []

    for status, offset in (("wo", WO_MARK_OFFSET), ("dq", DQ_MARK_OFFSET)):

        row = set_start_row + offset
        abc_marked, xyz_marked = read_side_marks(prot_values, row)

        if abc_marked:
            marks.append((status, "abc", f"{ABC_MARK_COLUMN}{row}"))

        if xyz_marked:
            marks.append((status, "xyz", f"{XYZ_MARK_COLUMN}{row}"))

    if not marks:
        return "finished", None

    if len(marks) > 1:
        raise ValueError(
            f"В игре со строки {set_start_row} несколько отметок WO/DQ: "
            + ", ".join(cell for _, _, cell in marks)
        )

    status, loser_side, _ = marks[0]
    if status == "wo" and wo_statuses is not None:
        status = wo_statuses[set_start_row]

    return status, loser_side


def read_card_marks(prot_values, set_start_row):
    """Returns [(side, row, card type, cell)] for every card mark in the
    five rows of one game block."""

    marks = []

    for row in range(set_start_row, set_start_row + SETS_PER_GAME):

        for side, columns in (
            ("abc", ABC_CARD_COLUMNS),
            ("xyz", XYZ_CARD_COLUMNS),
        ):

            for column, card_type in columns.items():

                cell = f"{column}{row}"
                value = prot_values[cell].value

                if not is_marked(value):
                    continue

                if str(value).strip() != CARD_MARK:
                    raise ValueError(
                        f"В ячейке карточки {cell} должен стоять "
                        f"«{CARD_MARK}»: {value!r}"
                    )

                marks.append((side, row, card_type, cell))

    return marks


def save_cards(cursor, match_id, game_column, game_id, cards, seen_cards):
    """Saves the cards of one game: [(player_id, card type, set number, cell)].

    seen_cards holds (player_id, card type) already saved in this match;
    such a card is a carry-over from an earlier game and is skipped.
    Returns the number of saved cards.
    """

    saved = 0
    in_this_game = set()

    for player_id, card_type, set_number, cell in cards:

        key = (player_id, card_type)

        if key in in_this_game:
            raise ValueError(
                f"Карточка {card_type} отмечена у игрока дважды "
                f"в одной игре ({cell})"
            )

        in_this_game.add(key)

        if key in seen_cards:
            continue

        seen_cards.add(key)

        cursor.execute(
            f"""
            INSERT INTO cards (
                match_id,
                {game_column},
                player_id,
                card_type,
                set_number
            )
            VALUES (%s, %s, %s, %s, %s)
            """,
            (match_id, game_id, player_id, card_type, set_number)
        )

        saved += 1

    return saved


@dataclass
class DoublesCard:
    game_id: int
    card_type: str
    set_number: int
    side: str
    players: dict[int, str]
    carried: set[int]

    @property
    def label(self):
        return (f"{self.side} · парная встреча, партия {self.set_number}\n"
                f"{YELLOW_CARD_TYPES[self.card_type]}")


def save_yellow_reasons(cursor, match_id, match_name, ask_card_reasons, doubles_cards=None):
    """Prompt once for the match. Doubles marks are keyed by cell until assigned."""
    doubles_cards = doubles_cards or {}
    cursor.execute("""
        SELECT c.id, pe.last_name, pe.first_name, COALESCE(NULLIF(t.pseudonym, ''), t.name),
               c.set_number, c.doubles_game_id, c.card_type
        FROM cards c
        JOIN players p ON p.id = c.player_id
        JOIN people pe ON pe.id = p.people_id
        JOIN teams t ON t.id = p.team_id
        WHERE c.match_id = %s AND c.card_type = ANY(%s) AND c.reason IS NULL
        ORDER BY c.id
    """, (match_id, list(YELLOW_CARD_TYPES)))
    labels = {}
    for card_id, last, first, team, set_number, doubles_id, card_type in cursor.fetchall():
        game = "парная встреча" if doubles_id is not None else "одиночная встреча"
        if set_number is not None:
            game += f", партия {set_number}"
        labels[card_id] = f"{last} {first} ({team})\n{YELLOW_CARD_TYPES[card_type]}, {game}"

    if not labels and not doubles_cards:
        return 0
    if ask_card_reasons is None:
        raise ValueError("Для жёлтых карточек необходимо указать причины.")
    answers = ask_card_reasons(match_name, {**labels, **doubles_cards})
    if answers is None:
        raise ValueError("Ввод причин жёлтых карточек отменён. Матч не загружен.")
    reasons = {key: answers.get(key, "").strip() for key in labels}
    if any(reason not in YELLOW_CARD_REASONS for reason in reasons.values()):
        raise ValueError("Выберите причину каждой жёлтой карточки из списка.")
    assigned = set()
    inserts = []
    for cell, card in doubles_cards.items():
        answer = answers.get(cell)
        if not isinstance(answer, tuple) or len(answer) != 2:
            raise ValueError(f"Выберите игрока и причину карточки ({cell}).")
        player_id, reason = answer
        if player_id not in card.players:
            raise ValueError(f"Выберите игрока отмеченной пары ({cell}).")
        key = (player_id, card.card_type)
        if key in assigned:
            raise ValueError(f"Карточка {card.card_type} отмечена у игрока дважды ({cell}).")
        assigned.add(key)
        if player_id in card.carried:
            continue
        if reason not in YELLOW_CARD_REASONS:
            raise ValueError(f"Выберите причину карточки из списка ({cell}).")
        inserts.append((match_id, card.game_id, player_id, card.card_type, card.set_number, reason))

    if reasons:
        cursor.executemany(
            "UPDATE cards SET reason = %s WHERE id = %s AND match_id = %s AND reason IS NULL",
            [(reason, key, match_id) for key, reason in reasons.items()]
        )
    if inserts:
        cursor.executemany(
            """INSERT INTO cards (match_id, doubles_game_id, player_id, card_type, set_number, reason)
               VALUES (%s, %s, %s, %s, %s, %s)""", inserts
        )
    return len(inserts)


def console_card_reasons(match_name, labels):
    return console_reasons(f"Карточки. {match_name}", labels, YELLOW_CARD_REASONS)


def console_dq_reasons(match_name, labels):
    print(f"Дисквалификация. {match_name}")
    answers = {}
    for key, label in labels.items():
        reason = input(f"{label}. Причина дисквалификации (Enter для отмены): ").strip()
        if not reason:
            return None
        answers[key] = reason
    return answers


def console_wo_reasons(match_name, labels):
    return console_reasons(f"Причины WO. {match_name}", labels, WO_REASONS.values())


def console_reasons(title, labels, reasons):
    print(title)
    options = {str(i): reason for i, reason in enumerate(reasons, 1)}
    for number, reason in options.items():
        print(f"{number}. {reason}")
    answers = {}
    for key, label in labels.items():
        player_id = None
        if isinstance(label, DoublesCard):
            card = label
            label = card.label
            print(label)
            players = {str(i): pid for i, pid in enumerate(card.players, 1)}
            for number, pid in players.items():
                suffix = " (уже учтена)" if pid in card.carried else ""
                print(f"{number}. {card.players[pid]}{suffix}")
            while player_id is None:
                choice = input("Номер игрока (Enter для отмены): ").strip()
                if not choice:
                    return None
                player_id = players.get(choice)
            if player_id in card.carried:
                answers[key] = (player_id, "")
                continue
            label = card.players[player_id]
        while True:
            choice = input(f"{label}. Номер причины (Enter для отмены): ").strip()
            if not choice:
                return None
            if choice in options:
                reason = options[choice]
                answers[key] = reason if player_id is None else (player_id, reason)
                break
            print(f"Введите номер от 1 до {len(options)}.")
    return answers


def get_winner_side(status, loser_side, set_scores, set_start_row):
    """'abc' or 'xyz': the opponent of the marked side for WO / DQ,
    otherwise the side that won more sets."""

    if status != "finished":
        return "xyz" if loser_side == "abc" else "abc"

    abc_won, xyz_won = count_set_wins(set_scores, set_start_row)

    return "abc" if abc_won > xyz_won else "xyz"


class MatchSides:
    """Which match team plays ABC (left protocol column) and which XYZ.

    The protocol always has ABC on the left, but ABC may be either team of
    the match. In the DB player_1 / pair_1 always belong to matches.team_1.
    """

    def __init__(self, team_1_id, team_2_id, abc_team_number):
        self.abc_is_team_1 = abc_team_number == 1
        self.abc_team_id = team_1_id if self.abc_is_team_1 else team_2_id
        self.xyz_team_id = team_2_id if self.abc_is_team_1 else team_1_id

    def to_team_order(self, abc_value, xyz_value):
        """(ABC, XYZ) -> (team_1, team_2)."""

        if self.abc_is_team_1:
            return abc_value, xyz_value

        return xyz_value, abc_value


def import_singles_game(
    cursor,
    prot_values,
    prot,
    match_id,
    sides,
    player_row,
    set_start_row,
    seen_cards,
    wo_statuses=None,
    dq_reason=None
):
    """Imports one singles game. Returns (number of saved sets, status,
    number of saved cards) or None when the game was not played (the match
    was decided earlier)."""

    abc_name = prot_values[f"C{player_row}"].value
    xyz_name = prot_values[f"S{player_row}"].value

    set_scores = read_set_scores(prot_values, set_start_row)
    status, loser_side = read_game_status(prot_values, set_start_row, wo_statuses)
    card_marks = read_card_marks(prot_values, set_start_row)

    # Player names are formulas and are filled even for games that were
    # not played, so a game without any score and WO / DQ mark is skipped.
    if not set_scores and status == "finished":

        if card_marks:
            raise ValueError(
                "Карточка отмечена в несыгранной игре: "
                + ", ".join(cell for *_, cell in card_marks)
            )

        return None

    if not abc_name or not xyz_name:
        raise ValueError(
            "Есть счёт или отметка WO/DQ, но не заполнены оба игрока "
            f"в строке {player_row}"
        )

    abc_id = get_player_id(cursor, abc_name, sides.abc_team_id)
    xyz_id = get_player_id(cursor, xyz_name, sides.xyz_team_id)

    abc_won = get_winner_side(status, loser_side, set_scores, set_start_row) == "abc"
    if status in FORFEIT_STATUSES:
        set_scores = write_awarded_sets(prot, set_start_row, set_scores, abc_won)

    game_id = save_singles_result(cursor, match_id, sides, abc_id, xyz_id, abc_won,
                                  status, set_scores, dq_reason)
    side_ids = {"abc": abc_id, "xyz": xyz_id}

    saved_cards = save_cards(
        cursor,
        match_id,
        "game_id",
        game_id,
        [
            (side_ids[side], card_type, row - set_start_row + 1, cell)
            for side, row, card_type, cell in card_marks
        ],
        seen_cards
    )

    return len(set_scores), status, saved_cards


def save_singles_result(cursor, match_id, sides, abc_id, xyz_id, abc_won, status, set_scores,
                        dq_reason=None):
    player_1_id, player_2_id = sides.to_team_order(abc_id, xyz_id)

    if abc_won:
        winner_id, loser_id = abc_id, xyz_id
    else:
        winner_id, loser_id = xyz_id, abc_id

    cursor.execute(
        """
        INSERT INTO games (
            match_id,
            player_1_id,
            player_2_id,
            winner_id,
            loser_id,
            status,
            dq_reason
        )
        VALUES (%s, %s, %s, %s, %s, %s, %s)
        RETURNING id
        """,
        (match_id, player_1_id, player_2_id, winner_id, loser_id, status, dq_reason)
    )

    game_id = cursor.fetchone()[0]

    for set_number, abc_score, xyz_score in set_scores:

        player_1_score, player_2_score = sides.to_team_order(
            abc_score,
            xyz_score
        )

        cursor.execute(
            """
            INSERT INTO sets (
                game_id,
                player_1_score,
                player_2_score,
                set_number
            )
            VALUES (%s, %s, %s, %s)
            """,
            (game_id, player_1_score, player_2_score, set_number)
        )

    return game_id


def import_doubles_game(cursor, prot_values, prot, match_id, sides, seen_cards, wo_statuses=None,
                        dq_reason=None, team_names=None):
    """Return (set count, status, pending cards) or None for an unplayed game."""

    abc_names = [
        prot_values[f"C{row}"].value for row in DOUBLES_PLAYER_ROWS
    ]

    xyz_names = [
        prot_values[f"S{row}"].value for row in DOUBLES_PLAYER_ROWS
    ]

    all_names = abc_names + xyz_names

    set_scores = read_set_scores(prot_values, DOUBLES_SET_START_ROW)
    status, loser_side = read_game_status(prot_values, DOUBLES_SET_START_ROW, wo_statuses)
    card_marks = read_card_marks(prot_values, DOUBLES_SET_START_ROW)

    # The doubles game is played only at 2:2; partner names are formulas and
    # are filled anyway, so no score and no WO / DQ mark means the game was
    # not played.
    if not set_scores and status == "finished":

        if card_marks:
            raise ValueError(
                "Карточка отмечена в несыгранной парной встрече: "
                + ", ".join(cell for *_, cell in card_marks)
            )

        return None

    if not all(all_names):
        raise ValueError(
            "Есть счёт или отметка WO/DQ парной встречи, "
            "но пары заполнены не полностью: "
            f"C{DOUBLES_PLAYER_ROWS[0]}:C{DOUBLES_PLAYER_ROWS[-1]} = "
            f"{abc_names}, "
            f"S{DOUBLES_PLAYER_ROWS[0]}:S{DOUBLES_PLAYER_ROWS[-1]} = "
            f"{xyz_names}"
        )

    abc_ids = [get_player_id(cursor, name, sides.abc_team_id) for name in abc_names]
    xyz_ids = [get_player_id(cursor, name, sides.xyz_team_id) for name in xyz_names]

    if len(set(abc_ids)) < 2 or len(set(xyz_ids)) < 2:
        raise ValueError(
            f"В паре указан один и тот же игрок дважды: {all_names}"
        )

    pair_1_ids, pair_2_ids = sides.to_team_order(abc_ids, xyz_ids)
    player_ids = [*pair_1_ids, *pair_2_ids]

    # winner_pair: 1 - pair of matches.team_1, 2 - pair of matches.team_2
    abc_won = get_winner_side(
        status, loser_side, set_scores, DOUBLES_SET_START_ROW
    ) == "abc"
    if status in FORFEIT_STATUSES:
        set_scores = write_awarded_sets(prot, DOUBLES_SET_START_ROW, set_scores, abc_won)
    for _, row, _, cell in card_marks:
        number = row - DOUBLES_SET_START_ROW + 1
        if number > len(set_scores):
            raise ValueError(f"Карточка в {cell}: в парной встрече нет партии № {number}.")
    winner_pair = 1 if abc_won == sides.abc_is_team_1 else 2

    cursor.execute(
        """
        INSERT INTO doubles_games (
            match_id,
            pair_1_player_1_id,
            pair_1_player_2_id,
            pair_2_player_1_id,
            pair_2_player_2_id,
            winner_pair,
            status,
            dq_reason
        )
        VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
        RETURNING id
        """,
        (match_id, *player_ids, winner_pair, status, dq_reason)
    )

    doubles_game_id = cursor.fetchone()[0]

    for set_number, abc_score, xyz_score in set_scores:

        pair_1_score, pair_2_score = sides.to_team_order(abc_score, xyz_score)

        cursor.execute(
            """
            INSERT INTO doubles_sets (
                doubles_game_id,
                set_number,
                pair_1_score,
                pair_2_score
            )
            VALUES (%s, %s, %s, %s)
            """,
            (doubles_game_id, set_number, pair_1_score, pair_2_score)
        )

    partners = {"abc": dict(zip(abc_ids, abc_names)), "xyz": dict(zip(xyz_ids, xyz_names))}
    pending = {}
    for side, row, card_type, cell in card_marks:
        players = partners[side]
        team_id = sides.abc_team_id if side == "abc" else sides.xyz_team_id
        team = team_names[team_id] if team_names else side.upper()
        pending[cell] = DoublesCard(
            doubles_game_id, card_type, row - DOUBLES_SET_START_ROW + 1,
            f"{team} ({cell})", players,
            {pid for pid in players if (pid, card_type) in seen_cards}
        )
    return len(set_scores), status, pending


def top_three_players(app, team_number):
    """Use the tour roster saved in the application, preserving row order on ties."""
    rating_col, name_col = ("C", "D") if team_number == 1 else ("M", "N")
    players = []
    for row in range(10, 15):
        cell = app[f"{name_col}{row}"]
        if cell.data_type in ("e", "f") or not is_marked(cell.value):
            continue
        rating_cell = app[f"{rating_col}{row}"]
        try:
            rating = int(rating_cell.value or 0)
        except (TypeError, ValueError):
            raise ValueError(f"Некорректный рейтинг в заявке, ячейка {rating_cell.coordinate}.")
        players.append((rating, str(cell.value).strip()))

    names = []
    seen = set()
    for _, name in sorted(players, key=lambda item: item[0], reverse=True):
        key = " ".join(name.casefold().split())
        if key not in seen:
            seen.add(key)
            names.append(name)
        if len(names) == WINS_TO_WIN:
            return names
    team = app[TEAM_1_CELL if team_number == 1 else TEAM_2_CELL].value
    raise ValueError(f"Для командного WO в заявке «{team}» нужны три разных игрока.")


def present_team_players(app, prot_values, team_number, side):
    """Keep singles order, including substitutions already shown in the protocol."""
    player_col, order_col = ("C", "D") if side == "ABC" else ("S", "Y")
    names = []
    for row in PLAYER_ROWS[:WINS_TO_WIN]:
        cell = prot_values[f"{player_col}{row}"]
        if cell.data_type not in ("e", "f") and isinstance(cell.value, str) and cell.value.strip():
            names.append(cell.value.strip())

    if len(names) < WINS_TO_WIN:
        # Formula caches can be empty before Excel recalculates the external links.
        orders = [app[f"{order_col}{row}"] for row in range(19, 22)]
        if not any(is_marked(cell.value) for cell in orders):
            if not names:
                return top_three_players(app, team_number)
            raise ValueError(f"В протоколе неполный состав {side}. Укажите трёх игроков.")
        roster_col = "D" if team_number == 1 else "N"
        names = []
        for cell in orders:
            number = parse_optional_id(cell.value, f"app!{cell.coordinate}")
            if number not in range(1, 6):
                raise ValueError(f"Проверьте номер игрока {side} в заявке, ячейка {cell.coordinate}.")
            player = app[f"{roster_col}{9 + number}"]
            if player.data_type in ("e", "f") or not is_marked(player.value):
                raise ValueError(f"В заявке {side} отсутствует игрок № {number}.")
            names.append(str(player.value).strip())
    if len({" ".join(name.casefold().split()) for name in names}) != WINS_TO_WIN:
        raise ValueError(f"В составе {side} для командного WO нужны три разных игрока.")
    return names


def import_team_walkover(cursor, prot_values, prot, app, match_id, sides, abc_did_not_show):
    """Save three official singles results and the team walkover."""

    mark_cell = (
        f"{ABC_MARK_COLUMN if abc_did_not_show else XYZ_MARK_COLUMN}"
        f"{TEAM_WO_ROW}"
    )

    for set_start_row in [*SET_START_ROWS, DOUBLES_SET_START_ROW]:

        # A gap before a score must not let a team WO overwrite that score.
        game_filled = (
            any(is_marked(prot[f"{col}{row}"].value)
                for row in range(set_start_row, set_start_row + SETS_PER_GAME)
                for col in ("L", "N"))
            or read_game_status(prot_values, set_start_row)[0] != "finished"
            or read_card_marks(prot_values, set_start_row)
        )

        if game_filled:
            raise ValueError(
                f"Отмечена неявка команды ({mark_cell}), "
                f"но игра со строки {set_start_row} заполнена"
            )

    winner_team_id = (
        sides.xyz_team_id if abc_did_not_show else sides.abc_team_id
    )

    abc_number = 1 if sides.abc_is_team_1 else 2
    if abc_did_not_show:
        abc_players = top_three_players(app, abc_number)
        xyz_players = present_team_players(app, prot_values, 3 - abc_number, "XYZ")
    else:
        abc_players = present_team_players(app, prot_values, abc_number, "ABC")
        xyz_players = top_three_players(app, 3 - abc_number)
    for index, (abc_name, xyz_name) in enumerate(zip(abc_players, xyz_players)):
        abc_id = get_player_id(cursor, abc_name, sides.abc_team_id)
        xyz_id = get_player_id(cursor, xyz_name, sides.xyz_team_id)
        player_row = PLAYER_ROWS[index]
        prot[f"C{player_row}"] = abc_name
        prot[f"S{player_row}"] = xyz_name
        sets = write_awarded_sets(prot, SET_START_ROWS[index], [], not abc_did_not_show)
        save_singles_result(
            cursor, match_id, sides, abc_id, xyz_id, not abc_did_not_show, "wo", sets
        )

    cursor.execute(
        """
        UPDATE matches
        SET status = 'wo',
            winner_team_id = %s
        WHERE id = %s
        """,
        (winner_team_id, match_id)
    )

    return winner_team_id


# ============================================================
# ПОИСК ПРОТОКОЛОВ И ЗАЯВОК
# ============================================================

# ============================================================
# ПРОВЕРКА ПРОТОКОЛА ПЕРЕД ЗАГРУЗКОЙ
# ============================================================

GAME_NAMES = [
    "Игра 1 (A–Y)", "Игра 2 (B–X)", "Игра 3 (C–Z)", "Игра 4 (A–X)",
    "Парная игра",
]
GAME_START_ROWS = [*SET_START_ROWS, DOUBLES_SET_START_ROW]
SINGLES_NAME_CELLS = {
    "ABC": [("C11", "A"), ("C18", "B"), ("C26", "C")],
    "XYZ": [("S11", "Y"), ("S18", "X"), ("S26", "Z")],
}


def collect_bench_cards(sheet, sides, names, match_name, ask):
    """Bench sanctions are independent of racket control and player DQ marks."""
    cards = []
    labels = {}
    for cell, team in (("B47", sides.abc_team_id), ("X47", sides.xyz_team_id)):
        raw = sheet[cell].value
        if not is_marked(raw):
            continue
        text = str(raw).strip()
        if re.fullmatch(r"\++", text):
            count = len(text)
        elif re.fullmatch(r"[0-9]{1,2}", text):
            count = int(text)
        else:
            raise ValueError(f"{cell}: укажите + или количество красных карточек.")
        if count > 99:
            raise ValueError(f"{cell}: проверьте число красных карточек.")
        for number in range(count):
            key = len(cards)
            labels[key] = f"{names[team]} · {cell} · № {number + 1}"
            cards.append({"team_id": team})
    if not cards:
        return []
    if ask is None:
        raise ValueError("Укажите получателя и причину каждой красной карточки скамейки.")
    for start in range(0, len(cards), 6):
        batch = {key: labels[key] for key in range(start, min(start + 6, len(cards)))}
        answers = ask(match_name, batch)
        if answers is None:
            raise ValueError("Ввод карточек скамейки отменён. Матч не загружен.")
        for key in batch:
            recipient, reason = answers.get(key, ("", ""))
            if not recipient.strip() or not reason.strip():
                raise ValueError("Заполните получателя и причину каждой карточки скамейки.")
            cards[key].update(recipient=recipient.strip(), reason=reason.strip())
    return cards


def console_bench_cards(match_name, labels):
    print(f"Красные карточки скамейки. {match_name}")
    answers = {}
    for key, label in labels.items():
        recipient = input(f"{label}. Кому выдана карточка: ").strip()
        if not recipient:
            return None
        reason = input("Причина: ").strip()
        if not reason:
            return None
        answers[key] = (recipient, reason)
    return answers


def game_status_labels(prot_values, mark):
    """Identify the losing player or pair for each mark in a match."""
    labels = {}
    if any(read_side_marks(prot_values, TEAM_WO_ROW)):
        return labels
    for name, start in zip(GAME_NAMES, GAME_START_ROWS):
        status, side = read_game_status(prot_values, start)
        if status != mark:
            continue
        column = "C" if side == "abc" else "S"
        rows = DOUBLES_PLAYER_ROWS if start == DOUBLES_SET_START_ROW else [start + 1]
        players = [prot_values[f"{column}{row}"].value for row in rows]
        if not all(players):
            raise ValueError(f"{name}: не заполнены игроки со стороны {mark.upper()}.")
        labels[start] = f"{name}, {side.upper()}\n" + " / ".join(map(str, players))
    return labels


def game_wo_labels(prot_values):
    return game_status_labels(prot_values, "wo")


def collect_dq_reasons(match_name, labels, ask_dq_reasons):
    if not labels:
        return {}
    if ask_dq_reasons is None:
        raise ValueError("Для встреч с отметкой DQ укажите причину дисквалификации.")
    answers = ask_dq_reasons(match_name, labels)
    if answers is None:
        raise ValueError("Ввод причин дисквалификации отменён. Матч не загружен.")
    reasons = {row: (answers.get(row) or "").strip() for row in labels}
    if not all(reasons.values()):
        raise ValueError("Впишите причину каждой дисквалификации.")
    return reasons


def choose_wo_statuses(match_name, labels, ask_wo_reasons):
    if ask_wo_reasons is None:
        raise ValueError("Для встреч с отметкой WO необходимо выбрать причину.")
    answers = ask_wo_reasons(match_name, labels)
    if answers is None:
        raise ValueError("Ввод причин WO отменён. Матч не загружен.")
    statuses = {reason: status for status, reason in WO_REASONS.items()}
    if any(answers.get(row) not in statuses for row in labels):
        raise ValueError("Выберите причину каждой отметки WO из списка.")
    return {row: statuses[answers[row]] for row in labels}


def check_game(prot_values, game_index, wo_statuses=None, *, correcting=False):
    """Returns (winner side or None, played, problems) of one game block."""

    name = GAME_NAMES[game_index]
    start = GAME_START_ROWS[game_index]
    problems = []

    rows = []
    for set_index in range(SETS_PER_GAME):
        row = start + set_index
        rows.append((
            row,
            prot_values[f"L{row}"].value,
            prot_values[f"N{row}"].value,
        ))

    try:
        status, loser_side = read_game_status(prot_values, start, wo_statuses)
    except ValueError as error:
        return None, True, [f"{name}: {error}"]

    filled = [
        (row, a, b) for row, a, b in rows
        if not (a in (None, "") and b in (None, ""))
    ]

    if not filled and status == "finished":
        return None, False, []

    abc_won = xyz_won = 0
    last_filled = filled[-1][0] if filled else start - 1

    for set_index, (row, a, b) in enumerate(rows):

        if row > last_filled:
            break

        if a in (None, "") and b in (None, ""):
            problems.append(
                f"{name}: пропущена партия {set_index + 1} "
                f"(строка {row}), а следующие заполнены."
            )
            continue

        try:
            a = parse_score(a, f"L{row}")
            b = parse_score(b, f"N{row}")
        except ValueError as error:
            problems.append(f"{name}: {error}")
            continue

        if a is None or b is None:
            problems.append(
                f"{name}: в партии {set_index + 1} счёт записан "
                f"только у одной стороны (строка {row})."
            )
            continue

        if max(abc_won, xyz_won) >= WINS_TO_WIN:
            problems.append(
                f"{name}: партия {set_index + 1} записана после того, "
                f"как игра уже закончилась."
            )
            continue

        target = SET_TARGETS[set_index]
        unfinished_set = (
            status in FORFEIT_STATUSES
            and row == last_filled and 0 <= min(a, b) and max(a, b) < target
        )

        if unfinished_set:
            continue

        if max(a, b) != target or min(a, b) > target - 1 or a < 0 or b < 0:
            problems.append(
                f"{name}: в партии {set_index + 1} счёт {a}:{b} невозможен "
                f"(партия идёт до {target}, строка {row})."
            )
            continue

        if a > b:
            abc_won += 1
        else:
            xyz_won += 1

    if status != "finished":
        awarded_wins = xyz_won if loser_side == "abc" else abc_won
        if max(abc_won, xyz_won) >= WINS_TO_WIN and not (correcting and awarded_wins == WINS_TO_WIN):
            problems.append(
                f"{name}: отметка «{RETIREMENTS.get(status, status.upper())}», но игра уже "
                f"закончилась со счётом {abc_won}:{xyz_won}."
            )
        winner = "xyz" if loser_side == "abc" else "abc"
        return winner, True, problems

    if max(abc_won, xyz_won) < WINS_TO_WIN and not problems:
        problems.append(
            f"{name}: игра не доиграна, счёт по партиям "
            f"{abc_won}:{xyz_won}."
        )

    winner = None
    if abc_won >= WINS_TO_WIN:
        winner = "abc"
    elif xyz_won >= WINS_TO_WIN:
        winner = "xyz"

    return winner, True, problems


def check_protocol(prot_values, wo_statuses=None, *, correcting=False):
    """Checks the filled protocol before anything is written.

    Returns True for an empty protocol (the round is made but not played).
    Raises ValueError with every problem found.
    """

    team_marks = read_side_marks(prot_values, TEAM_WO_ROW)

    if any(team_marks):
        return False

    problems = []
    winners = []
    played = []

    for game_index in range(len(GAME_START_ROWS)):
        winner, was_played, game_problems = check_game(prot_values, game_index, wo_statuses,
                                                       correcting=correcting)
        winners.append(winner)
        played.append(was_played)
        problems.extend(game_problems)

    if not any(played):
        return True

    if problems:
        raise ValueError("\n".join(problems))

    abc = xyz = 0

    for game_index, (winner, was_played) in enumerate(zip(winners, played)):

        decided = max(abc, xyz) >= WINS_TO_WIN

        if decided and was_played:
            problems.append(
                f"{GAME_NAMES[game_index]}: записана, хотя матч уже "
                f"закончился со счётом {abc}:{xyz}."
            )
            continue

        if not was_played:
            if not decided:
                later = [
                    GAME_NAMES[i] for i in range(game_index + 1, len(played))
                    if played[i]
                ]
                if later:
                    problems.append(
                        f"{GAME_NAMES[game_index]} не заполнена, а "
                        f"следующие заполнены: {', '.join(later)}."
                    )
            continue

        if winner == "abc":
            abc += 1
        elif winner == "xyz":
            xyz += 1

    if max(abc, xyz) < WINS_TO_WIN and not problems:
        problems.append(
            f"Матч не доигран: счёт по играм {abc}:{xyz}. "
            f"Матч идёт до {WINS_TO_WIN} побед."
        )

    for side, cells in SINGLES_NAME_CELLS.items():
        names = {}
        for game_index, (cell, letter) in enumerate(cells):
            name = prot_values[cell].value
            if played[game_index] and name:
                names.setdefault(str(name).strip().casefold(), []).append(letter)
        for letters in names.values():
            if len(letters) > 1:
                problems.append(
                    f"Команда {side}: один и тот же игрок записан как "
                    f"{' и '.join(letters)}."
                )

    if problems:
        raise ValueError("\n".join(problems))

    return False


def find_protocol_files(output_dir):

    if not output_dir.exists():
        raise FileNotFoundError(
            f"Папка не найдена: {output_dir}"
        )

    protocol_files = []

    for file_path in output_dir.rglob("*.xlsx"):

        if file_path.name.startswith("~$"):
            continue

        if "протокол" in file_path.stem.casefold():
            protocol_files.append(file_path)

    return sorted(protocol_files)


def find_application_for_protocol(protocol_path):

    application_stem = re.sub(
        r"протокол",
        "Заявка на матч",
        protocol_path.stem,
        count=1,
        flags=re.IGNORECASE,
    )

    application_path = protocol_path.with_name(
        application_stem + protocol_path.suffix
    )

    if not application_path.exists():
        raise FileNotFoundError(
            "Не найдена соответствующая заявка.\n"
            f"Протокол: {protocol_path.name}\n"
            f"Ожидалась заявка: {application_path.name}"
        )

    return application_path


# ============================================================
# ПОИСК КОМАНД И ИГРОКОВ
# ============================================================

def get_team_id(cursor, team_name):

    if not isinstance(team_name, str) or not team_name.strip():
        raise ValueError(
            f"Пустое название команды: {team_name!r}"
        )

    cursor.execute(
        """
        SELECT id, name
        FROM teams
        WHERE LOWER(TRIM(name)) = LOWER(TRIM(%s))
          AND league_id = %s
          AND deleted_at IS NULL
        """,
        (team_name.strip(), SUPERLEAGUE_ID),
    )

    results = cursor.fetchall()

    if not results:
        raise ValueError(
            f"Команда не найдена в Суперлиге: {team_name}"
        )

    if len(results) > 1:
        raise ValueError(
            f"Несколько команд с названием {team_name}: {results}"
        )

    return results[0][0]


def get_player_id(cursor, player_name, team_id):
    """Finds the player in the given team.

    A player may have several registrations in the same team; the latest
    registered one is taken.
    """

    if not isinstance(player_name, str) or not player_name.strip():
        raise ValueError(
            f"Некорректное имя игрока: {player_name!r}"
        )

    parts = player_name.strip().split()

    if len(parts) != 2:
        raise ValueError(
            "Ожидается формат «Фамилия Имя»: "
            f"{player_name!r}"
        )

    last_name, first_name = parts

    cursor.execute(
        """
        SELECT p.id, pe.last_name, pe.first_name, pe.middle_name
        FROM players p
        JOIN people pe ON pe.id = p.people_id
        WHERE LOWER(TRIM(pe.last_name)) = LOWER(%s)
          AND LOWER(TRIM(pe.first_name)) = LOWER(%s)
          AND p.team_id = %s
          AND p.deleted_at IS NULL
        ORDER BY p.created_at DESC NULLS LAST, p.id DESC
        LIMIT 1
        """,
        (last_name, first_name, team_id),
    )

    result = cursor.fetchone()

    if result is None:
        raise ValueError(
            f"Игрок {player_name} не найден в команде (team_id={team_id})"
        )

    return result[0]


# ============================================================
# СОХРАНЕНИЕ ID В EXCEL
# ============================================================

def save_workbooks_with_id(
    application_wb,
    protocol_wb,
    application_path,
    protocol_path,
    match_id,
):

    app_temp = None
    protocol_temp = None

    try:

        application_wb["app"]["O4"] = match_id
        protocol_wb["prot"]["U2"] = match_id

        with tempfile.NamedTemporaryFile(
            suffix=application_path.suffix,
            prefix=application_path.stem + "_tmp_",
            dir=application_path.parent,
            delete=False,
        ) as temp_file:
            app_temp = Path(temp_file.name)

        with tempfile.NamedTemporaryFile(
            suffix=protocol_path.suffix,
            prefix=protocol_path.stem + "_tmp_",
            dir=protocol_path.parent,
            delete=False,
        ) as temp_file:
            protocol_temp = Path(temp_file.name)

        application_wb.save(app_temp)
        protocol_wb.save(protocol_temp)

        os.replace(app_temp, application_path)
        app_temp = None

        os.replace(protocol_temp, protocol_path)
        protocol_temp = None

    finally:

        for temp_path in (app_temp, protocol_temp):
            if temp_path and temp_path.exists():
                temp_path.unlink(missing_ok=True)


# ============================================================
# ИМПОРТ ОДНОГО МАТЧА
# ============================================================

def import_one_match(conn, protocol_path, *, year, season_tour, round_number=None,
                     ask_card_reasons=None, ask_wo_reasons=None, ask_dq_reasons=None,
                     correction_reason=None, ask_bench_cards=None):

    file_year = re.search(r"Суперлига (\d{4})$", protocol_path.stem, re.IGNORECASE)
    if file_year and int(file_year.group(1)) != year:
        raise ValueError(f"Год в названии протокола не совпадает с сезоном {year}.")

    application_path = find_application_for_protocol(
        protocol_path
    )

    application_wb = load_workbook(
        application_path,
        data_only=False
    )

    protocol_wb = load_workbook(
        protocol_path,
        data_only=False
    )

    protocol_values_wb = load_workbook(
        protocol_path,
        data_only=True,
        read_only=True
    )

    try:

        if "app" not in application_wb.sheetnames:
            raise ValueError("В заявке отсутствует лист app")

        if "prot" not in protocol_wb.sheetnames:
            raise ValueError("В протоколе отсутствует лист prot")

        app = application_wb["app"]
        prot = protocol_wb["prot"]
        prot_values = protocol_values_wb["prot"]

        team_1_name = app["C8"].value
        team_2_name = app["M8"].value

        if not team_1_name or not team_2_name:
            raise ValueError(
                "Не заполнены команды в app!C8 или app!M8"
            )

        # D17: 1 - team from C8 plays ABC, 2 - team from M8 plays ABC.
        abc_team_number = parse_optional_id(
            app[ABC_TEAM_CELL].value,
            f"{application_path.name}!{ABC_TEAM_CELL}"
        )

        if abc_team_number not in (1, 2):
            raise ValueError(
                f"В заявке не указано, какая команда играет за ABC "
                f"(app!{ABC_TEAM_CELL} должна быть 1 или 2): "
                f"{app[ABC_TEAM_CELL].value!r}"
            )

        app_match_id = parse_optional_id(
            app["O4"].value,
            f"{application_path.name}!O4"
        )

        protocol_match_id = parse_optional_id(
            prot["U2"].value,
            f"{protocol_path.name}!U2"
        )

        if (
            app_match_id is not None
            and protocol_match_id is not None
            and app_match_id != protocol_match_id
        ):
            raise ValueError(
                "ID в заявке и протоколе различаются: "
                f"{app_match_id} и {protocol_match_id}"
            )

        stored_match_id = (
            app_match_id
            if app_match_id is not None
            else protocol_match_id
        )
        correcting = correction_reason is not None
        if correcting:
            if not correction_reason.strip():
                raise ValueError("Укажите причину исправления.")
            if not app_match_id or not protocol_match_id:
                raise ValueError("Для исправления нужен ID загруженного матча в заявке и протоколе.")

        # Пустой протокол: раунд создан, но ещё не сыгран.
        # A marked game is not empty. Resolve its reason after duplicate checks,
        # when a previously saved workbook may lack cached player names.
        has_wo = any(
            any(read_side_marks(prot_values, start + WO_MARK_OFFSET))
            for start in GAME_START_ROWS
        )
        if stored_match_id is None and not has_wo and check_protocol(prot_values):
            return {
                "status": "empty",
                "match_id": None,
                "games": 0,
                "sets": 0,
                "doubles": 0,
                "doubles_sets": 0,
                "wo_dq_games": 0,
                "cards": 0,
                "walkover_winner": None,
            }

        with conn.transaction():

            with conn.cursor() as cursor:

                team_1_id = get_team_id(
                    cursor,
                    team_1_name
                )

                team_2_id = get_team_id(
                    cursor,
                    team_2_name
                )

                match_id = None

                # Проверяем ранее записанный ID.
                if stored_match_id is not None:

                    cursor.execute(
                        """
                        SELECT id, team_1_id, team_2_id, year, season_tour, round, status
                        FROM matches
                        WHERE id = %s
                        """,
                        (stored_match_id,)
                    )

                    existing_match = cursor.fetchone()

                    if existing_match:

                        _, existing_team_1, existing_team_2, match_year, match_tour, saved_round, old_status = existing_match
                        if correcting and (not round_number or saved_round != round_number):
                            raise ValueError("Раунд протокола не совпадает с раундом матча в базе.")

                        if (match_year, match_tour) != (year, season_tour):
                            raise ValueError(
                                f"Матч № {stored_match_id} относится к другому сезону "
                                f"или туру ({match_year}, тур {match_tour})."
                            )

                        if (
                            existing_team_1 != team_1_id
                            or existing_team_2 != team_2_id
                        ):
                            raise ValueError(
                                "Команды существующего матча "
                                "не совпадают с заявкой."
                            )

                        match_id = stored_match_id

                # Создаём новый матч, если его ещё нет.
                if match_id is None:
                    if correcting:
                        raise ValueError("Матч с указанным ID не найден в базе.")

                    # The same two teams play once per season tour: a match
                    # already in the DB means this protocol was made again.
                    cursor.execute(
                        """
                        SELECT id
                        FROM matches
                        WHERE year = %s AND season_tour = %s
                          AND LEAST(team_1_id, team_2_id) = %s
                          AND GREATEST(team_1_id, team_2_id) = %s
                        """,
                        (year, season_tour, min(team_1_id, team_2_id), max(team_1_id, team_2_id))
                    )

                    duplicate = cursor.fetchone()

                    if duplicate:
                        raise ValueError(
                            f"Матч {team_1_name} — {team_2_name} уже есть в "
                            f"базе (матч № {duplicate[0]}). Этот протокол, "
                            f"похоже, создан заново, поэтому он не загружен."
                        )

                    cursor.execute(
                        """
                        INSERT INTO matches (
                            team_1_id,
                            team_2_id,
                            year,
                            season_tour,
                            round
                        )
                        VALUES (%s, %s, %s, %s, %s)
                        RETURNING id
                        """,
                        (team_1_id, team_2_id, year, season_tour, round_number)
                    )

                    match_id = cursor.fetchone()[0]

                # Older team walkovers may have no individual games.
                cursor.execute(
                    """
                    SELECT EXISTS (
                        SELECT 1
                        FROM games
                        WHERE match_id = %s
                    )
                    OR EXISTS (
                        SELECT 1
                        FROM matches
                        WHERE id = %s
                          AND status = 'wo'
                    )
                    """,
                    (match_id, match_id)
                )

                games_exist = cursor.fetchone()[0]

                if correcting and not games_exist:
                    raise ValueError("У матча ещё нет загруженного результата.")
                if games_exist and not correcting:

                    protocol_values_wb.close()

                    # The files already hold this id: no need to save them.
                    if stored_match_id != match_id:
                        save_workbooks_with_id(
                            application_wb,
                            protocol_wb,
                            application_path,
                            protocol_path,
                            match_id
                        )

                    return {
                        "status": "skipped",
                        "match_id": match_id,
                        "games": 0,
                        "sets": 0,
                        "doubles": 0,
                        "doubles_sets": 0,
                        "wo_dq_games": 0,
                        "cards": 0,
                        "walkover_winner": None,
                    }

                # Serialize new results against publication from another computer.
                cursor.execute("SELECT pg_advisory_xact_lock_shared(%s, 0)", (year,))
                cursor.execute("""
                    SELECT EXISTS (SELECT FROM tour_standings
                                   WHERE year=%s AND season_tour=%s AND finalized_at IS NOT NULL)
                """, (year, season_tour))
                if cursor.fetchone()[0]:
                    raise ValueError(f"Тур {season_tour} сезона {year} уже завершён. "
                                     "Изменять результаты нельзя.")

                if correcting:
                    cursor.execute("""
                        SELECT begin_match_correction(%s, %s, %s, %s, %s, %s, %s)
                    """, (match_id, year, season_tour, round_number, team_1_id, team_2_id,
                          correction_reason.strip()))

                sides = MatchSides(
                    team_1_id,
                    team_2_id,
                    abc_team_number
                )

                abc_did_not_show, xyz_did_not_show = read_side_marks(
                    prot_values,
                    TEAM_WO_ROW
                )

                if abc_did_not_show and xyz_did_not_show:
                    raise ValueError(
                        f"Отмечена неявка обеих команд "
                        f"({ABC_MARK_COLUMN}{TEAM_WO_ROW} и "
                        f"{XYZ_MARK_COLUMN}{TEAM_WO_ROW})"
                    )

                match_name = f"{protocol_path.parent.name}  {team_1_name} — {team_2_name}"
                bench = collect_bench_cards(
                    prot_values, sides, {team_1_id: team_1_name, team_2_id: team_2_name},
                    match_name, ask_bench_cards
                )
                if bench or correcting:
                    # Older databases can still correct matches without bench cards.
                    try:
                        with conn.transaction():
                            cursor.execute("UPDATE matches SET bench_red_cards = %s WHERE id = %s",
                                           (Jsonb(bench), match_id))
                    except psycopg.errors.UndefinedColumn:
                        if bench:
                            raise ValueError("Для карточек скамейки обновите схему базы данных. "
                                             "Матч не загружен.") from None

                if abc_did_not_show or xyz_did_not_show:

                    # Previously awarded team WO scores are generated by the importer.
                    if correcting and old_status == "wo":
                        for start in SET_START_ROWS[:3]:
                            scores = read_set_scores(prot_values, start)
                            if len(scores) == 3 and all((a, b) in ((11, 0), (0, 11))
                                                        for _, a, b in scores):
                                for row in range(start, start + 3):
                                    prot[f"L{row}"] = prot[f"N{row}"] = None

                    winner_team_id = import_team_walkover(
                        cursor,
                        prot_values,
                        prot,
                        app,
                        match_id,
                        sides,
                        abc_did_not_show
                    )

                    protocol_values_wb.close()

                    save_workbooks_with_id(
                        application_wb,
                        protocol_wb,
                        application_path,
                        protocol_path,
                        match_id
                    )

                    return {
                        "status": "imported",
                        "match_id": match_id,
                        "games": WINS_TO_WIN,
                        "sets": WINS_TO_WIN * WINS_TO_WIN,
                        "doubles": 0,
                        "doubles_sets": 0,
                        "wo_dq_games": WINS_TO_WIN,
                        "cards": len(bench),
                        "walkover_winner": (
                            team_1_name
                            if winner_team_id == team_1_id
                            else team_2_name
                        ),
                    }

                wo_statuses = {}
                if has_wo:
                    wo_labels = game_wo_labels(prot_values)
                    wo_statuses = choose_wo_statuses(match_name, wo_labels, ask_wo_reasons)
                # Saved forfeits already contain three winning sets. Skip existing
                # matches before validating a protocol that carries a match ID.
                if has_wo or stored_match_id is not None:
                    if check_protocol(prot_values, wo_statuses, correcting=correcting):
                        raise ValueError("Пустой протокол не может заменить результат матча.")

                dq_reasons = collect_dq_reasons(
                    match_name, game_status_labels(prot_values, "dq"), ask_dq_reasons
                )

                total_games = 0
                total_sets = 0
                wo_dq_games = 0
                total_cards = 0

                # (player_id, card type) already saved in this match.
                seen_cards = set()

                # Четыре одиночные игры матча.
                for player_row, set_start_row in zip(
                    PLAYER_ROWS,
                    SET_START_ROWS
                ):

                    game = import_singles_game(
                        cursor,
                        prot_values,
                        prot,
                        match_id,
                        sides,
                        player_row,
                        set_start_row,
                        seen_cards,
                        wo_statuses,
                        dq_reason=dq_reasons.get(set_start_row)
                    )

                    if game is None:
                        continue

                    game_sets, game_status, game_cards = game

                    total_games += 1
                    total_sets += game_sets
                    wo_dq_games += game_status != "finished"
                    total_cards += game_cards

                if total_games == 0:
                    raise ValueError(
                        "В протоколе не найдено заполненных игр"
                    )

                # Парная встреча.
                doubles = import_doubles_game(
                    cursor,
                    prot_values,
                    prot,
                    match_id,
                    sides,
                    seen_cards,
                    wo_statuses,
                    dq_reason=dq_reasons.get(DOUBLES_SET_START_ROW),
                    team_names={team_1_id: team_1_name, team_2_id: team_2_name}
                )

                total_doubles = 0 if doubles is None else 1
                doubles_sets = 0
                doubles_cards = {}

                if doubles is not None:
                    doubles_sets, doubles_status, doubles_cards = doubles
                    wo_dq_games += doubles_status != "finished"

                if doubles_cards or seen_cards:
                    total_cards += save_yellow_reasons(
                        cursor, match_id, match_name, ask_card_reasons, doubles_cards
                    )

                # Записываем ID в Excel.
                protocol_values_wb.close()

                save_workbooks_with_id(
                    application_wb,
                    protocol_wb,
                    application_path,
                    protocol_path,
                    match_id
                )

                return {
                    "status": "imported",
                    "match_id": match_id,
                    "games": total_games,
                    "sets": total_sets,
                    "doubles": total_doubles,
                    "doubles_sets": doubles_sets,
                    "wo_dq_games": wo_dq_games,
                    "cards": total_cards + len(bench),
                    "walkover_winner": None,
                }

    finally:

        application_wb.close()
        protocol_wb.close()
        protocol_values_wb.close()


# ============================================================
# ГЛАВНАЯ ФУНКЦИЯ
# ============================================================

def main():

    settings = tour_settings.suggest(tour_settings.load(PROJECT_DIR / "data" / "tour_settings.json"))
    year = tour_settings.season_year(settings)
    season_dir = OUTPUT_DIR / tour_settings.season_folder_name(settings)
    protocol_files = find_protocol_files(season_dir)

    if not protocol_files:
        print(
            f"Протоколы не найдены: {season_dir}"
        )
        return

    print(f"Папка поиска: {season_dir}")
    print(f"Найдено протоколов: {len(protocol_files)}")
    print("=" * 70)

    imported = 0
    skipped = 0
    failed = 0

    total_games = 0
    total_sets = 0
    total_doubles = 0
    total_doubles_sets = 0
    total_wo_dq = 0
    total_cards = 0
    walkovers = 0

    with psycopg.connect(**DB_CONFIG) as conn:

        for index, protocol_path in enumerate(
            protocol_files,
            start=1
        ):

            print(
                f"\n[{index}/{len(protocol_files)}] "
                f"{protocol_path.relative_to(season_dir)}"
            )

            try:

                tour = re.fullmatch(r"Тур (\d+)", protocol_path.parent.parent.name)
                round_match = re.fullmatch(r"R(\d+)", protocol_path.parent.name)
                if not tour or not round_match:
                    raise ValueError("Ожидается протокол в папке «Тур N/RN».")
                result = import_one_match(
                    conn,
                    protocol_path,
                    year=year,
                    season_tour=int(tour.group(1)),
                    round_number=int(round_match.group(1)),
                    ask_card_reasons=console_card_reasons,
                    ask_wo_reasons=console_wo_reasons,
                    ask_dq_reasons=console_dq_reasons,
                    ask_bench_cards=console_bench_cards
                )

                if result["walkover_winner"] is not None:

                    imported += 1
                    walkovers += 1
                    total_games += result["games"]
                    total_sets += result["sets"]
                    total_wo_dq += result["wo_dq_games"]

                    print(
                        f"ИМПОРТИРОВАНО (неявка команды): "
                        f"match_id={result['match_id']}, "
                        f"победа присуждена: {result['walkover_winner']}"
                    )

                elif result["status"] == "imported":

                    imported += 1
                    total_wo_dq += result["wo_dq_games"]
                    total_cards += result["cards"]
                    total_games += result["games"]
                    total_sets += result["sets"]
                    total_doubles += result["doubles"]
                    total_doubles_sets += result["doubles_sets"]

                    print(
                        f"ИМПОРТИРОВАНО: "
                        f"match_id={result['match_id']}, "
                        f"игр={result['games']}, "
                        f"сетов={result['sets']}, "
                        f"парных игр={result['doubles']}, "
                        f"сетов в паре={result['doubles_sets']}, "
                        f"из них WO/DQ={result['wo_dq_games']}, "
                        f"карточек={result['cards']}"
                    )

                else:

                    skipped += 1

                    print(
                        f"ПРОПУСК: матч ID {result['match_id']}. "
                        f"Игры уже есть в БД."
                    )

            except Exception as error:

                failed += 1

                print(f"ОШИБКА: {error}")
                print(
                    "Текущий матч не был импортирован."
                )

    print("\n" + "=" * 70)
    print("ИТОГ ИМПОРТА")
    print(f"Найдено протоколов: {len(protocol_files)}")
    print(f"Импортировано матчей: {imported}")
    print(f"Пропущено: {skipped}")
    print(f"Ошибок: {failed}")
    print(f"Добавлено игр: {total_games}")
    print(f"Добавлено сетов: {total_sets}")
    print(f"Добавлено парных игр: {total_doubles}")
    print(f"Добавлено сетов в парных играх: {total_doubles_sets}")
    print(f"Игр с WO/DQ: {total_wo_dq}")
    print(f"Неявок команд: {walkovers}")
    print(f"Добавлено карточек: {total_cards}")
    print("=" * 70)


if __name__ == "__main__":

    try:
        main()

    except KeyboardInterrupt:
        print("\nИмпорт прерван пользователем.")
        sys.exit(1)

    except Exception as error:
        print(f"\nКритическая ошибка: {error}")
        sys.exit(1)
