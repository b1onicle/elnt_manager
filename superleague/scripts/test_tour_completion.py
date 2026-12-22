from contextlib import redirect_stdout
from io import BytesIO, StringIO
from pathlib import Path
import sqlite3
import unittest
from unittest.mock import MagicMock, Mock, patch

from openpyxl import Workbook, load_workbook

import app_prot_generation as app
import enter_results
import export_results_from_db as export
import season_total
import seeding
import tour_completion as close


class TourCompletionTest(unittest.TestCase):
    def setUp(self):
        self.book = Workbook()
        self.ws = self.book.active
        self.ws.title = "res"
        self.ws["Z6"] = "М"
        order = [seeding.Team(i, f"Club {i}", str(i), str(i), str(i)) for i in range(1, 13)]
        seeding.write_draw(self.book, order, set())
        saved = seeding.read_draw(self.book)
        positions = export.get_team_positions(self.ws)
        self.matches, self.games = [], []
        results = {}
        for r, schedule in seeding.ROUND_PAIRS.items():
            if r == 6:
                for rows in seeding.GROUP_ROWS.values():
                    for place, row in enumerate(rows, 1):
                        self.ws.cell(row, 26).value = place
            for group in seeding.match_slots(self.book, r >= 6):
                for a, b in schedule:
                    left, right = group[a].team_id, group[b].team_id
                    mid = len(self.matches) + 1
                    self.matches.append((mid, r, left, right, "finished", None))
                    win = left < right
                    for n in range(3):
                        scores = [(s, 11, 1) if win else (s, 1, 11) for s in range(1, 4)]
                        self.games.append((mid, 0, mid * 3 + n, "finished", None,
                                           [left, right], [left, right], 1 if win else 2, scores))
                    winner, loser = sorted((left, right))
                    results[frozenset((left, right))] = {winner: (2, "0, 0, 0"), loser: (1, "0:3")}
        by_id = {t.team_id: positions[t.short_name] for t in saved.values()}
        with redirect_stdout(StringIO()):
            _, self.places = export.fill_places_and_finals(self.ws, by_id, results)
        for rows in seeding.GROUP_ROWS.values():
            export.fill_final(self.ws, {"rows": rows}, [saved[row].team_id for row in rows], results)
        export.write_points_totals(self.ws)

    def validate(self):
        cur = Mock()
        cur.fetchall.side_effect = [self.matches, self.games, []]
        return close.validate(cur, self.book, 2027, 2)

    def test_complete_draw_and_incomplete_match(self):
        self.assertEqual(self.validate(), (self.places, []))
        self.games.pop()
        with self.assertRaisesRegex(ValueError, "матч не завершён"):
            self.validate()

    def test_round_and_match_count(self):
        self.matches[0] = (1, 7, *self.matches[0][2:])
        with self.assertRaisesRegex(ValueError, "R1"):
            self.validate()
        self.matches.pop(0)
        with self.assertRaisesRegex(ValueError, "47 из 48"):
            self.validate()

    def test_duplicate_blank_wrong_order_and_stale_score(self):
        for cell, value, text in (("Z7", 2, "места"), ("Z60", None, "Z60"),
                                  ("Z58", self.ws["Z60"].value, "повторяется"),
                                  ("H7", 0, "не совпадает"), ("V7", 0, "сумму очков")):
            with self.subTest(cell=cell):
                old = self.ws[cell].value
                self.ws[cell].value = value
                with self.assertRaisesRegex(ValueError, text):
                    self.validate()
                self.ws[cell].value = old
        self.ws["Z58"], self.ws["Z60"] = self.ws["Z60"].value, self.ws["Z58"].value
        with self.assertRaisesRegex(ValueError, "Допустимые места"):
            self.validate()

    def test_legacy_exceptions_are_scoped(self):
        game = (936, 1, 348, "dq", None, [1, 2, 3, 4], [10, 20, 10, 20], 1,
                [(1, 11, 0), (2, 11, 0), (3, 11, 0)])
        card = (172, 936, None, 348, 1, None, "Выброс мяча")
        cur = Mock()
        cur.fetchall.side_effect = [[game], [card]]
        warnings = []
        close.read_games(cur, [936], True, warnings)
        self.assertEqual(len(warnings), 2)
        for legacy, g, c in [(False, game, card), (True, (937, *game[1:]), card),
                             (True, game, (999, *card[1:])), (True, game, (*card[:-1], None))]:
            cur.fetchall.side_effect = [[g], [c]]
            with self.assertRaises(ValueError):
                close.read_games(cur, [936], legacy, [])

    def test_only_explicitly_completed_tours_in_season(self):
        db = sqlite3.connect(":memory:")
        self.addCleanup(db.close)
        db.executescript("""
            CREATE TABLE teams(id INTEGER, pseudonym TEXT, name TEXT);
            CREATE TABLE tour_standings(year INTEGER, season_tour INTEGER, team_id INTEGER,
                place INTEGER, finalized_at TEXT, UNIQUE(year, season_tour, place),
                UNIQUE(year, season_tour, team_id));
        """)
        db.executemany("INSERT INTO teams VALUES (?, NULL, ?)", [(i, str(i)) for i in self.places])
        db.executemany("INSERT INTO tour_standings VALUES (2027, 1, ?, ?, NULL)", self.places.items())
        db.execute("INSERT INTO tour_standings VALUES (2027, 2, 1, 1, 'partial')")
        local = db.cursor()
        cur = Mock()
        cur.execute.side_effect = lambda q, args: local.execute(q.replace("%s", "?"), args)
        cur.executemany.side_effect = lambda q, args: local.executemany(q.replace("%s", "?"), args)
        cur.fetchall.side_effect = local.fetchall
        self.assertFalse(season_total.load_standings(cur, 2027))
        with self.assertRaises(ValueError):
            close.save_places(cur, 2027, 1, {1: 1})
        self.assertEqual(db.execute("SELECT count(*) FROM tour_standings").fetchone(), (13,))
        close.save_places(cur, 2027, 1, self.places)
        self.assertFalse(season_total.load_standings(cur, 2026))
        output = BytesIO()
        _, tours, teams = season_total.build(cur, Path("unused-total.xlsx"), 2027, destination=output)
        self.assertEqual(tours, [1])
        self.assertEqual(len(teams), 12)
        sheet = load_workbook(output).active
        self.assertEqual(sheet.max_row, 16)
        self.assertEqual({sheet.cell(r, 2).value for r in range(5, 17)}, set(range(1, 13)))

    def test_valid_tour_saves_only_after_checks_and_stages_file(self):
        with patch.object(close.psycopg, "connect") as connect, patch.object(close, "load_workbook", return_value=self.book), \
                patch.object(close, "stage_total") as stage:
            cur = connect.return_value.__enter__.return_value.cursor.return_value.__enter__.return_value
            cur.fetchone.return_value = (0,)
            cur.fetchall.side_effect = [self.matches, self.games, []]
            staged = Mock()
            stage.return_value = (staged, None, [], [2])
            self.assertFalse(close.finish_tour(2027, 2, app.RESULT_TEMPLATE, "total.xlsx", "backup")[0])
            self.assertEqual(set(cur.executemany.call_args.args[1]),
                             {(2027, 2, team, place) for team, place in self.places.items()})
            staged.replace.assert_called_once_with(Path("total.xlsx"))

    def test_set_scores_and_walkover(self):
        for scores in ([(1, 11, 0)] * 3, [(1, 11, 0), (2, 11, 0)],
                       [(1, 11, 0), (2, 11, 0), (3, 11, 11)]):
            with self.assertRaises(ValueError):
                close.check_sets(scores, 1, "Test")
        games = [((0, i), 1, 2, 1, [(11, 0)] * 3) for i in range(3)]
        close.check_match(1, 1, 2, "wo", 1, games)
        games[0][-1][0] = (11, 1)
        with self.assertRaisesRegex(ValueError, "неявки"):
            close.check_match(1, 1, 2, "wo", 1, games)

    def test_failed_validation_and_repeat_never_overwrite_standings(self):
        with patch.object(close.psycopg, "connect") as connect, patch.object(close, "save_places") as save, \
                patch.object(close, "stage_total") as stage, patch.object(close, "validate") as validate:
            cur = connect.return_value.__enter__.return_value.cursor.return_value.__enter__.return_value
            cur.fetchone.return_value = (0,)
            validate.side_effect = ValueError("invalid")
            with self.assertRaisesRegex(ValueError, "invalid"):
                close.finish_tour(2027, 2, app.RESULT_TEMPLATE, "total.xlsx", "backup")
            stage.assert_not_called()
            cur.fetchone.return_value = (12,)
            staged = Mock()
            stage.return_value = (staged, None, [], [2])
            self.assertTrue(close.finish_tour(2027, 2, "unused.xlsx", "total.xlsx", "backup")[0])
            save.assert_not_called()
            staged.replace.assert_called_once_with(Path("total.xlsx"))

    def test_import_and_tie_break_do_not_publish(self):
        for resolve in (False, True):
            with patch.object(enter_results, "check_result_file"), \
                    patch.object(enter_results, "load_workbook", return_value=self.book), \
                    patch.object(enter_results.shutil, "copy2"), patch.object(Path, "mkdir"), \
                    patch.object(enter_results.psycopg, "connect", return_value=MagicMock()), \
                    patch.object(export, "main"), patch.object(season_total, "build") as build, \
                    patch.object(close, "save_places") as save:
                enter_results.enter_results(1, Mock(), "unused", "tour.xlsx", "backup", resolve, year=2027)
                build.assert_not_called()
                save.assert_not_called()
