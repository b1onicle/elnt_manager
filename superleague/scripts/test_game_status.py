import unittest
from io import BytesIO
from unittest.mock import Mock, patch

from openpyxl import Workbook, load_workbook

import export_results_from_db as export
import import_protocols_to_db as importer
from game_status import awarded_sets


class GameStatusTest(unittest.TestCase):
    def test_team_wo_does_not_overwrite_a_score_after_a_gap(self):
        app, prot = Workbook().active, Workbook().active
        prot["Y5"], prot["L12"] = "+", 6
        cur = Mock()
        with self.assertRaisesRegex(ValueError, "со строки 10"):
            importer.import_team_walkover(
                cur, prot, prot, app, 88, importer.MatchSides(1, 2, 1), False
            )
        self.assertEqual(prot["L12"].value, 6)
        cur.execute.assert_not_called()

    def test_team_wo_selects_three_distinct_players_by_rating(self):
        app = Workbook().active
        for row, (name, rating) in enumerate([
            ("A", None), ("B", 14), ("C", 14), ("B", 14), ("D", 20)
        ], 10):
            app[f"D{row}"], app[f"C{row}"] = name, rating
        self.assertEqual(importer.top_three_players(app, 1), ["D", "B", "C"])
        app["D12"] = None
        self.assertEqual(importer.top_three_players(app, 1), ["D", "B", "A"])
        app["D10"] = "=MissingName"
        with self.assertRaisesRegex(ValueError, "три разных игрока"):
            importer.top_three_players(app, 1)

    def test_team_wo_writes_three_games_and_nine_sets(self):
        app, prot = Workbook().active, Workbook().active
        for row, rating in enumerate([10, 20, 30, 40, 50], 10):
            app[f"D{row}"], app[f"C{row}"] = f"First {row}", rating
            app[f"N{row}"], app[f"M{row}"] = f"Second {row}", 60 - rating
        prot["A5"] = "+"
        cur = Mock()
        cur.fetchone.side_effect = [(11,), (12,), (13,)]
        with patch.object(importer, "get_player_id", side_effect=[4, 1, 5, 2, 6, 3]):
            winner = importer.import_team_walkover(
                cur, prot, prot, app, 88, importer.MatchSides(1, 2, 2), True
            )
        self.assertEqual(winner, 1)
        for i, row in enumerate([11, 18, 26]):
            self.assertEqual(prot[f"C{row}"].value, f"Second {10+i}")
            self.assertEqual(prot[f"S{row}"].value, f"First {14-i}")
            self.assertEqual(importer.read_set_scores(prot, row-1),
                             [(j, 0, 11) for j in range(1, 4)])
        self.assertIsNone(prot["L32"].value)
        self.assertIsNone(prot["N39"].value)
        games = [call.args[1] for call in cur.execute.call_args_list if "INSERT INTO games" in call.args[0]]
        sets = [call.args[1] for call in cur.execute.call_args_list if "INSERT INTO sets" in call.args[0]]
        self.assertEqual(games, [(88, i, i+3, i, i+3, "wo", None) for i in range(1, 4)])
        self.assertEqual(sets, [(g, 11, 0, j) for g in range(11, 14) for j in range(1, 4)])

    def test_present_team_keeps_protocol_or_application_order(self):
        for side, column, order, team, roster in [
            ("ABC", "C", "D", 2, "N"), ("XYZ", "S", "Y", 1, "D")
        ]:
            with self.subTest(side=side):
                app, prot = Workbook().active, Workbook().active
                for i in range(1, 6):
                    app[f"{roster}{9+i}"] = f"Player {i}"
                for i, number in enumerate((5, 1, 4), 19):
                    app[f"{order}{i}"] = number
                self.assertEqual(importer.present_team_players(app, prot, team, side),
                                 ["Player 5", "Player 1", "Player 4"])
                for row, number in zip((11, 18, 26), (5, 1, 3)):
                    prot[f"{column}{row}"] = f"Player {number}"
                self.assertEqual(importer.present_team_players(app, prot, team, side),
                                 ["Player 5", "Player 1", "Player 3"])

    def test_incomplete_lineup_is_not_replaced_by_top_three(self):
        app, prot = Workbook().active, Workbook().active
        app["D10"], app["D11"], app["D12"] = "A", "B", "C"
        app["D19"] = 2
        with self.assertRaisesRegex(ValueError, "D20"):
            importer.present_team_players(app, prot, 1, "ABC")
        app["D20"], app["D21"] = 1, 2
        with self.assertRaisesRegex(ValueError, "три разных игрока"):
            importer.present_team_players(app, prot, 1, "ABC")

    def test_singles_save_official_scores_in_protocol_and_team_order(self):
        ws = Workbook().active
        ws["C11"], ws["S11"], ws["A14"] = "Alice", "Bob", "+"
        for row, scores in enumerate([(11, 6), (11, 8), (10, 0)], 10):
            ws[f"L{row}"], ws[f"N{row}"] = scores
        cur = Mock()
        cur.fetchone.return_value = (42,)
        with patch.object(importer, "get_player_id", side_effect=[1, 2]):
            result = importer.import_singles_game(
                cur, ws, ws, 1, importer.MatchSides(1, 2, 2), 11, 10, set(), dq_reason="Test reason"
            )
        self.assertEqual(result, (5, "dq", 0))
        self.assertEqual(cur.execute.call_args_list[0].args[1][-2:], ("dq", "Test reason"))
        saved = BytesIO()
        ws.parent.save(saved)
        saved.seek(0)
        prot = load_workbook(saved).active
        expected = [(11, 6), (11, 8), (10, 11), (0, 11), (0, 7)]
        self.assertEqual(importer.read_set_scores(prot, 10),
                         [(i, a, b) for i, (a, b) in enumerate(expected, 1)])
        self.assertEqual(prot["A14"].value, "+")
        self.assertEqual([call.args[1] for call in cur.execute.call_args_list[1:]],
                         [(42, b, a, i) for i, (a, b) in enumerate(expected, 1)])
        self.assertEqual(awarded_sets(expected, False), expected)

    def test_doubles_without_play_save_three_sets(self):
        ws = Workbook().active
        ws["C40"], ws["C41"], ws["S40"], ws["S41"] = "A", "B", "X", "Y"
        ws["Y40"] = "+"
        for status in ("wo", "injury", "refusal"):
            with self.subTest(status=status):
                prot = Workbook().active
                cur = Mock()
                cur.fetchone.return_value = (42,)
                with patch.object(importer, "get_player_id", side_effect=[1, 2, 3, 4]):
                    result = importer.import_doubles_game(
                        cur, ws, prot, 1, importer.MatchSides(1, 2, 1), set(), {39: status}
                    )
                self.assertEqual(result, (3, status, {}))
                self.assertEqual(importer.read_set_scores(prot, 39),
                                 [(1, 11, 0), (2, 11, 0), (3, 11, 0)])
                self.assertEqual([call.args[1] for call in cur.execute.call_args_list[1:]],
                                 [(42, i, 11, 0) for i in range(1, 4)])

    def test_retirement_while_leading_preserves_played_scores(self):
        scores = [(11, 3), (9, 5)]
        self.assertEqual(awarded_sets(scores, False),
                         [(11, 3), (9, 11), (0, 11), (0, 11)])
        self.assertEqual(scores, [(11, 3), (9, 5)])

    def test_fifth_set_ends_at_seven(self):
        scores = [(11, 4), (3, 11), (11, 10), (0, 11)]
        self.assertEqual(awarded_sets(scores, True), scores + [(7, 0)])
        self.assertEqual(awarded_sets(scores + [(5, 5)], False), scores + [(5, 7)])

    def test_result_and_tie_break_use_the_same_awarded_sets(self):
        cur = Mock()
        cur.fetchone.return_value = ("finished", None)
        cur.fetchall.return_value = [
            (0, 1, 1, 2, 2, "injury", [(11, 3), (9, 5)]),
            (0, 2, 1, 2, 1, "finished", [(11, 6)] * 3),
            (0, 3, 1, 2, 2, "wo", []),
            (0, 4, 1, 2, 1, "finished", [(11, 6)] * 3),
            (1, 1, 1, 2, 1, "refusal", [(5, 5)]),
        ]
        result = export.get_match_result(cur, 10, 1, 2)
        self.assertEqual((result["points_1"], result["points_2"]), (2, 1))
        self.assertEqual((result["scores_1"], result["scores_2"]),
                         ("-1, 0, 0, 0, 0", "2:3"))
        stats = export.match_stats(cur, 10, 1, 2)
        self.assertEqual(stats[1], (3, 2, 10, 6, 119, 110))
        self.assertEqual(stats[2], (2, 3, 6, 10, 110, 119))

    def test_wo_and_dq_while_leading_ten_zero(self):
        for cell, status, index in [("A11", "wo", 0), ("A43", "dq", 4)]:
            with self.subTest(mark=cell):
                ws = Workbook().active
                start = importer.GAME_START_ROWS[index]
                ws[cell], ws[f"L{start}"], ws[f"N{start}"] = "+", 10, 0
                self.assertEqual(importer.check_game(ws, index), ("xyz", True, []))
                cur = Mock()
                cur.fetchone.return_value = ("finished", None)
                cur.fetchall.return_value = [(int(index == 4), 1, 1, 2, 2, status, [(10, 0)])]
                self.assertEqual(list(export.scored_games(cur, 1))[0][-1],
                                 [(10, 11), (0, 11), (0, 11)])
                self.assertEqual(export.match_stats(cur, 1, 1, 2)[2], (1, 0, 3, 0, 33, 10))
                self.assertEqual(export.get_match_result(cur, 1, 1, 2)["scores_2"], "0")

    def test_forfeit_awards_only_missing_sets(self):
        for status in ("wo", "dq", "injury", "refusal"):
            for scores, expected in [
                ([], [(11, 0)] * 3),
                ([(0, 11), (1, 11), (0, 10)], [(0, 11), (1, 11), (11, 10), (11, 0), (7, 0)]),
                ([(11, 5), (11, 6), (4, 4)], [(11, 5), (11, 6), (11, 4)]),
                ([(11, 0), (0, 11)] * 2 + [(0, 6)], [(11, 0), (0, 11)] * 2 + [(7, 6)]),
            ]:
                with self.subTest(status=status, scores=scores):
                    cur = Mock()
                    cur.fetchall.return_value = [(0, 1, 1, 2, 1, status, scores)]
                    self.assertEqual(list(export.scored_games(cur, 1))[0][-1], expected)

    def test_team_walkover_credits_ninety_nine_points(self):
        for winner, loser in [(1, 2), (2, 1)]:
            cur = Mock()
            cur.fetchone.return_value = ("wo", winner)
            stats = export.match_stats(cur, 1, 1, 2)
            self.assertEqual(stats[winner], (3, 0, 9, 0, 99, 0))
            self.assertEqual(stats[loser], (0, 3, 0, 9, 0, 99))
            result = export.get_match_result(cur, 1, 1, 2)
            self.assertEqual(result[f"team_{winner}_wins"], 3)
            self.assertEqual(result[f"team_{loser}_wins"], 0)
            self.assertEqual(result[f"points_{winner}"], 2)
            self.assertEqual(result[f"points_{loser}"], 0)
            self.assertEqual((result["scores_1"], result["scores_2"]), ("WO", "WO"))

    def test_team_dq_cannot_be_imported_as_walkover(self):
        for cell, mark in [("A5", "DQ"), ("Y5", "дисквалификация")]:
            ws = Workbook().active
            ws[cell] = mark
            with self.assertRaisesRegex(ValueError, "Командная дисквалификация"):
                importer.check_protocol(ws)

    def test_singles_and_doubles_marks(self):
        ws = Workbook().active
        ws["A11"], ws["Y40"] = "+", "+"
        ws["C11"], ws["S40"], ws["S41"] = "Alice", "Bob", "Dan"
        ws["L10"], ws["N10"] = 4, 4
        labels = importer.game_wo_labels(ws)
        self.assertIn("Alice", labels[10])
        self.assertIn("Bob / Dan", labels[39])
        ask = Mock(return_value={10: "Травма", 39: "Отказ продолжать игру"})
        statuses = importer.choose_wo_statuses("Match", labels, ask)
        ask.assert_called_once_with("Match", labels)
        self.assertEqual(statuses, {10: "injury", 39: "refusal"})
        self.assertEqual(importer.check_game(ws, 0, statuses), ("xyz", True, []))
        self.assertEqual(importer.check_game(ws, 4, statuses), ("abc", True, []))

    def test_cancel_or_invalid_reason_blocks_import(self):
        for answer in (None, {}, {10: "dq"}):
            with self.subTest(answer=answer), self.assertRaises(ValueError):
                importer.choose_wo_statuses("Match", {10: "Player"}, Mock(return_value=answer))

    def test_dq_reasons_for_singles_and_doubles(self):
        ws = Workbook().active
        ws["A14"], ws["Y43"], ws["Y18"] = "+", "+", "+"
        ws["C11"], ws["S18"] = "Alice", "Eve"
        ws["C40"], ws["C41"], ws["S40"], ws["S41"] = "A", "B", "X", "Y"
        labels = importer.game_status_labels(ws, "dq")
        self.assertEqual(set(labels), {10, 39})
        self.assertIn("Alice", labels[10])
        self.assertIn("X / Y", labels[39])
        ask = Mock(return_value={39: "  Pair reason ", 10: "Single reason"})
        reasons = importer.collect_dq_reasons("Match", labels, ask)
        ask.assert_called_once_with("Match", labels)
        self.assertEqual(reasons, {10: "Single reason", 39: "Pair reason"})
        cur = Mock()
        cur.fetchone.return_value = (7,)
        with patch.object(importer, "get_player_id", side_effect=[1, 2, 3, 4]):
            importer.import_doubles_game(
                cur, ws, Workbook().active, 1, importer.MatchSides(1, 2, 2), set(),
                dq_reason=reasons[39]
            )
        self.assertEqual(cur.execute.call_args_list[0].args[1][-2:], ("dq", "Pair reason"))

    def test_dq_reason_required_only_for_marked_games(self):
        ask = Mock()
        self.assertEqual(importer.collect_dq_reasons("Match", {}, ask), {})
        ask.assert_not_called()
        for answer in (None, {}, {10: "   "}):
            with self.subTest(answer=answer), self.assertRaises(ValueError):
                importer.collect_dq_reasons("Match", {10: "A"}, Mock(return_value=answer))

    def test_team_wo_and_dq_do_not_prompt_for_wo(self):
        for cell in ("Y5", "A14"):
            ws = Workbook().active
            ws[cell] = "+"
            self.assertEqual(importer.game_wo_labels(ws), {})

    def test_walkover_without_scores(self):
        ws = Workbook().active
        ws["A11"] = "+"
        statuses = importer.choose_wo_statuses("Match", {10: "Player"}, Mock(return_value={10: "Неявка"}))
        self.assertEqual(statuses, {10: "wo"})
        self.assertEqual(importer.check_game(ws, 0, statuses), ("xyz", True, []))
        ws["L10"], ws["N10"] = 4, 0
        self.assertEqual(importer.check_game(ws, 0, statuses), ("xyz", True, []))

    def test_ordinary_marks_and_conflicting_results(self):
        ws = Workbook().active
        ws["A11"] = "+"
        self.assertEqual(importer.read_game_status(ws, 10), ("wo", "abc"))
        ws["Y14"] = "+"
        self.assertTrue(importer.check_game(ws, 0)[2])
        ws["A11"] = None
        self.assertEqual(importer.read_game_status(ws, 10), ("dq", "xyz"))
        ws["Y14"], ws["A11"] = None, "+"
        for row in range(10, 13):
            ws[f"L{row}"], ws[f"N{row}"] = 6, 11
        self.assertTrue(importer.check_game(ws, 0, {10: "injury"})[2])
