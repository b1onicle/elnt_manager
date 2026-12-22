from io import BytesIO
import unittest
from unittest.mock import Mock, patch

from openpyxl import load_workbook

import season_total as season


def result(a, b, scores=(3, 0, 9, 0, 99, 0)):
    return {a: scores, b: tuple(scores[i ^ 1] for i in range(6))}


def clubs(*places):
    return {i: {"name": str(i), "places": dict(enumerate(row, 1))}
            for i, row in enumerate(places, 1)}


class SeasonTest(unittest.TestCase):
    def test_compact_season_layout(self):
        teams = clubs([1, 2], [2, 1])
        season.rank(teams, [1, 2], {}, lambda: ([result(1, 2)], {}, {}, {}))
        output = BytesIO()
        season.write_table(output, teams, [1, 2], 2027)
        ws = load_workbook(output).active
        self.assertEqual(ws["A2"].value, f"{season.SUBTITLE} 2027")
        self.assertIn("A1:L1", ws.merged_cells)
        self.assertEqual([cell.value for cell in ws[4][7:12]],
                         ["Св", "Сп", "Со", "Лучшее место", "Карточки"])
        self.assertTrue(all(ws.column_dimensions[c].hidden for c in "MNOPQR"))
        self.assertFalse(ws.column_dimensions["L"].hidden)
        self.assertIn("$A$1:$L$6", ws.print_area)
        self.assertEqual(ws["A5"].font.name, "Calibri")
        self.assertEqual(ws["H5"].font.name, "Cambria")
        self.assertTrue(ws["G5"].font.bold)

    def test_ratio_order(self):
        for level, scores in enumerate([
            (3, 1, 9, 3, 99, 33), (3, 0, 9, 1, 100, 11), (3, 0, 9, 0, 99, 1)
        ]):
            with self.subTest(level=level):
                teams = clubs([2, 1], [1, 2])
                games = [result(1, 2)]
                if scores:
                    games.append(result(2, 1, scores))
                games.extend([result(3, 1)] * 3)
                self.assertFalse(season.rank(teams, [1, 2], {}, lambda: (games, {1: 10}, {}, {})))
                self.assertEqual(teams[1]["place"], 1)
                self.assertEqual(list(teams[2]["details"]), season.CRITERIA[:level + 1])

    def test_four_tours_and_partial_tie(self):
        standings = [(tour, tid, tid if tour % 2 else 13 - tid, str(tid))
                     for tour in range(1, 5) for tid in range(1, 13)]
        cur = Mock()
        cur.fetchall.return_value = standings
        games = [result(a, b) for a in range(1, 13) for b in range(a + 1, 13)]
        games.append(result(2, 1, (3, 2, 9, 6, 99, 66)))
        out = BytesIO()
        with patch.object(season, "load_stats", return_value=(games, {}, {}, {})) as load:
            messages, tours, teams = season.build(cur, "unused-total.xlsx", 2026, destination=out)
        self.assertFalse(messages)
        load.assert_called_once_with(cur, 2026, [1, 2, 3, 4])
        self.assertEqual(tours, [1, 2, 3, 4])
        self.assertEqual([t["place"] for t in teams.values()], list(range(1, 13)))
        self.assertEqual(list(teams[1]["details"]), ["Встречи"])
        self.assertEqual(list(teams[3]["details"]), ["Встречи"])
        self.assertEqual(load_workbook(out).active["G5"].value, 1)

    def test_example_36_to_34(self):
        teams = clubs([1, 3, 2, 2], [2, 2, 1, 3])
        matches = [result(1, 2, (3, 2, 10, 7, 110, 105)),
                   result(2, 1, (3, 2, 10, 8, 110, 90))] * 2
        matches += [result(3, 1)] * 4
        season.rank(teams, [1, 2, 3, 4], {}, lambda: (matches, {1: 50}, {}, {}))
        self.assertEqual(teams[1]["place"], 1)
        self.assertEqual(teams[1]["details"], {"Встречи": "10:10 = 1,000", "Партии": "36:34 = 1,059"})
        self.assertEqual(teams[2]["details"]["Партии"], "34:36 = 0,944")

    def test_more_team_wins_do_not_override_games(self):
        teams = clubs([1, 2, 3], [3, 1, 2])
        matches = [result(1, 2, (3, 2, 9, 6, 99, 66))] * 2 + [result(2, 1)]
        season.rank(teams, [1, 2, 3], {}, lambda: (matches, {}, {}, {}))
        self.assertEqual(teams[2]["place"], 1)
        self.assertEqual(teams[2]["details"], {"Встречи": "7:6 = 1,167"})

    def test_partial_split_restarts_with_remaining_opponents(self):
        teams = clubs([1, 2, 3], [2, 3, 1], [3, 1, 2])
        matches = [result(1, 2), result(2, 3)] + [result(3, 1)] * 3 + [result(3, 2)] * 2
        season.rank(teams, [1, 2, 3], {}, lambda: (matches, {}, {}, {}))
        self.assertEqual([t["place"] for t in teams.values()], [2, 3, 1])
        self.assertEqual(teams[1]["details"], {"Встречи": "3:0 = ∞"})

    def test_best_place_before_cards(self):
        teams = clubs([1, 4, 4, 1], [2, 3, 3, 2])
        season.rank(teams, [1, 2, 3, 4], {}, lambda: ([], {1: 8}, {}, {}))
        self.assertEqual(teams[1]["place"], 1)
        self.assertEqual(teams[1]["details"]["Лучшее место"], 1)
        self.assertEqual(list(teams[1]["details"]), ["Лучшее место"])

    def test_cards_and_manual_subset(self):
        teams = clubs([1, 2, 3], [2, 3, 1], [3, 1, 2])
        tours = [1, 2, 3]
        load = lambda: ([], {1: 3, 2: 3, 3: 1}, {}, {})
        self.assertIn("жеребьёвку", season.rank(teams, tours, {"1": 1, "2": 2}, load)[-1])
        self.assertEqual([t["place"] for t in teams.values()], [None, None, 1])
        output = BytesIO()
        season.write_table(output, teams, tours, 2026)
        wb = load_workbook(output)
        ws = wb.active
        ws["G5"], ws["G6"] = 3, 2
        updated = BytesIO()
        wb.save(updated)
        with patch.object(season.os.path, "exists", return_value=True):
            typed = season.typed_places(updated, 2026, teams, tours)
            self.assertEqual(typed, {"1": 3, "2": 2})
            self.assertEqual(season.typed_places(updated, 2027, teams, tours), {})
            self.assertEqual(season.typed_places(updated, 2026, teams, tours + [4]), {})
        self.assertEqual(len(season.rank(teams, tours, typed, load)), 1)
        self.assertEqual([t["place"] for t in teams.values()], [3, 2, 1])

    def test_manual_red_cards(self):
        teams = clubs([1, 2], [2, 1])
        load = lambda: ([], {1: 1, 2: 2}, {}, {})
        season.rank(teams, [1, 2], {}, load)
        self.assertEqual(teams[1]["place"], 1)
        output = BytesIO()
        season.write_table(output, teams, [1, 2], 2026)
        wb = load_workbook(output)
        for red in (-1, 1):
            wb.active.cell(5, season.RED_COLUMN).value = red
            updated = BytesIO()
            wb.save(updated)
            with patch.object(season.os.path, "exists", return_value=True):
                if red < 0:
                    with self.assertRaises(ValueError):
                        season.typed_places(updated, 2026, teams, [1, 2])
                else:
                    season.typed_places(updated, 2026, teams, [1, 2])
        season.rank(teams, [1, 2], {}, load)
        self.assertEqual(teams[1]["details"]["Штрафные очки"], 4)
        self.assertEqual(teams[1]["place"], 2)

    def test_other_team_members_and_old_sheet(self):
        teams = clubs([1, 2], [2, 1])
        load = lambda: ([], {1: 1}, {}, {})
        season.rank(teams, [1, 2], {}, load)
        output = BytesIO()
        season.write_table(output, teams, [1, 2], 2026)
        wb = load_workbook(output)
        ws = wb.active
        ws.cell(6, len(season.COLUMNS)).value = 2
        for old in (False, True):
            if old:
                ws.insert_cols(8)
                ws["H4"] = "Матчи"
                ws["P5"] = 1
            stream = BytesIO()
            wb.save(stream)
            with patch.object(season.os.path, "exists", return_value=True):
                season.typed_places(stream, 2026, teams, [1, 2])
            season.rank(teams, [1, 2], {}, load)
            self.assertEqual(teams[2]["details"]["Штрафные очки"], 2)
            self.assertEqual(teams[1]["place"], 2 if old else 1)

    def test_more_missed_tours_always_rank_lower(self):
        teams = clubs([1], [2, 1], [3, 2, 1], [4, 3, 2, 1])
        season.rank(teams, [1, 2, 3, 4], {}, Mock(side_effect=AssertionError))
        self.assertEqual([t["place"] for t in teams.values()], [4, 3, 2, 1])

    def test_missed_tour_below_complete_season(self):
        teams = clubs([1], [2, 1])
        season.rank(teams, [1, 2], {}, Mock(side_effect=AssertionError))
        self.assertEqual(teams[1]["place"], 2)

    def test_awarded_match_and_doubles(self):
        cur = Mock()
        games = [(1, i == 4, i, "finished", None, [], [2, 1], winner,
                  [(n, 11, 0) if winner == 1 else (n, 0, 11) for n in range(1, 4)])
                 for i, winner in enumerate([1, 2, 1, 2, 2])]
        cur.fetchall.side_effect = [
            [(1, 2, 1, "finished", None, []), (2, 2, 1, "wo", 2, [])], games, [(2, 3)]]
        matches, cards, dq, bench = season.load_stats(cur, 2026, [1, 3])
        self.assertEqual(matches[0][1], (3, 2, 9, 6, 99, 66))
        self.assertEqual(matches[1][2], (3, 0, 9, 0, 99, 0))
        self.assertEqual(cards, {2: 3})
        self.assertFalse(dq)
        self.assertEqual(cur.execute.call_args_list[0].args[1], (2026, [1, 3]))


    def test_bench_cards_decide_season(self):
        cur = Mock()
        cur.fetchall.side_effect = [
            [(1, 1, 2, "wo", 2, [{"team_id": 2}, {"team_id": 2}])], [], [(1, 5)]]
        _, cards, dq, bench = season.load_stats(cur, 2026, [1])
        teams = clubs([1, 2], [2, 1])
        season.rank(teams, [1, 2], {}, lambda: ([], cards, dq, bench))
        self.assertEqual(teams[2]["bench"], 2)
        self.assertEqual(teams[2]["details"]["Штрафные очки"], 6)
        self.assertEqual(teams[1]["place"], 1)

    def test_single_and_doubles_dq_count_once_each(self):
        cur = Mock()
        games = [(1, i == 4, i, status, None, [], [1, 2, 1, 2] if i == 4 else [1, 2],
                  winner, [(n, 11, 0) if winner == 1 else (n, 0, 11) for n in range(1, 4)])
                 for i, (status, winner) in enumerate([
                     ("dq", 1), ("injury", 2), ("wo", 1), ("refusal", 2), ("dq", 2)])]
        cur.fetchall.side_effect = [[(1, 1, 2, "finished", None, [])], games, [(1, 2)]]
        _, cards, dq, bench = season.load_stats(cur, 2026, [1])
        self.assertEqual(dq, {1: 1, 2: 1})
        teams = clubs([1, 2], [2, 1])
        teams[2]["red"] = 1
        season.rank(teams, [1, 2], {}, lambda: ([], cards, dq, bench))
        self.assertEqual(teams[1]["details"]["Штрафные очки"], 5)
        self.assertEqual(teams[2]["details"]["Штрафные очки"], 6)
        self.assertEqual(teams[1]["place"], 1)
        output = BytesIO()
        season.write_table(output, teams, [1, 2], 2026)
        sheet = load_workbook(output).active
        self.assertEqual(sheet.cell(6, season.RED_COLUMN).value, 1)
        self.assertEqual(sheet.cell(6, season.RED_COLUMN + 1).value, 1)
