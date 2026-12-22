import unittest
from contextlib import redirect_stdout
from io import StringIO
from itertools import combinations, product
from unittest.mock import Mock, patch

from openpyxl import Workbook

import export_results_from_db as export
import result_layout
import tie_break


class TieBreakTest(unittest.TestCase):
    def test_legacy_layout_keeps_places_and_redirects_final_formulas(self):
        ws = Workbook().active
        ws["W6"], ws["X6"] = "С", "М"
        ws["W7"], ws["X7"], ws["X62"] = 1.5, 3, 12
        ws["C37"] = '=INDEX($C$7:$C$18,MATCH(1,$X$7:$X$17,0))'
        self.assertTrue(result_layout.ensure_result_layout(ws))
        self.assertFalse(result_layout.ensure_result_layout(ws))
        self.assertEqual((ws["W7"].value, ws["Z7"].value, ws["Z62"].value), (1.5, 3, 12))
        self.assertIsNone(ws["X7"].value)
        self.assertIn("$Z$7:$Z$17", ws["C37"].value)

    def test_display_ratios(self):
        self.assertEqual(tie_break.ratio_values((6, 3, 17, 15, 212, 201)), [2, 1.133, 1.055])
        self.assertEqual(tie_break.ratio_values((3, 0, 9, 0, 99, 0)), ["∞"] * 3)

    def test_only_needed_ratios_are_written_on_request(self):
        sheet = Workbook().active
        teams = list(range(5))
        rows = [7, 9, 11, 13, 15]
        results, stats = {}, {}
        for a in teams:
            for b in ((a + 1) % 5, (a + 2) % 5):
                pair = frozenset((a, b))
                results[pair] = {a: (2, ""), b: (1, "")}
                games = int((a, b) == (0, 1))
                sets = 3 * games + int((a, b) == (0, 2))
                stats[pair] = {a: (3, games, 9, sets, 99, 54), b: (games, 3, sets, 9, 54, 99)}
        args = (sheet, "Table", rows, teams, results, 1, dict(enumerate("ABCDE")), stats)

        def ratios():
            return [[sheet.cell(row, col).value for col in export.RATIO_COLUMNS] for row in rows]

        with redirect_stdout(StringIO()), patch.object(tie_break, "totals") as totals:
            export.fill_places(*args)
            totals.assert_not_called()
        self.assertEqual(ratios(), [[None] * 3] * 5)
        for row in rows:
            for col in export.RATIO_COLUMNS:
                sheet.cell(row, col).value = 100
        with redirect_stdout(StringIO()):
            places = export.fill_places(*args, use_tie_break=True)
        self.assertEqual(places, {1: 1, 2: 2, 0: 5})
        self.assertEqual(ratios(), [
            [0.857, None, None], [1.167, None, None], [1, 1.056, None],
            [1, 1, 1], [1, 1, 1],
        ])
        previous = ratios()
        with redirect_stdout(StringIO()):
            export.fill_places(*args)
        self.assertEqual(ratios(), previous)

    def test_match_wins_and_head_to_head_need_no_ratios(self):
        stats = {}
        for a, b in ("AB", "AC", "BD", "BC", "CD", "DA"):
            stats[frozenset((a, b))] = {a: (3, 0), b: (0, 3)}
        ranking, _, sums = tie_break.resolve("ABCD", stats, {t: t for t in "ABCD"})
        self.assertEqual(ranking, [["A"], ["B"], ["C"], ["D"]])
        self.assertEqual(sums, {})

    def test_dialog_requires_at_least_one_selection(self):
        import app_prot_generation as app

        with patch.object(app.simpledialog.Dialog, "__init__", return_value=None), \
                patch.object(app, "ttk") as widgets, patch.object(app.tk, "BooleanVar", side_effect=lambda *a, **kw: Mock()):
            dialog = app.TieBreakDialog(None)
            dialog.resizable = Mock()
            dialog.body(None)
            self.assertEqual(widgets.Checkbutton.call_count, 4)
            self.assertEqual(widgets.Label.call_count, 1)
            dialog.calculate = Mock()
            for variable in dialog.selection.values():
                variable.get.return_value = False
            dialog.update_button()
            self.assertFalse(dialog.validate())
            dialog.calculate.configure.assert_called_with(state="disabled")
            selected = ("Группа № 2", next(iter(export.FINALS)))
            for title in selected:
                dialog.selection[title].get.return_value = True
            dialog.update_button()
            dialog.calculate.configure.assert_called_with(state="normal")
            self.assertTrue(dialog.validate())
            dialog.apply()
            self.assertEqual(dialog.result, selected)

    def test_selected_tables_only(self):
        positions = {
            team: {"name": str(team), "row": row}
            for team, row in enumerate(export.GROUPS[1] + export.GROUPS[2])
        }
        results, stats = {}, {}

        # Each trio has a circular tie. The calculated order reverses the
        # manual order, so an accidental recalculation is visible.
        for a, b in combinations(positions, 2):
            if a // 6 != b // 6 and (a % 6) // 3 != (b % 6) // 3:
                continue
            if a // 3 == b // 3 and b - a == 2:
                a, b = b, a
            lost = (72, 81, 54)[a % 3]
            pair = frozenset((a, b))
            results[pair] = {a: (2, "3:0"), b: (1, "0:3")}
            stats[pair] = {
                a: (3, 0, 9, 0, 99, lost),
                b: (0, 3, 0, 9, lost, 99),
            }

        tables = {
            "Группа № 1": (export.GROUPS[1], 1),
            "Группа № 2": (export.GROUPS[2], 1),
            **{title: (final["rows"], final["first_place"])
               for title, final in export.FINALS.items()},
        }
        for selected in [*tables, None, *combinations(tables, 2), *combinations(tables, 3), tuple(tables)]:
            with self.subTest(selected=selected):
                sheet = Workbook().active
                for rows, first in tables.values():
                    for place, row in enumerate(rows, first):
                        sheet.cell(row, export.PLACE_COLUMN).value = place

                log = StringIO()
                with redirect_stdout(log):
                    export.fill_places_and_finals(
                        sheet, positions, results, stats,
                        use_tie_break=True, tie_break_table=selected
                    )

                chosen = (selected,) if isinstance(selected, str) else selected or tuple(tables)
                for title, (rows, first) in tables.items():
                    active = title in chosen
                    count = log.getvalue().count(f"[{title}] КРУТИЛОВКА")
                    self.assertEqual(count, 2 if active else 0)
                    order = list(range(6))
                    for group, start in ((1, 0), (2, 3)):
                        # Final rows already follow the updated group order.
                        sorted_group = title in export.FINALS and f"Группа № {group}" in chosen
                        if active and not sorted_group:
                            order[start:start + 3] = reversed(order[start:start + 3])
                    self.assertEqual(
                        [sheet.cell(row, export.PLACE_COLUMN).value for row in rows],
                        [first + offset for offset in order],
                    )

    def test_only_tied_opponents_count_in_group_and_final(self):
        positions = {
            team: {"name": team, "row": row}
            for team, row in zip("ABCDEFGHIJKL", export.GROUPS[1] + export.GROUPS[2])
        }
        results, stats = {}, {}

        def win(winner, loser, lost_points):
            pair = frozenset((winner, loser))
            results[pair] = {winner: (2, "3:0"), loser: (1, "0:3")}
            stats[pair] = {
                winner: (3, 0, 9, 0, 99, lost_points),
                loser: (0, 3, 0, 9, lost_points, 99),
            }

        # A, B and C each win once in their mini-table. Only points differ.
        win("A", "B", 72)
        win("B", "C", 81)
        win("C", "A", 54)
        for group in ("DEF", "GHIJKL"):
            for winner, loser in combinations(group, 2):
                win(winner, loser, 72)
        for winner, loser in product("DEF", "JKL"):
            win(winner, loser, 72)

        # Change the margins against outsiders without changing match winners.
        # The final carries over A-B, B-C and C-A from the first group.
        for margin in (0, 81):
            with self.subTest(margin=margin):
                for team, opponent in product("ABC", "DEFGHI"):
                    win(team, opponent, margin if team == "A" else 81 - margin)

                sheet = Workbook().active
                log = StringIO()
                with redirect_stdout(log):
                    _, places = export.fill_places_and_finals(
                        sheet, positions, results, stats, use_tie_break=True
                    )

                for team, place in zip("CBA", (1, 2, 3)):
                    row = positions[team]["row"]
                    self.assertEqual(sheet.cell(row, export.PLACE_COLUMN).value, place)
                    self.assertEqual(places[team], place)
                for score in ("180:153", "171:180", "153:171"):
                    self.assertEqual(log.getvalue().count(score), 2)
                for first in (7, 37):
                    for i, team in enumerate("ABC" if first == 7 else "CBA"):
                        expected = {"A": 153/171, "B": 171/180, "C": 180/153}[team]
                        values = [sheet.cell(first + i * 2, col).value for col in export.RATIO_COLUMNS]
                        self.assertEqual(values, [1, 1, round(expected, 3)])
                    for col in export.RATIO_COLUMNS:
                        self.assertIsNone(sheet.cell(first + 6, col).value)
