import unittest
from io import BytesIO
from pathlib import Path
from unittest.mock import Mock, patch

import pandas as pd
from openpyxl import Workbook, load_workbook

import app_prot_generation as app
import enter_results
from result_layout import place_column


class TableNumbersTest(unittest.TestCase):
    settings = dict(city="Test", start="01.03.2027", end="05.03.2027",
                    game_days=["02.03.2027"] * 4, season_tour=1)

    def test_dialog_requires_distinct_positive_numbers(self):
        dialog = Mock()
        dialog.entries = [Mock(), Mock()]
        dialog.entries[0].get.return_value = " 12 "
        for value in ("", "0", "-1", "1.5", "A", "012"):
            with self.subTest(value=value):
                dialog.entries[1].get.return_value = value
                self.assertFalse(app.TableNumbersDialog.validate(dialog))
                self.assertIs(dialog.initial_focus, dialog.entries[1])
        dialog.entries[1].get.return_value = "3"
        self.assertTrue(app.TableNumbersDialog.validate(dialog))
        self.assertEqual(dialog.result, [12, 3])

    def seeded_book(self):
        book = Workbook()
        book.active.title = "res"
        order = [app.seeding.Team(i, f"Team {i}", f"T{i}", f"Team {i}", f"City {i}")
                 for i in range(1, 13)]
        app.seeding.write_draw(book, order, set())
        return book

    def test_missing_draw_stops_before_changes(self):
        prompt = Mock()
        for exists in (False, True):
            with self.subTest(exists=exists), patch.object(app.os.path, "isfile", return_value=exists), \
                    patch.object(app, "load_workbook", return_value=Workbook()), \
                    patch.object(app, "move_tour_to_backup") as move:
                with self.assertRaisesRegex(ValueError, "Сначала выполните посев команд"):
                    app.generate_documents(1, Mock(), self.settings, ask_table_numbers=prompt,
                                           backup_existing=True)
                move.assert_not_called()
        prompt.assert_not_called()
        with patch.object(enter_results, "check_result_file"), \
                patch.object(enter_results, "load_workbook", return_value=Workbook()), \
                patch.object(enter_results.psycopg, "connect") as connect:
            with self.assertRaisesRegex(ValueError, "Сначала выполните посев команд"):
                enter_results.enter_results(1, Mock(), "out", "result.xlsx", "backup", year=2027)
        connect.assert_not_called()

    def test_cancel_preserves_existing_documents(self):
        prompt = Mock(return_value=None)
        with patch.object(app, "load_workbook", return_value=self.seeded_book()), \
                patch.object(app.os.path, "isfile", return_value=True), \
                patch.object(app, "move_tour_to_backup") as move, \
                patch.object(app.os, "makedirs") as mkdir, \
                patch.object(app, "generate_match") as generate:
            self.assertFalse(app.generate_documents(
                1, Mock(), self.settings, ask_table_numbers=prompt, backup_existing=True
            ))
        pairs = [(4, 8), (1, 9), (5, 12), (3, 7), (2, 10), (6, 11)]
        prompt.assert_called_once_with(1, [f"Team {a} — Team {b}" for a, b in pairs])
        move.assert_not_called()
        mkdir.assert_not_called()
        generate.assert_not_called()

    def test_final_uses_prompt_order_for_both_groups(self):
        book = self.seeded_book()
        ws = book["res"]
        with self.assertRaisesRegex(ValueError, "места с 1 по 6"):
            app.seeding.match_slots(book, True)
        for rows in app.seeding.GROUP_ROWS.values():
            for place, row in enumerate(rows, 1):
                ws.cell(row, place_column(ws)).value = place
        pairs = [(6, 1), (4, 3), (5, 2), (11, 8), (9, 10), (12, 7)]
        labels = [f"Team {a} — Team {b}" for a, b in pairs]
        numbers = [9, 3, 5, 1, 8, 2]
        prompt = Mock(return_value=numbers)
        with patch.object(app, "load_workbook", return_value=book) as load, \
                patch.object(app.os.path, "isfile", return_value=True), \
                patch.object(app, "load_players", return_value=pd.DataFrame({"Название": []})), \
                patch.object(app.os, "makedirs"), patch.object(app, "generate_match") as generate:
            self.assertTrue(app.generate_documents(6, Mock(), self.settings, ask_table_numbers=prompt))
        load.assert_called_once_with(app.result_file(self.settings))
        prompt.assert_called_once_with(6, labels)
        assignments = [(" — ".join(call.kwargs["teams"][:2]), call.kwargs["table_number"])
                       for call in generate.call_args_list]
        self.assertEqual(assignments, list(zip(labels, numbers)))

    def test_each_group_pair_and_final_crossover_occurs_once(self):
        self.assertEqual(set(app.ROUND_PAIRS), set(range(1, 9)))
        for pairs in app.ROUND_PAIRS.values():
            self.assertEqual(sorted(i for pair in pairs for i in pair), list(range(1, 7)))
        for rounds, expected in (
            (range(1, 6), {(i, j) for i in range(1, 7) for j in range(i + 1, 7)}),
            (range(6, 9), {(i, j) for i in range(1, 4) for j in range(4, 7)}),
        ):
            actual = {tuple(sorted(pair)) for r in rounds for pair in app.ROUND_PAIRS[r]}
            self.assertEqual(actual, expected)

    def test_number_in_saved_templates_and_filenames(self):
        files = {}
        save = Workbook.save

        def store(book, path):
            stream = BytesIO()
            save(book, stream)
            files[path] = stream

        def load(path):
            return load_workbook(files.get(path, path))

        players = pd.DataFrame(columns=["Название", app.PLAYER_NAME_COLUMN, app.PLAYER_RATING_COLUMN])
        with patch.object(Workbook, "save", store), patch.object(app, "load_workbook", load):
            app.generate_match(("A", "B", "A", "B"), 14, players, 1, "round", Mock(), self.settings)
        application, protocol = files
        for path in files:
            self.assertTrue(Path(path).name.startswith("Т14 - "))
        form = load(application)["app"]
        self.assertEqual([form[cell].value for cell in ("T5", "AO5")], [14, 14])
        sheet = load(protocol)["prot"]
        self.assertEqual(sheet["W3"].value, "TABLE 14")
        for mark, label in (("B47", "C47"), ("X47", "O47")):
            self.assertIsNone(sheet[mark].value)
            self.assertIsNone(sheet[label].value)
            self.assertTrue(sheet[mark].has_style)
        self.assertEqual([sheet[cell].value for cell in ("B14", "X14")], ["RC:", "RC:"])
        self.assertIn(Path(application).name, sheet["D3"].value)
