import unittest
from unittest.mock import Mock, patch

from openpyxl import Workbook

import app_prot_generation as app
import import_protocols_to_db as importer


class CardReasonsTest(unittest.TestCase):
    def setUp(self):
        self.cursor = Mock()
        self.cursor.fetchall.return_value = [
            (11, "Player", "One", "Alpha", 2, None, "Y"),
            (19, "Player", "Two", "Beta", None, 4, "Y"),
        ]

    def test_one_prompt_and_reasons_bound_to_card_ids(self):
        ask = Mock(return_value={19: "Затяжка времени", 11: "Удар рукой по столу"})
        importer.save_yellow_reasons(self.cursor, 7, "Alpha — Beta", ask)
        ask.assert_called_once()
        match, labels = ask.call_args.args
        self.assertEqual(match, "Alpha — Beta")
        self.assertIn("Player One (Alpha)", labels[11])
        self.assertIn("партия 2", labels[11])
        self.assertIn("парная встреча", labels[19])
        self.assertEqual(self.cursor.executemany.call_args.args[1],
                         [("Удар рукой по столу", 11, 7), ("Затяжка времени", 19, 7)])

    def test_cancel_blank_and_missing_reasons_abort_before_update(self):
        for answers in (None, {11: "Выброс мяча"}, {11: "Выброс мяча", 19: "   "},
                        {11: "Выброс мяча", 19: "Другая причина"}):
            with self.subTest(answers=answers), self.assertRaises(ValueError):
                importer.save_yellow_reasons(self.cursor, 7, "Match", Mock(return_value=answers))
        self.cursor.executemany.assert_not_called()

    def test_same_player_has_a_separate_reason_for_each_card_type(self):
        self.cursor.fetchall.return_value = [
            (11, "Player", "One", "Alpha", 2, None, "Y"),
            (12, "Player", "One", "Alpha", 3, None, "YR1"),
            (13, "Player", "One", "Alpha", None, 4, "YR2"),
        ]
        ask = Mock(return_value={11: "Выброс мяча", 12: "Затяжка времени", 13: "Удар рукой по столу"})
        importer.save_yellow_reasons(self.cursor, 7, "Match", ask)
        ask.assert_called_once()
        labels = ask.call_args.args[1]
        self.assertIn("Жёлтая с красной, первый раз", labels[12])
        self.assertIn("Жёлтая с красной, второй раз", labels[13])
        self.assertEqual(self.cursor.executemany.call_args.args[1], [
            ("Выброс мяча", 11, 7), ("Затяжка времени", 12, 7), ("Удар рукой по столу", 13, 7)
        ])

    def test_reason_list_and_console_selection(self):
        self.assertEqual(len(importer.YELLOW_CARD_REASONS), 22)
        self.assertEqual(len(set(importer.YELLOW_CARD_REASONS)), 22)
        with patch("builtins.print"), patch("builtins.input", side_effect=["0", "1", "22", ""]):
            labels = {11: "Player One", 19: "Player Two"}
            self.assertEqual(importer.console_card_reasons("Match", labels),
                             {11: "Бросок ракетки на стол", 19: "Разрушение мяча ногой"})
            self.assertIsNone(importer.console_card_reasons("Match", labels))

    def test_no_new_yellow_cards_no_prompt(self):
        self.cursor.fetchall.return_value = []
        ask = Mock()
        importer.save_yellow_reasons(self.cursor, 7, "Match", ask)
        ask.assert_not_called()
        self.cursor.executemany.assert_not_called()

    def doubles_marks(self, *cells, seen=None, sets=5):
        ws = Workbook().active
        ws["C40"], ws["C41"], ws["S40"], ws["S41"] = "A", "B", "X", "Y"
        scores = [(11, 5), (6, 11), (8, 11), (11, 2), (7, 4)] if sets == 5 else [(11, 5)] * sets
        for row, (left, right) in enumerate(scores, 39):
            ws[f"L{row}"], ws[f"N{row}"] = left, right
        for cell in cells:
            ws[cell] = "+"
        self.cursor.fetchone.return_value = (42,)
        self.cursor.fetchall.return_value = []
        with patch.object(importer, "get_player_id", side_effect=[1, 2, 3, 4]):
            _, _, pending = importer.import_doubles_game(
                self.cursor, ws, ws, 7, importer.MatchSides(10, 20, 2), seen or set(),
                team_names={10: "Beta", 20: "Alpha"}
            )
        return pending

    def test_set_rows_and_partner_ids_with_reversed_teams(self):
        pending = self.doubles_marks("J39", "P40", "I41", "Q42", "H43", "R43")
        self.assertEqual(pending["J39"].players, {1: "A", 2: "B"})
        self.assertEqual(pending["R43"].players, {3: "X", 4: "Y"})
        self.assertIn("Alpha", pending["J39"].label)
        self.assertIn("Beta", pending["R43"].label)
        self.assertIn("партия 5", pending["R43"].label)
        reason = "Затяжка времени"
        ask = Mock(return_value={cell: (pid, reason) for cell, pid in
                                 zip(pending, [2, 3, 2, 4, 1, 3])})
        self.assertEqual(importer.save_yellow_reasons(self.cursor, 7, "Match", ask, pending), 6)
        self.assertEqual(self.cursor.executemany.call_args.args[1], [
            (7, 42, 2, "Y", 1, reason), (7, 42, 3, "Y", 2, reason),
            (7, 42, 2, "YR1", 3, reason), (7, 42, 4, "YR1", 4, reason),
            (7, 42, 1, "YR2", 5, reason), (7, 42, 3, "YR2", 5, reason),
        ])

    def test_one_dialog_for_singles_and_both_partners_skips_carryover(self):
        pending = self.doubles_marks("J39", "J40", seen={(1, "Y")})
        self.cursor.fetchall.return_value = [(11, "Player", "A", "Alpha", 2, None, "Y")]
        ask = Mock(return_value={11: "Выброс мяча", "J39": (1, ""), "J40": (2, "Затяжка времени")})
        self.assertEqual(importer.save_yellow_reasons(self.cursor, 7, "Match", ask, pending), 1)
        ask.assert_called_once()
        self.assertEqual(set(ask.call_args.args[1]), {11, "J39", "J40"})
        self.assertEqual(self.cursor.executemany.call_args_list[0].args[1], [("Выброс мяча", 11, 7)])
        self.assertEqual(self.cursor.executemany.call_args_list[1].args[1],
                         [(7, 42, 2, "Y", 2, "Затяжка времени")])

    def test_invalid_doubles_selection_saves_no_cards(self):
        pending = self.doubles_marks("P39", "P42")
        reason = "Выброс мяча"
        for answers in (None, {}, {"P39": (1, reason)}, {"P39": (3, "")},
                        {"P39": (3, reason), "P42": (3, reason)}):
            with self.subTest(answers=answers), self.assertRaises(ValueError):
                importer.save_yellow_reasons(self.cursor, 7, "Match", Mock(return_value=answers), pending)
        self.cursor.executemany.assert_not_called()

    def test_cannot_assign_a_card_to_a_missing_set(self):
        with self.assertRaisesRegex(ValueError, "J42"):
            self.doubles_marks("J42", sets=3)
        self.cursor.execute.assert_not_called()

    def test_dialog_requires_bench_recipient_and_reason(self):
        dialog = app.ReasonsDialog.__new__(app.ReasonsDialog)
        dialog.bench, dialog.doubles, dialog.options = True, {}, None
        dialog.hint = Mock()
        dialog.player_boxes, dialog.entries = {0: Mock()}, {0: Mock()}
        dialog.player_boxes[0].get.return_value = " "
        dialog.entries[0].get.return_value = ""
        self.assertFalse(dialog.validate())
        dialog.player_boxes[0].get.return_value = " Coach "
        self.assertFalse(dialog.validate())
        dialog.entries[0].get.return_value = "Misconduct"
        self.assertTrue(dialog.validate())
        dialog.apply()
        self.assertEqual(dialog.result, {0: ("Coach", "Misconduct")})

    def test_dialog_requires_partner_and_preserves_selected_id(self):
        dialog = app.ReasonsDialog.__new__(app.ReasonsDialog)
        dialog.bench = False
        dialog.doubles = self.doubles_marks("J39", "J42")
        dialog.hint = Mock()
        dialog.entries = {cell: Mock() for cell in dialog.doubles}
        dialog.player_boxes = {cell: Mock() for cell in dialog.doubles}
        for box in dialog.player_boxes.values():
            box.current.return_value = -1
        for entry in dialog.entries.values():
            entry.get.return_value = "Выброс мяча"
        self.assertFalse(dialog.validate())
        for box in dialog.player_boxes.values():
            box.current.return_value = 1
        self.assertFalse(dialog.validate())
        dialog.player_boxes["J42"].current.return_value = 0
        self.assertTrue(dialog.validate())
        dialog.apply()
        self.assertEqual(dialog.result, {"J39": (2, "Выброс мяча"), "J42": (1, "Выброс мяча")})

    def test_console_doubles_asks_for_player_and_reason(self):
        pending = self.doubles_marks("J43")
        with patch("builtins.print"), patch("builtins.input", side_effect=["2", "1"]):
            self.assertEqual(importer.console_card_reasons("Match", pending),
                             {"J43": (2, importer.YELLOW_CARD_REASONS[0])})
