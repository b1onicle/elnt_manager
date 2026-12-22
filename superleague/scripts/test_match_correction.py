from pathlib import Path
import unittest
from unittest.mock import MagicMock, Mock, patch

from openpyxl import Workbook

import app_prot_generation as app
import enter_results
import import_protocols_to_db as importer


class MatchCorrectionTest(unittest.TestCase):
    def setUp(self):
        self.conn = MagicMock()
        self.cursor = self.conn.cursor.return_value.__enter__.return_value
        self.existing = (88, 1, 2, 2026, 1, 3, "finished")
        self.application = Workbook()
        self.application.active.title = "app"
        sheet = self.application.active
        sheet["C8"], sheet["M8"], sheet["D17"], sheet["O4"] = "A", "B", 1, 88
        self.protocol = Workbook()
        self.protocol.active.title = "prot"
        self.ws = self.protocol.active
        self.ws["U2"] = 88
        for index, start in enumerate(importer.SET_START_ROWS[:3]):
            self.ws[f"C{start+1}"] = f"First {index}"
            self.ws[f"S{start+1}"] = f"Second {index}"
            for row in range(start, start + 3):
                self.ws[f"L{row}"], self.ws[f"N{row}"] = 11, 7
        self.path = Path("R3/Протокол A - B Суперлига 2026.xlsx")
        self.save = Mock()

    def run_import(self, reason="Score correction", closed=False, **options):
        self.cursor.fetchone.side_effect = [self.existing, (True,), (closed,), (11,), (12,), (13,)]
        with patch.object(importer, "find_application_for_protocol", return_value=Path("app.xlsx")), \
                patch.object(importer, "load_workbook", side_effect=[self.application, self.protocol, self.protocol]), \
                patch.object(importer, "get_team_id", side_effect=[1, 2]), \
                patch.object(importer, "get_player_id", side_effect=range(1, 9)), \
                patch.object(importer, "save_workbooks_with_id", self.save):
            return importer.import_one_match(self.conn, self.path, year=2026, season_tour=1,
                                             round_number=3, correction_reason=reason, **options)

    def replacements(self):
        return [c.args[1] for c in self.cursor.execute.call_args_list if "begin_match_correction" in c.args[0]]

    def test_replace_one_preserves_id_and_reimports_games(self):
        result = self.run_import()
        self.assertEqual((result["match_id"], result["games"], result["sets"]), (88, 3, 9))
        self.assertEqual(self.replacements(), [(88, 2026, 1, 3, 1, 2, "Score correction")])
        self.save.assert_called_once()

    def test_bench_card_replacement(self):
        self.ws["B47"] = "+"
        self.ws["X47"] = 2
        result = self.run_import(ask_bench_cards=lambda name, labels: {
            k: ("Coach", "Misconduct") for k in labels})
        self.assertEqual(result["cards"], 3)
        updates = [c.args[1] for c in self.cursor.execute.call_args_list
                   if "SET bench_red_cards" in c.args[0]]
        self.assertEqual(len(updates), 1)
        cards, match_id = updates[0]
        self.assertEqual(match_id, 88)
        self.assertEqual([c["team_id"] for c in cards.obj], [1, 2, 2])
        self.assertEqual(cards.obj[0]["recipient"], "Coach")

    def test_missing_bench_column_never_discards_a_card(self):
        def execute(sql, *args):
            if "SET bench_red_cards" in sql:
                raise importer.psycopg.errors.UndefinedColumn()
        self.cursor.execute.side_effect = execute
        self.assertEqual(self.run_import()["status"], "imported")
        self.ws["X47"] = "+"
        with self.assertRaisesRegex(ValueError, "обновите схему"):
            self.run_import(ask_bench_cards=lambda *args: {0: ("Coach", "Misconduct")})
        self.save.assert_called_once()

    def test_bench_cancel(self):
        self.ws["X47"] = "+"
        with self.assertRaisesRegex(ValueError, "отменён"):
            self.run_import(ask_bench_cards=lambda *args: None)
        self.save.assert_not_called()

    def test_racket_control_never_creates_bench_cards(self):
        for start in importer.GAME_START_ROWS:
            self.ws[f"C{start + 4}"] = "+"
            self.ws[f"W{start + 4}"] = "RC"
        ask = Mock()
        self.assertEqual(self.run_import(ask_bench_cards=ask)["cards"], 0)
        ask.assert_not_called()

    def test_bench_is_independent_of_dq_and_respects_side_order(self):
        self.ws["A14"] = self.ws["Y43"] = "+"
        self.ws["B47"], self.ws["X47"] = "++", "+"
        cards = importer.collect_bench_cards(
            self.ws, importer.MatchSides(1, 2, 2), {1: "A", 2: "B"}, "Match",
            lambda name, labels: {k: ("Coach", "Misconduct") for k in labels})
        self.assertEqual([c["team_id"] for c in cards], [2, 2, 1])

    def test_normal_import_still_skips(self):
        self.assertEqual(self.run_import(None)["status"], "skipped")
        self.assertFalse(self.replacements())

    def test_wrong_identity_and_closed_tour_block_replacement(self):
        for record in [None, (88, 2, 1, 2026, 1, 3, "finished"),
                       (88, 1, 2, 2026, 1, 4, "finished"), (88, 1, 2, 2025, 1, 3, "finished"),
                       (88, 1, 2, 2026, 2, 3, "finished"), self.existing]:
            self.existing = record
            with self.assertRaises(ValueError):
                self.run_import(closed=True)
        self.assertFalse(self.replacements())
        self.save.assert_not_called()

    def test_missing_and_different_ids_are_rejected(self):
        for value in [None, 89]:
            self.ws["U2"] = value
            with self.assertRaises(ValueError):
                self.run_import()
        self.assertFalse(self.replacements())

    def test_empty_or_cancelled_protocol_exits_transaction_with_error(self):
        self.ws["J10"] = "+"
        self.cursor.fetchall.return_value = [(1, "First", "A", "Alpha", 1, None, "Y")]
        with self.assertRaisesRegex(ValueError, "отменён"):
            self.run_import(ask_card_reasons=Mock(return_value=None))
        self.assertIs(self.conn.transaction.return_value.__exit__.call_args.args[0], ValueError)
        for row in self.ws.iter_rows(min_row=10):
            for cell in row:
                cell.value = None
        with self.assertRaisesRegex(ValueError, "Пустой"):
            self.run_import()
        self.save.assert_not_called()

    def test_previously_awarded_sets_must_match_the_marked_side(self):
        self.ws["Y11"] = "+"
        with self.assertRaises(ValueError):
            importer.check_protocol(self.ws)
        self.assertFalse(importer.check_protocol(self.ws, correcting=True))
        self.ws["A11"], self.ws["Y11"] = "+", None
        with self.assertRaises(ValueError):
            importer.check_protocol(self.ws, correcting=True)

    def test_other_tour_path_and_cancel_do_not_connect(self):
        with patch.object(enter_results.psycopg, "connect") as connect:
            with self.assertRaises(ValueError):
                enter_results.correct_match(self.path, "unrelated", "result", "backup", 2026, 1, "test", Mock())
            connect.assert_not_called()
        view = Mock(is_generating=False, settings_ready=True)
        settings = dict(start="01.01.2026", season_tour=1)
        with patch.object(app, "load_tour_settings", return_value=settings), \
                patch.object(app, "tour_output_dir", return_value="."), \
                patch.object(app.filedialog, "askopenfilename", return_value=str(self.path)), \
                patch.object(app.simpledialog, "askstring", return_value="Test"), \
                patch.object(app.messagebox, "askyesno", return_value=False), \
                patch.object(app.threading, "Thread") as thread:
            app.SuperLeagueApp.start_correction(view)
            thread.assert_not_called()
