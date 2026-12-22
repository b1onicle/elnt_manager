import unittest
from io import BytesIO
from pathlib import Path
from unittest.mock import Mock, patch

import pandas as pd
from openpyxl import Workbook, load_workbook

import app_prot_generation as app
import export_results_from_db as export
import seeding


def teams():
    return [seeding.Team(i, f"Club {i}", f"T{i}", f"Club {i}", f"City {i}") for i in range(1, 13)]


class SeedingTest(unittest.TestCase):
    def test_export_identity_and_team_city(self):
        directory = [(i, f"Club {i}", f"T{i}", f"City {i}", f"club-{i}") for i in range(1, 13)]
        players = pd.DataFrame([
            {"Название": f"Old {i}", "Страница команды": f"https://example.org/club-{i}/",
             "Город": "Other city"} for i in range(1, 13)
        ])
        result = seeding.team_list(players, directory)
        self.assertEqual(result[0].name, "Club 1")
        self.assertEqual(result[0].export_name, "Old 1")
        self.assertEqual(result[0].city, "City 1")
        with self.assertRaises(ValueError):
            seeding.team_list(players.iloc[:-1], directory)

    def test_first_tour_filter_duplicates_top_three_and_weight(self):
        players = pd.DataFrame([
            [1, "Club 1", "A", "Да"], [1, "Club 1", "A", "Да"],
            [1, "Club 1", "B", "Да"], [1, "Club 1", "C", "Да"],
            [1, "Club 1", "D", "Да"], [1, "Club 1", "E", "Нет"],
            [2, "Club 1", "E", "Да"], [1, "Club 2", "F", "Да"],
            [1, "Club 2", "G", "Да"], [1, "Club 2", "H", "Да"],
            [1, "Club 3", "I", "Да"],
        ], columns=["Лига", "Название", "Фамилия", "Тур 1"])
        players["Имя"] = "Test"
        players["Дата рождения"] = None
        players["Тур 4"] = "Нет"
        values = dict(A=(50, 1), B=(40, 1), C=(30, 1), D=(5, 99), E=(99, 10),
                      F=(60, 2), G=(40, 2), H=(20, 2))

        def rating(name, *args):
            if name[0] in values:
                score, weight = values[name[0]]
                return {"rating": score, "weight": weight, "place": 1}

        with patch.object(app, "load_ranking"), patch.object(app, "load_ranking_aliases"), \
                patch.object(app, "find_rating", side_effect=rating):
            selected = app.load_players(lambda _: None, 1, players)
        ranked = seeding.rank_first_tour(teams()[:3], selected)
        self.assertEqual([(t.team_id, t.score, t.weight) for t in ranked],
                         [(2, 120, 6), (1, 120, 3), (3, 0, 0)])
        with self.assertRaisesRegex(ValueError, "Тур 2"):
            app.load_players(lambda _: None, 2, players)

    def test_manual_order_only_within_exact_ties(self):
        order = teams()[:3]
        order[0].ratings = (5, 0, 0)
        self.assertEqual(seeding.manual_order(order, {2: 3, 3: 2}), [order[0], order[2], order[1]])
        for invalid in ({}, {2: 1, 3: 3}, {2: 2, 3: 2}):
            with self.assertRaises(ValueError):
                seeding.manual_order(order, invalid)

    def test_only_adjacent_pairs_can_swap(self):
        order = teams()
        draw = seeding.groups(order, set())
        self.assertEqual([[t.team_id for t in group] for group in draw],
                         [[1, 4, 5, 8, 9, 12], [2, 3, 6, 7, 10, 11]])
        for i in range(6):
            changed = seeding.groups(order, {i})
            self.assertEqual({g[i].team_id for g in changed}, {2 * i + 1, 2 * i + 2})
            self.assertEqual(changed[0][i], draw[1][i])
            self.assertEqual(changed[1][i], draw[0][i])

    def test_conflicts_and_impossible_draw(self):
        order = teams()
        order[3].city = " CITY 1 "
        swaps = seeding.suggest_swaps(order, set())
        self.assertEqual(len(swaps), 1)
        self.assertFalse(any(seeding.conflicts(group) for group in seeding.groups(order, swaps)))
        order[5].city = "City 1"
        self.assertIsNone(seeding.suggest_swaps(order, set()))

    def test_city_restriction_only_applies_to_first_tour(self):
        order = teams()
        order[3].city = order[0].city
        book = load_workbook(app.RESULT_TEMPLATE)
        with self.assertRaisesRegex(ValueError, "Разведите"):
            seeding.write_draw(book, order, set(), tour=1)
        for tour in (2, 3, 4):
            with self.subTest(tour=tour):
                seeding.write_draw(book, order, {0}, tour=tour)
                for side, group in enumerate(seeding.groups(order, set()), 1):
                    rows = seeding.GROUP_ROWS[side]
                    self.assertEqual([book["res"][f"C{row}"].value for row in rows],
                                     [team.short_name for team in group])

    def test_seeding_controls_by_tour(self):
        order = teams()
        order[3].city = order[0].city
        for tour in (1, 2, 3, 4):
            with self.subTest(tour=tour), patch("seeding_dialog.ttk") as widgets, \
                    patch("seeding_dialog.simpledialog.Dialog.__init__", return_value=None):
                dialog = app.SeedingDialog(None, order, tour, {0} if tour > 1 else set())
                dialog.resizable = dialog.bind = Mock()
                dialog.body(None)
                dialog.buttonbox()
                buttons = [call.kwargs["text"] for call in widgets.Button.call_args_list]
                if tour == 1:
                    self.assertEqual(buttons.count("⇄"), 6)
                    dialog.save_button.configure.assert_called_with(state="disabled")
                else:
                    self.assertEqual(buttons, ["Отмена", "Сохранить посев"])
                    dialog.save_button.configure.assert_not_called()
                    dialog.apply()
                    self.assertEqual(dialog.result, set())

    def test_save_checks_all_rounds_before_writing(self):
        window = Mock()
        settings = {"season_tour": 4, "start": "23.12.2026"}
        output = BytesIO()
        save = Workbook.save
        with patch.object(app, "SeedingDialog") as dialog, \
                patch.object(app, "existing_tour_files", return_value=([], [])) as check, \
                patch.object(app, "ensure_result_file", return_value=(app.RESULT_TEMPLATE, True)), \
                patch.object(Path, "mkdir"), patch.object(Path, "exists", return_value=False), \
                patch.object(seeding, "write_seed_report") as report, \
                patch.object(Workbook, "save", lambda book, path: save(book, output)):
            dialog.return_value.result = {0}
            app.SuperLeagueApp.show_seeding(window, settings, teams(), {}, set())
            window.seeding_failed.assert_not_called()
            self.assertEqual(check.call_count, 8)
            self.assertEqual(load_workbook(output)["res"]["C7"].value, "T1")
            target = Path(app.OUTPUT_DIR) / "Сезон 2026" / "Тур 4" / "seed.xlsx"
            report.assert_called_once_with(target, teams(), 2026, 4)
            check.return_value = (["file"], ["protocol"])
            app.SuperLeagueApp.show_seeding(window, settings, teams(), {}, set())
            window.seeding_failed.assert_called_once()
            report.assert_called_once()

    def test_seed_report_uses_manual_order_and_keeps_zero_ratings(self):
        order = teams()
        for team in order:
            team.ratings = (0, 0, 0)
        order[0], order[1] = order[1], order[0]
        buf = BytesIO()
        seeding.write_seed_report(buf, order, 2026, 1)
        sheet = load_workbook(buf)["Посев"]
        rows = list(sheet.values)[2:]
        self.assertEqual([r[0] for r in rows], list(range(1, 13)))
        self.assertEqual(rows[0], (1, "Club 2", "City 2", None, 0, 0))

    def test_seed_report_ratings_do_not_change_previous_order(self):
        order = teams()[::-1]
        for place, team in enumerate(order, 1):
            team.previous_place = place
        players = pd.DataFrame([
            ["Club 12", 25, 3], ["Club 11", 60, 5], ["Club 11", 50, 9],
            ["Club 11", 40, 4], ["Club 11", 30, 100],
        ], columns=["Название", "Рейтинг", "Вес"])
        seeding.calculate_ratings(order, players)
        buf = BytesIO()
        seeding.write_seed_report(buf, order, 2027, 2)
        sheet = load_workbook(buf)["Посев"]
        rows = list(sheet.values)[2:]
        self.assertEqual(rows[0], (1, "Club 12", "City 12", 1, 25, 3))
        self.assertEqual(rows[1], (2, "Club 11", "City 11", 2, 150, 18))
        self.assertEqual(rows[2], (3, "Club 10", "City 10", 3, None, None))

    def test_round_trip_and_next_tour_without_cached_formulas(self):
        order = teams()
        book = load_workbook(app.RESULT_TEMPLATE)
        seeding.write_draw(book, order, {0})
        sheet = book["res"]
        self.assertEqual((sheet["C7"].value, sheet["C8"].value), ("T2", "City 2"))
        self.assertEqual(sheet["C22"].value, "T1")
        self.assertEqual(len(export.get_team_positions(sheet)), 12)
        self.assertEqual(seeding.match_slots(book, False)[0][1].team_id, 2)
        for rows in seeding.GROUP_ROWS.values():
            for index, row in enumerate(rows):
                sheet.cell(row, export.PLACE_COLUMN).value = 6 - index
        for row, place in zip(seeding.FINAL_ROWS, [6, 5, 4, 3, 2, 1, 12, 11, 10, 9, 8, 7]):
            sheet.cell(row, export.PLACE_COLUMN).value = place
        with self.assertRaises(ValueError):
            seeding.write_draw(book, order, set())
        buf = BytesIO()
        book.save(buf)
        book.close()
        saved = load_workbook(buf)
        self.assertFalse(saved._external_links)
        self.assertEqual(seeding.saved_choices(saved, order)[1], {0})
        self.assertEqual(seeding.match_slots(saved, True)[0][1].team_id, 12)
        with patch.object(seeding, "load_workbook", return_value=saved):
            ranked = seeding.previous_order(teams(), app.RESULT_TEMPLATE)
        self.assertEqual([t.team_id for t in ranked], [7, 10, 11, 8, 9, 12, 1, 3, 6, 2, 4, 5])

    def test_legacy_results_and_incomplete_places(self):
        book = Workbook()
        book.active.title = "res"
        ws = book["res"]
        ws["X6"] = "М"
        for i, row in enumerate(seeding.FINAL_ROWS, 1):
            ws[f"C{row}"] = f"T{i}"
            ws[f"X{row}"] = i
        with patch.object(seeding, "load_workbook", return_value=book):
            order = seeding.previous_order(teams(), app.RESULT_TEMPLATE)
            self.assertEqual([(t.team_id, t.previous_place) for t in order],
                             [(i, i) for i in range(1, 13)])
            ws["X62"] = 11
            with self.assertRaisesRegex(ValueError, "X62"):
                seeding.previous_order(teams(), app.RESULT_TEMPLATE)
