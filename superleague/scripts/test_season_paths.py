import unittest
from io import BytesIO
from pathlib import Path
from unittest.mock import Mock, patch

from openpyxl import Workbook, load_workbook

import app_prot_generation as app
import enter_results
import import_protocols_to_db as importer
import tour_settings


class SeasonPathsTest(unittest.TestCase):
    def test_import_and_backup_follow_tour_start(self):
        for year in (2026, 2027):
            with self.subTest(year=year):
                settings = {
                    "start": f"30.12.{year}",
                    "end": f"03.01.{year + 1}",
                    "season_tour": 4,
                }
                folder = Path(f"Сезон {year}") / "Тур 4"
                output = Path(app.OUTPUT_DIR) / folder
                self.assertEqual(Path(app.tour_output_dir(settings)), output)
                data = Path(app.BASE_DIR) / "data" / f"Сезон {year}"
                self.assertEqual(Path(app.result_file(settings)), data / "result4.xlsx")
                self.assertEqual(Path(app.season_result_file(settings)), data / "result_total.xlsx")

                with patch.object(app, "ensure_result_file", return_value=("table", False)), \
                        patch.object(enter_results, "enter_results") as run:
                    app.SuperLeagueApp.run_results(Mock(), settings)
                    run.assert_called_once()
                    self.assertEqual(Path(run.call_args.args[2]), output)
                    self.assertEqual(run.call_args.kwargs["year"], year)
                    self.assertNotIn(str(data / "result_total.xlsx"), run.call_args.args)

                with patch.object(Path, "mkdir"), patch.object(Path, "rename", autospec=True) as move:
                    target = app.move_tour_to_backup(settings, 8)
                    move.assert_called_once_with(output / "R8", target)
                    self.assertEqual(target.parent, Path(app.BACKUP_DIR) / folder)

    def test_result_has_no_external_seeding_links(self):
        settings = dict(city="Test", season_tour=1, start="01.03.2027", end="05.03.2027")
        output = BytesIO()
        save = Workbook.save
        with patch.object(Workbook, "save", lambda book, path: save(book, output)):
            tour_settings.update_result_header(app.RESULT_TEMPLATE, settings)
        book = load_workbook(output)
        try:
            self.assertFalse(book._external_links)
            self.assertIn("2027", book["res"]["A2"].value)
        finally:
            book.close()

    def test_protocol_from_another_year_is_rejected_before_import(self):
        protocol = Path("Протокол A - B Суперлига 2026.xlsx")
        with self.assertRaisesRegex(ValueError, "2027"):
            importer.import_one_match(None, protocol, year=2027, season_tour=1)

    def test_invalid_date_does_not_silently_select_another_season(self):
        with self.assertRaises(ValueError):
            tour_settings.season_year({"start": "31.02.2027"})
