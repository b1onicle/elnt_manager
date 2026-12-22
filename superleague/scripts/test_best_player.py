import unittest
from unittest.mock import Mock, patch

import app_prot_generation as app
import best_player


class BestPlayerTest(unittest.TestCase):
    def test_top_ten_and_games_from_player_side(self):
        conn = Mock()
        players = [(f"P{i}", 5, 8, 15-i, 0, 0, 0, i) for i in range(1, 13)]
        players.append(("Excluded", 1, 8, 30, 0, 0, 0, 13))
        scores = [(11, 8), (2, 11), (8, 11), (9, 11)]
        conn.execute.side_effect = [players, [
            (1, 2, "A", "B", "finished", "finished", False, scores, [11, 1], ["P11", "P1"]),
            (2, 3, "C", "D", "wo", "wo", True, [], [1, 12], ["P1", "P12"]),
            (3, 1, "E", "F", "finished", "finished", False, scores,
             [11, 12, 2, 1], ["P11", "P12", "P2", "P1"]),
        ]]
        rows = best_player.top_ten(conn, 2026, 1)
        self.assertEqual([p.person_id for p in rows], list(range(1, 11)))
        self.assertEqual(rows[0].games, (
            (1, 2, "B — A", "P1", "3:1", "P11"),
            (2, 3, "C — D", "P1", "3:0 (WO)", "P12"),
            (3, 1, "F — E", "P1 / P2", "3:1", "P11 / P12"),
        ))
        self.assertEqual(rows[1].games[0][3], "P2 / P1")

    def test_losses_in_singles_doubles_and_walkovers(self):
        conn = Mock()
        scores = [(11, 8), (2, 11), (8, 11), (9, 11)]
        conn.execute.side_effect = [[("A", 3, 4, 0, 2, 0, 1, 1)], [
            (1, 1, "X", "Y", "finished", "finished", False, scores, [1, 2], ["A", "B"]),
            (1, 2, "Y", "X", "finished", "wo", True, [], [2, 1], ["B", "A"]),
            (2, 1, "Z", "Y", "finished", "finished", False, scores,
             [3, 1, 2, 4], ["C", "A", "B", "D"]),
        ]]
        player, = best_player.top_ten(conn, 2026, 1)
        self.assertEqual(player.games, (
            (1, 1, "X — Y", "A", "1:3", "B"),
            (1, 2, "X — Y", "A", "0:3 (WO)", "B"),
            (2, 1, "Z — Y", "A / C", "1:3", "B / D"),
        ))

    def test_click_opens_only_the_selected_player(self):
        rows = [best_player.Player(name, 5, 8, 3, 1, 0, 0) for name in ("A", "B")]
        with patch.object(best_player.tk, "Toplevel") as window, patch.object(best_player, "ttk") as widgets, \
                patch.object(best_player, "show_games") as show:
            best_player.show_table(Mock(), "Season", rows)
            table = widgets.Treeview.return_value
            click = dict(call.args for call in table.bind.call_args_list)["<ButtonRelease-1>"]
            table.identify_row.side_effect = ["", "1"]
            click(Mock(y=1))
            click(Mock(y=50))
            show.assert_called_once_with(window.return_value, rows[1])

    def test_table_counts_games_before_weighting_doubles(self):
        rows = [best_player.Player("A", 4, 8, 4, 1, 1, 0),
                best_player.Player("B", 4, 8, 3, 1, 4, 3),
                best_player.Player("C", 4, 8, 2, 2, 0, 0)]
        with patch.object(best_player.tk, "Toplevel"), patch.object(best_player, "ttk") as widgets:
            best_player.show_table(Mock(), "Season", rows)
        widgets.Label.assert_not_called()
        self.assertNotIn("team", widgets.Treeview.call_args.kwargs["columns"])
        table = widgets.Treeview.return_value
        table.heading.assert_any_call("singles_count", text="Личных игр")
        table.heading.assert_any_call("pairs_count", text="Парных игр")
        table.heading.assert_any_call("singles", text="Личные")
        table.heading.assert_any_call("pairs", text="Парные")
        values = [call.kwargs["values"][3:] for call in table.insert.call_args_list]
        self.assertEqual(values, [(5, "4/1", 1, "0.5/0", "3,5"),
                                  (4, "3/1", 7, "2/1.5", "2,5"),
                                  (4, "2/2", 0, "0/0", "0")])

    def test_team_walkover_counts_for_points_and_participation(self):
        conn = Mock()
        conn.execute.return_value = [
            ("Winner", 1, 2, 1, 0, 0, 0),
            ("Loser", 1, 2, 0, 1, 0, 0),
        ]
        rows = best_player.standings(conn, 2026, 1)
        query, _ = conn.execute.call_args.args
        self.assertIn("m.status IN ('finished', 'wo')", query)
        self.assertEqual([(p.points, p.eligible) for p in rows], [(1, True), (-1, True)])

    def test_points_and_eligibility(self):
        player = best_player.Player("Player", 4, 8, 4, 1, 2, 3)
        self.assertEqual(player.points, 2.5)
        self.assertTrue(player.eligible)
        self.assertFalse(best_player.Player("A", 4, 9, 5, 0, 3, 0).eligible)
        self.assertEqual(best_player.Player("A", 1, 1, 0, 1, 0, 1).points, -1.5)

    def test_ranking_includes_equal_leaders_and_excludes_low_participation(self):
        conn = Mock()
        conn.execute.return_value = [
            ("C", 4, 8, 1, 3, 0, 0),
            ("D", 3, 8, 6, 0, 3, 0),
            ("B", 4, 8, 2, 2, 2, 0),
            ("A", 5, 8, 3, 2, 1, 1),
        ]
        rows = best_player.standings(conn, 2026, 1)
        self.assertEqual(conn.execute.call_args.args[1], (2026, 1, 1))
        self.assertEqual([(n, p.name) for n, p in best_player.ranked_players(rows)],
                         [(1, "A"), (1, "B"), (3, "C"), (None, "D")])

    def test_no_eligible_players(self):
        player = best_player.Player("A", 1, 3, 1, 0, 0, 0)
        self.assertEqual(list(best_player.ranked_players([player])), [(None, player)])

    def test_empty_season_releases_buttons(self):
        window = Mock()
        with patch.object(app.messagebox, "showinfo") as info:
            app.SuperLeagueApp.show_best_player(window, 2027, [])
        info.assert_called_once()
        self.assertIn("2027", info.call_args.args[1])
        window.set_buttons_ready.assert_called_once()
