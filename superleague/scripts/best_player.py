"""Individual season standings based on awarded singles and doubles results."""

from dataclasses import dataclass, replace
import tkinter as tk
from tkinter import font, ttk
from game_status import FORFEIT_STATUSES, RETIREMENTS, awarded_sets


@dataclass(frozen=True)
class Player:
    name: str
    played: int
    team_matches: int
    wins: int
    losses: int
    pair_wins: int
    pair_losses: int
    person_id: int = 0
    games: tuple = ()

    @property
    def points(self):
        return self.wins - self.losses + (self.pair_wins - self.pair_losses) / 2

    @property
    def eligible(self):
        return self.team_matches > 0 and 2 * self.played >= self.team_matches


def standings(conn, year, league_id):
    """Count a team match once for participation, even with three appearances."""
    rows = conn.execute("""
        WITH season AS (
            SELECT m.id, m.team_1_id, m.team_2_id
            FROM matches m
            JOIN teams a ON a.id = m.team_1_id
            JOIN teams b ON b.id = m.team_2_id
            WHERE m.year = %s AND m.status IN ('finished', 'wo')
              AND a.league_id = %s AND b.league_id = %s
        ), totals AS (
            SELECT side.team_id, count(*) AS matches
            FROM season s
            CROSS JOIN LATERAL (VALUES (s.team_1_id), (s.team_2_id)) side(team_id)
            GROUP BY side.team_id
        ), appearances AS (
            SELECT g.match_id, player.id AS player_id, false AS paired,
                   player.id = g.winner_id AS won
            FROM games g
            JOIN season s ON s.id = g.match_id
            CROSS JOIN LATERAL (VALUES (g.player_1_id), (g.player_2_id)) player(id)
            WHERE g.winner_id IS NOT NULL
            UNION ALL
            SELECT d.match_id, player.id, true, player.side = d.winner_pair
            FROM doubles_games d
            JOIN season s ON s.id = d.match_id
            CROSS JOIN LATERAL (VALUES
                (d.pair_1_player_1_id, 1), (d.pair_1_player_2_id, 1),
                (d.pair_2_player_1_id, 2), (d.pair_2_player_2_id, 2)
            ) player(id, side)
            WHERE d.winner_pair IS NOT NULL
        )
        SELECT concat_ws(' ', pe.last_name, pe.first_name),
               -- A transfer must not double the season participation threshold.
               count(DISTINCT a.match_id), max(totals.matches),
               count(*) FILTER (WHERE NOT paired AND won),
               count(*) FILTER (WHERE NOT paired AND NOT won),
               count(*) FILTER (WHERE paired AND won),
               count(*) FILTER (WHERE paired AND NOT won), pe.id
        FROM appearances a
        JOIN players p ON p.id = a.player_id
        JOIN people pe ON pe.id = p.people_id
        JOIN totals ON totals.team_id = p.team_id
        GROUP BY pe.id, pe.last_name, pe.first_name
        ORDER BY pe.id
    """, (year, league_id, league_id))
    return sorted((Player(*row) for row in rows),
                  key=lambda p: (not p.eligible, -p.points, p.name.casefold()))


def top_ten(conn, year, league_id):
    """Fetch the leaders and their games before the background connection closes."""
    leaders = [p for p in standings(conn, year, league_id) if p.eligible][:10]
    if not leaders:
        return []
    history = {p.person_id: [] for p in leaders}
    rows = conn.execute("""
        WITH contests AS (
            SELECT g.match_id, g.id, false AS paired, g.status,
                   g.winner_id = g.player_1_id AS first_won,
                   ARRAY[g.player_1_id, g.player_2_id] AS ids,
                   ARRAY(SELECT ARRAY[s.player_1_score, s.player_2_score]
                         FROM sets s WHERE s.game_id=g.id ORDER BY s.set_number) AS scores
            FROM games g WHERE g.winner_id IS NOT NULL
            UNION ALL
            SELECT d.match_id, d.id, true, d.status, d.winner_pair=1,
                   ARRAY[d.pair_1_player_1_id, d.pair_1_player_2_id,
                         d.pair_2_player_1_id, d.pair_2_player_2_id],
                   ARRAY(SELECT ARRAY[s.pair_1_score, s.pair_2_score]
                         FROM doubles_sets s WHERE s.doubles_game_id=d.id ORDER BY s.set_number)
            FROM doubles_games d WHERE d.winner_pair IS NOT NULL
        )
        SELECT m.season_tour, m.round, coalesce(nullif(a.pseudonym,''),a.name),
               coalesce(nullif(b.pseudonym,''),b.name), m.status, c.status,
               c.first_won, c.scores, lineup.people, lineup.names
        FROM contests c
        JOIN matches m ON m.id=c.match_id
        JOIN teams a ON a.id=m.team_1_id
        JOIN teams b ON b.id=m.team_2_id
        CROSS JOIN LATERAL (
            SELECT array_agg(pe.id ORDER BY slot) AS people,
                   array_agg(concat_ws(' ',trim(pe.last_name),trim(pe.first_name))
                             ORDER BY slot) AS names
            FROM unnest(c.ids) WITH ORDINALITY AS line(pid, slot)
            JOIN players p ON p.id=line.pid
            JOIN people pe ON pe.id=p.people_id
        ) lineup
        WHERE m.year=%s AND m.status IN ('finished','wo')
          AND a.league_id=%s AND b.league_id=%s AND lineup.people && %s::bigint[]
        ORDER BY m.season_tour, m.round, m.id, c.paired, c.id
    """, (year, league_id, league_id, list(history)))
    for tour, rnd, left, right, match_status, status, first, scores, ids, names in rows:
        if status in FORFEIT_STATUSES or match_status == "wo":
            scores = awarded_sets(scores, first)
        sets_left = sum(a > b for a, b in scores)
        sets_right = len(scores) - sets_left
        mark = "WO" if match_status == "wo" else {**RETIREMENTS, "wo": "WO", "dq": "DQ"}.get(status)
        size = len(ids) // 2
        for index, person in enumerate(ids):
            if person not in history:
                continue
            if index < size:
                team, opponent = left, right
                own, other = names[:size], names[size:]
                score = f"{sets_left}:{sets_right}"
            else:
                team, opponent = right, left
                own, other = names[size:], names[:size]
                score = f"{sets_right}:{sets_left}"
            if mark:
                score += f" ({mark})"
            if index % size:
                own = own[::-1]
            history[person].append((tour, rnd, f"{team} — {opponent}",
                                    " / ".join(own), score, " / ".join(other)))
    return [replace(p, games=tuple(history[p.person_id])) for p in leaders]


def ranked_players(rows):
    """Equal scores share the same place. Ineligible players have no place."""
    last_score = place = None
    for index, player in enumerate(rows, 1):
        if player.eligible and player.points != last_score:
            place = index
            last_score = player.points
        yield place if player.eligible else None, player


def show_games(parent, player):
    window = tk.Toplevel(parent)
    window.title(f"Все встречи — {player.name}")
    window.transient(parent)
    window.bind("<Escape>", lambda event: window.destroy())
    if not player.games:
        ttk.Label(window, text="Нет встреч в этом сезоне.", padding=16).pack()
        return
    frame = ttk.Frame(window, padding=12)
    frame.pack(fill="both", expand=True)
    frame.columnconfigure(0, weight=1)
    frame.rowconfigure(0, weight=1)
    columns = [("tour", "Тур", 48), ("round", "Раунд", 62), ("match", "Матч", 260),
               ("player", "Игрок", 190), ("score", "Счёт", 85), ("opponent", "Соперник", 190)]
    table = ttk.Treeview(frame, columns=[c[0] for c in columns], show="headings",
                         height=min(15, len(player.games)))
    face = font.Font(font=ttk.Style(window).lookup("Treeview", "font") or "TkDefaultFont")
    for i, (key, label, width) in enumerate(columns):
        width = max(width, max(face.measure(str(row[i])) for row in player.games) + 24)
        table.heading(key, text=label)
        table.column(key, width=width, minwidth=width, anchor="center" if i in (0, 1, 4) else "w")
    for row in player.games:
        table.insert("", "end", values=row)
    vertical = ttk.Scrollbar(frame, command=table.yview)
    horizontal = ttk.Scrollbar(frame, orient="horizontal", command=table.xview)
    table.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
    table.grid(row=0, column=0, sticky="nsew")
    vertical.grid(row=0, column=1, sticky="ns")
    horizontal.grid(row=1, column=0, sticky="ew")
    ttk.Button(frame, text="Закрыть", command=window.destroy).grid(row=2, column=0, sticky="e", pady=(8, 0))
    window.update_idletasks()
    window.geometry(f"{min(window.winfo_reqwidth(), window.winfo_screenwidth() - 70)}x"
                    f"{min(window.winfo_reqheight(), window.winfo_screenheight() - 110)}")


def show_table(parent, title, rows):
    window = tk.Toplevel(parent)
    window.title(title)
    window.transient(parent)
    window.minsize(720, 320)
    window.bind("<Escape>", lambda event: window.destroy())
    frame = ttk.Frame(window, padding=14)
    frame.pack(fill="both", expand=True)
    grid = ttk.Frame(frame)
    grid.pack(fill="both", expand=True)
    columns = [
        ("place", "Место", 62), ("name", "Игрок", 240),
        ("played", "Матчи", 78),
        ("singles_count", "Личных игр", 110), ("singles", "Личные", 86),
        ("pairs_count", "Парных игр", 110), ("pairs", "Парные", 86),
        ("points", "Баллы", 75),
    ]
    table = ttk.Treeview(grid, columns=[key for key, _, _ in columns], show="headings",
                         height=len(rows), selectmode="browse")
    for key, label, width in columns:
        text = key == "name"
        table.heading(key, text=label)
        table.column(key, width=width, anchor="w" if text else "center", stretch=text)
    scroll = ttk.Scrollbar(grid, orient="vertical", command=table.yview)
    table.configure(yscrollcommand=scroll.set)
    scroll.pack(side="right", fill="y")
    table.pack(side="left", fill="both", expand=True)
    table.tag_configure("leader", background="#DBF2E7", foreground="#164F39")
    for index, (place, p) in enumerate(ranked_players(rows)):
        tag = "leader" if place == 1 else "ranked"
        table.insert("", "end", iid=str(index), tags=(tag,), values=(
            place or "—", p.name, f"{p.played}/{p.team_matches}",
            p.wins + p.losses, f"{p.wins}/{p.losses}",
            p.pair_wins + p.pair_losses, f"{p.pair_wins / 2:g}/{p.pair_losses / 2:g}",
            f"{p.points:g}".replace(".", ",")
        ))
    def open_player(event):
        item = table.identify_row(event.y) if event.keysym != "Return" else table.focus()
        if item:
            show_games(window, rows[int(item)])

    table.bind("<ButtonRelease-1>", open_player)
    table.bind("<Return>", open_player)
    table.bind("<Motion>", lambda e: table.configure(cursor="hand2" if table.identify_row(e.y) else ""))
    ttk.Button(frame, text="Закрыть", command=window.destroy).pack(anchor="e", pady=(8, 0))
