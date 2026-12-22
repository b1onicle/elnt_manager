"""Places of teams with equal points in one table of a tour (крутиловка).

Rules given by the league:
- two teams: the winner of their match is higher;
- three or more: the number of matches won against these teams only. Teams
  with the same number of wins are compared again among themselves by the
  same rules. If all of them have the same number of wins - the ratio of
  games (личные и парные встречи) won to lost in the matches between them;
  if equal - the same for sets, then for points. Teams still equal after
  that are left to the user.

`stats` holds, for every played pair of teams, a tuple per team:
(games won, games lost, sets won, sets lost, points won, points lost).
"""

from fractions import Fraction

GAMES, SETS, POINTS = 0, 2, 4
INFINITY = float("inf")


def ratio(won, lost):
    """won / lost; a team that lost nothing is above any finite ratio."""

    if lost == 0:
        return INFINITY if won else Fraction(0)

    return Fraction(won, lost)


def ratio_text(won, lost):
    value = ratio(won, lost)

    if value == INFINITY:
        return f"{won}:{lost} = ∞"

    return f"{won}:{lost} = {float(value):.3f}".replace(".", ",")


def totals(block, stats):
    """Sum of the stats of every team over the matches inside the block."""

    result = {team: [0] * 6 for team in block}

    for team in block:
        for other in block:
            if other != team:
                values = stats[frozenset((team, other))][team]
                result[team] = [a + b for a, b in zip(result[team], values)]

    return result


def match_wins(block, stats):
    """{team: matches won against the other teams of the block}."""

    return {
        team: sum(
            stats[frozenset((team, other))][team][GAMES]
            > stats[frozenset((team, other))][other][GAMES]
            for other in block if other != team
        )
        for team in block
    }


def resolve(block, stats, names):
    """Orders a block of teams with equal points.

    Returns (ranking, explanation, sums) where ranking is a list of groups
    in order from the best; a group of more than one team is still equal.
    sums contains only the won/lost pairs actually used for each team.
    """

    if len(block) == 2:

        a, b = block
        sa, sb = stats[frozenset(block)][a], stats[frozenset(block)][b]

        if sa[GAMES] == sb[GAMES]:
            return [list(block)], "личная встреча не определила победителя", {}

        winner, loser = (a, b) if sa[GAMES] > sb[GAMES] else (b, a)
        score = (
            f"{max(sa[GAMES], sb[GAMES])}:{min(sa[GAMES], sb[GAMES])}"
        )

        return (
            [[winner], [loser]],
            f"{names[winner]} выиграла личную встречу у {names[loser]} ({score})",
            {},
        )

    wins = match_wins(block, stats)

    if len(set(wins.values())) > 1:

        by_wins = sorted(block, key=wins.get, reverse=True)
        ranking = []
        sums = {}
        lines = ["личные победы: " + ", ".join(
            f"{names[team]} — {wins[team]}" for team in by_wins
        )]

        for value in sorted(set(wins.values()), reverse=True):

            group = [team for team in block if wins[team] == value]

            if len(group) == 1:
                ranking.append(group)
                continue

            # Equal wins: the same rules, now only between these teams.
            group_ranking, explanation, group_sums = resolve(group, stats, names)
            ranking.extend(group_ranking)
            sums.update(group_sums)
            lines.append(explanation)

        return ranking, "; ".join(lines), sums

    # Keep the same opponents for all ratios. Only unresolved teams advance.
    sums = totals(block, stats)
    used = {team: [] for team in block}
    ranking = [list(block)]
    for index in (GAMES, SETS, POINTS):
        next_ranking = []
        for group in ranking:
            if len(group) == 1:
                next_ranking.append(group)
                continue
            by_ratio = {}
            for team in group:
                pair = sums[team][index:index + 2]
                used[team].extend(pair)
                by_ratio.setdefault(ratio(*pair), []).append(team)
            for value in sorted(by_ratio, reverse=True):
                next_ranking.append(by_ratio[value])
        ranking = next_ranking
        if len(ranking) == len(block):
            break

    lines = ["личных побед поровну"]
    for group in ranking:
        for team in group:
            s = used[team]
            details = [
                f"{label} {ratio_text(s[i], s[i + 1])}"
                for label, i in zip(("встречи", "партии", "очки"), range(0, len(s), 2))
            ]
            lines.append(f"{names[team]}: " + ", ".join(details))

    return ranking, "; ".join(lines), used


def ratio_values(totals):
    """Display ratios in games, sets and points order. Rank with exact fractions."""
    values = []
    for index in range(0, len(totals), 2):
        value = ratio(totals[index], totals[index + 1])
        values.append("∞" if value == INFINITY else round(float(value), 3))
    return values
