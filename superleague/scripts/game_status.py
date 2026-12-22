"""Scoring rules for individual and doubles games in a team match."""

SET_TARGETS = (11, 11, 11, 11, 7)
WINS_TO_WIN = 3
RETIREMENTS = {"injury": "Травма", "refusal": "Отказ продолжать игру"}
WO_REASONS = {"wo": "Неявка", **RETIREMENTS}
FORFEIT_STATUSES = frozenset(WO_REASONS) | {"dq"}


def awarded_sets(scores, first_won):
    """Return scoring copies of the played sets and award the remaining sets."""
    result = []
    wins = 0
    for first, second in scores:
        target = SET_TARGETS[len(result)]
        if max(first, second) < target:
            if first_won:
                first = target
            else:
                second = target
        result.append((first, second))
        if (first > second) == first_won:
            wins += 1

    while wins < WINS_TO_WIN:
        target = SET_TARGETS[len(result)]
        result.append((target, 0) if first_won else (0, target))
        wins += 1
    return result
