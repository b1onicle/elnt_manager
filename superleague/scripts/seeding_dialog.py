"""Manual ordering of exact ties and paired exchanges between groups."""

from tkinter import messagebox, simpledialog, ttk

import seeding


class EqualSeedsDialog(simpledialog.Dialog):
    def __init__(self, parent, order, saved):
        self.order = order
        self.saved = saved
        self.entries = {}
        super().__init__(parent, "Равные показатели посева")

    def body(self, master):
        ttk.Label(master, text="Суммы Rж и N равны. Впишите разные номера посева для этих команд.").grid(
            row=0, columnspan=5, padx=10, pady=10
        )
        for i, title in enumerate(("Команда", "Rж", "N", "Места", "Посев")):
            ttk.Label(master, text=title).grid(row=1, column=i, padx=8, pady=4)
        allowed = seeding.equal_seeds(self.order)
        for team in self.order:
            if team.team_id not in allowed:
                continue
            row = len(self.entries) + 2
            places = allowed[team.team_id]
            for i, text in enumerate((team.short_name, team.score, team.weight, f"{places.start}–{places.stop - 1}")):
                ttk.Label(master, text=text).grid(row=row, column=i, padx=8, pady=3, sticky="w")
            entry = ttk.Entry(master, width=5)
            entry.grid(row=row, column=4, padx=8, pady=3)
            if self.saved.get(team.team_id) in places:
                entry.insert(0, self.saved[team.team_id])
            self.entries[team.team_id] = entry
        return next(iter(self.entries.values()))

    def buttonbox(self):
        buttons = ttk.Frame(self, padding=10)
        buttons.pack(fill="x")
        ttk.Button(buttons, text="Отмена", command=self.cancel).pack(side="right")
        ttk.Button(buttons, text="К группам", command=self.ok).pack(side="right", padx=8)
        self.bind("<Return>", self.ok)
        self.bind("<Escape>", self.cancel)

    def validate(self):
        values = {team_id: entry.get().strip() for team_id, entry in self.entries.items()}
        try:
            self.result = seeding.manual_order(
                self.order, {k: int(v) for k, v in values.items() if v.isdecimal()}
            )
            return True
        except ValueError as error:
            messagebox.showwarning("Проверьте номера", str(error), parent=self)
            return False


class SeedingDialog(simpledialog.Dialog):
    def __init__(self, parent, order, tour, swaps):
        self.order = order
        self.swaps = set(swaps) if tour == 1 else set()
        self.labels = {}
        self.tour = tour
        super().__init__(parent, f"Посев команд — тур {tour}")

    def body(self, master):
        self.resizable(False, False)
        frame = ttk.Frame(master, padding=(12, 8))
        frame.pack()
        for side in (0, 1):
            ttk.Label(frame, text=f"Группа № {side + 1}", font=("Arial", 11, "bold")).grid(
                row=2, column=2 * side, sticky="w", pady=4
            )
            for i in range(6):
                label = ttk.Label(frame, width=39, anchor="w", padding=(4, 5))
                label.grid(row=i + 3, column=2 * side, sticky="ew")
                self.labels[side, i] = label
        if self.tour != 1:
            frame.columnconfigure(1, minsize=24)
            return
        for i in range(6):
            ttk.Button(frame, text="⇄", width=5, command=lambda i=i: self.exchange(i)).grid(
                row=i + 3, column=1, padx=10
            )
        self.status = ttk.Label(frame, wraplength=620)
        self.status.grid(row=9, columnspan=3, pady=(10, 0), sticky="w")

    def buttonbox(self):
        buttons = ttk.Frame(self, padding=(16, 4, 16, 14))
        buttons.pack(fill="x")
        if self.tour == 1:
            ttk.Button(buttons, text="Развести автоматически", command=self.auto).pack(side="left")
            ttk.Button(buttons, text="Исходные группы", command=self.reset).pack(side="left", padx=8)
        ttk.Button(buttons, text="Отмена", command=self.cancel).pack(side="right")
        self.save_button = ttk.Button(buttons, text="Сохранить посев", command=self.ok)
        self.save_button.pack(side="right", padx=8)
        self.bind("<Escape>", self.cancel)
        self.refresh()

    def exchange(self, index):
        self.swaps.symmetric_difference_update({index})
        self.refresh()

    def reset(self):
        self.swaps.clear()
        self.refresh()

    def auto(self):
        proposed = seeding.suggest_swaps(self.order, self.swaps)
        if proposed is None:
            self.status.configure(text="Допустимыми обменами развести все города невозможно. Проверьте города команд в БД.")
            return
        self.swaps = proposed
        self.refresh()

    def refresh(self):
        issues = []
        for side, group in enumerate(seeding.groups(self.order, self.swaps)):
            repeated = seeding.conflicts(group) if self.tour == 1 else set()
            cities = set()
            for index, team in enumerate(group):
                conflict = seeding.key(team.city) in repeated
                if conflict:
                    cities.add(team.city)
                detail = team.city
                if self.tour == 1:
                    detail += f"   Rж {team.score}   N {team.weight}"
                self.labels[side, index].configure(
                    text=f"{self.order.index(team) + 1}.  {team.short_name}\n{detail}",
                    foreground="#a62717" if conflict else "#183249"
                )
            if cities:
                issues.append(f"Группа {side + 1} — {', '.join(sorted(cities))}")
        if self.tour != 1:
            return
        self.status.configure(
            text="Повторяются города. " + ". ".join(issues) if issues else "Команды одного города в разных группах.",
            foreground="#a62717" if issues else "#116441"
        )
        self.save_button.configure(state="disabled" if issues else "normal")

    def apply(self):
        self.result = self.swaps
