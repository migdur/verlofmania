#!/usr/bin/python3
"""
Verlofmania GUI - Dezelfde verlofplanner als verlofmania, in een venster in plaats van de terminal.
Leest dezelfde profiel-Excels (~/.config/verlofmania/profielen) en plannen, dus je plan is in beide hetzelfde;
Synchroniseren (ook bij het starten en na elke wijziging) houdt ze via rclone gelijk met de Google Drive-map van de app.
Bestemming (feestdagen daar) en Agenda inlezen (Google Agenda) blijven op deze computer.
"""
import subprocess
import sys
import threading
import tkinter as tk
from datetime import date, datetime, timedelta
from pathlib import Path
from tkinter import filedialog, font, messagebox, ttk

sys.path.insert(0, str(Path(__file__).resolve().parent))
import extern  # noqa: E402
from verlofplan import (DRIVE, EDITS, MONTHS, PROFILES, SORTS, STATUSES, STRATEGIES, WEEKDAYS, Window,  # noqa: E402
                        adjust_in_plan, day, export_ics, import_profile, open_excel, plan_together, profiles, read_plan,
                        read_profile, request_text, sort_rows, strategy, sync, today, together, together_ratio, write_plan)

FREE, IMPOSED, WEEKEND, PLAN, SELECTED = "#2e9e4f", "#e8892b", "#d0d0d0", "#1f5fbf", "#ffd700"
CELL, ROW = 40, 30
FONT, SIZE = "Noto Sans", 13


def fade(color: str) -> str:
    """De kleur voor 65% naar wit: voorbije dagen"""
    r, g, b = (int(color[i:i + 2], 16) for i in (1, 3, 5))
    return "#%02x%02x%02x" % tuple(round(v + (255 - v) * 0.65) for v in (r, g, b))


class VerlofGui(tk.Tk):
    def __init__(self):
        super().__init__()
        for name in ("TkDefaultFont", "TkTextFont", "TkHeadingFont", "TkMenuFont"):
            font.nametofont(name).configure(family=FONT, size=SIZE)
        ttk.Style(self).configure("Treeview", rowheight=int(SIZE * 2.6))
        self.title("Verlofmania – verlof optimaliseren")
        self.geometry("1900x1250")
        self.plan, self.states, self.rows, self.kind, self.cache = [], {}, [], "bridges", {}
        self.adjusted = set()  # periodes die in de app met + dag / - dag zijn aangepast
        self.profile, self.year, self.found = None, None, []

        left = ttk.Frame(self, padding=8)
        left.pack(side="left", fill="y")
        ttk.Label(left, text="Profiel", font=(FONT, SIZE + 1, "bold")).pack(anchor="w")
        self.profiles = ttk.Combobox(left, state="readonly", font=(FONT, SIZE))
        self.profiles.pack(fill="x", pady=(0, 12))
        self.profiles.bind("<<ComboboxSelected>>", lambda e: self.pick(self.found[self.profiles.current()]))
        ttk.Label(left, text="Strategie", font=(FONT, SIZE + 1, "bold")).pack(anchor="w")
        self.strategies = tk.Listbox(left, width=30, height=len(STRATEGIES), exportselection=False, font=(FONT, SIZE))
        for _, title, _ in STRATEGIES:
            self.strategies.insert("end", title)
        self.strategies.pack(anchor="w")
        self.strategies.bind("<<ListboxSelect>>", lambda e: self.show(STRATEGIES[self.strategies.curselection()[0]][0]))
        sorting = ttk.Frame(left)
        sorting.pack(fill="x", pady=(6, 0))
        ttk.Label(sorting, text="Sorteren").pack(side="left")
        self.sort = ""  # zie SORTS; "" = de volgorde van de strategie
        self.partner, self.costs = None, {}  # Samen vrij: (Excel, Year) van het andere profiel met hetzelfde jaar; periode -> verlofdagen
        self.holidays, self.events, self.countries = [], [], []  # bestemming, agenda (extern.py), landenlijst
        self.sorts = ttk.Combobox(sorting, state="readonly", values=[t for _, t in SORTS], font=(FONT, SIZE), width=16)
        self.sorts.current(0)
        self.sorts.pack(side="left", padx=(8, 0), fill="x", expand=True)
        self.sorts.bind("<<ComboboxSelected>>", lambda e: self.set_sort(SORTS[self.sorts.current()][0]))
        place = ttk.Frame(left)
        place.pack(fill="x", pady=(6, 0))
        ttk.Label(place, text="Bestemming").pack(side="left")
        self.dest = ttk.Combobox(place, state="readonly", font=(FONT, SIZE), width=16, values=["Geen"])
        self.dest.set(extern.destination() or "Geen")
        self.dest.pack(side="left", padx=(8, 0), fill="x", expand=True)
        self.dest.bind("<<ComboboxSelected>>", lambda e: self.set_destination())
        self.background(extern.countries, self.got_countries)  # landenlijst op de achtergrond
        self.hint = ttk.Label(left, wraplength=380, foreground="grey30")
        self.hint.pack(anchor="w", pady=(4, 12))
        self.info = ttk.Label(left, wraplength=380, justify="left")
        self.info.pack(anchor="w")
        self.sync_label = ttk.Label(left, wraplength=380, justify="left", foreground="grey30")
        self.sync_label.pack(anchor="w", pady=(8, 0))
        ttk.Label(left, wraplength=380, justify="left", foreground="grey30", text=(
            "\nRendement = dagen vrij ÷ verlofdagen.\n×1,4 is een gewone week (5 verlofdagen = 7 dagen vrij); "
            "alles daarboven wint tijd dankzij weekends, feestdagen en opgelegde dagen.")).pack(anchor="w")
        for text, command in [("In/uit mijn plan", self.toggle), ("Status wisselen", self.cycle_status),
                              ("Jaarplan overnemen", self.adopt), ("Plan wissen", self.clear), ("Excel openen", self.edit),
                              ("Naar agenda (.ics)", self.export), ("Agenda inlezen", self.read_agenda), ("Synchroniseren", lambda: self.start_sync(reload=True)),
                              ("Google Drive openen", lambda: subprocess.Popen(["xdg-open", DRIVE])),
                              ("Excel inladen…", self.import_excel)]:
            ttk.Button(left, text=text, command=command).pack(fill="x", pady=2)
            if text == "Status wisselen":  # de periode uit je plan aanpassen, zoals in de app
                edit = ttk.Frame(left)
                edit.pack(fill="x", pady=2)
                for n, (edge, delta, label) in enumerate(EDITS):
                    ttk.Button(edit, text=label, command=lambda e=edge, d=delta: self.adjust(e, d)).grid(
                        row=n // 2, column=n % 2, sticky="ew", padx=(0, 2) if n % 2 == 0 else (2, 0), pady=1)
                edit.columnconfigure((0, 1), weight=1)

        right = ttk.Frame(self, padding=8)
        right.pack(side="left", fill="both", expand=True)
        ttk.Label(right, text="Voorstellen (dubbelklik: in of uit je plan)", font=(FONT, SIZE + 1, "bold")).pack(anchor="w")
        columns = ("van", "tot", "vrij", "verlof", "rendement", "aanvragen", "feestdagen")
        self.table = ttk.Treeview(right, columns=columns, show="headings", height=8)
        for c, w in zip(columns, (150, 130, 80, 80, 120, 420, 520)):
            self.table.heading(c, text=c.capitalize())
            self.table.column(c, width=w, stretch=c == "feestdagen")
        self.table.tag_configure("plan", background="#dbe6f7")
        self.table.tag_configure("total", font=(FONT, SIZE, "bold"))
        self.table.pack(fill="x")
        self.table.bind("<<TreeviewSelect>>", lambda e: self.draw())
        self.table.bind("<Double-1>", lambda e: self.toggle())

        legend = ttk.Frame(right)
        legend.pack(anchor="w", pady=(8, 0))
        for color, text in [(FREE, "vrij (feestdag, werkgever)"), (IMPOSED, "opgelegd verlof"), (PLAN, "mijn plan"), (SELECTED, "geselecteerd")]:
            tk.Label(legend, bg=color, width=2).pack(side="left", padx=(8, 2))
            ttk.Label(legend, text=text).pack(side="left")
        ttk.Label(legend, text="   ● = aanvragen   ▢ = vandaag   lichter = voorbij   rood kruis = geblokkeerd   paarse lijn = afspraak").pack(side="left")
        self.canvas = tk.Canvas(right, height=3 * 9 * ROW + 20, bg="white", highlightthickness=0)
        self.canvas.pack(fill="both", expand=True, pady=4)
        self.status = tk.Label(self, anchor="center", bg=PLAN, fg="white", font=(FONT, SIZE), pady=6)
        self.status.pack(side="bottom", fill="x", before=left)

        self.load()
        self.strategies.selection_set(0)
        self.start_sync(reload=True)

    def load(self):
        self.found = profiles()
        if self.profile not in self.found:
            self.profile = self.found[0] if self.found else None
        self.year, self.plan, self.states, self.cache, self.partner = None, [], {}, {}, None
        if not self.profile:
            info = f"Geen Excel gevonden. Zet je profiel-Excel (het sjabloon uit de app) in {PROFILES}."
        else:
            self.year, errors, warnings, name = read_profile(self.profile)
            self.plan, self.states, self.adjusted = read_plan(self.year) if self.year else ([], {}, set())
            if self.year:  # alleen wat al bewaard is: laden wacht niet op het internet
                self.holidays, self.events = extern.destination_holidays(self.year.year, fetch=False), extern.agenda_events(self.year.year)
            for other in self.found:  # Samen vrij: het eerste andere profiel met hetzelfde jaar
                partner = read_profile(other)[0] if other != self.profile and self.year else None
                if partner and partner.year == self.year.year:
                    self.partner = (other, partner)
                    break
            info = (f"Budget {self.year.budget}, opgelegd {self.year.budget - self.year.available}, "
                    f"vrij te kiezen {self.year.available}" if self.year else "")
            info += "".join(f"\n\n{m}" for m in errors + warnings)
            self.title(f"Verlofmania – {name}" + (f", verlof {self.year.year}" if self.year else ""))
        self.profiles.config(values=[p.stem for p in self.found])
        if self.profile:
            self.profiles.current(self.found.index(self.profile))
        self.info.config(text=info.strip(), foreground="red" if not self.year else "")
        self.show(self.kind)

    def set_sort(self, mode: str):
        self.sort = mode
        self.show(self.kind)

    def pick(self, profile: Path):
        self.profile = profile
        self.load()

    def show(self, kind: str):
        self.kind = kind
        hint = next(d for k, _, d in STRATEGIES if k == kind)
        if kind == "together":
            hint += f" (met {self.partner[1].name or self.partner[0].stem})" if self.partner else (
                ". Zet eerst een tweede Excel met hetzelfde jaar in de profielenmap.")
        self.hint.config(text=hint)
        if not self.year:
            self.rows = []
        elif kind == "together":
            if kind not in self.cache and self.partner:
                rows = together(self.year, self.partner[1])
                self.costs = {w: (ca, cb) for w, ca, cb in rows}
                self.cache[kind] = [w for w, _, _ in rows]
            self.rows = self.cache.get(kind, [])
        elif kind == "mine":
            self.rows = sorted(self.plan, key=lambda w: w.start)
        else:
            if kind not in self.cache:
                self.cache[kind] = strategy(self.year, kind)
            self.rows = self.cache[kind]
        self.rows = sort_rows(self.rows, self.sort)
        self.table.delete(*self.table.get_children())
        if kind == "together":
            partner_plan = read_plan(self.partner[1])[0] if self.partner else []
            for i, w in enumerate(self.rows):
                ca, cb = self.costs[w]
                both = (not ca or Window(w.start, w.end, ca) in self.plan) and (not cb or Window(w.start, w.end, cb) in partner_plan)
                you = request_text(self.year.request_days(w)) if ca else "al vrij"
                them = request_text(self.partner[1].request_days(w)) if cb else "al vrij"
                self.table.insert("", "end", iid=str(i), tags=("plan",) if both else (), values=(
                    ("● " if both else "") + day(w.start), day(w.end), f"{w.length} d", f"{ca}+{cb}", f"×{together_ratio(w):.1f}",
                    f"jij: {you} · {self.partner[1].name or 'partner'}: {them}", self.year.label(w) + self.extras(w)))
            self.draw()
            return
        for i, w in enumerate(self.rows):
            self.table.insert("", "end", iid=str(i), tags=("plan",) if w in self.plan else (),
                              values=(("● " if w in self.plan else "") + day(w.start), day(w.end), f"{w.length} d", w.cost,
                                      f"×{w.ratio:.1f}", request_text(self.year.request_days(w)),
                                      (f"[{self.states.get(w, STATUSES[0])}{', aangepast' if w in self.adjusted else ''}] " if w in self.plan else "") + self.year.label(w) + self.extras(w)))
        if kind.startswith("plan"):
            self.table.insert("", "end", iid="total", tags=("total",), values=(
                "", "Totaal", f"{sum(w.length for w in self.rows)} d", sum(w.cost for w in self.rows), "", "", ""))
        self.draw()

    def selected(self):
        sel = self.table.selection()
        return self.rows[int(sel[0])] if sel and sel[0] != "total" else None

    def draw(self):
        current = self.selected()
        planned = {w.start + timedelta(n) for w in self.plan for n in range(w.length)}
        shown = {current.start + timedelta(n) for n in range(current.length)} if current else set()
        # stip voor de dagen die je moet aanvragen, van de getoonde periode en van je plan
        ask = {d for w in self.plan + ([current] if current else []) for d in self.year.request_days(w)} if self.year else set()
        c = self.canvas
        c.delete("all")
        if not self.year:
            self.status.config(bg="red", text="Geen bruikbaar profiel: zie links")
            return
        for m in range(1, 13):
            x0, y0 = ((m - 1) % 4) * (7 * CELL + 36) + 14, ((m - 1) // 4) * 9 * ROW + 6
            c.create_text(x0 + 7 * CELL / 2, y0, text=MONTHS[m - 1], font=(FONT, SIZE, "bold"), anchor="n")
            for i, wd in enumerate(WEEKDAYS):
                c.create_text(x0 + i * CELL + CELL / 2, y0 + ROW, text=wd, fill="grey40", anchor="n", font=(FONT, SIZE - 2))
            first = date(self.year.year, m, 1)
            d, week, now = first, 0, today()
            while d.month == m:
                x, y = x0 + d.weekday() * CELL, y0 + (week + 2) * ROW
                fill = (SELECTED if d in shown else PLAN if d in planned else FREE if d in self.year.free
                        else IMPOSED if d in self.year.imposed else WEEKEND if d.weekday() not in self.year.workdays else "")
                ink = "white" if fill in (PLAN, FREE) else "black"
                if d < now:  # voorbij: vervaagd
                    fill, ink = fade(fill) if fill else "", "grey55"
                if fill:
                    c.create_rectangle(x + 1, y + 1, x + CELL - 1, y + ROW - 1, fill=fill, outline="")
                c.create_text(x + CELL / 2, y + ROW / 2, text=d.day, fill=ink,
                              font=(FONT, SIZE - 1, "bold") if d == now else (FONT, SIZE - 1))
                if d in ask:
                    c.create_oval(x + CELL - 10, y + 4, x + CELL - 4, y + 10, fill="white" if ink == "white" else ink, outline="")
                if any(date.fromisoformat(e["from"]) <= d <= date.fromisoformat(e["to"]) for e in self.events):
                    c.create_line(x + 3, y + ROW - 2, x + CELL - 3, y + ROW - 2, fill="#8e44ad", width=3)  # afspraak
                if d in self.year.blocked:  # geblokkeerd: rood kruis door de dag
                    c.create_line(x + 4, y + 4, x + CELL - 4, y + ROW - 4, fill="#c62828", width=2)
                    c.create_line(x + 4, y + ROW - 4, x + CELL - 4, y + 4, fill="#c62828", width=2)
                if d == now:  # vandaag: kader
                    c.create_rectangle(x + 1, y + 1, x + CELL - 1, y + ROW - 1, outline="#1b2330", width=3)
                week += d.weekday() == 6
                d += timedelta(1)
        used = sum(w.cost for w in self.plan)
        left = self.year.available - used
        self.status.config(bg="red" if left < 0 else PLAN, text=(
            f"Gepland: {used} verlofdagen voor {sum(w.length for w in self.plan)} dagen vrij   ·   "
            f"nog {left} van {self.year.available} vrij te kiezen (+{self.year.budget - self.year.available} opgelegd)"))

    def toggle(self):
        w = self.selected()
        if w is None:
            return
        if self.kind == "together":
            self.toggle_both(w)
            return
        if w in self.plan:
            self.plan.remove(w)
        elif clash := [p for p in self.plan if p.start <= w.end and w.start <= p.end]:
            self.status.config(bg=IMPOSED, text=f"Overlapt met {day(clash[0].start)} – {day(clash[0].end)} in je plan")
            return
        else:
            self.plan.append(w)
        self.save_plan()

    def cycle_status(self):
        w = self.selected()
        if w not in self.plan:
            self.status_bar_warning("Kies een periode uit je plan om de status te wijzigen")
            return
        self.states[w] = STATUSES[(STATUSES.index(self.states.get(w, STATUSES[0])) + 1) % len(STATUSES)]
        self.save_plan()

    def adjust(self, edge: str, delta: int):
        w = self.selected()
        if w not in self.plan:
            self.status_bar_warning("Kies een periode uit je plan (Mijn plan) om ze aan te passen")
            return
        new, message = adjust_in_plan(self.year, self.plan, self.states, self.adjusted, w, edge, delta)
        if message:
            self.status_bar_warning(message)
            return
        self.save_plan()
        if new in self.rows:
            self.table.selection_set(str(self.rows.index(new)))

    def toggle_both(self, w):
        """In of uit het plan van allebei, zoals '+ Beiden plannen' in de app; beide planbestanden gaan naar Drive"""
        ca, cb = self.costs[w]
        partner_year = self.partner[1]
        partner_plan, partner_states, partner_adjusted = read_plan(partner_year)
        message = plan_together([(self.year, self.plan, self.states, self.adjusted, ca),
                                 (partner_year, partner_plan, partner_states, partner_adjusted, cb)], w)
        if message:
            self.status_bar_warning(message)
            return
        if cb:
            write_plan(partner_year, partner_plan, partner_states, partner_adjusted)
        self.save_plan()  # eigen plan, tekent opnieuw en synchroniseert (ook het plan van je partner)

    def export(self):
        if not self.year or not self.plan:
            self.status_bar_warning("Je plan is nog leeg")
            return
        target = export_ics(self.year, self.plan, self.states, self.adjusted)
        self.sync_label.config(text=f"Agenda: bewaard als {target}; open het om je plan in je agenda te zetten", foreground="grey30")

    def adopt(self):
        if self.year and self.kind.startswith("plan"):
            self.plan, self.states, self.adjusted = list(self.rows), {}, set()
            self.save_plan()

    def clear(self):
        if self.year:
            self.plan, self.states, self.adjusted = [], {}, set()
            self.save_plan()

    def status_bar_warning(self, text: str):
        self.status.config(bg=IMPOSED, text=text)

    def save_plan(self):
        write_plan(self.year, self.plan, self.states, self.adjusted)
        row = self.table.selection()
        self.show(self.kind)
        if row and self.table.exists(row[0]):
            self.table.selection_set(row[0])
        self.start_sync(reload=False)  # meteen naar Drive, zodat de app het ziet

    def background(self, work, then):
        """work() in een thread, daarna then(resultaat of fout) in de hoofdthread (Tk mag alleen daar)"""
        result = []

        def run():
            try:
                result.append(work())
            except (OSError, RuntimeError) as e:
                result.append(e)

        thread = threading.Thread(target=run, daemon=True)
        thread.start()

        def check():
            if thread.is_alive():
                self.after(200, check)
            else:
                then(result[0])

        self.after(200, check)

    def got_countries(self, result):
        if isinstance(result, Exception):
            return  # offline: alleen de huidige keuze
        self.countries = result
        self.dest.config(values=["Geen"] + [f"{name} ({cc})" for cc, name in result])
        cc = extern.destination()
        self.dest.set(next((f"{name} ({c})" for c, name in result if c == cc), cc or "Geen"))

    def set_destination(self):
        choice = self.dest.get()
        cc = choice[-3:-1] if choice.endswith(")") else ""
        extern.set_destination(cc)
        if not cc or not self.year:
            self.load()
            return
        self.sync_label.config(text=f"Feestdagen van {choice} ophalen…", foreground="grey30")
        self.background(lambda: extern.destination_holidays(self.year.year), self.got_holidays)

    def got_holidays(self, result):
        if isinstance(result, Exception):
            self.sync_label.config(text=f"Feestdagen ophalen lukt niet: {result}", foreground="red")
        else:
            self.sync_label.config(text=f"Bestemming {extern.destination()}: {len(result)} feestdagen", foreground="grey30")
        self.load()

    def read_agenda(self):
        if not self.year:
            return
        self.sync_label.config(text="Agenda inlezen… (de eerste keer opent je browser voor toestemming)", foreground="grey30")
        self.background(lambda: extern.read_agenda(self.year.year), self.got_agenda)

    def got_agenda(self, result):
        if isinstance(result, Exception):
            self.sync_label.config(text=f"Agenda inlezen mislukt: {result}", foreground="red")
            return
        self.sync_label.config(text=f"{len(result)} afspraken ingelezen (blijven op deze computer)", foreground="grey30")
        self.load()

    def extras(self, w) -> str:
        return extern.period_extras(self.holidays, self.events, w.start, w.end)

    def start_sync(self, reload: bool):
        # rclone in een thread; Tk zelf alleen vanuit de hoofdthread, dus het resultaat wordt opgepikt met after()
        result = []
        thread = threading.Thread(target=lambda: result.append(sync()), daemon=True)
        thread.start()
        if reload:
            self.sync_label.config(text="Synchroniseren met Google Drive…", foreground="grey30")

        def done():
            if thread.is_alive():
                self.after(200, done)
                return
            if reload:
                self.load()
            message = result[0]
            self.sync_label.config(text=message or f"Google Drive: gesynchroniseerd om {datetime.now():%H:%M}",
                                   foreground="red" if message else "grey30")

        self.after(200, done)

    def edit(self):
        open_excel(self.profile)  # daarna op Herladen klikken

    def import_excel(self):
        downloads = Path.home() / "Downloads"
        chosen = filedialog.askopenfilename(parent=self, title="Excel inladen (bv. gedownload uit Google Drive)",
                                            initialdir=downloads if downloads.is_dir() else Path.home(),
                                            filetypes=[("Excel", "*.xlsx")])
        if not chosen:
            return
        target, errors = import_profile(Path(chosen))
        if errors:
            messagebox.showerror("Excel niet ingeladen", "\n".join(errors), parent=self)
        else:
            self.pick(target)


if __name__ == "__main__":
    VerlofGui().mainloop()
