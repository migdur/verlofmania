#!/usr/bin/env python3
"""
Verlofmania - Plan je verlof zo dat je met zo weinig mogelijk verlofdagen zo lang mogelijk vrij bent.
Leest dezelfde Excel als de Verlofmania-app (https://migdur.github.io/verlofmania/): elke .xlsx in
~/.config/verlofmania/profielen is een profiel (p wisselt, e opent de Excel). Kies links een strategie,
Enter/spatie zet een periode in je plan, a neemt een heel jaarplan over, t wisselt de status (gepland/aangevraagd/goedgekeurd).
Een periode uit je plan pas je aan met [ (+ dag ervoor), { (− eerste dag), } (− laatste dag) en ] (+ dag erna).
Samen vrij zoekt periodes met het andere profiel van hetzelfde jaar (spatie plant voor jullie allebei); x zet je plan in een .ics.
b kiest een bestemming (feestdagen daar), g leest je Google Agenda in; beide blijven op deze computer.
Excels en plannen lopen via rclone gelijk met de Google Drive-map van de app (bij het starten, na elke wijziging, en met r).
"""
import sys
from datetime import date, timedelta
from pathlib import Path

from rich.markup import escape
from rich.text import Text
from textual import work
from textual.app import App, ComposeResult
from textual.binding import Binding
from textual.containers import Horizontal, ScrollableContainer, Vertical
from textual.widgets import DataTable, Footer, Header, Input, OptionList, Static
from textual.widgets.option_list import Option

sys.path.insert(0, str(Path(__file__).resolve().parent))
import extern  # noqa: E402
from verlofplan import (MONTHS, PROFILES, SORTS, STATUSES, STRATEGIES, Window, adjust_in_plan, day, open_excel,  # noqa: E402
                        export_ics, plan_together, profiles, read_plan, read_profile, request_text, sort_rows, strategy,
                        sync, today, together, together_ratio, write_plan)


class Verlofmania(App):
    TITLE = "Verlofmania"
    SUB_TITLE = "Verlof optimaliseren"
    CSS = """
    #left { width: 46; border: solid $primary; padding: 0 1; height: 100%; }
    #right { width: 1fr; border: solid $primary; padding: 0 1; height: 100%; }
    #strategies { height: 1fr; border: solid $primary-background; }
    #info { height: auto; color: $text-muted; }
    #suggestions { height: 1fr; border: solid $primary-background; }
    #cal-scroll { height: auto; max-height: 30; border: solid $primary-background; }
    #strategies:focus, #suggestions:focus { border: solid $accent; }
    .section-title { color: $accent; text-style: bold; }
    #status-bar { height: 3; background: $primary; color: $text; content-align: center middle; }
    #status-bar.error { background: red; }
    #dest-input { display: none; }
    #dest-input.shown { display: block; }
    """
    BINDINGS = [
        Binding("q", "quit", "Stoppen"),
        Binding("a", "adopt", "Jaarplan overnemen"),
        Binding("space", "toggle", "In/uit plan"),
        Binding("c", "clear", "Plan wissen"),
        Binding("p", "next_profile", "Volgend profiel"),
        Binding("e", "edit", "Excel openen"),
        Binding("t", "cycle_status", "Status"),
        Binding("o", "cycle_sort", "Sorteren"),
        Binding("x", "export", "Naar agenda (.ics)"),
        Binding("b", "destination", "Bestemming"),
        Binding("g", "agenda", "Agenda inlezen"),
        Binding("escape", "close_input", "Sluiten", show=False),
        Binding("left_square_bracket", "adjust('start', 1)", "+ dag ervoor"),
        Binding("left_curly_bracket", "adjust('start', -1)", "− eerste dag"),
        Binding("right_curly_bracket", "adjust('end', -1)", "− laatste dag"),
        Binding("right_square_bracket", "adjust('end', 1)", "+ dag erna"),
        Binding("r", "sync", "Synchroniseren"),
        Binding("tab", "focus_next", "Wissel paneel", show=False),
    ]

    def __init__(self):
        super().__init__()
        self.plan, self.status, self.profile, self.year = [], {}, None, None
        self.adjusted = set()  # periodes die in de app met + dag / - dag zijn aangepast
        self.sync_message = ""  # laatste melding van sync(), om een blijvend probleem niet na elke wijziging te herhalen
        self.rows: list = []
        self.kind = "bridges"
        self.sort = ""  # zie SORTS; "" = de volgorde van de strategie
        self.partner = None  # (Excel, Year) van het andere profiel met hetzelfde jaar, voor Samen vrij
        self.holidays, self.events = [], []  # feestdagen op de bestemming en agenda-afspraken van dit jaar (extern.py)
        self.costs = {}  # Samen vrij: periode -> (verlofdagen jij, verlofdagen partner)

    def compose(self) -> ComposeResult:
        yield Header()
        with Horizontal():
            with Vertical(id="left"):
                yield Static("Strategie", classes="section-title")
                yield OptionList(*[Option(f"[b]{t}[/b]\n[dim]{d}[/dim]", id=k) for k, t, d in STRATEGIES], id="strategies")
                yield Static("", id="info")
            with Vertical(id="right"):
                yield Static("", id="list-title", classes="section-title")
                yield DataTable(id="suggestions", cursor_type="row", zebra_stripes=True)
                yield Static("Kalender: [green]feestdag/UGent vrij[/] [dark_orange]opgelegd verlof[/] "
                             "[on #1f5fbf] je plan [/] [black on #ffd700] geselecteerd [/] [black on #ffd700]•[/] aanvragen [reverse bold] vandaag [/] [dim]voorbij[/] [strike red]geblokkeerd[/] [overline]afspraak[/]", classes="section-title")
                with ScrollableContainer(id="cal-scroll"):
                    yield Static(id="calendar")
        yield Input(placeholder="Bestemming: landcode of naam (bv. ES of Spain), leeg = geen; Enter kiest, Esc sluit", id="dest-input")
        yield Static("", id="status-bar")
        yield Footer()

    def on_mount(self):
        self.query_one("#suggestions", DataTable).add_columns("Van", "Tot", "Vrij", "Verlof", "Rendement", "Aanvragen", "Feestdagen erin")
        self.load()
        self.action_sync()

    def load(self):
        found = profiles()
        if self.profile not in found:
            self.profile = found[0] if found else None
        self.year, self.plan, self.status, self.cache, self.partner = None, [], {}, {}, None
        if not self.profile:
            info = f"[red]Geen Excel gevonden. Zet je profiel-Excel (het sjabloon uit de app) in {PROFILES}.[/red]"
        else:
            self.year, errors, warnings, name = read_profile(self.profile)
            self.plan, self.status, self.adjusted = read_plan(self.year) if self.year else ([], {}, set())
            if self.year:  # alleen wat al bewaard is: laden wacht niet op het internet
                self.holidays, self.events = extern.destination_holidays(self.year.year, fetch=False), extern.agenda_events(self.year.year)
            for other in found:  # Samen vrij: het eerste andere profiel met hetzelfde jaar
                partner = read_profile(other)[0] if other != self.profile and self.year else None
                if partner and partner.year == self.year.year:
                    self.partner = (other, partner)
                    break
            self.sub_title = f"{name} · verlof {self.year.year} optimaliseren" if self.year else name
            info = (f"Budget {self.year.budget}, opgelegd {self.year.budget - self.year.available}, "
                    f"vrij te kiezen {self.year.available}\n" if self.year else "")
            info += f"[dim]Profiel {found.index(self.profile) + 1}/{len(found)}: {escape(self.profile.name)} (p wisselt)[/dim]"
            info += "".join(f"\n[red]{escape(e)}[/red]" for e in errors) + "".join(f"\n[dark_orange]{escape(w)}[/dark_orange]" for w in warnings)
        self.query_one("#info", Static).update(info)
        self.show(self.kind)

    def suggestions(self, kind: str) -> list:
        if not self.year:
            return []
        if kind == "mine":
            return sorted(self.plan, key=lambda w: w.start)
        if kind == "together":
            if not self.partner:
                return []
            if kind not in self.cache:
                rows = together(self.year, self.partner[1])
                self.costs = {w: (ca, cb) for w, ca, cb in rows}
                self.cache[kind] = [w for w, _, _ in rows]
            return self.cache[kind]
        if kind not in self.cache:
            self.cache[kind] = strategy(self.year, kind)
        return self.cache[kind]

    def show(self, kind: str):
        self.kind, self.rows = kind, sort_rows(self.suggestions(kind), self.sort)
        title = "Voorstellen (Enter/spatie: in of uit je plan)"
        if kind == "together":
            title = (f"Samen vrij met {self.partner[1].name or self.partner[0].stem} (Enter/spatie: voor jullie allebei)" if self.partner
                     else "Samen vrij: zet eerst een tweede Excel met hetzelfde jaar in de profielenmap")
        self.query_one("#list-title", Static).update(f"{title} · sortering: {dict(SORTS)[self.sort]} (o wisselt)")
        table = self.query_one("#suggestions", DataTable)
        table.clear()
        if kind == "together":
            for w in self.rows:
                ca, cb = self.costs[w]
                you = request_text(self.year.request_days(w)) if ca else "al vrij"
                them = request_text(self.partner[1].request_days(w)) if cb else "al vrij"
                both = self.both_planned(w)
                table.add_row(("● " if both else "  ") + day(w.start), day(w.end), f"{w.length} d", f"{ca}+{cb}",
                              Text(f"×{together_ratio(w):.1f}", "bold green" if together_ratio(w) >= 2.5 else "green"),
                              f"jij: {you} · {self.partner[1].name or 'partner'}: {them}", self.year.label(w) + self.extras(w))
            self.refresh_view()
            return
        for w in self.rows:
            mark = "● " if w in self.plan else "  "
            state = f"[{self.status.get(w, STATUSES[0])}{', aangepast' if w in self.adjusted else ''}] " if w in self.plan else ""
            table.add_row(mark + day(w.start), day(w.end), f"{w.length} d", str(w.cost),
                          Text(f"×{w.ratio:.1f}", "bold green" if w.ratio >= 2.5 else "green" if w.ratio >= 2 else ""),
                          request_text(self.year.request_days(w)), state + self.year.label(w) + self.extras(w))
        if kind.startswith("plan"):
            table.add_row("", "Totaal", f"{sum(w.length for w in self.rows)} d", str(sum(w.cost for w in self.rows)), "", "", "")
        self.refresh_view()

    def selected(self):
        row = self.query_one("#suggestions", DataTable).cursor_row
        return self.rows[row] if 0 <= row < len(self.rows) else None

    def refresh_view(self):
        bar = self.query_one("#status-bar", Static)
        if not self.year:
            self.query_one("#calendar", Static).update("")
            bar.update("Geen bruikbaar profiel: zie links")
            bar.set_class(True, "error")
            return
        self.query_one("#calendar", Static).update(self.calendar(self.selected()))
        used = sum(w.cost for w in self.plan)
        left = self.year.available - used
        bar.update(f"Gepland: {used} verlofdagen voor {sum(w.length for w in self.plan)} dagen vrij  ·  "
                   f"nog {left} van {self.year.available} vrij te kiezen (+{self.year.budget - self.year.available} opgelegd)")
        bar.set_class(left < 0, "error")

    def calendar(self, current) -> Text:
        planned = {w.start + timedelta(n) for w in self.plan for n in range(w.length)}
        shown = {current.start + timedelta(n) for n in range(current.length)} if current else set()
        # stip voor de dagen die je moet aanvragen, van de getoonde periode en van je plan
        ask = {d for w in self.plan + ([current] if current else []) for d in self.year.request_days(w)}
        now = today()
        text = Text()
        for row in range(0, 12, 4):
            lines = [Text() for _ in range(8)]
            for m in range(row + 1, row + 5):
                lines[0].append(f"{MONTHS[m - 1]:^22}", "bold")
                lines[1].append(" ma di wo do vr za zo ", "dim")
                first = date(self.year.year, m, 1)
                cells = [None] * first.weekday() + [first + timedelta(n) for n in range(31) if (first + timedelta(n)).month == m]
                for week in range(6):
                    line = lines[2 + week]
                    for d in (cells[week * 7:week * 7 + 7] + [None] * 7)[:7]:
                        if d is None:
                            line.append("   ")
                            continue
                        style = ("green" if d in self.year.free else "dark_orange" if d in self.year.imposed
                                 else "dim" if d.weekday() not in self.year.workdays else "")
                        if any(date.fromisoformat(e["from"]) <= d <= date.fromisoformat(e["to"]) for e in self.events):
                            style += " overline"  # afspraak in je agenda
                        if d in self.year.blocked:
                            style += " strike red"  # geblokkeerd: geen verlof mogelijk
                        if d in planned:
                            style += " on #1f5fbf"
                        if d in shown:
                            style = "black on #ffd700"
                        if d == now:
                            style += " bold underline reverse"  # vandaag: omgekeerde kleuren als kader
                        elif d < now:
                            style += " dim"
                        line.append(f"{'•' if d in ask else ' '}{d.day:2}", style)
                    line.append(" ")
            for line in lines:
                text.append_text(line)
                text.append("\n")
        return text

    def on_option_list_option_highlighted(self, event: OptionList.OptionHighlighted):
        self.show(event.option.id)

    def on_data_table_row_highlighted(self, event: DataTable.RowHighlighted):
        self.refresh_view()

    def on_data_table_row_selected(self, event: DataTable.RowSelected):
        self.action_toggle()

    def both_planned(self, w) -> bool:
        ca, cb = self.costs[w]
        partner_plan = read_plan(self.partner[1])[0]
        return (not ca or Window(w.start, w.end, ca) in self.plan) and (not cb or Window(w.start, w.end, cb) in partner_plan)

    def action_toggle(self):
        w = self.selected()
        if w is None:
            return
        if self.kind == "together":
            self.toggle_both(w)
            return
        if w in self.plan:
            self.plan.remove(w)
        elif clash := [p for p in self.plan if p.start <= w.end and w.start <= p.end]:
            self.notify(f"Overlapt met {clash[0].start:%d/%m}-{clash[0].end:%d/%m} in je plan", severity="warning")
            return
        else:
            self.plan.append(w)
        self.save_plan()
        row = self.query_one("#suggestions", DataTable).cursor_row
        self.show(self.kind)
        self.query_one("#suggestions", DataTable).move_cursor(row=min(row, len(self.rows) - 1))

    def action_adopt(self):
        if not self.year or not self.kind.startswith("plan"):
            self.notify("Kies eerst een jaarplan links", severity="warning")
            return
        self.plan, self.status, self.adjusted = list(self.rows), {}, set()
        self.save_plan()
        self.notify("Jaarplan overgenomen als je plan")
        self.show(self.kind)

    def action_clear(self):
        if self.year:
            self.plan, self.status, self.adjusted = [], {}, set()
            self.save_plan()
            self.show(self.kind)

    def action_cycle_status(self):
        w = self.selected()
        if w not in self.plan:
            self.notify("Kies een periode uit je plan", severity="warning")
            return
        self.status[w] = STATUSES[(STATUSES.index(self.status.get(w, STATUSES[0])) + 1) % len(STATUSES)]
        self.save_plan()
        row = self.query_one("#suggestions", DataTable).cursor_row
        self.show(self.kind)
        self.query_one("#suggestions", DataTable).move_cursor(row=row)

    def toggle_both(self, w):
        """In of uit het plan van allebei, zoals '+ Beiden plannen' in de app; beide planbestanden gaan naar Drive"""
        ca, cb = self.costs[w]
        partner_year = self.partner[1]
        partner_plan, partner_status, partner_adjusted = read_plan(partner_year)
        message = plan_together([(self.year, self.plan, self.status, self.adjusted, ca),
                                 (partner_year, partner_plan, partner_status, partner_adjusted, cb)], w)
        if message:
            self.notify(message, severity="warning")
            return
        if cb:
            write_plan(partner_year, partner_plan, partner_status, partner_adjusted)
        if ca:
            write_plan(self.year, self.plan, self.status, self.adjusted)
        self.run_sync(reload=False)
        row = self.query_one("#suggestions", DataTable).cursor_row
        self.show(self.kind)
        self.query_one("#suggestions", DataTable).move_cursor(row=row)

    def extras(self, w) -> str:
        return extern.period_extras(self.holidays, self.events, w.start, w.end)

    def action_destination(self):
        box = self.query_one("#dest-input", Input)
        box.value = extern.destination()
        box.add_class("shown")
        box.focus()

    def action_close_input(self):
        self.query_one("#dest-input", Input).remove_class("shown")
        self.query_one("#suggestions", DataTable).focus()

    def on_input_submitted(self, event: Input.Submitted):
        self.action_close_input()
        self.set_destination(event.value.strip())

    @work(thread=True, group="extern")
    def set_destination(self, wanted: str):
        try:
            if wanted:
                match = [cc for cc, name in extern.countries() if wanted.lower() in (cc.lower(), name.lower())] or \
                        [cc for cc, name in extern.countries() if name.lower().startswith(wanted.lower())]
                if not match:
                    self.call_from_thread(self.notify, f"Land '{wanted}' niet gevonden", severity="warning")
                    return
                extern.set_destination(match[0])
                extern.destination_holidays(self.year.year)
            else:
                extern.set_destination("")
        except OSError as e:
            self.call_from_thread(self.notify, f"Feestdagen ophalen lukt niet: {e}", severity="warning")
        self.call_from_thread(self.load)
        self.call_from_thread(self.notify, f"Bestemming: {extern.destination() or 'geen'}")

    def action_agenda(self):
        if self.year:
            self.notify("Agenda inlezen… (de eerste keer opent je browser voor toestemming)")
            self.read_agenda()

    @work(thread=True, group="extern")
    def read_agenda(self):
        try:
            events = extern.read_agenda(self.year.year)
        except RuntimeError as e:
            self.call_from_thread(self.notify, f"Agenda inlezen mislukt: {e}", severity="warning", timeout=10)
            return
        self.call_from_thread(self.load)
        self.call_from_thread(self.notify, f"{len(events)} afspraken ingelezen (blijven op deze computer)")

    def action_export(self):
        if not self.year or not self.plan:
            self.notify("Je plan is nog leeg", severity="warning")
            return
        target = export_ics(self.year, self.plan, self.status, self.adjusted)
        self.notify(f"Bewaard als {target}: open het om je plan in je agenda te zetten", timeout=8)

    def action_cycle_sort(self):
        modes = [k for k, _ in SORTS]
        self.sort = modes[(modes.index(self.sort) + 1) % len(modes)]
        self.show(self.kind)

    def action_adjust(self, edge: str, delta: int):
        w = self.selected()
        if w not in self.plan:
            self.notify("Kies een periode uit je plan (Mijn plan)", severity="warning")
            return
        new, message = adjust_in_plan(self.year, self.plan, self.status, self.adjusted, w, edge, delta)
        if message:
            self.notify(message, severity="warning")
            return
        row = self.query_one("#suggestions", DataTable).cursor_row
        self.save_plan()
        self.show(self.kind)
        self.query_one("#suggestions", DataTable).move_cursor(row=self.rows.index(new) if new in self.rows else row)

    def save_plan(self):
        write_plan(self.year, self.plan, self.status, self.adjusted)
        self.run_sync(reload=False)  # meteen naar Drive, zodat de app het ziet

    def action_next_profile(self):
        found = profiles()
        if found:
            self.profile = found[(found.index(self.profile) + 1) % len(found)] if self.profile in found else found[0]
            self.load()

    def action_edit(self):
        open_excel(self.profile)
        self.notify("Na het bewaren: r herlaadt")

    def action_sync(self):
        self.query_one("#status-bar", Static).update("Synchroniseren met Google Drive…")
        self.run_sync(reload=True)

    @work(thread=True, group="sync")
    def run_sync(self, reload: bool):
        message = sync()
        self.call_from_thread(self.synced, message, reload)

    def synced(self, message: str, reload: bool):
        if reload:
            self.load()
        if message and (reload or message != self.sync_message):
            self.notify(message, severity="warning", timeout=8)
        self.sync_message = message


if __name__ == "__main__":
    Verlofmania().run()
