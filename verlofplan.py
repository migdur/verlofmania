"""
Verlofplan - Het inlezen van de verlof-Excel (zelfde sjabloon als de app) en de optimalisatie van verlof; gedeeld door verlofmania en verlofmania-gui.
"""
import json
import os
import re
import shutil
import threading
import subprocess
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

import numpy as np

CONFIG = Path.home() / ".config" / "verlofmania"
PROFILES = CONFIG / "profielen"  # één Excel per persoon per jaar, zoals de app ze inleest
DRIVE = "https://drive.google.com/drive/folders/1cZ1x3jQVIe7w2URHUoTyeQ8NYEE0VLWs"  # map Verlofmania met de Excels
REMOTE = "verlofmania:"  # rclone-remote op die map (README: rclone config create verlofmania drive ...)
STATUSES = ["gepland", "aangevraagd", "goedgekeurd"]
MAX_COST = 20  # langste aaneengesloten aanvraag die we bekijken, in werkdagen
WEEKDAYS = ["ma", "di", "wo", "do", "vr", "za", "zo"]
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}


def read_xlsx(path: Path) -> dict:
    """{tabblad in kleine letters: {(rij, kolom): waarde}}, getallen als float, tekst als str (alleen de stdlib nodig)"""
    with zipfile.ZipFile(path) as z:
        strings = []
        if "xl/sharedStrings.xml" in z.namelist():
            for si in ET.fromstring(z.read("xl/sharedStrings.xml")).findall("m:si", NS):
                strings.append("".join(t.text or "" for t in si.iter(f"{{{NS['m']}}}t")))
        rels = {r.get("Id"): r.get("Target") for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
        sheets = {}
        for sheet in ET.fromstring(z.read("xl/workbook.xml")).find("m:sheets", NS):
            target = rels[sheet.get(f"{{{NS['r']}}}id")].lstrip("/")
            cells = {}
            for c in ET.fromstring(z.read(target if target.startswith("xl/") else "xl/" + target)).iter(f"{{{NS['m']}}}c"):
                letters = re.match(r"[A-Z]+", c.get("r")).group()
                col = sum((ord(ch) - 64) * 26 ** i for i, ch in enumerate(reversed(letters)))
                kind, v = c.get("t"), c.find("m:v", NS)
                if kind == "inlineStr":
                    value = "".join(t.text or "" for t in c.iter(f"{{{NS['m']}}}t"))
                elif v is None:
                    continue
                elif kind == "s":
                    value = strings[int(v.text)]
                elif kind in ("str", "e", "b"):
                    value = v.text
                else:
                    value = float(v.text)
                cells[(int(c.get("r")[len(letters):]), col)] = value
            sheets[sheet.get("name").strip().lower()] = cells
    return sheets


def text(value) -> str:
    return str(int(value)) if isinstance(value, float) and value.is_integer() else str(value or "").strip()


def parse_date(value):
    """Een datumcel: serieel Excel-getal of tekst 2027-03-19 / 19/03/2027; None als het geen datum is"""
    if isinstance(value, float):
        return date(1899, 12, 30) + timedelta(int(value))
    s = text(value)
    m = re.fullmatch(r"(\d{4})-(\d{1,2})-(\d{1,2})", s) or re.fullmatch(r"(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})", s)
    if not m:
        return None
    y, mo, d = (m[1], m[2], m[3]) if len(m[1]) == 4 else (m[3], m[2], m[1])
    try:
        return date(int(y), int(mo), int(d))
    except ValueError:  # 31/02
        return None


def read_profile(path: Path) -> tuple:
    """(Year of None, fouten, waarschuwingen, naam) uit een Excel volgens het sjabloon van de Verlofmania-app"""
    try:
        sheets = read_xlsx(path)
    except (zipfile.BadZipFile, KeyError, ET.ParseError, OSError, AttributeError, IndexError):
        return None, [f"{path.name} is geen leesbaar .xlsx-bestand."], [], path.stem
    if "profiel" not in sheets or "dagen" not in sheets:
        return None, ["De Excel heeft geen tabbladen 'Profiel' en 'Dagen'. Vertrek van het sjabloon."], [], path.stem
    profiel, dagen = sheets["profiel"], sheets["dagen"]
    fields = {text(v).lower(): text(profiel.get((r, 2))) for (r, c), v in profiel.items() if c == 1}
    errors, warnings = [], []
    year = int(fields["jaar"]) if fields.get("jaar", "").isdigit() else 0
    budget = int(fields["vakantiedagen"]) if fields.get("vakantiedagen", "").isdigit() else -1
    if not 2000 <= year <= 2100:
        errors.append("Profiel: vul 'Jaar' in, bv. 2027.")
    if budget < 0:
        errors.append("Profiel: vul 'Vakantiedagen' in (je totaal, opgelegde dagen inbegrepen).")
    names = re.split(r"[\s,;/]+", (fields.get("werkdagen") or "ma di wo do vr").lower())
    workdays = sorted({WEEKDAYS.index(n[:2]) if n[:2] in WEEKDAYS else -1 for n in names if n})
    if not workdays or -1 in workdays:
        errors.append("Profiel: 'Werkdagen' zijn afkortingen zoals: ma di wo do vr.")
    free, imposed, blocked = {}, {}, {}
    for r in sorted({r for (r, c) in dagen if r > 1 and c in (1, 3)}):
        start, until = parse_date(dagen.get((r, 1))), dagen.get((r, 2))
        end = start if text(until) == "" else parse_date(until)
        kind = text(dagen.get((r, 3))).lower()
        if not start or not end or end < start:
            errors.append(f"Dagen, rij {r}: datum niet begrepen (gebruik bv. 19/03/{year or 2027}).")
        elif kind not in ("vrij", "opgelegd", "geblokkeerd"):
            errors.append(f"Dagen, rij {r}: 'Soort' moet 'vrij', 'opgelegd' of 'geblokkeerd' zijn.")
        else:
            if year not in (start.year, end.year):
                warnings.append(f"Dagen, rij {r}: valt niet in {year} en telt niet mee.")
            for n in range((end - start).days + 1):
                {"vrij": free, "opgelegd": imposed, "geblokkeerd": blocked}[kind][start + timedelta(n)] = text(dagen.get((r, 4))) or kind
    y = None if errors else Year(budget, free, imposed, year, workdays, fields.get("naam", ""), blocked)
    return y, errors, warnings, fields.get("naam") or path.stem


@dataclass(frozen=True)
class Window:
    start: date
    end: date
    cost: int  # verlofdagen die je moet aanvragen

    @property
    def length(self) -> int:
        return (self.end - self.start).days + 1

    @property
    def ratio(self) -> float:
        return self.length / self.cost


class Year:
    def __init__(self, budget: int, free: dict, imposed: dict, year: int, workdays=(0, 1, 2, 3, 4), name: str = "", blocked=None):
        self.budget, self.free, self.year, self.workdays, self.name = budget, free, year, workdays, name
        # opgelegd verlof op een vrije dag of buiten je werkdagen kost niets (21/7 valt in de Gentse Feesten)
        self.imposed = {d: n for d, n in imposed.items() if d.weekday() in workdays and d not in free and d.year == year}
        self.days = [date(year, 1, 1) + timedelta(n) for n in range((date(year, 12, 31) - date(year, 1, 1)).days + 1)]
        self.work = [d for d in self.days if d.weekday() in workdays and d not in free and d not in self.imposed]
        work = set(self.work)
        # geblokkeerd: een werkdag waarop je geen verlof kan nemen; geen enkele periode mag die aanvragen
        self.blocked = {d: n for d, n in (blocked or {}).items() if d in work}
        # shortcut: periodes stoppen op 1/1 en 31/12, ook als de kerstvakantie doorloopt in het andere jaar
        self.windows = []
        for i in range(len(self.work)):
            for k in range(1, MAX_COST + 1):
                if i + k > len(self.work) or self.work[i + k - 1] in self.blocked:
                    break
                self.windows.append(self.window_at(i, k))

    def window_at(self, i: int, k: int) -> Window:
        """De periode rond k werkdagen vanaf werkdag nummer i, met de vrije dagen ervoor en erna"""
        start = self.work[i - 1] + timedelta(1) if i else self.days[0]
        end = self.work[i + k] - timedelta(1) if i + k < len(self.work) else self.days[-1]
        return Window(start, end, k)

    def adjust(self, w: Window, edge: str, delta: int):
        """Zoals adjust() in de app: een werkdag erbij (1) of eraf (-1) aan 'start' of 'end'; None als dat niet kan"""
        days = self.request_days(w)
        if not days:
            return None
        i, k = self.work.index(days[0]), len(days) + delta
        if edge == "start":
            i -= delta
        return self.window_at(i, k) if k >= 1 and i >= 0 and i + k <= len(self.work) else None

    @property
    def available(self) -> int:
        """Verlofdagen die je zelf kan kiezen: het opgelegd verlof gaat er al af"""
        return self.budget - len(self.imposed)

    def label(self, w: Window) -> str:
        names = []
        for d in self.days[(w.start - self.days[0]).days:(w.end - self.days[0]).days + 1]:
            name = self.free.get(d) or self.imposed.get(d)
            if name and name not in names:
                names.append(name)
        return ", ".join(names)

    def request_days(self, w: Window) -> list:
        """De werkdagen in de periode: precies die vraag je aan als verlof"""
        return [d for d in self.work if w.start <= d <= w.end]

    def bridges(self, top: int = 40) -> list:
        """Hoogste rendement eerst: korte aanvragen die feestdagen aan een weekend koppelen"""
        return sorted((w for w in self.windows if w.cost <= 5), key=lambda w: (-w.ratio, -w.length, w.start))[:top]

    def longest(self) -> list:
        """Per aantal verlofdagen de langste periode"""
        return [max((w for w in self.windows if w.cost == k), key=lambda w: (w.length, -w.start.toordinal()))
                for k in range(1, MAX_COST + 1)]

    def plan(self, periods: int, budget: int = None) -> list:
        """Hoogstens `periods` losse periodes, samen hoogstens `budget` verlofdagen, zo veel mogelijk dagen vrij"""
        budget = max(0, self.available if budget is None else budget)
        ws = sorted(self.windows, key=lambda w: w.end)
        ends = [w.end for w in ws]
        # best[j][b, p] = meeste vrije dagen met de eerste j vensters, b verlofdagen, p periodes
        best = np.full((len(ws) + 1, budget + 1, periods + 1), -1, dtype=np.int32)
        best[0, 0, 0] = 0
        took = np.zeros((len(ws) + 1, budget + 1, periods + 1), dtype=bool)
        prev = np.searchsorted(np.array([e.toordinal() for e in ends]), [w.start.toordinal() for w in ws], side="left")
        for j, w in enumerate(ws, 1):
            best[j] = best[j - 1]
            if w.cost > budget:
                continue
            base = best[prev[j - 1], :budget + 1 - w.cost, :periods]
            cand = np.where(base >= 0, base + w.length, -1)
            better = cand > best[j, w.cost:, 1:]
            best[j, w.cost:, 1:][better] = cand[better]
            took[j, w.cost:, 1:] |= better
        b, p = np.unravel_index(np.argmax(best[-1]), best[-1].shape)
        chosen, j = [], len(ws)
        while j > 0 and p > 0:
            if took[j, b, p]:
                w = ws[j - 1]
                chosen.append(w)
                b, p, j = b - w.cost, p - 1, prev[j - 1]
            else:
                j -= 1
        return sorted(chosen, key=lambda w: w.start)


def profiles() -> list:
    """De Excel-bestanden in PROFILES, één per persoon per jaar"""
    # niet: het lege sjabloon, en het slotbestand (~$) van een open Excel
    return sorted(p for p in PROFILES.glob("*.xlsx") if not p.name.startswith("~$") and not p.name.lower().startswith("sjabloon"))


def import_profile(source: Path) -> tuple:
    """Kopieert een geldige Excel naar PROFILES als <Naam>-<Jaar>.xlsx, zodat een nieuwe download het oude profiel (en zijn plan) vervangt.
    Geeft (doelbestand of None, fouten)."""
    year, errors, _, name = read_profile(source)
    if errors:
        return None, errors
    PROFILES.mkdir(parents=True, exist_ok=True)
    target = PROFILES / f"{slug(year.name)}-{year.year}.xlsx"
    shutil.copyfile(source, target)
    return target, []


def open_excel(profile):
    """De Excel in LibreOffice Calc: xdg-open kiest de standaard-app voor .xlsx, en dat is hier de Excel-webapp"""
    PROFILES.mkdir(parents=True, exist_ok=True)
    cmd = ["localc", str(profile)] if profile else ["xdg-open", str(PROFILES)]
    subprocess.Popen(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, start_new_session=True)


def today() -> date:
    """Vandaag, of VERLOFMANIA_VANDAAG=2027-05-12 om de kalender van een ander moment te bekijken (testen)"""
    return date.fromisoformat(os.environ["VERLOFMANIA_VANDAAG"]) if os.environ.get("VERLOFMANIA_VANDAAG") else date.today()


def slug(name: str) -> str:
    """Zoals slug() in de app (plan.js): alleen ASCII-letters, cijfers, _ . en -"""
    return re.sub(r"[^\w.-]+", "-", name or "", flags=re.ASCII).strip("-") or "profiel"


def plan_file(y: "Year") -> Path:
    """plan-<Naam>-<Jaar>.json naast de Excels: hetzelfde bestand dat de app in de Drive-map zet"""
    return PROFILES / f"plan-{slug(y.name)}-{y.year}.json"


def decode_plan(text: str) -> tuple:
    """(periodes, {periode: status}, {in de app aangepaste periodes}); ongeldige periodes vallen weg zoals in decodePlan() van de app"""
    plan, status, adjusted = [], {}, set()
    for p in json.loads(text)["periodes"]:
        try:
            w = Window(date.fromisoformat(p["van"]), date.fromisoformat(p["tot"]), p["verlofdagen"])
        except (KeyError, TypeError, ValueError):
            continue
        if isinstance(w.cost, int) and w.cost > 0 and w.start <= w.end:
            plan.append(w)
            status[w] = p.get("status") if p.get("status") in STATUSES else STATUSES[0]
            if p.get("aangepast") is True:
                adjusted.add(w)
    return plan, status, adjusted


def read_plan(y: "Year") -> tuple:
    try:
        return decode_plan(plan_file(y).read_text())
    except (OSError, ValueError, KeyError, TypeError):
        return [], {}, set()


def write_plan(y: "Year", plan: list, status: dict, adjusted=frozenset()):
    periods = [{"van": str(w.start), "tot": str(w.end), "verlofdagen": w.cost, "status": status.get(w, STATUSES[0]),
                **({"aangepast": True} if w in adjusted else {})} for w in sorted(plan, key=lambda w: w.start)]
    PROFILES.mkdir(parents=True, exist_ok=True)
    plan_file(y).write_text(json.dumps({"profiel": y.name, "jaar": y.year, "periodes": periods}, indent=2, ensure_ascii=False) + "\n")


_sync_lock = threading.Lock()


def sync() -> str:
    """Nieuwere Excels en plannen uit de Drive-map halen en nieuwere plannen terugzetten. rclone --update laat de
    nieuwste wijziging winnen (op wijzigingstijd), net als de app. Geeft '' of een melding waarom het niet lukte."""
    if not shutil.which("rclone"):
        return "Geen synchronisatie: rclone is niet geïnstalleerd (zie README)"
    PROFILES.mkdir(parents=True, exist_ok=True)
    with _sync_lock:  # een push na een wijziging en een volledige sync mogen niet door elkaar lopen
        for source, target, patterns in ((REMOTE, str(PROFILES), ["*.xlsx", "plan-*.json"]), (str(PROFILES), REMOTE, ["plan-*.json"])):
            cmd = ["rclone", "copy", source, target, "--update"]  # geen --drive-*-vlaggen: dan noemt rclone de remote verlofmania{xxxxx}:
            cmd += [arg for pattern in patterns for arg in ("--include", pattern)]
            try:
                result = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
            except subprocess.TimeoutExpired:
                return "Synchroniseren mislukt: Google Drive antwoordt niet"
            if result.returncode:
                last = (result.stderr.strip().splitlines() or ["rclone gaf een fout"])[-1]
                if "accessNotConfigured" in result.stderr:
                    return "Geen synchronisatie: de Google Drive API staat nog niet aan in het Google Cloud-project (of pas net: wacht een paar minuten)"
                if any(hint in last for hint in ("empty token", "didn't find section", "not found in config")):
                    return ("Geen synchronisatie: rclone is nog niet aangemeld bij Google. Maak de remote opnieuw met "
                            "'rclone config delete verlofmania' en 'rclone config create verlofmania drive client_id=…' (zie README)")
                return f"Synchroniseren mislukt: {last[-160:]}"
    return ""


EDITS = [("start", 1, "+ dag ervoor"), ("start", -1, "− eerste dag"), ("end", -1, "− laatste dag"), ("end", 1, "+ dag erna")]


def adjust_in_plan(y: Year, plan: list, status: dict, adjusted: set, w: Window, edge: str, delta: int) -> tuple:
    """Past periode w uit het plan aan, zoals de knoppen in de app; plan, status en adjusted worden bijgewerkt.
    Geeft (nieuwe periode, '') of (None, melding waarom het niet kan)."""
    new = y.adjust(w, edge, delta)
    if not new:
        return None, "Een periode heeft minstens 1 verlofdag" if delta < 0 else "Verder kan niet: einde van het jaar"
    blocked = [d for d in y.request_days(new) if d in y.blocked]
    if blocked:
        return None, f"Dat kan niet: {day(blocked[0])} is geblokkeerd ({y.blocked[blocked[0]]})"
    clash = [p for p in plan if p != w and p.start <= new.end and new.start <= p.end]
    if clash:
        return None, f"Dan overlapt het met {day(clash[0].start)} → {day(clash[0].end)} in je plan"
    plan[plan.index(w)] = new
    status[new] = status.pop(w, STATUSES[0])
    adjusted.discard(w)
    adjusted.add(new)
    return new, ""


SORTS = [("", "Standaard"), ("rendement-af", "Rendement ↓"), ("rendement-op", "Rendement ↑"), ("datum-op", "Datum ↑"), ("datum-af", "Datum ↓")]


def sort_rows(rows: list, mode: str) -> list:
    """Zoals sortRows() in de app: "" laat de volgorde van de strategie; bij gelijke waarde de vroegste periode eerst"""
    if mode.startswith("rendement"):
        return sorted(rows, key=lambda w: (-w.ratio if mode.endswith("af") else w.ratio, w.start, w.end))
    if mode.startswith("datum"):
        return sorted(rows, key=lambda w: (w.start, w.end), reverse=mode.endswith("af"))
    return list(rows)


def together(a: Year, b: Year, top: int = 40) -> list:
    """Zoals together() in de app: [(periode, verlofdagen a, verlofdagen b)] waarin beiden vrij zijn, max. 5 elk,
    gerangschikt op samen-rendement (vrije dagen per persoon per verlofdag)."""
    if a.year != b.year:
        return []
    aw, bw = set(a.work), set(b.work)
    days = [d for d in a.days if d in aw or d in bw]  # dagen waarop minstens één van beiden werkt
    out = []
    for i in range(len(days)):
        ca = cb = 0
        for k in range(1, MAX_COST + 1):
            if i + k > len(days):
                break
            d = days[i + k - 1]
            if d in a.blocked or d in b.blocked:
                break
            ca, cb = ca + (d in aw), cb + (d in bw)
            if ca > 5 or cb > 5:
                break
            start = days[i - 1] + timedelta(1) if i else a.days[0]
            end = days[i + k] - timedelta(1) if i + k < len(days) else a.days[-1]
            out.append((Window(start, end, ca + cb), ca, cb))
    out.sort(key=lambda t: (-together_ratio(t[0]), -t[0].length, t[0].start))
    return out[:top]


def together_ratio(w: Window) -> float:
    return 2 * w.length / w.cost


def plan_together(people: list, w: Window) -> str:
    """'+ Beiden plannen' van de app: people = [(Year, plan, status, adjusted, verlofdagen)], bijgewerkt in place.
    Wie niets hoeft aan te vragen, krijgt niets in zijn plan. Staat het al bij allebei: eruit. Geeft '' of een melding."""
    people = [p for p in people if p[4]]
    entries = [Window(w.start, w.end, p[4]) for p in people]
    if all(e in p[1] for p, e in zip(people, entries)):
        for (_, plan, status, adjusted, _), e in zip(people, entries):
            plan.remove(e)
            status.pop(e, None)
            adjusted.discard(e)
        return ""
    for (y, plan, *_), e in zip(people, entries):
        clash = [p for p in plan if p != e and p.start <= e.end and e.start <= p.end]
        if clash:
            return f"{y.name or 'Je partner'} heeft al {day(clash[0].start)} → {day(clash[0].end)} in het plan"
    for (_, plan, *_), e in zip(people, entries):
        if e not in plan:
            plan.append(e)
    return ""


def plan_ics(y: Year, plan: list, status: dict, adjusted: set, stamp: str = "") -> str:
    """Zoals planIcs() in de app: het plan als agenda (.ics), één hele-dag-evenement per periode"""
    def esc(t):
        return t.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")

    def fold(line):  # shortcut: telt tekens, geen bytes (zoals in de app)
        return "\r\n ".join(line[i:i + 60] for i in range(0, len(line), 60)) or line

    stamp = stamp or datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Verlofmania//NL", "CALSCALE:GREGORIAN", "METHOD:PUBLISH"]
    for w in sorted(plan, key=lambda w: w.start):
        state = status.get(w, STATUSES[0]) + (", aangepast" if w in adjusted else "")
        days = f"{w.length} dagen vrij voor {w.cost} verlofdag{'en' if w.cost > 1 else ''}"
        description = f"Aanvragen: {request_text(y.request_days(w))}\n{days}"
        lines += ["BEGIN:VEVENT", f"UID:{w.start:%Y%m%d}-{w.end:%Y%m%d}-{slug(y.name)}@verlofmania", f"DTSTAMP:{stamp}",
                  f"DTSTART;VALUE=DATE:{w.start:%Y%m%d}", f"DTEND;VALUE=DATE:{w.end + timedelta(1):%Y%m%d}",
                  f"SUMMARY:{esc(f'Verlof {y.name} ({state})')}", f"DESCRIPTION:{esc(description)}",
                  "TRANSP:TRANSPARENT", "END:VEVENT"]
    lines.append("END:VCALENDAR")
    return "\r\n".join(fold(l) for l in lines) + "\r\n"


def export_ics(y: Year, plan: list, status: dict, adjusted: set) -> Path:
    """Bewaart het plan als .ics in Downloads; openen zet het in je agenda"""
    folder = Path.home() / "Downloads"
    target = (folder if folder.is_dir() else Path.home()) / f"verlof-{slug(y.name)}-{y.year}.ics"
    target.write_text(plan_ics(y, plan, status, adjusted), newline="")
    return target


def request_text(days: list) -> str:
    """Zoals requestText() in de app: "ma 12/07 – vr 16/07, ma 19/07"; een weekend ertussen splitst de reeks"""
    runs = []
    for d in days:
        if runs and runs[-1][1] + timedelta(1) == d:
            runs[-1][1] = d
        else:
            runs.append([d, d])
    return ", ".join(day(a) if a == b else f"{day(a)} – {day(b)}" for a, b in runs)


def strategy(year: Year, kind: str) -> list:
    return year.bridges() if kind == "bridges" else year.longest() if kind == "longest" else year.plan(int(kind[4:]))


MONTHS = ["januari", "februari", "maart", "april", "mei", "juni", "juli", "augustus", "september", "oktober", "november", "december"]


def day(d: date) -> str:
    return f"{WEEKDAYS[d.weekday()]} {d:%d/%m}"


STRATEGIES = [
    ("bridges", "Brugdagen", "kort verlof met het hoogste rendement"),
    ("longest", "Langste vakantie", "per aantal verlofdagen de langste periode"),
    ("plan2", "Jaarplan: 2 lange periodes", "bv. zomer + winter met je hele budget"),
    ("plan4", "Jaarplan: 4 periodes", "een vakantie per seizoen"),
    ("plan6", "Jaarplan: 6 periodes", "om de 2 maanden er even tussenuit"),
    ("plan10", "Jaarplan: 10 periodes", "alle bruggen pakken + enkele langere"),
    ("together", "Samen vrij", "periodes waarin jullie allebei vrij zijn, met zo weinig mogelijk verlofdagen samen"),
    ("mine", "Mijn plan", "wat je hebt gekozen (Enter haalt eruit)"),
]
