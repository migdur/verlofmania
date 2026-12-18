import os
import shutil
import tempfile
from datetime import date
from pathlib import Path

import verlofplan
from verlofplan import Window, Year, adjust_in_plan, plan_ics, plan_together, sort_rows, today, together, together_ratio, decode_plan, request_text, import_profile, parse_date, read_plan, read_profile, slug, sync, write_plan

UGENT = Path(__file__).with_name("ugent-2027.xlsx")  # UGent 2027 zoals in de app, met Naam "Voorbeeld"


def test_parse_date():
    assert parse_date(46465.0) == date(2027, 3, 19)
    assert parse_date("19/03/2027") == date(2027, 3, 19)
    assert parse_date("2027-3-9") == date(2027, 3, 9)
    assert parse_date("31/02/2027") is None
    assert parse_date("morgen") is None


def test_read_profile_ugent():
    y, errors, warnings, name = read_profile(UGENT)
    assert (errors, warnings, name) == ([], [], "Voorbeeld")
    assert y.budget == 38 and y.available == 38 - 5
    assert y.free[date(2027, 3, 19)].startswith("Dies Natalis")
    assert y.work[-1] == date(2027, 12, 24)  # 27-31/12 compensatieverlof
    # Hemelvaart do 6/5 + opgelegde brug vr 7/5: ma 3/5 t/m wo 5/5 nemen = za 1/5 t/m zo 9/5
    assert Window(date(2027, 5, 1), date(2027, 5, 9), 3) in y.windows
    assert y.bridges()[0] == Window(date(2027, 7, 16), date(2027, 7, 25), 1)
    # do 6/5 t/m ma 17/5: Hemelvaart, opgelegde brug, weekends en Pinkstermaandag; aanvragen ma 10/5 - vr 14/5
    w = Window(date(2027, 5, 6), date(2027, 5, 17), 5)
    assert request_text(y.request_days(w)) == "ma 10/05 – vr 14/05"
    assert all(len(y.request_days(x)) == x.cost for x in y.windows[:500])
    plan = y.plan(4)  # zelfde uitkomst als de app (plan.js)
    assert sum(w.length for w in plan) == 73 and sum(w.cost for w in plan) == 33
    assert all(a.end < b.start for a, b in zip(plan, plan[1:]))
    assert sum(w.length for w in y.plan(6)) >= 73


def test_read_profile_not_excel():
    bad = Path(tempfile.mkdtemp()) / "geen-excel.xlsx"
    bad.write_text("dit is geen zip")
    y, errors, _, _ = read_profile(bad)
    assert y is None and "geen leesbaar" in errors[0]


def test_import_profile():
    tmp = Path(tempfile.mkdtemp())
    verlofplan.PROFILES = tmp / "profielen"
    download = tmp / "Voorbeeld-2027 (1).xlsx"  # zo bewaart een browser een tweede download
    shutil.copyfile(UGENT, download)
    target, errors = import_profile(download)
    assert errors == [] and target == tmp / "profielen" / "Voorbeeld-2027.xlsx" and target.read_bytes() == UGENT.read_bytes()
    bad = tmp / "kapot.xlsx"
    bad.write_text("geen excel")
    assert import_profile(bad)[0] is None and list((tmp / "profielen").iterdir()) == [target]


# dezelfde tekst staat in de test van de app (pwa/test/plan.test.mjs)
SAMPLE = '{"profiel": "Miguel", "jaar": 2027, "periodes": [{"van": "2027-11-27", "tot": "2027-12-31", "verlofdagen": 20, "status": "goedgekeurd"}]}'


def test_plan_file():
    assert slug("Zoë De Smet") == "Zo-De-Smet" and slug("") == "profiel"  # zoals slug() in plan.js
    w = Window(date(2027, 11, 27), date(2027, 12, 31), 20)
    assert decode_plan(SAMPLE) == ([w], {w: "goedgekeurd"}, set())
    verlofplan.PROFILES = Path(tempfile.mkdtemp())
    y, *_ = read_profile(UGENT)
    assert read_plan(y) == ([], {}, set())
    first = Window(date(2027, 7, 16), date(2027, 7, 25), 1)
    write_plan(y, [w, first], {w: "aangevraagd"})
    assert (verlofplan.PROFILES / "plan-Voorbeeld-2027.json").exists()
    assert read_plan(y) == ([first, w], {first: "gepland", w: "aangevraagd"}, set())
    # een periode die de app als aangepast markeerde, blijft dat na opslaan op de desktop
    plan_text = verlofplan.plan_file(y).read_text().replace('"status": "aangevraagd"', '"status": "aangevraagd", "aangepast": true')
    verlofplan.plan_file(y).write_text(plan_text)
    plan, status, adjusted = read_plan(y)
    assert adjusted == {w}
    write_plan(y, plan, status, adjusted)
    assert read_plan(y)[2] == {w} and '"aangepast": true' in verlofplan.plan_file(y).read_text()


def test_sync_with_fake_rclone():
    tmp = Path(tempfile.mkdtemp())
    verlofplan.PROFILES = tmp / "profielen"
    log = tmp / "calls"
    fake = tmp / "bin" / "rclone"
    fake.parent.mkdir()
    fake.write_text(f'#!/bin/sh\necho "$@" >> {log}\n')
    fake.chmod(0o755)
    path = os.environ["PATH"]
    os.environ["PATH"] = f"{fake.parent}:{path}"
    try:
        assert sync() == ""
        pull, push = log.read_text().splitlines()
        assert pull.startswith(f"copy verlofmania: {tmp}/profielen --update") and "--include *.xlsx --include plan-*.json" in pull
        assert push.startswith(f"copy {tmp}/profielen verlofmania: --update") and "*.xlsx" not in push  # Excels gaan nooit terug
        assert "--drive-" not in pull  # anders hangt rclone een {code} aan de remote-naam
        fake.write_text('#!/bin/sh\necho "failed to create oauth client: empty token found" >&2\nexit 1\n')
        assert "nog niet aangemeld" in sync()
        fake.write_text('#!/bin/sh\necho "Error 403: ... disabled.\n  , accessNotConfigured" >&2\nexit 1\n')
        assert "Drive API staat nog niet aan" in sync()
        fake.write_text('#!/bin/sh\necho "Failed to copy: quota exceeded" >&2\nexit 1\n')
        assert sync() == "Synchroniseren mislukt: Failed to copy: quota exceeded"
        os.environ["PATH"] = "/nonexistent"
        assert "niet geïnstalleerd" in sync()
    finally:
        os.environ["PATH"] = path


def test_adjust():
    # dezelfde gevallen als de test van adjust() in de app
    y = Year(38, {date(2027, 7, 21): "21 juli"}, {}, 2027)
    w = Window(date(2027, 7, 17), date(2027, 7, 25), 4)  # ma 19 - vr 23/7 zonder 21/7
    assert y.adjust(w, "end", 1) == Window(date(2027, 7, 17), date(2027, 7, 26), 5)
    assert y.adjust(w, "start", 1) == Window(date(2027, 7, 16), date(2027, 7, 25), 5)
    assert y.adjust(w, "start", -1) == Window(date(2027, 7, 20), date(2027, 7, 25), 3)
    assert y.adjust(Window(date(2027, 7, 16), date(2027, 7, 18), 1), "end", -1) is None
    assert y.adjust(Window(date(2027, 1, 1), date(2027, 1, 4), 1), "start", 1) is None
    # in een plan: status en aangepast gaan mee, overlap wordt geweigerd
    other = Window(date(2027, 7, 27), date(2027, 7, 27), 1)
    plan, status, adjusted = [w, other], {w: "aangevraagd"}, set()
    new, message = adjust_in_plan(y, plan, status, adjusted, w, "end", 1)
    assert message == "" and plan == [new, other] and status == {new: "aangevraagd"} and adjusted == {new}
    assert adjust_in_plan(y, plan, status, adjusted, new, "end", 1) == (None, "Dan overlapt het met di 27/07 → di 27/07 in je plan")
    assert plan == [new, other]


def test_today_override():
    os.environ["VERLOFMANIA_VANDAAG"] = "2027-05-12"
    try:
        assert today() == date(2027, 5, 12)
    finally:
        del os.environ["VERLOFMANIA_VANDAAG"]
    assert today() == date.today()


def test_sort_rows():
    # dezelfde gevallen als de test van sortRows() in de app
    a, b = Window(date(2027, 5, 5), date(2027, 5, 9), 1), Window(date(2027, 7, 16), date(2027, 7, 25), 1)
    c, d = Window(date(2027, 3, 1), date(2027, 3, 7), 5), Window(date(2027, 11, 1), date(2027, 11, 7), 5)
    rows = [b, a, d, c]
    assert sort_rows(rows, "rendement-af") == [b, a, c, d]
    assert sort_rows(rows, "rendement-op") == [c, d, a, b]
    assert sort_rows(rows, "datum-op") == [c, a, b, d]
    assert sort_rows(rows, "datum-af") == [d, b, a, c]
    assert sort_rows(rows, "") == rows and rows == [b, a, d, c]


def test_blocked():
    y = Year(30, {date(2027, 7, 21): "21 juli"}, {}, 2027, blocked={date(2027, 7, 14): "deadline", date(2027, 7, 17): "zaterdag telt niet"})
    assert y.blocked == {date(2027, 7, 14): "deadline"}  # alleen werkdagen kunnen geblokkeerd zijn
    assert all(date(2027, 7, 14) not in y.request_days(w) for w in y.windows)
    w = Window(date(2027, 7, 15), date(2027, 7, 18), 2)
    plan = [w]
    assert adjust_in_plan(y, plan, {}, set(), w, "start", 1) == (None, "Dat kan niet: wo 14/07 is geblokkeerd (deadline)")
    assert plan == [w]


def test_together():
    # dezelfde gevallen als de test van together() in de app
    a = Year(30, {date(2027, 5, 6): "Hemelvaart"}, {date(2027, 5, 7): "brug"}, 2027)
    b = Year(30, {date(2027, 5, 6): "Hemelvaart"}, {}, 2027, blocked={date(2027, 1, 8): "x"})
    rows = together(a, b)
    best, ca, cb = rows[0]
    assert (best, ca, cb) == (Window(date(2027, 5, 6), date(2027, 5, 9), 1), 0, 1) and together_ratio(best) == 8
    assert all((len(a.request_days(w)), len(b.request_days(w))) == (x, y) and x <= 5 and y <= 5 for w, x, y in rows)
    assert together(a, Year(30, {}, {}, 2028)) == []
    # beiden plannen: alleen wie iets aanvraagt krijgt het, tweede keer eruit, overlap wordt geweigerd
    pa, pb = [], [Window(date(2027, 5, 3), date(2027, 5, 4), 2)]
    people = lambda: [(a, pa, {}, set(), ca), (b, pb, {}, set(), cb)]
    assert plan_together(people(), best) == "" and pa == [] and Window(best.start, best.end, 1) in pb
    assert plan_together(people(), best) == "" and pb == [Window(date(2027, 5, 3), date(2027, 5, 4), 2)]
    clash = Window(date(2027, 5, 1), date(2027, 5, 9), 3)
    assert plan_together([(a, pa, {}, set(), 1), (b, pb, {}, set(), 2)], clash).startswith("Je partner heeft al ma 03/05")


def test_plan_ics():
    # zoals de test van planIcs() in de app
    y = Year(30, {}, {}, 2027, name="Zoë, test")
    w = Window(date(2027, 7, 17), date(2027, 7, 27), 7)
    ics = plan_ics(y, [w], {w: "aangevraagd"}, {w}, stamp="20261218T123456Z")
    assert ics.startswith("BEGIN:VCALENDAR\r\n") and ics.endswith("END:VCALENDAR\r\n")
    assert "DTSTART;VALUE=DATE:20270717\r\nDTEND;VALUE=DATE:20270728\r\n" in ics
    assert "UID:20270717-20270727-Zo-test@verlofmania" in ics and "DTSTAMP:20261218T123456Z" in ics
    assert "SUMMARY:Verlof Zoë\\, test (aangevraagd\\, aangepast)" in ics
    assert all(len(line) <= 75 for line in ics.split("\r\n"))
    assert "DESCRIPTION:Aanvragen: ma 19/07 – vr 23/07\\, ma 26/07 – di 27/07\\n11 dagen vrij voor 7 verlofdagen" in ics.replace("\r\n ", "")


def test_extern():
    import extern
    hol = extern.holidays_from_api([
        {"date": "2027-07-25", "localName": "Santiago Apóstol", "name": "Saint James Day", "global": False},
        {"date": "2027-08-15", "localName": "Asunción", "name": "Asunción", "global": True}])
    assert hol == [{"date": "2027-07-25", "name": "Santiago Apóstol (Saint James Day)", "regional": True},
                   {"date": "2027-08-15", "name": "Asunción", "regional": False}]
    assert extern.holidays_in(hol, date(2027, 7, 16), date(2027, 7, 25)) == "zo 25/07 Santiago Apóstol (Saint James Day) (regio)"
    events = extern.events_from_api([
        {"summary": "Citytrip", "start": {"date": "2027-08-12"}, "end": {"date": "2027-08-17"}},   # hele dagen, einde exclusief
        {"summary": "Trouw", "start": {"dateTime": "2027-07-17T14:00:00+02:00"}, "end": {"dateTime": "2027-07-18T01:00:00+02:00"}},
        {"start": {"date": "2027-07-20"}, "end": {"date": "2027-07-21"}}])
    assert events[0] == {"title": "Citytrip", "from": "2027-08-12", "to": "2027-08-16"}
    assert [e["title"] for e in extern.events_in(events, date(2027, 7, 16), date(2027, 7, 25))] == ["Trouw", "(zonder titel)"]
    assert extern.rclone_client("[verlofmania]\ntype = drive\nclient_id = abc.apps\nclient_secret = GOCSPX-x\n") == ("abc.apps", "GOCSPX-x")
    assert extern.rclone_client("[verlofmania]\ntype = drive\n") == (None, None)
    # bestemming: één keer ophalen per land en jaar, daarna uit het bestand
    tmp = Path(tempfile.mkdtemp())
    extern.CONFIG, extern.DEST_FILE = tmp, tmp / "bestemming.json"
    calls = []
    extern._json = lambda url, *a, **k: calls.append(url) or [{"date": "2027-08-15", "localName": "x", "name": "x", "global": True}]
    assert extern.destination_holidays(2027) == []        # nog geen land gekozen
    extern.set_destination("es")
    assert extern.destination_holidays(2027, fetch=False) == [] and calls == []  # alleen wat al bewaard is
    assert extern.destination() == "ES"
    assert extern.destination_holidays(2027)[0]["date"] == "2027-08-15" and extern.destination_holidays(2027)
    assert calls == ["https://date.nager.at/api/v3/PublicHolidays/2027/ES"]
    text = extern.period_extras(extern.destination_holidays(2027), events, date(2027, 7, 16), date(2027, 8, 15))
    assert text == " · [ES] zo 15/08 x · [agenda] za 17/07 Trouw, di 20/07 (zonder titel), do 12/08 Citytrip"


def test_part_time():
    # vaste vrije woensdag: kost niets en is geen werkdag
    y = Year(30, {}, {date(2027, 7, 21): "opgelegd op een woensdag"}, 2027, workdays=[0, 1, 3, 4])
    assert not any(d.weekday() == 2 for d in y.work) and y.available == 30


if __name__ == "__main__":
    test_parse_date(); test_read_profile_ugent(); test_read_profile_not_excel(); test_import_profile(); test_plan_file(); test_sync_with_fake_rclone(); test_adjust(); test_today_override(); test_sort_rows(); test_blocked(); test_together(); test_plan_ics(); test_extern(); test_part_time(); print("ok")
