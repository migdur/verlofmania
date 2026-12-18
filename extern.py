"""
Extern - Bestemming (feestdagen per land, Nager.Date) en Google Agenda (alleen lezen) voor de desktoptools, zoals in de app.
Alles blijft in ~/.config/verlofmania op deze computer, niet in Drive. De agenda gebruikt de Desktop-client van de
rclone-remote 'verlofmania'; de eerste keer opent de browser om toestemming te geven.
"""
import base64
import hashlib
import json
import os
import re
import secrets
import subprocess
import urllib.error
import urllib.parse
import urllib.request
import webbrowser
from datetime import date, timedelta
from http.server import BaseHTTPRequestHandler, HTTPServer

from verlofplan import CONFIG, REMOTE, day

DEST_FILE = CONFIG / "bestemming.json"  # {"cc": "ES", "years": {"2027": [{"date", "name", "regional"}]}}
AGENDA_FILE = CONFIG / "agenda.json"  # {"2027": {"fetched": ..., "events": [{"title", "from", "to"}]}}
TOKEN_FILE = CONFIG / "google-agenda.json"  # {"refresh_token": ...}, alleen leesbaar voor jou
NAGER = "https://date.nager.at/api/v3"
SCOPE = "https://www.googleapis.com/auth/calendar.readonly"


def _load(path, fallback):
    try:
        return json.loads(path.read_text())
    except (OSError, ValueError):
        return fallback


def _save(path, value, private=False):
    CONFIG.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=1))
    if private:
        os.chmod(path, 0o600)


def _json(url, data=None, headers=None):
    request = urllib.request.Request(url, data=urllib.parse.urlencode(data).encode() if data else None, headers=headers or {})
    with urllib.request.urlopen(request, timeout=20) as r:
        return json.loads(r.read())


# ---- bestemming

def countries() -> list:
    """[(landcode, naam)] van Nager.Date, op naam gesorteerd; OSError als er geen verbinding is"""
    return sorted(((c["countryCode"], c["name"]) for c in _json(f"{NAGER}/AvailableCountries")), key=lambda c: c[1])


def destination() -> str:
    return _load(DEST_FILE, {}).get("cc", "")


def set_destination(cc: str):
    _save(DEST_FILE, {"cc": cc.upper(), "years": {}})


def destination_holidays(year: int, fetch: bool = True) -> list:
    """De feestdagen van het gekozen land in dat jaar; de eerste keer opgehaald en daarna bewaard (ook offline).
    fetch=False: alleen wat al bewaard is (bij het laden mag de tool niet op het internet wachten). OSError als ophalen mislukt."""
    stored = _load(DEST_FILE, {})
    if not stored.get("cc"):
        return []
    if str(year) not in stored.setdefault("years", {}):
        if not fetch:
            return []
        stored["years"][str(year)] = holidays_from_api(_json(f"{NAGER}/PublicHolidays/{year}/{stored['cc']}"))
        _save(DEST_FILE, stored)
    return stored["years"][str(year)]


def holidays_from_api(items: list) -> list:
    # zoals in de app: lokale naam met de Engelse erbij, regionale feestdagen gemarkeerd
    return [{"date": h["date"], "name": h["name"] if h["localName"] == h["name"] else f"{h['localName']} ({h['name']})",
             "regional": not h.get("global", True)} for h in items]


def holidays_in(holidays: list, start: date, end: date) -> str:
    return ", ".join(f"{day(date.fromisoformat(h['date']))} {h['name']}{' (regio)' if h['regional'] else ''}"
                     for h in holidays if start <= date.fromisoformat(h["date"]) <= end)


# ---- agenda

def agenda_events(year: int) -> list:
    return _load(AGENDA_FILE, {}).get(str(year), {}).get("events", [])


def events_in(events: list, start: date, end: date) -> list:
    hits = [e for e in events if date.fromisoformat(e["from"]) <= end and date.fromisoformat(e["to"]) >= start]
    return sorted(hits, key=lambda e: e["from"])


def events_from_api(items: list) -> list:
    """Google-afspraken als {title, from, to}; een hele-dagafspraak eindigt (exclusief) de dag erna"""
    def until(e):
        if "date" in e["end"]:
            return str(date.fromisoformat(e["end"]["date"]) - timedelta(1))
        return e["end"]["dateTime"][:10]
    return [{"title": e.get("summary") or "(zonder titel)", "from": (e["start"].get("date") or e["start"]["dateTime"])[:10],
             "to": until(e)} for e in items]


def rclone_client(text: str) -> tuple:
    """(client_id, client_secret) uit de uitvoer van 'rclone config show verlofmania'"""
    found = dict(re.findall(r"^(client_id|client_secret)\s*=\s*(\S+)", text, re.M))
    return found.get("client_id"), found.get("client_secret")


def _client() -> tuple:
    result = subprocess.run(["rclone", "config", "show", REMOTE.rstrip(":")], capture_output=True, text=True)
    client = rclone_client(result.stdout)
    if not all(client):
        raise RuntimeError("geen Google-client gevonden in de rclone-remote 'verlofmania' (zie README)")
    return client


def _authorize(client_id: str, secret: str) -> str:
    """Toestemming via de browser (loopback zoals Google voorschrijft voor desktop-apps); geeft het refresh-token"""
    verifier = secrets.token_urlsafe(48)
    challenge = base64.urlsafe_b64encode(hashlib.sha256(verifier.encode()).digest()).rstrip(b"=").decode()
    state, answer = secrets.token_urlsafe(16), {}

    class Handler(BaseHTTPRequestHandler):
        def do_GET(self):
            answer.update(urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query))
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.end_headers()
            self.wfile.write("<p>Verlofmania: klaar, je kan dit venster sluiten.</p>".encode())

        def log_message(self, *args):  # geen uitvoer in de terminal
            pass

    server = HTTPServer(("127.0.0.1", 0), Handler)
    server.timeout = 300
    redirect = f"http://127.0.0.1:{server.server_port}"
    webbrowser.open("https://accounts.google.com/o/oauth2/v2/auth?" + urllib.parse.urlencode({
        "client_id": client_id, "redirect_uri": redirect, "response_type": "code", "scope": SCOPE, "access_type": "offline",
        "prompt": "consent", "state": state, "code_challenge": challenge, "code_challenge_method": "S256"}))
    server.handle_request()
    server.server_close()
    if answer.get("state") != [state] or "code" not in answer:
        raise RuntimeError("geen toestemming gekregen" + (f" ({answer['error'][0]})" if "error" in answer else ""))
    token = _json("https://oauth2.googleapis.com/token", {
        "code": answer["code"][0], "client_id": client_id, "client_secret": secret, "redirect_uri": redirect,
        "grant_type": "authorization_code", "code_verifier": verifier})
    return token["refresh_token"]


def _access_token() -> str:
    client_id, secret = _client()
    refresh = _load(TOKEN_FILE, {}).get("refresh_token")
    if refresh:
        try:
            return _json("https://oauth2.googleapis.com/token", {
                "refresh_token": refresh, "client_id": client_id, "client_secret": secret, "grant_type": "refresh_token"})["access_token"]
        except urllib.error.HTTPError as e:
            if e.code not in (400, 401):  # 400 invalid_grant: ingetrokken of verlopen, dan opnieuw toestemming vragen
                raise
    refresh = _authorize(client_id, secret)
    _save(TOKEN_FILE, {"refresh_token": refresh}, private=True)
    return _access_token()


def read_agenda(year: int) -> list:
    """Je afspraken van dat jaar uit je hoofdagenda (alleen lezen), bewaard op deze computer; RuntimeError met uitleg"""
    params = urllib.parse.urlencode({"timeMin": f"{year}-01-01T00:00:00Z", "timeMax": f"{year + 1}-01-01T00:00:00Z",
                                     "singleEvents": "true", "maxResults": "2500", "fields": "items(summary,start,end)"})
    try:
        items = _json(f"https://www.googleapis.com/calendar/v3/calendars/primary/events?{params}",
                      headers={"Authorization": f"Bearer {_access_token()}"}).get("items", [])
    except urllib.error.HTTPError as e:
        raise RuntimeError("de Google Calendar API staat nog niet aan in het Google Cloud-project" if e.code == 403
                           else f"Google Agenda gaf fout {e.code}") from e
    except OSError as e:
        raise RuntimeError(f"geen verbinding ({e})") from e
    events = events_from_api(items)
    stored = _load(AGENDA_FILE, {})
    stored[str(year)] = {"fetched": str(date.today()), "events": events}
    _save(AGENDA_FILE, stored, private=True)
    return events


def period_extras(holidays: list, events: list, start: date, end: date) -> str:
    """De extra regels van de app-kaarten als tekst voor een tabelcel: feestdagen op de bestemming en agenda-afspraken"""
    text = ""
    if hol := holidays_in(holidays, start, end):
        text += f" · [{destination()}] {hol}"
    if ev := events_in(events, start, end):
        shown = ", ".join(f"{day(date.fromisoformat(e['from']))} {e['title']}" for e in ev[:3])
        text += f" · [agenda] {shown}{f' +{len(ev) - 3} meer' if len(ev) > 3 else ''}"
    return text
