// Google Drive: de Excels en planbestanden in de gedeelde map, met de rechten van wie inlogt (Google Identity Services).
// Het toegangstoken blijft alleen in het geheugen: na het herstarten van de app vraagt Synchroniseren opnieuw toegang.

export const CLIENT_ID = "48841500305-6gt9hhki00ves5r4murfkgf3cs0vbarv.apps.googleusercontent.com"; // OAuth-client (Webapplicatie), zie README; leeg = geen Drive-koppeling
export const FOLDER = "1cZ1x3jQVIe7w2URHUoTyeQ8NYEE0VLWs"; // de map Verlofmania
const SCOPE = "https://www.googleapis.com/auth/drive"; // de app moet ook Excels lezen die hij niet zelf aanmaakte
const CALENDAR = "https://www.googleapis.com/auth/calendar.readonly"; // apart gevraagd, pas bij Agenda inlezen
const API = "https://www.googleapis.com/drive/v3";
const UPLOAD = "https://www.googleapis.com/upload/drive/v3";
const SHEET = "application/vnd.google-apps.spreadsheet";
const XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

const tokens = {}; // per scope: {token, expires}
const clients = {};

export const enabled = () => !!CLIENT_ID;
const valid = (scope) => !!tokens[scope] && Date.now() < tokens[scope].expires;
export const connected = () => valid(SCOPE);
// een Excel in de map is een profiel, behalve het lege sjabloon en het slotbestand (~$) van een open Excel
export const isSheet = (f) => f.mimeType === SHEET;
export const isExcel = (f) => (f.mimeType === SHEET || f.name.toLowerCase().endsWith(".xlsx")) && !/^(~\$|sjabloon)/i.test(f.name);

function requestToken(scope) {
  // Alleen vanuit een tik: Google opent een venster om (opnieuw) toegang te geven
  return new Promise((resolve, reject) => {
    if (!window.google?.accounts?.oauth2) return reject(new Error("geen verbinding met Google"));
    const client = (clients[scope] ??= google.accounts.oauth2.initTokenClient({ client_id: CLIENT_ID, scope, callback: () => {} }));
    client.callback = (r) => {
      if (r.error) return reject(new Error(r.error));
      if (!google.accounts.oauth2.hasGrantedAllScopes(r, scope)) return reject(new Error("geen toestemming gegeven"));
      tokens[scope] = { token: r.access_token, expires: Date.now() + (r.expires_in - 60) * 1000 };
      resolve();
    };
    client.error_callback = (e) => reject(new Error(e.type === "popup_closed" ? "aanmelden afgebroken" : e.type || "aanmelden mislukt"));
    client.requestAccessToken({ prompt: "" });
  });
}

export const signIn = () => requestToken(SCOPE);

async function call(url, options = {}, scope = SCOPE) {
  const r = await fetch(url, { ...options, headers: { Authorization: `Bearer ${tokens[scope]?.token}`, ...options.headers } });
  if (r.status === 401) {
    delete tokens[scope];
    throw new Error("opnieuw aanmelden nodig, tik nog eens");
  }
  if (r.status === 403 && scope === CALENDAR) throw new Error("de Google Calendar API staat nog niet aan in het Google Cloud-project");
  if (!r.ok) throw new Error(r.status === 404 ? "map niet gevonden of niet met jou gedeeld" : `Drive gaf fout ${r.status}`);
  return r;
}

export async function list() {
  const q = encodeURIComponent(`'${FOLDER}' in parents and trashed = false`);
  const r = await call(`${API}/files?q=${q}&fields=files(id,name,mimeType,modifiedTime)&pageSize=200&supportsAllDrives=true&includeItemsFromAllDrives=true`);
  return (await r.json()).files;
}

export async function download(f) {
  // Een Google Sheet wordt als .xlsx geëxporteerd, zodat het sjabloon ook in Sheets mag staan
  const url = f.mimeType === SHEET ? `${API}/files/${f.id}/export?mimeType=${encodeURIComponent(XLSX)}`
    : `${API}/files/${f.id}?alt=media&supportsAllDrives=true`;
  return (await call(url)).arrayBuffer();
}

export async function upload(name, text, modifiedTime, id) {
  // modifiedTime = het moment van de laatste planwijziging: daarop beslissen de toestellen wie de nieuwste versie heeft
  const meta = id ? { modifiedTime } : { name, parents: [FOLDER], mimeType: "application/json", modifiedTime };
  const body = new FormData();
  body.append("metadata", new Blob([JSON.stringify(meta)], { type: "application/json" }));
  body.append("file", new Blob([text], { type: "application/json" }));
  const r = await call(`${UPLOAD}/files${id ? `/${id}` : ""}?uploadType=multipart&supportsAllDrives=true&fields=id,modifiedTime`,
    { method: id ? "PATCH" : "POST", body });
  return r.json();
}

export async function replace(id, data) {
  // Een bestaande Excel overschrijven (na bewerken in de app)
  const r = await call(`${UPLOAD}/files/${id}?uploadType=media&supportsAllDrives=true&fields=id,modifiedTime`,
    { method: "PATCH", headers: { "Content-Type": XLSX }, body: data });
  return r.json();
}

export async function calendarEvents(year) {
  // Je afspraken van dat jaar uit je hoofdagenda, alleen lezen; elke keer vanuit een tik (toestemming voor de agenda)
  if (!valid(CALENDAR)) await requestToken(CALENDAR);
  const params = new URLSearchParams({
    timeMin: `${year}-01-01T00:00:00Z`, timeMax: `${year + 1}-01-01T00:00:00Z`, singleEvents: "true", maxResults: "2500",
    fields: "items(summary,start,end)",
  });
  const r = await call(`https://www.googleapis.com/calendar/v3/calendars/primary/events?${params}`, {}, CALENDAR);
  return ((await r.json()).items || []).map(eventDays);
}

export function eventDays(e) {
  // De dagen van een afspraak. Het einde telt niet mee: een hele-dagafspraak eindigt de dag erna, en wat om middernacht eindigt niet op die dag.
  const before = (d) => new Date(Date.parse(`${d}T00:00:00Z`) - 86400000).toISOString().slice(0, 10);
  const from = (e.start.date || e.start.dateTime).slice(0, 10);
  const end = e.end.date || e.end.dateTime.slice(0, 10), midnight = !e.end.date && e.end.dateTime.slice(11, 19) === "00:00:00";
  return { title: e.summary || "(zonder titel)", from, to: (e.end.date || midnight) && end > from ? before(end) : end };
}
