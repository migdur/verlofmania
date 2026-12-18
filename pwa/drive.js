// Google Drive: de Excels en planbestanden in de gedeelde map, met de rechten van wie inlogt (Google Identity Services).
// Het toegangstoken blijft alleen in het geheugen: na het herstarten van de app vraagt Synchroniseren opnieuw toegang.

export const CLIENT_ID = "48841500305-6gt9hhki00ves5r4murfkgf3cs0vbarv.apps.googleusercontent.com"; // OAuth-client (Webapplicatie), zie README; leeg = geen Drive-koppeling
export const FOLDER = "1cZ1x3jQVIe7w2URHUoTyeQ8NYEE0VLWs"; // de map Verlofmania
const SCOPE = "https://www.googleapis.com/auth/drive"; // de app moet ook Excels lezen die hij niet zelf aanmaakte
const API = "https://www.googleapis.com/drive/v3";
const UPLOAD = "https://www.googleapis.com/upload/drive/v3";
const SHEET = "application/vnd.google-apps.spreadsheet";
const XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

let token = null, expires = 0, client = null;

export const enabled = () => !!CLIENT_ID;
export const connected = () => !!token && Date.now() < expires;
export const isExcel = (f) => (f.mimeType === SHEET || f.name.toLowerCase().endsWith(".xlsx")) && !f.name.startsWith("~$");

export function signIn() {
  // Alleen vanuit een tik: Google opent een venster om (opnieuw) toegang te geven
  return new Promise((resolve, reject) => {
    if (!window.google?.accounts?.oauth2) return reject(new Error("geen verbinding met Google"));
    client ??= google.accounts.oauth2.initTokenClient({ client_id: CLIENT_ID, scope: SCOPE, callback: () => {} });
    client.callback = (r) => {
      if (r.error) return reject(new Error(r.error));
      token = r.access_token;
      expires = Date.now() + (r.expires_in - 60) * 1000;
      resolve();
    };
    client.error_callback = (e) => reject(new Error(e.type === "popup_closed" ? "aanmelden afgebroken" : e.type || "aanmelden mislukt"));
    client.requestAccessToken({ prompt: "" });
  });
}

async function call(url, options = {}) {
  const r = await fetch(url, { ...options, headers: { Authorization: `Bearer ${token}`, ...options.headers } });
  if (r.status === 401) {
    token = null;
    throw new Error("opnieuw aanmelden nodig, tik nog eens op Synchroniseren");
  }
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
  // modifiedTime = het moment van de laatste planwijziging: daarop beslissen app en desktop wie de nieuwste versie heeft
  const meta = id ? { modifiedTime } : { name, parents: [FOLDER], mimeType: "application/json", modifiedTime };
  const body = new FormData();
  body.append("metadata", new Blob([JSON.stringify(meta)], { type: "application/json" }));
  body.append("file", new Blob([text], { type: "application/json" }));
  const r = await call(`${UPLOAD}/files${id ? `/${id}` : ""}?uploadType=multipart&supportsAllDrives=true&fields=id,modifiedTime`,
    { method: id ? "PATCH" : "POST", body });
  return r.json();
}
