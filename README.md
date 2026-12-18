# Verlofmania

Plant verlof zo dat je met zo weinig mogelijk verlofdagen zo lang mogelijk vrij bent. Profielen (één Excel per persoon
per jaar) en plannen staan in een gedeelde Google Drive-map, zodat telefoon en desktop gelijk lopen.

- `pwa/`: de app voor de telefoon, live op https://migdur.github.io/verlofmania/ (zie `pwa/README.md`).
  GitHub Pages publiceert alleen deze map, via `.github/workflows/pages.yml`.
- `verlofmania.py` (TUI), `verlofmania_gui.py` (venster) en `verlofplan.py` (gedeelde logica): de desktoptools.
  Ze lezen hetzelfde Excel-sjabloon en planbestand als de app.

## Desktop

Elke `.xlsx` in `~/.config/verlofmania/profielen` is een profiel; het plan staat ernaast als `plan-<Naam>-<Jaar>.json`.
`~/.local/bin/verlofmania` en `verlofmania-gui` zijn links naar de scripts hier.

## Synchroniseren met Google Drive (rclone)

Eenmalig:

    sudo apt install rclone
    rclone config create verlofmania drive client_id=<Client ID> client_secret=<Client secret> scope=drive root_folder_id=1cZ1x3jQVIe7w2URHUoTyeQ8NYEE0VLWs

Client ID en secret komen van een eigen client van type **Desktop app** in het Google Cloud-project van de app (pwa/README.md):
de gedeelde client van rclone zelf haalt vaak de inloglimiet van Google. Het commando opent de browser om in te loggen. Daarna halen beide tools bij het starten,
na elke planwijziging en met Synchroniseren (`r` in de TUI) de nieuwste Excels en plannen op en zetten ze nieuwere plannen
terug. De nieuwste wijziging wint, net als in de app. Zonder rclone werken de tools gewoon lokaal.

## Tests

    python3 test_verlofmania.py      # desktop, draait ook zonder rclone
    npm --prefix pwa test            # app (eerst eenmalig: npm --prefix pwa install)
