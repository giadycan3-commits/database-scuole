# Database scuole statali

Database Excel delle scuole statali italiane, costruito dagli open data del Ministero dell'Istruzione e del Merito (anagrafe, anno scolastico 2026/27).

## Contenuto

- `data/scuole_statali_italia.xlsx`: database con fogli per ordine di scuola e per indirizzo della secondaria di II grado.
- `scripts/costruisci_database_pubbliche.py`: costruisce il database dal CSV dell'anagrafe.
- `scripts/estrai_social.py`: cerca nelle home page delle scuole i link ai social (Facebook, Instagram, YouTube, LinkedIn, X, TikTok).
- `.github/workflows/social-scuole.yml`: esegue la ricerca dei social su GitHub Actions.

## Ricerca dei social su GitHub Actions

1. Vai nella scheda **Actions**, scegli **Cerca social delle scuole statali** e clicca **Run workflow**.
2. Per un test, inserisci per esempio `100` nel campo "limit". Lascia `0` per il giro completo.
3. Al termine, scarica l'artefatto `scuole-statali-social` dalla pagina del run.

Il file di risultato contiene la colonna "Social" con i link trovati, nel formato `Piattaforma: URL`.

## Note

- Vengono controllate solo le home page dei siti.
- Il giro completo può durare diverse ore. Il limite di un job su GitHub è di 6 ore.
