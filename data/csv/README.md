# Database scuole statali — CSV per ordine e regione

Dati MIM (anagrafe scuole statali, a.s. 2026/27) con sito e social aggiunti. Un file per ordine di scuola e regione, così ogni file si legge per intero (da 1 a circa 600 KB).

Percorso: `data/csv/<ordine>/<regione>.csv`. L'elenco di tutti i file, con il numero di righe, è in `data/csv/indice.csv`.

Ordini: `infanzia`, `primaria`, `secondaria-i-grado`, `istituto-comprensivo`, `licei`, `istituti-tecnici`, `istituti-professionali`, `sec-ii-non-indicato`, `sec-ii-altro`, `altro`.

Regioni (nome del file): `abruzzo`, `basilicata`, `calabria`, `campania`, `emilia-romagna`, `friuli-venezia-g`, `lazio`, `liguria`, `lombardia`, `marche`, `molise`, `piemonte`, `puglia`, `sardegna`, `sicilia`, `toscana`, `umbria`, `veneto` (più, dove presenti, `trentino-alto-adige` e `valle-d-aosta`).

Esempio: i licei della Calabria sono in `data/csv/licei/calabria.csv`.

## Colonne principali
- `CODICESCUOLA`: codice meccanografico (10 caratteri).
- `DESCRIZIONETIPOLOGIAGRADOISTRUZIONESCUOLA`: tipologia, per esempio LICEO CLASSICO o LICEO SCIENTIFICO.
- `Sito usato`: sito ufficiale dell'istituto di riferimento. È uno per istituto: i plessi usano il sito del loro istituto.
- `Social`: link social trovati sulla home del sito (Facebook, Instagram, YouTube, LinkedIn, X, TikTok), nella forma `Piattaforma: URL | ...`. Una cella che inizia con `ERRORE` indica che il sito non si è aperto; una cella vuota indica che il sito si apre ma non ha link social in home.
- `Origine sito`: MIM, corretto a mano, oppure con variante .edu.it.
- `Verifica sito`: se il codice dell'istituto compare nella home (sito verificato) oppure no (da controllare).
- `Nota classificazione`: righe di istituti magistrali e d'arte riclassificate come licei.

## Altri file
- `data/scuole_statali_italia_per_ordine.xlsx`: tutto in un unico Excel, una scheda per ordine.
- `data/siti_da_correggere_per_ordine.xlsx`: istituti con sito non raggiungibile o non verificato.
- `data/correzioni_siti.csv`: correzioni manuali dei siti.

Licenza dei dati di partenza: dati aperti del Ministero dell'Istruzione e del Merito. I link ai social riportano solo quanto pubblicato dalle scuole sulle proprie pagine.
