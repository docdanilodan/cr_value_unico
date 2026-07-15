# WEB APP CR VALUE UNICO

**Suite Streamlit FinancePlus.Tech per Cliente 360, Centrale Rischi,
bilancio, flussi bancari e valutazione creditizia integrata.**

![Dashboard](assets/screenshots/01_dashboard.png)

## Funzioni principali

- anagrafica cliente univoca per partita IVA o codice fiscale;
- archivio documentale con hash SHA-256 e controllo duplicati;
- importazione PDF, Office, CSV, testo e immagini;
- OCR opzionale per documenti scansiti;
- analisi Centrale Rischi su ultimo mese, 12 mesi e 36 mesi;
- KPI di bilancio, PFN, DSCR e indicatori di sostenibilità;
- analisi dei movimenti di conto corrente;
- score integrato, rating consulenziale e PD stimata;
- report PDF professionali;
- storico analisi e backup ZIP;
- database locale SQLite.

## Avvio rapido

```bash
python -m venv .venv
# Windows: .venv\Scripts\activate
# macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
streamlit run WEB_APP_CR_VALUE_UNICO.py
```

## Struttura

```text
WEB_APP_CR_VALUE_UNICO.py
requirements.txt
packages.txt
.streamlit/config.toml
assets/screenshots/
docs/Guida_WEB_APP_CR_VALUE_UNICO.pdf
web_app_cr_value_unico_data/
```

## Schermate

### Cliente 360
![Cliente 360](assets/screenshots/02_cliente_360.png)

### Analisi Centrale Rischi
![Analisi CR](assets/screenshots/03_analisi_cr.png)

### Valutazione integrata
![Valutazione integrata](assets/screenshots/04_valutazione_integrata.png)

## Documentazione

- [Guida illustrativa PDF](docs/Guida_WEB_APP_CR_VALUE_UNICO.pdf)
- [Procedura di pubblicazione Streamlit](DEPLOY_STREAMLIT.md)
- [Privacy e sicurezza](PRIVACY_E_SICUREZZA.md)

## Avvertenza metodologica

Gli score, le PD, i rating e le stime di finanziabilità sono indicatori
consulenziali interni. Non rappresentano rating ufficiali di Banca d'Italia,
MCC, banche, fintech o altri intermediari. Ogni risultato deve essere
verificato sui documenti originali e valutato da un professionista.

## Aggiornamento 4.1

- caricamento senza filtro di estensione: l'app accetta e archivia qualsiasi file;
- lettura diretta di PDF, DOCX, fogli Excel/CSV/TSV, immagini OCR, ODT, PPTX, RTF, EML e ZIP;
- i formati non interpretabili vengono comunque salvati nel fascicolo con avviso tecnico;
- P.IVA e codice fiscale cliente sono facoltativi;
- chiave interna invisibile per i clienti privi di identificativo fiscale;
- collegamenti e selettori cliente uniformati tra tutte le sezioni.
