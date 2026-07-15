# Privacy e sicurezza

L'applicazione può trattare dati societari, bancari e personali. Prima
dell'utilizzo operativo devono essere adottate misure coerenti con il GDPR e
con le policy interne del titolare del trattamento.

## Presidi minimi

- repository GitHub privato;
- nessun documento cliente o database incluso nel repository;
- accesso autenticato all'applicazione;
- cifratura dei dati a riposo e in transito;
- storage persistente con backup e controllo accessi;
- registro accessi e operazioni;
- tempi di conservazione e cancellazione documentati;
- verifica manuale dei dati estratti tramite OCR;
- separazione tra ambiente dimostrativo e ambiente operativo.

## Streamlit Community Cloud

Il filesystem dell'istanza non deve essere utilizzato come archivio
definitivo. Per produzione collegare database e documenti a servizi
persistenti e protetti, ad esempio PostgreSQL/Supabase e object storage.
