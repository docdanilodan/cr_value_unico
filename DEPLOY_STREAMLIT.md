# Pubblicazione su Streamlit

## 1. Caricamento su GitHub

1. Creare un repository privato.
2. Estrarre lo ZIP.
3. Caricare il contenuto della cartella, mantenendo la struttura.
4. Verificare che il file principale sia `WEB_APP_CR_VALUE_UNICO.py`.

## 2. Distribuzione

Nel pannello Streamlit:

- repository: quello appena creato;
- branch: `main`;
- main file path: `WEB_APP_CR_VALUE_UNICO.py`;
- Python: versione supportata dal servizio.

## 3. Avvio locale

### Windows

```powershell
py -m venv .venv
.venv\Scripts\activate
python -m pip install --upgrade pip
pip install -r requirements.txt
streamlit run WEB_APP_CR_VALUE_UNICO.py
```

### macOS / Linux

```bash
python3 -m venv .venv
source .venv/bin/activate
python3 -m pip install --upgrade pip
pip install -r requirements.txt
streamlit run WEB_APP_CR_VALUE_UNICO.py
```

## 4. Aggiornamenti

Ogni push sul branch collegato aggiorna l'app. Prima di pubblicare:

```bash
python -m py_compile WEB_APP_CR_VALUE_UNICO.py
```
