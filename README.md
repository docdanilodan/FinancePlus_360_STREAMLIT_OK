# FinancePlus 360 CLEAN PRO - Streamlit OK

Questa versione risolve l'errore Streamlit Cloud generato dal file desktop Tkinter.

## Perche il vecchio file non parte su Streamlit

Il file desktop importa `tkinter` e crea finestre locali. Streamlit Cloud lavora in ambiente server senza display grafico, quindi mostra errore del tipo:

```text
import tkinter as tk
TclError: no display name and no $DISPLAY environment variable
```

## File corretto da caricare su GitHub

Carica questi file nella root del repository:

- `streamlit_app.py`
- `requirements.txt`
- cartella `.streamlit/config.toml`

## Avvio locale

```bash
pip install -r requirements.txt
streamlit run streamlit_app.py
```

## Funzioni incluse

- Dashboard
- Nuovo Cliente
- Lettura Report PDF / Visura e compilazione automatica dati azienda
- Elenco Clienti
- Gestione Documenti
- Archivio temporaneo documenti non abbinati
- Anti-duplicati SHA256
- Gestione Richieste
- Mail multi-account IMAP
- Account preimpostati:
  - pratiche@financeplus.tech
  - d.dangelo@financeplus.tech
- Mittenti autorizzati precaricati
- Salvataggio configurazione mail
- Salvataggio email `.eml`
- Eliminazione opzionale mail dal server dopo salvataggio allegati
- Report PDF cliente
- Export CSV clienti
- Backup ZIP archivio
- Predisposizione Google Drive / pCloud

## Nota importante sulle password

La configurazione viene salvata in `financeplus_data/mail_config.json`.
Per uso professionale su server pubblico, e meglio usare `st.secrets` o un servizio cloud sicuro.

## Nota importante sull'archivio Streamlit Cloud

Su Streamlit Cloud lo spazio locale puo essere temporaneo. Per archivio stabile usare Google Drive, pCloud o database esterno.
