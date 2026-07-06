# FinancePlus APP 11_07 - Cartella Streamlit

Pacchetto pronto per **GitHub** e **Streamlit Cloud**.

## Contenuto

- `app.py` - web app Streamlit principale.
- `requirements.txt` - librerie Python da installare.
- `.streamlit/config.toml` - tema grafico blu/rame FinancePlus.
- `data/` - archivio, catalogo, clienti, email, report e upload.
- `docs/` - PDF illustrativo APP 11_07 con confronto e voti.

## Avvio locale

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Avvio su Streamlit Cloud

1. Caricare questa cartella su GitHub.
2. Aprire Streamlit Cloud.
3. Collegare il repository GitHub.
4. Impostare `app.py` come file principale.
5. Deploy.

## Funzioni incluse

| Area | Funzione |
|---|---|
| Dashboard | KPI, moduli, ultimi documenti e tabella voti |
| Carica e classifica | Upload multiplo e classificazione documenti |
| Archivio IA | Salvataggio in `azienda/mese/tipologia` |
| Cerca azienda | Vedi tutto e scarica tutto in ZIP |
| Catalogo IA | Filtro per azienda, tipologia e score |
| Report PDF | Generazione riepilogo archivio |
| Guida | Istruzioni operative e struttura cartelle |

## Naming file

Formato consigliato:

```text
AZIENDA_TIPO_DOCUMENTO_GG-MM-AAAA.estensione
```

Esempio:

```text
BEL_GARDEN_EUROPE_SRL_VISURA_06-07-2026.pdf
```

## Note tecniche

Questa versione usa una classificazione light basata su testo estraibile e parole chiave. Per OCR avanzato su scansioni/immagini si può integrare successivamente un motore OCR dedicato.
