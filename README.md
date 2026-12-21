# Relazioni Tecniche – Impianti Elettrici BT

Il repository contiene due app Streamlit:

| App | Avvio | Uso |
|-----|-------|-----|
| **Relazione Tecnica di Progetto** (nuova) | `streamlit run app_progetti.py` | Relazione di progetto ai sensi del D.M. 37/2008 art. 5 per impianti residenziali, terziari, industriali, di cantiere e infrastrutture di ricarica VE, con dimensionamento e verifica delle linee secondo CEI 64-8 |
| Relazione Tecnica DiCo – ricarica VE | `streamlit run app.py` | Relazione allegata alla DiCo per infrastrutture di ricarica |

## Avvio locale
```bash
python -m venv .venv
source .venv/bin/activate  # (Windows: .venv\Scripts\activate)
pip install -r requirements.txt
streamlit run app_progetti.py
```

## Relazione Tecnica di Progetto – funzionalità
- Compilazione guidata a schede: documento e revisioni, fornitura (POD, sistema TT/TN, Icc CEI 0-21), descrizione e quadri, linee, verifiche, emissione PDF.
- Salvataggio e riapertura del progetto in formato `.json` (per emettere revisioni successive).
- Verifica automatica dell'obbligo di progetto da professionista (D.M. 37/2008 art. 5 c. 2).
- Per ogni linea: Ib, Iz (CEI UNEL 35024/1 – IEC 60364-5-52 con fattori di temperatura e raggruppamento),
  sovraccarico Ib ≤ In ≤ Iz, caduta di tensione con R a temperatura di esercizio, potere di interruzione,
  corrente di cortocircuito minima a fondo linea e tempo ammissibile (K·S/I)², contatti indiretti (TT: Ra·Idn ≤ UL;
  TN: Zs·Ia ≤ U0), sezione PE (tab. 54F), prescrizioni sez. 722 per i circuiti di ricarica VE.
- Bilancio delle potenze con coefficienti Ku e Kc.
- PDF con copertina e cartiglio, elenco revisioni, indice, capitoli normativi, tabelle di calcolo in A4 orizzontale, esito OK/NON OK per ogni verifica.

Struttura del codice:
```
app_progetti.py              interfaccia Streamlit
relazione_progetto/cavi.py   tabelle portate, fattori di correzione, resistenze, tipi di cavo
relazione_progetto/calcoli_bt.py  motore di verifica delle linee
relazione_progetto/testi.py  norme di riferimento e testi tecnici standard
relazione_progetto/documento.py   modello dati del progetto e composizione dei capitoli
relazione_progetto/pdf.py    generazione PDF (ReportLab)
tests/                       test automatici (pytest)
```

Test: `pip install pytest && python -m pytest -q`

## Note tecniche
- Le portate in posa interrata (D1) sono quelle IEC 60364-5-52 a 2,5 K·m/W, più cautelative della CEI UNEL 35026 (1,5 K·m/W).
  Per pose o cavi particolari usare il campo "Iz manuale".
- L'energia specifica passante alla Icc massima (I²t ≤ K²S²) va confermata con le curve del costruttore: inserendo il valore
  I²t nella tabella linee la verifica viene eseguita automaticamente.
- I calcoli sono uno strumento di supporto: i risultati vanno validati dal progettista che firma la relazione.
