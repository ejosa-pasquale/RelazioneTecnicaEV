"""Testi tecnici standard della relazione di progetto (modificabili dall'utente nell'app)."""
from __future__ import annotations

from typing import Dict, List

TIPOLOGIE = [
    "Residenziale",
    "Terziario / commerciale",
    "Industriale / artigianale",
    "Infrastruttura di ricarica veicoli elettrici",
    "Cantiere",
]

AMBIENTI_PARTICOLARI: Dict[str, str] = {
    "Locali contenenti bagni o docce (sez. 701)":
        "Nei locali da bagno e doccia (CEI 64-8 sez. 701) si rispettano le zone 0, 1 e 2 con i relativi gradi di "
        "protezione minimi (IPX7 zona 0, IPX4 zone 1-2, IPX5 se soggette a getti d'acqua) e i limiti sui componenti "
        "installabili. Tutti i circuiti del locale sono protetti da interruttore differenziale con Idn ≤ 30 mA e si "
        "realizza il collegamento equipotenziale supplementare delle masse estranee ove richiesto.",
    "Ambienti all'aperto / esterni":
        "Per le installazioni all'aperto i componenti hanno grado di protezione almeno IP44 (IP55 dove esposti a getti "
        "d'acqua), sono resistenti ai raggi UV e alla corrosione; le prese a spina fino a 32 A sono protette da "
        "differenziale con Idn ≤ 30 mA.",
    "Ambienti a maggior rischio in caso d'incendio (sez. 751)":
        "Negli ambienti a maggior rischio in caso d'incendio (CEI 64-8 sez. 751) le condutture sono realizzate con cavi "
        "a bassa emissione di fumi e gas tossici e corrosivi (LSZH) di classe CPR adeguata, i circuiti terminali sono "
        "protetti da differenziale con Idn ≤ 300 mA (≤ 30 mA ove richiesto) e gli involucri hanno grado minimo IP4X.",
    "Alimentazione di veicoli elettrici (sez. 722)":
        "Ogni punto di connessione è alimentato da un circuito dedicato e protetto da un proprio interruttore "
        "differenziale con Idn ≤ 30 mA di tipo B, oppure di tipo A associato a un dispositivo di rilevamento della "
        "corrente continua (RDC-DD 6 mA) conforme a CEI EN IEC 62955, eventualmente integrato nella stazione di "
        "ricarica (CEI 64-8 art. 722.531.3.101). Il circuito è dimensionato per la corrente nominale della stazione "
        "con fattore di utilizzo pari a 1, salvo sistemi di gestione dinamica del carico (art. 722.311).",
    "Cantiere (sez. 704)":
        "L'impianto di cantiere (CEI 64-8 sez. 704) è alimentato da quadri ASC conformi a CEI EN 61439-4; le prese a "
        "spina fino a 32 A sono protette da differenziale con Idn ≤ 30 mA; la tensione di contatto limite assunta è "
        "UL = 25 V; i cavi flessibili sono del tipo H07RN-F o equivalente.",
    "Locali ad uso medico (sez. 710)":
        "Per i locali ad uso medico si rimanda alla CEI 64-8 sez. 710 (gruppi 0, 1 e 2, sistema IT-M per i locali di "
        "gruppo 2, nodo equipotenziale, alimentazione di sicurezza). Gli specifici requisiti sono trattati in elaborato dedicato.",
}

NORME_BASE: List[str] = [
    "Legge 1 marzo 1968 n. 186 – Regola dell'arte per materiali e impianti elettrici",
    "D.M. 22 gennaio 2008 n. 37 – Riordino delle disposizioni in materia di installazione degli impianti",
    "D.Lgs. 9 aprile 2008 n. 81 e s.m.i. – Tutela della salute e della sicurezza nei luoghi di lavoro",
    "D.Lgs. 19 maggio 2016 n. 86 – Attuazione della Direttiva 2014/35/UE (materiale elettrico in bassa tensione)",
    "Regolamento (UE) 305/2011 (CPR) e D.Lgs. 16 giugno 2017 n. 106 – Prodotti da costruzione (cavi)",
    "CEI 64-8:2024 (9ª edizione) – Impianti elettrici utilizzatori a tensione nominale non superiore a 1000 V c.a. e 1500 V c.c.",
    "CEI 0-21 – Regola tecnica di riferimento per la connessione di utenti attivi e passivi alle reti BT",
    "CEI EN 61439-1/-2/-3 – Apparecchiature assiemate di protezione e manovra (quadri BT)",
    "CEI 23-51 – Quadri per uso domestico e similare",
    "CEI EN 60898-1 / CEI EN 60947-2 – Interruttori automatici",
    "CEI EN 61008-1 / CEI EN 61009-1 / CEI EN 62423 – Interruttori differenziali",
    "CEI UNEL 35024/1 e CEI UNEL 35026 – Portate dei cavi in regime permanente",
    "CEI UNEL 35016 – Classi di reazione al fuoco dei cavi (CPR)",
    "CEI UNEL 00722 – Colori distintivi delle anime dei cavi",
    "CEI 64-14 – Guida alle verifiche degli impianti elettrici utilizzatori",
    "CEI EN 61643-11 / CEI EN 62305 (CEI 81-10) – SPD e protezione contro i fulmini (ove applicabile)",
]

NORME_PER_TIPOLOGIA: Dict[str, List[str]] = {
    "Residenziale": [
        "CEI 64-8 Parte 3 cap. 37 – Prestazioni dell'impianto negli ambienti residenziali (livelli 1, 2, 3)",
        "CEI 64-100/1, /2, /3 – Predisposizione per impianti ausiliari e di telecomunicazione negli edifici",
    ],
    "Terziario / commerciale": [
        "D.P.R. 22 ottobre 2001 n. 462 – Verifiche periodiche degli impianti di messa a terra",
        "D.P.R. 1 agosto 2011 n. 151 e D.M. 3 agosto 2015 (Codice di prevenzione incendi), ove l'attività sia soggetta",
        "UNI EN 1838 / UNI 11222 / CEI EN 50172 – Illuminazione di sicurezza",
        "UNI EN 12464-1 – Illuminazione dei luoghi di lavoro in interni",
    ],
    "Industriale / artigianale": [
        "D.P.R. 22 ottobre 2001 n. 462 – Verifiche periodiche degli impianti di messa a terra",
        "CEI EN 60204-1 – Equipaggiamento elettrico delle macchine (interfaccia con l'impianto)",
        "D.P.R. 1 agosto 2011 n. 151 e D.M. 3 agosto 2015 (Codice di prevenzione incendi), ove l'attività sia soggetta",
        "CEI EN 60079-14 / CEI 31-108 – Luoghi con pericolo di esplosione (ove presenti)",
        "UNI EN 1838 / CEI EN 50172 – Illuminazione di sicurezza",
    ],
    "Infrastruttura di ricarica veicoli elettrici": [
        "CEI 64-8 Sezione 722 – Alimentazione dei veicoli elettrici",
        "CEI EN IEC 61851-1 – Sistemi di ricarica conduttiva dei veicoli elettrici: prescrizioni generali",
        "CEI EN IEC 62196 – Spine, prese e connettori per la ricarica conduttiva",
        "CEI EN IEC 62955 – Dispositivi di rilevamento della corrente continua residua (RDC-DD)",
        "D.Lgs. 16 dicembre 2016 n. 257 – Infrastruttura per i combustibili alternativi",
        "Circolare VV.F. prot. n. 15000 del 05/11/2018 – Linee guida per l'installazione di infrastrutture di ricarica",
    ],
    "Cantiere": [
        "CEI 64-8 Sezione 704 – Cantieri di costruzione e demolizione",
        "CEI EN 61439-4 – Quadri per cantiere (ASC)",
        "CEI 64-17 – Guida all'esecuzione degli impianti elettrici nei cantieri",
        "D.P.R. 22 ottobre 2001 n. 462 – Verifiche periodiche degli impianti di messa a terra",
    ],
}


def elenco_norme(tipologia: str, extra: str = "") -> List[str]:
    out = list(NORME_BASE) + NORME_PER_TIPOLOGIA.get(tipologia, [])
    for riga in (extra or "").splitlines():
        riga = riga.strip(" •-\t")
        if riga:
            out.append(riga)
    return out


def testo_premessa(d: dict) -> str:
    return (
        f"La presente relazione tecnica costituisce parte integrante del progetto dell'impianto elettrico "
        f"relativo a: {d.get('oggetto', '')}, presso {d.get('indirizzo', '')}, "
        f"per conto della Committenza {str(d.get('committente', '')).rstrip('.')}.\n\n"
        f"Il progetto è redatto ai sensi dell'art. 5 del D.M. 37/2008 secondo la regola dell'arte (Legge 186/1968), "
        f"intendendosi tale la conformità alle norme CEI applicabili. Il documento descrive le caratteristiche "
        f"dell'impianto, i criteri di dimensionamento adottati e i risultati delle verifiche di calcolo, e "
        f"unitamente agli schemi elettrici e alle planimetrie allegati costituisce il riferimento per l'impresa "
        f"installatrice ai fini della realizzazione e della successiva Dichiarazione di Conformità (art. 7 D.M. 37/2008).\n\n"
        f"Tipologia dell'intervento: {d.get('tipo_intervento', '')}. Destinazione d'uso: {d.get('tipologia', '')}."
    )


def testo_criteri(par: dict) -> str:
    return (
        "Dimensionamento delle condutture. La corrente d'impiego di ciascun circuito è determinata come "
        "Ib = Ku·P / (k·Vn·cosφ), con k = 1 e Vn = 230 V per i circuiti monofase, k = √3 e Vn = 400 V per i "
        "circuiti trifase, Ku coefficiente di utilizzo. La portata della conduttura è Iz = Iz0·k1·k2·k3, dove Iz0 è "
        "la portata tabellare (CEI UNEL 35024/1 per pose in aria a 30 °C; IEC 60364-5-52 metodo D1 per pose "
        "interrate a 20 °C), k1 il fattore di temperatura, k2 il fattore di raggruppamento e k3 un eventuale "
        "fattore aggiuntivo.\n\n"
        "Protezione dal sovraccarico (CEI 64-8 art. 433.2): Ib ≤ In ≤ Iz e If ≤ 1,45·Iz. Per interruttori conformi a "
        "CEI EN 60898-1 (If = 1,45·In) e CEI EN 60947-2 (If = 1,30·In) la seconda condizione è soddisfatta quando In ≤ Iz.\n\n"
        f"Caduta di tensione: ΔV% = k·Ib·L·(R·cosφ + X·sinφ)/Vn·100, con k = 2 in monofase e k = √3 in trifase. "
        f"La resistenza è valutata alla temperatura massima di esercizio dell'isolante (70 °C PVC, 90 °C HEPR/XLPE), "
        f"a favore di sicurezza. Il limite adottato dal punto di consegna all'utilizzatore più lontano è "
        f"{par.get('dv_max_perc', 4):.1f}% (CEI 64-8 art. 525).\n\n"
        "Protezione dal cortocircuito (CEI 64-8 art. 434): il potere di interruzione dei dispositivi è non inferiore "
        "alla corrente di cortocircuito presunta nel punto di installazione; la corrente di guasto minima a fondo "
        "linea, calcolata con fattore di tensione 0,95 e resistenze a temperatura massima, è non inferiore alla "
        "soglia di intervento magnetico istantaneo, così che il tempo di intervento sia inferiore al tempo "
        "ammissibile t = (K·S/I)², con K = 115 per cavi in PVC e K = 143 per cavi in HEPR/XLPE. L'energia specifica "
        "passante alla corrente massima va confermata con le curve I²t del costruttore (I²t ≤ K²S²).\n\n"
        f"Protezione contro i contatti indiretti (CEI 64-8 art. 413.1): nei sistemi TT Ra·Idn ≤ UL con "
        f"UL = {par.get('ul_v', 50):.0f} V; nei sistemi TN Zs·Ia ≤ U0, con Ia corrente che provoca l'intervento entro "
        "i tempi della tab. 41A.\n\n"
        "Conduttori di protezione: sezione secondo CEI 64-8 tab. 54F (S ≤ 16 mm²: SPE = S; 16 < S ≤ 35 mm²: "
        "SPE = 16 mm²; S > 35 mm²: SPE = S/2)."
    )


def testo_contatti_diretti() -> str:
    return (
        "La protezione contro i contatti diretti (protezione principale, CEI 64-8 art. 412) è ottenuta mediante "
        "isolamento delle parti attive e mediante involucri o barriere con grado di protezione almeno IPXXB "
        "(IPXXD sulle superfici orizzontali superiori a portata di mano), rimovibili solo con attrezzo. Come "
        "protezione addizionale, i circuiti prese fino a 32 A e i circuiti terminali indicati nelle tabelle sono "
        "protetti da interruttori differenziali ad alta sensibilità (Idn ≤ 30 mA)."
    )


def testo_verifiche_iniziali() -> str:
    return (
        "A fine lavori l'impresa installatrice esegue le verifiche iniziali previste dalla CEI 64-8 Parte 6 "
        "(guida CEI 64-14), registrandone gli esiti:\n"
        "• esame a vista (scelta e installazione dei componenti, identificazione dei circuiti, gradi di protezione);\n"
        "• prova della continuità dei conduttori di protezione ed equipotenziali;\n"
        "• misura della resistenza di isolamento;\n"
        "• prova di polarità e sequenza delle fasi;\n"
        "• misura della resistenza di terra (TT) o dell'impedenza dell'anello di guasto (TN);\n"
        "• prova di funzionamento dei dispositivi differenziali (corrente e tempo di intervento);\n"
        "• misura della caduta di tensione ove significativa e prove funzionali.\n"
        "Gli esiti sono allegati alla Dichiarazione di Conformità. Per i luoghi di lavoro la messa in esercizio "
        "dell'impianto di terra va trasmessa all'INAIL e all'ASL/ARPA competenti tramite DiCo (D.P.R. 462/2001), "
        "con successive verifiche periodiche."
    )


ALLEGATI_DEFAULT = [
    "Schemi elettrici unifilari dei quadri",
    "Planimetrie con ubicazione di quadri, condutture e utilizzatori",
    "Tabelle di calcolo delle linee (incluse nella presente relazione)",
    "Schede tecniche dei principali componenti",
]
