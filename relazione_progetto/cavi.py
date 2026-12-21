"""Dati tabellari dei cavi in rame per il dimensionamento BT.

Fonti (da verificare sempre con l'edizione della norma in uso e con i dati del costruttore):
- Portate Iz0: IEC 60364-5-52 tabelle B.52.2 ... B.52.5 e B.52.10/B.52.12 (metodo E),
  recepite in Italia da CEI 64-8/5 e CEI UNEL 35024/1 (posa in aria, 30 °C).
- Posa interrata (metodo D1): IEC 60364-5-52, terreno 20 °C e resistività 2,5 K·m/W.
  La CEI UNEL 35026 assume 1,5 K·m/W e dà portate più alte: il valore qui adottato è quindi
  cautelativo. Per pose particolari l'utente può imporre Iz manualmente.
- Fattori di temperatura: IEC 60364-5-52 tab. B.52.14 (aria) e B.52.15 (terreno).
- Fattori di raggruppamento: IEC 60364-5-52 tab. B.52.17 (righe 1 e 4).
- Resistenze dei conduttori a 20 °C: IEC 60228 (classe 5, corde flessibili; classe 2, corde rigide).
- Coefficiente K (I²t ≤ K²S²): CEI 64-8/4 art. 434 / IEC 60364-4-43 tab. 43A.
"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Dict, List, Optional

SEZIONI_MM2: List[float] = [1.5, 2.5, 4, 6, 10, 16, 25, 35, 50, 70, 95, 120, 150, 185, 240]

# ---------------------------------------------------------------------------
# Metodi di installazione (riferimento IEC 60364-5-52, tab. B.52.1 / CEI 64-8 tab. 52C)
# ---------------------------------------------------------------------------
METODI_POSA: Dict[str, str] = {
    "A1": "A1 – Cavi unipolari in tubo in parete termicamente isolante",
    "A2": "A2 – Cavo multipolare in tubo in parete termicamente isolante",
    "B1": "B1 – Cavi unipolari in tubo su/in parete (o canale)",
    "B2": "B2 – Cavo multipolare in tubo su/in parete (o canale)",
    "C": "C – Cavo fissato direttamente su parete",
    "E": "E – Cavo multipolare in aria libera / passerella perforata",
    "D1": "D1 – Cavo in tubo interrato",
}

# Portate Iz0 [A] in rame: chiave (isolante, conduttori caricati) -> metodo -> lista allineata a SEZIONI_MM2.
# None = valore non tabellato per quella sezione/metodo.
_N = None
PORTATE_CU: Dict[tuple, Dict[str, List[Optional[float]]]] = {
    ("PVC", 2): {
        "A1": [14.5, 19.5, 26, 34, 46, 61, 80, 99, 119, 151, 182, 210, 240, 273, 320],
        "A2": [14, 18.5, 25, 32, 43, 57, 75, 92, 110, 139, 167, 192, 219, 248, 291],
        "B1": [17.5, 24, 32, 41, 57, 76, 101, 125, 151, 192, 232, 269, _N, _N, _N],
        "B2": [16.5, 23, 30, 38, 52, 69, 90, 111, 133, 168, 201, 232, 258, 294, 344],
        "C": [19.5, 27, 36, 46, 63, 85, 112, 138, 168, 213, 258, 299, 344, 392, 461],
        "E": [22, 30, 40, 51, 70, 94, 119, 148, 180, 232, 282, 328, 379, 434, 514],
        "D1": [22, 29, 38, 47, 63, 81, 104, 125, 148, 183, 216, 246, 278, 312, 361],
    },
    ("PVC", 3): {
        "A1": [13.5, 18, 24, 31, 42, 56, 73, 89, 108, 136, 164, 188, 216, 245, 286],
        "A2": [13, 17.5, 23, 29, 39, 52, 68, 83, 99, 125, 150, 172, 196, 223, 261],
        "B1": [15.5, 21, 28, 36, 50, 68, 89, 110, 134, 171, 207, 239, _N, _N, _N],
        "B2": [15, 20, 27, 34, 46, 62, 80, 99, 118, 149, 179, 206, 225, 255, 297],
        "C": [17.5, 24, 32, 41, 57, 76, 96, 119, 144, 184, 223, 259, 299, 341, 403],
        "E": [18.5, 25, 34, 43, 60, 80, 101, 126, 153, 196, 238, 276, 319, 364, 430],
        "D1": [18, 24, 31, 39, 52, 67, 86, 103, 122, 151, 179, 203, 230, 258, 297],
    },
    ("EPR", 2): {
        "A1": [19, 26, 35, 45, 61, 81, 106, 131, 158, 200, 241, 278, 318, 362, 424],
        "A2": [18.5, 25, 33, 42, 57, 76, 99, 121, 145, 183, 220, 253, 290, 329, 386],
        "B1": [23, 31, 42, 54, 75, 100, 133, 164, 198, 253, 306, 354, _N, _N, _N],
        "B2": [22, 30, 40, 51, 69, 91, 119, 146, 175, 221, 265, 305, 334, 384, 459],
        "C": [24, 33, 45, 58, 80, 107, 138, 171, 209, 269, 328, 382, 441, 506, 599],
        "E": [26, 36, 49, 63, 86, 115, 149, 185, 225, 289, 352, 410, 473, 542, 641],
        "D1": [25, 33, 43, 53, 71, 91, 116, 139, 164, 203, 239, 271, 306, 343, 395],
    },
    ("EPR", 3): {
        "A1": [17, 23, 31, 40, 54, 73, 95, 117, 141, 179, 216, 249, 285, 324, 380],
        "A2": [16.5, 22, 30, 38, 51, 68, 89, 109, 130, 164, 197, 227, 259, 295, 346],
        "B1": [20, 28, 37, 48, 66, 88, 117, 144, 175, 222, 269, 312, _N, _N, _N],
        "B2": [19.5, 26, 35, 44, 60, 80, 105, 128, 154, 194, 233, 268, 300, 340, 398],
        "C": [22, 30, 40, 52, 71, 96, 119, 147, 179, 229, 278, 322, 371, 424, 500],
        "E": [23, 32, 42, 54, 75, 100, 127, 158, 192, 246, 298, 346, 399, 456, 538],
        "D1": [21, 28, 36, 44, 58, 75, 96, 115, 135, 167, 197, 223, 251, 281, 324],
    },
}

# Fattori di correzione per temperatura ambiente (aria, rif. 30 °C) e terreno (rif. 20 °C)
K_TEMP_ARIA = {
    "PVC": {10: 1.22, 15: 1.17, 20: 1.12, 25: 1.06, 30: 1.00, 35: 0.94, 40: 0.87, 45: 0.79, 50: 0.71, 55: 0.61, 60: 0.50},
    "EPR": {10: 1.15, 15: 1.12, 20: 1.08, 25: 1.04, 30: 1.00, 35: 0.96, 40: 0.91, 45: 0.87, 50: 0.82, 55: 0.76, 60: 0.71},
}
K_TEMP_TERRENO = {
    "PVC": {10: 1.10, 15: 1.05, 20: 1.00, 25: 0.95, 30: 0.89, 35: 0.84, 40: 0.77},
    "EPR": {10: 1.07, 15: 1.04, 20: 1.00, 25: 0.96, 30: 0.93, 35: 0.89, 40: 0.85},
}

# Raggruppamento: riga 1 (fascio in aria, su superficie, incassati o in tubo/canale)
_K_GRUPPO_FASCIO = {1: 1.00, 2: 0.80, 3: 0.70, 4: 0.65, 5: 0.60, 6: 0.57, 7: 0.54, 8: 0.52, 9: 0.50, 12: 0.45, 16: 0.41, 20: 0.38}
# Raggruppamento: riga 4 (strato singolo su passerella perforata) – usato per il metodo E
_K_GRUPPO_PASSERELLA = {1: 1.00, 2: 0.88, 3: 0.82, 4: 0.77, 5: 0.75, 6: 0.73, 7: 0.73, 8: 0.72, 9: 0.72}

# Resistenza del conduttore a 20 °C [ohm/km] – IEC 60228
R20_CLASSE5 = [13.3, 7.98, 4.95, 3.30, 1.91, 1.21, 0.780, 0.554, 0.386, 0.272, 0.206, 0.161, 0.129, 0.106, 0.0801]
R20_CLASSE2 = [12.1, 7.41, 4.61, 3.08, 1.83, 1.15, 0.727, 0.524, 0.387, 0.268, 0.193, 0.153, 0.124, 0.0991, 0.0754]
# Reattanza indicativa per cavi multipolari/unipolari affiancati a 50 Hz [ohm/km]
X_50HZ = [0.118, 0.109, 0.101, 0.0955, 0.0861, 0.0817, 0.0813, 0.0783, 0.0779, 0.0751, 0.0762, 0.0740, 0.0745, 0.0752, 0.0742]

ALFA_CU = 0.00393  # 1/°C


@dataclass(frozen=True)
class TipoCavo:
    sigla: str
    isolante: str          # "PVC" (70 °C) oppure "EPR" (90 °C, HEPR/XLPE)
    tensione: str          # Uo/U
    classe_conduttore: int  # 5 = flessibile, 2 = rigido
    descrizione: str

    @property
    def theta_max(self) -> float:
        return 70.0 if self.isolante == "PVC" else 90.0

    @property
    def k_cto(self) -> float:
        """Coefficiente K per la verifica I²t ≤ K²S² (rame)."""
        return 115.0 if self.isolante == "PVC" else 143.0


TIPI_CAVO: Dict[str, TipoCavo] = {
    "FG16OR16": TipoCavo("FG16OR16", "EPR", "0,6/1 kV", 5, "Multipolare HEPR G16, guaina PVC R16, CPR Cca-s3,d1,a3"),
    "FG16R16": TipoCavo("FG16R16", "EPR", "0,6/1 kV", 5, "Unipolare HEPR G16, guaina PVC R16, CPR Cca-s3,d1,a3"),
    "FG16OM16": TipoCavo("FG16OM16", "EPR", "0,6/1 kV", 5, "Multipolare HEPR G16, guaina LSZH M16, CPR Cca-s1b,d1,a1"),
    "FG16M16": TipoCavo("FG16M16", "EPR", "0,6/1 kV", 5, "Unipolare HEPR G16, guaina LSZH M16, CPR Cca-s1b,d1,a1"),
    "FG18OM16": TipoCavo("FG18OM16", "EPR", "0,6/1 kV", 5, "Multipolare HEPR G18, guaina LSZH M16, CPR B2ca-s1a,d1,a1"),
    "FG17": TipoCavo("FG17", "EPR", "450/750 V", 5, "Unipolare senza guaina HEPR G17, LSZH, CPR Cca-s1b,d1,a1"),
    "FS17": TipoCavo("FS17", "PVC", "450/750 V", 5, "Unipolare senza guaina PVC S17, CPR Cca-s3,d1,a3"),
    "H07V-K": TipoCavo("H07V-K", "PVC", "450/750 V", 5, "Unipolare senza guaina PVC (non CPR: solo se preesistente)"),
    "N1VV-K": TipoCavo("N1VV-K", "PVC", "0,6/1 kV", 5, "Multipolare/unipolare PVC con guaina PVC"),
    "FTG18OM16": TipoCavo("FTG18OM16", "EPR", "0,6/1 kV", 5, "Resistente al fuoco PH120 (circuiti di sicurezza)"),
}


def _idx(sezione: float) -> int:
    for i, s in enumerate(SEZIONI_MM2):
        if abs(s - float(sezione)) < 1e-6:
            return i
    raise ValueError(f"Sezione {sezione} mm² non unificata. Sezioni ammesse: {SEZIONI_MM2}")


def _interp_tabella(tab: Dict[int, float], t: float) -> float:
    keys = sorted(tab)
    if t <= keys[0]:
        return tab[keys[0]]
    if t >= keys[-1]:
        return tab[keys[-1]]
    for a, b in zip(keys, keys[1:]):
        if a <= t <= b:
            return tab[a] + (tab[b] - tab[a]) * (t - a) / (b - a)
    return 1.0


def k_temperatura(isolante: str, temperatura: float, interrato: bool) -> float:
    tab = (K_TEMP_TERRENO if interrato else K_TEMP_ARIA)[isolante]
    return _interp_tabella(tab, temperatura)


def k_raggruppamento(n_circuiti: int, metodo: str) -> float:
    """Fattore di raggruppamento: per D1 restituisce 1 (usare k aggiuntivo manuale, tab. B.52.18/19)."""
    n = max(1, int(n_circuiti))
    if metodo == "D1":
        return 1.0
    tab = _K_GRUPPO_PASSERELLA if metodo == "E" else _K_GRUPPO_FASCIO
    keys = sorted(tab)
    # valore cautelativo: primo valore tabellato con n_tab >= n
    for k in keys:
        if n <= k:
            return tab[k]
    return tab[keys[-1]]


def portata_iz0(isolante: str, conduttori_caricati: int, metodo: str, sezione: float) -> float:
    tab = PORTATE_CU[(isolante, 3 if conduttori_caricati >= 3 else 2)]
    if metodo not in tab:
        raise ValueError(f"Metodo di posa {metodo} non previsto")
    v = tab[metodo][_idx(sezione)]
    if v is None:
        raise ValueError(f"Portata non tabellata per {sezione} mm² con metodo {metodo}: inserire Iz manuale")
    return float(v)


def resistenza_ohm_km(sezione: float, theta: float, classe: int = 5) -> float:
    r20 = (R20_CLASSE5 if classe == 5 else R20_CLASSE2)[_idx(sezione)]
    return r20 * (1.0 + ALFA_CU * (theta - 20.0))


def reattanza_ohm_km(sezione: float) -> float:
    return X_50HZ[_idx(sezione)]


def sezione_pe_minima(sezione_fase: float) -> float:
    """CEI 64-8/5 tab. 54F (PE nella stessa conduttura, stesso materiale)."""
    s = float(sezione_fase)
    if s <= 16:
        return s
    if s <= 35:
        return 16.0
    return s / 2.0
