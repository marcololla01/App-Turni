import calendar
import datetime
import io
import re
import altair as alt
import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from ortools.sat.python import cp_model

# ==========================================
# CONFIGURAZIONE PAGINA E COSTANTI H24
# ==========================================
st.set_page_config(page_title="Ottimizzatore Turni H24 (1-4 Mesi)", layout="wide")

ORE = list(range(24))
ETICHETTE_ORE = [f"{h:02d}:00" for h in ORE]
GIORNI = ["Lun", "Mar", "Mer", "Gio", "Ven", "Sab", "Dom"]

# Fasce orarie di pausa per i soli Full-Time (30 min retribuiti)
SLOT_PRANZO = ["12:00-12:30", "12:30-13:00", "13:00-13:30", "13:30-14:00"]
SLOT_CENA = ["19:00-19:30", "19:30-20:00", "20:00-20:30"]
ORE_BUFFER_PAUSE = {12, 13, 19, 20}  # Buffer fisso +1 sulle ore interessate dalle pause

MAPPA_GIORNI_IT = {
    "lun": "Lun", "lunedi": "Lun", "lunedì": "Lun",
    "mar": "Mar", "martedi": "Mar", "martedì": "Mar",
    "mer": "Mer", "mercoledi": "Mer", "mercoledì": "Mer",
    "gio": "Gio", "giovedi": "Gio", "giovedì": "Gio",
    "ven": "Ven", "venerdi": "Ven", "venerdì": "Ven",
    "sab": "Sab", "sabato": "Sab",
    "dom": "Dom", "domenica": "Dom",
}

TURNI_FT_BASE = [
    ("M_06_14", 8, 6, 14, "Mattina", [(0, h) for h in range(6, 14)]),
    ("M_07_15", 8, 7, 15, "Mattina", [(0, h) for h in range(7, 15)]),
    ("C_08_16", 8, 8, 16, "Mattina", [(0, h) for h in range(8, 16)]),
    ("C_09_17", 8, 9, 17, "Mattina", [(0, h) for h in range(9, 17)]),
    ("P_14_22", 8, 14, 22, "Pomeriggio", [(0, h) for h in range(14, 22)]),
    (
        "N_22_06",
        8,
        22,
        30,
        "Notte",
        [(0, 22), (0, 23)] + [(1, h) for h in range(0, 6)],
    ),
]

TURNI_PT_BASE = [
    ("PT_08_13", 5, 8, 13, "Mattina", [(0, h) for h in range(8, 13)]),
    ("PT_15_20", 5, 15, 20, "Pomeriggio", [(0, h) for h in range(15, 20)]),
]

TURNO_FT_SERA = ("S_16_24", 8, 16, 24, "Pomeriggio", [(0, h) for h in range(16, 24)])
TURNO_PT_SERA = ("PT_19_24", 5, 19, 24, "Pomeriggio", [(0, h) for h in range(19, 24)])

TUTTI_I_TURNI = TURNI_FT_BASE + TURNI_PT_BASE + [TURNO_FT_SERA, TURNO_PT_SERA]
SLOTS_PER_CODICE = {t[0]: t[5] for t in TUTTI_I_TURNI}

MAPPA_ETICHETTE = {
    "M_06_14": "06-14",
    "M_07_15": "07-15",
    "C_08_16": "08-16",
    "C_09_17": "09-17",
    "P_14_22": "14-22",
    "S_16_24": "16-24",
    "N_22_06": "22-06",
    "PT_08_13": "08-13",
    "PT_15_20": "15-20",
    "PT_19_24": "19-24",
}

MAPPA_INVERSA = {}
for k, v in MAPPA_ETICHETTE.items():
    MAPPA_INVERSA[k] = k
    MAPPA_INVERSA[k.upper()] = k
    MAPPA_INVERSA[v] = k

CODICI_ASSENZA = {
    "F": "F", "FERIE": "F",
    "R": "R", "RIPOSO": "R",
    "P": "P", "PERMESSO": "P",
    "M": "M", "MALATTIA": "M",
}


# ==========================================
# CALENDARIO E FESTIVITÀ ITALIANE
# ==========================================
def calcola_pasqua(anno):
    a = anno % 19
    b = anno // 100
    c = anno % 100
    d = b // 4
    e = b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i = c // 4
    k = c % 4
    l = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l) // 451
    mese = (h + l - 7 * m + 114) // 31
    giorno = ((h + l - 7 * m + 114) % 31) + 1
    return datetime.date(anno, mese, giorno)


def festivi_italiani(anno):
    pasqua = calcola_pasqua(anno)
    pasquetta = pasqua + datetime.timedelta(days=1)
    return {
        datetime.date(anno, 1, 1),
        datetime.date(anno, 1, 6),
        pasqua,
        pasquetta,
        datetime.date(anno, 4, 25),
        datetime.date(anno, 5, 1),
        datetime.date(anno, 6, 2),
        datetime.date(anno, 8, 15),
        datetime.date(anno, 11, 1),
        datetime.date(anno, 12, 8),
        datetime.date(anno, 12, 25),
        datetime.date(anno, 12, 26),
    }


def lista_mesi(anno_inizio, mese_inizio, num_mesi):
    mesi = []
    a, m = anno_inizio, mese_inizio
    for _ in range(num_mesi):
        mesi.append((a, m))
        m += 1
        if m > 12:
            m = 1
            a += 1
    return mesi


# ==========================================
# STAGE 2: MICRO-SOLVER SCAGLIONAMENTO PAUSE FT
# ==========================================
def calcola_piano_pause_mese(df_cal, operatori):
    """
    Assegna in modo bilanciato uno slot da 30 min ai soli operatori Full-Time (FT):
    - Turni Mattina/Centrali (M_06_14, M_07_15, C_08_16, C_09_17) -> 12:00-14:00
    - Turni Pomeriggio/Sera (P_14_22, S_16_24) -> 19:00-20:30
    - PT e Notte (N_22_06) esclusi.
    """
    colonne_fisse = {"ID", "Operatore", "Tipo", "Ore_Mese", "Notti", "Weekend/Fest"}
    colonne_giorni = [c for c in df_cal.columns if c not in colonne_fisse]
    tipo_per_id = {op["id"]: op["tipo"] for op in operatori}

    turni_pranzo = {"M_06_14", "M_07_15", "C_08_16", "C_09_17"}
    turni_cena = {"P_14_22", "S_16_24"}

    righe_pause = []
    matrice_pause = {int(r["ID"]): {} for _, r in df_cal.iterrows()}

    for d_idx, col in enumerate(colonne_giorni):
        in_pranzo = []
        in_cena = []
        for _, r in df_cal.iterrows():
            op_id = int(r["ID"])
            cod = str(r[col]).strip()
            if tipo_per_id.get(op_id) != "FT":
                matrice_pause[op_id][col] = "-"
                continue
            if cod in turni_pranzo:
                in_pranzo.append((op_id, r["Operatore"], cod))
            elif cod in turni_cena:
                in_cena.append((op_id, r["Operatore"], cod))
            else:
                matrice_pause[op_id][col] = "-"

        # Scaglionamento circolare sfalsato per giorno (evita di mandare sempre gli stessi alle 12:00)
        in_pranzo_ord = sorted(in_pranzo, key=lambda x: (x[0] + d_idx) % max(1, len(in_pranzo)))
        for idx_p, (op_id, nome_op, cod) in enumerate(in_pranzo_ord):
            slot = SLOT_PRANZO[idx_p % len(SLOT_PRANZO)]
            matrice_pause[op_id][col] = slot

        in_cena_ord = sorted(in_cena, key=lambda x: (x[0] + d_idx) % max(1, len(in_cena)))
        for idx_c, (op_id, nome_op, cod) in enumerate(in_cena_ord):
            slot = SLOT_CENA[idx_c % len(SLOT_CENA)]
            matrice_pause[op_id][col] = slot

    for _, r in df_cal.iterrows():
        op_id = int(r["ID"])
        riga = {"ID": op_id, "Operatore": r["Operatore"], "Tipo": r["Tipo"]}
        tot_p = 0
        for col in colonne_giorni:
            val = matrice_pause[op_id].get(col, "-")
            riga[col] = val
            if val != "-":
                tot_p += 1
        riga["Tot_Pause_Mese"] = tot_p
        righe_pause.append(riga)

    return pd.DataFrame(righe_pause)


# ==========================================
# PARSING FILE INPUT (FABBISOGNO & ANAGRAFICA)
# ==========================================
def genera_template_anagrafica():
    """Genera un template Excel neutro con tutte le colonne contrattuali."""
    dati = [
        {
            "ID": 0, "Nome": "Operatore_01", "Tipo": "FT", "Costo_Orario": 15.0,
            "Max_Giorni": 5, "Esenzione_Notte": "No", "Esenzione_Festivi": "No",
            "Riposo_Fisso": "Si", "Riposo_1": "Lunedì", "Riposo_2": "Martedì",
            "Turno_Fisso_SN": "No", "Tipo_Turno_Fisso": "",
        },
        {
            "ID": 1, "Nome": "Operatore_02", "Tipo": "FT", "Costo_Orario": 15.0,
            "Max_Giorni": 5, "Esenzione_Notte": "Si", "Esenzione_Festivi": "Si",
            "Riposo_Fisso": "Si", "Riposo_1": "Sabato", "Riposo_2": "Domenica",
            "Turno_Fisso_SN": "Si", "Tipo_Turno_Fisso": "08-16",
        },
        {
            "ID": 2, "Nome": "Operatore_03", "Tipo": "PT", "Costo_Orario": 13.0,
            "Max_Giorni": 5, "Esenzione_Notte": "Si", "Esenzione_Festivi": "No",
            "Riposo_Fisso": "No", "Riposo_1": "", "Riposo_2": "",
            "Turno_Fisso_SN": "Si", "Tipo_Turno_Fisso": "08-13",
        },
    ]
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_t = pd.DataFrame(dati)
        df_t.to_excel(writer, sheet_name="Anagrafica", index=False)
        ws = writer.sheets["Anagrafica"]
        for c_idx in range(1, ws.max_column + 1):
            ws.column_dimensions[get_column_letter(c_idx)].width = 18

        dv_tipo = DataValidation(type="list", formula1='"FT,PT"', allow_blank=False)
        dv_si_no = DataValidation(type="list", formula1='"Si,No"', allow_blank=False)
        dv_gg = DataValidation(type="list", formula1='"Lunedì,Martedì,Mercoledì,Giovedì,Venerdì,Sabato,Domenica"', allow_blank=True)
        dv_turni = DataValidation(
            type="list",
            formula1='"06-14,07-15,08-16,09-17,14-22,16-24,22-06,08-13,15-20,19-24"',
            allow_blank=True,
        )
        ws.add_data_validation(dv_tipo)
        ws.add_data_validation(dv_si_no)
        ws.add_data_validation(dv_gg)
        ws.add_data_validation(dv_turni)
        dv_tipo.add("C2:C100")
        dv_si_no.add("F2:H100")
        dv_gg.add("I2:J100")
        dv_si_no.add("K2:K100")
        dv_turni.add("L2:L100")
    return buffer.getvalue()


def carica_matrice_7x24(uploaded_file, scenario="Medio"):
    nome = uploaded_file.name.lower()
    if nome.endswith(".csv"):
        df = pd.read_csv(uploaded_file)
    else:
        xls = pd.ExcelFile(uploaded_file)
        foglio_target = next(
            (s for s in xls.sheet_names if "matrice" in s.lower() or "7x24" in s.lower()),
            xls.sheet_names[0],
        )
        df_raw = pd.read_excel(uploaded_file, sheet_name=foglio_target, header=None)
        header_row = 0
        for idx, row in df_raw.iterrows():
            if row.astype(str).str.contains("Fascia Oraria", case=False, na=False).any():
                header_row = idx
                break
        df = pd.read_excel(uploaded_file, sheet_name=foglio_target, header=header_row)

    df = df[df.iloc[:, 0].astype(str).str.contains(":00", na=False)].head(24).reset_index(drop=True)
    prefisso = "Staff Medio" if scenario == "Medio" else "Staff P80"
    fabb_sett = []
    tabella_vis = pd.DataFrame({"Fascia Oraria": ETICHETTE_ORE})

    for g in GIORNI:
        col_match = [
            c for c in df.columns
            if prefisso.lower() in str(c).lower() and g.lower() in str(c).lower()
        ]
        if not col_match:
            raise ValueError(f"Colonna non trovata per '{prefisso}' e giorno '{g}'.")
        valori = pd.to_numeric(df[col_match[0]], errors="coerce").fillna(1).astype(int).tolist()
        fabb_sett.append(valori)
        tabella_vis[g] = valori

    return fabb_sett, tabella_vis


def normalizza_bool(val):
    return str(val).strip().lower() in ("si", "sì", "yes", "true", "1", "x")


def normalizza_giorno_it(val):
    if pd.isna(val):
        return None
    s = str(val).strip().lower()
    if s in MAPPA_GIORNI_IT:
        return MAPPA_GIORNI_IT[s]
    s3 = s[:3]
    return MAPPA_GIORNI_IT.get(s3, None)


def normalizza_codice_turno(val):
    if pd.isna(val):
        return None
    s = str(val).strip().upper()
    if not s or s == "NAN":
        return None
    if s in MAPPA_INVERSA:
        return MAPPA_INVERSA[s]
    m = re.match(r"^(\d{1,2})(?::00)?\s*[-–/]\s*(\d{1,2})(?::00)?$", s)
    if m:
        h1, h2 = int(m.group(1)), int(m.group(2))
        chiave = f"{h1:02d}-{h2:02d}"
        if chiave in MAPPA_INVERSA:
            return MAPPA_INVERSA[chiave]
    return None


def carica_anagrafica(uploaded_file):
    if uploaded_file.name.lower().endswith(".csv"):
        df = pd.read_csv(uploaded_file)
    else:
        df = pd.read_excel(uploaded_file)

    cols_lower = {c.strip().lower(): c for c in df.columns}
    codici_ft_validi = {t[0] for t in (TURNI_FT_BASE + [TURNO_FT_SERA])}
    codici_pt_validi = {t[0] for t in (TURNI_PT_BASE + [TURNO_PT_SERA])}

    operatori = []
    for _, r in df.iterrows():
        if pd.isna(r[cols_lower["id"]]):
            continue

        nome_op = str(r[cols_lower["nome"]]).strip()
        tipo = str(r[cols_lower["tipo"]]).strip().upper()
        es_notte = normalizza_bool(r[cols_lower["esenzione_notte"]]) if "esenzione_notte" in cols_lower else False
        es_festivi = normalizza_bool(r[cols_lower["esenzione_festivi"]]) if "esenzione_festivi" in cols_lower else False
        rip_fisso = normalizza_bool(r[cols_lower["riposo_fisso"]]) if "riposo_fisso" in cols_lower else False

        giorni_riposo = []
        if rip_fisso:
            for col_key in ("riposo_1", "riposo_2", "riposo_preferito"):
                if col_key in cols_lower:
                    g_norm = normalizza_giorno_it(r[cols_lower[col_key]])
                    if g_norm and g_norm not in giorni_riposo:
                        giorni_riposo.append(g_norm)

        col_tf_sn = next((cols_lower[k] for k in ("turno_fisso_sn", "turno_fisso") if k in cols_lower), None)
        col_tf_tipo = next((cols_lower[k] for k in ("tipo_turno_fisso", "orario_turno_fisso") if k in cols_lower), None)

        has_turno_fisso = normalizza_bool(r[col_tf_sn]) if col_tf_sn else False
        cod_turno_fisso = None
        if has_turno_fisso:
            raw_tf = r[col_tf_tipo] if col_tf_tipo else None
            cod_turno_fisso = normalizza_codice_turno(raw_tf)
            if cod_turno_fisso is None:
                raise ValueError(
                    f"Operatrice '{nome_op}': Turno_Fisso_SN = Si ma Tipo_Turno_Fisso ('{raw_tf}') non riconosciuto. "
                    f"Valori ammessi: {', '.join(MAPPA_ETICHETTE.values())}."
                )
            validi_tipo = codici_ft_validi if tipo == "FT" else codici_pt_validi
            if cod_turno_fisso not in validi_tipo:
                raise ValueError(
                    f"Operatrice '{nome_op}' ({tipo}): il turno fisso '{MAPPA_ETICHETTE[cod_turno_fisso]}' "
                    f"non è compatibile con il contratto {tipo}."
                )

        operatori.append({
            "id": int(r[cols_lower["id"]]),
            "nome": nome_op,
            "tipo": tipo,
            "costo_orario": float(r[cols_lower["costo_orario"]]),
            "max_giorni": int(r[cols_lower["max_giorni"]]),
            "esenzione_notte": es_notte or (tipo == "PT"),
            "esenzione_festivi": es_festivi,
            "riposo_fisso": rip_fisso and len(giorni_riposo) > 0,
            "riposi_fissi_giorni": giorni_riposo,
            "turno_fisso": has_turno_fisso and (cod_turno_fisso is not None),
            "tipo_turno_fisso": cod_turno_fisso,
        })
    return operatori, df


# ==========================================
# FUNZIONI GRAFICI ALTAIR
# ==========================================
def grafico_h24_copertura(df_cop_mese, filtro_giorno):
    if filtro_giorno == "Media Mensile (tutti i giorni)":
        df_plot = df_cop_mese.groupby(["Ora", "Fascia"], as_index=False)[["Fabbisogno", "Attivi"]].mean()
        df_plot["Fabbisogno"] = df_plot["Fabbisogno"].round(2)
        df_plot["Attivi"] = df_plot["Attivi"].round(2)
        titolo = "Media Giornaliera del Mese — Fabbisogno vs Attivi H24"
    elif filtro_giorno.startswith("Media "):
        g_sett = filtro_giorno.replace("Media ", "")
        df_sub = df_cop_mese[df_cop_mese["Giorno_Sett"] == g_sett]
        df_plot = df_sub.groupby(["Ora", "Fascia"], as_index=False)[["Fabbisogno", "Attivi"]].mean()
        df_plot["Fabbisogno"] = df_plot["Fabbisogno"].round(2)
        df_plot["Attivi"] = df_plot["Attivi"].round(2)
        titolo = f"{filtro_giorno} — Fabbisogno vs Attivi H24"
    else:
        df_plot = df_cop_mese[df_cop_mese["Giorno_Label"] == filtro_giorno].copy()
        titolo = f"Giorno {filtro_giorno} — Fabbisogno vs Attivi H24"

    df_long = df_plot.melt(
        id_vars=["Ora", "Fascia"],
        value_vars=["Fabbisogno", "Attivi"],
        var_name="Serie",
        value_name="Operatrici",
    )
    df_long["Serie"] = df_long["Serie"].map({
        "Fabbisogno": "Fabbisogno Ideale",
        "Attivi": "Operatrici Attive",
    })

    scala_colori = alt.Scale(
        domain=["Fabbisogno Ideale", "Operatrici Attive"],
        range=["#E45756", "#4C78A8"],
    )

    area_attivi = (
        alt.Chart(df_plot)
        .mark_area(color="#4C78A8", opacity=0.18)
        .encode(
            x=alt.X("Fascia:N", sort=ETICHETTE_ORE, title="Fascia Oraria"),
            y=alt.Y("Attivi:Q", title="Numero Operatrici"),
        )
    )

    linee = (
        alt.Chart(df_long)
        .mark_line(strokeWidth=3, point=True)
        .encode(
            x=alt.X("Fascia:N", sort=ETICHETTE_ORE, title="Fascia Oraria"),
            y=alt.Y("Operatrici:Q", title="Numero Operatrici"),
            color=alt.Color("Serie:N", scale=scala_colori, title="Curva"),
            tooltip=["Fascia", "Serie", "Operatrici"],
        )
    )

    return (area_attivi + linee).properties(height=340, title=titolo).interactive()


def grafico_radar_capacita(df_cap_mese, nome_mese):
    df_long = df_cap_mese.melt(
        id_vars=["Giorno_Num", "Giorno_Label"],
        value_vars=["In_Turno", "Riposo", "Assenze_FPM"],
        var_name="Stato",
        value_name="Operatrici",
    )
    mappa_stati = {
        "In_Turno": "In Turno",
        "Riposo": "Riposo (R)",
        "Assenze_FPM": "Ferie / Permessi / Malattia",
    }
    df_long["Stato"] = df_long["Stato"].map(mappa_stati)

    ordine_giorni = df_cap_mese["Giorno_Label"].tolist()
    scala_colori = alt.Scale(
        domain=["In Turno", "Riposo (R)", "Ferie / Permessi / Malattia"],
        range=["#2E86AB", "#B0BEC5", "#E45756"],
    )

    return (
        alt.Chart(df_long)
        .mark_bar()
        .encode(
            x=alt.X("Giorno_Label:N", sort=ordine_giorni, title="Giorno del Mese"),
            y=alt.Y("Operatrici:Q", title="Teste Organico", stack="zero"),
            color=alt.Color("Stato:N", scale=scala_colori, title="Stato Organico"),
            order=alt.Order("Stato:N", sort="ascending"),
            tooltip=["Giorno_Label", "Stato", "Operatrici"],
        )
        .properties(height=330, title=f"Radar Capacità Giornaliera — {nome_mese}")
        .interactive()
    )


def grafici_mix_efficienza(df_kpi_mesi):
    tot_fabb = int(df_kpi_mesi["Fabbisogno_h"].sum())
    tot_scop = int(df_kpi_mesi["Ore_Scoperte_h"].sum())
    tot_esub = int(df_kpi_mesi["Ore_Esubero_h"].sum())
    tot_utili = max(0, tot_fabb - tot_scop)

    df_eff = pd.DataFrame([
        {"Categoria": "Ore Nette Utili", "Ore": tot_utili},
        {"Categoria": "Ore Esubero", "Ore": tot_esub},
        {"Categoria": "Ore Scoperte", "Ore": tot_scop},
    ])
    chart_eff = (
        alt.Chart(df_eff)
        .mark_arc(innerRadius=55, outerRadius=105)
        .encode(
            theta=alt.Theta("Ore:Q", stack=True),
            color=alt.Color(
                "Categoria:N",
                scale=alt.Scale(
                    domain=["Ore Nette Utili", "Ore Esubero", "Ore Scoperte"],
                    range=["#2E86AB", "#F4B942", "#E45756"],
                ),
                title="Qualità Copertura",
            ),
            tooltip=["Categoria", "Ore"],
        )
        .properties(height=280, title="Ripartizione Ore (Utili vs Esubero vs Scoperte)")
    )

    tot_ft = int(df_kpi_mesi["Ore_FT_h"].sum())
    tot_pt = int(df_kpi_mesi["Ore_PT_h"].sum())
    df_mix = pd.DataFrame([
        {"Contratto": "Full-Time (8h)", "Ore": tot_ft},
        {"Contratto": "Part-Time (5h)", "Ore": tot_pt},
    ])
    chart_mix = (
        alt.Chart(df_mix)
        .mark_arc(innerRadius=55, outerRadius=105)
        .encode(
            theta=alt.Theta("Ore:Q", stack=True),
            color=alt.Color(
                "Contratto:N",
                scale=alt.Scale(
                    domain=["Full-Time (8h)", "Part-Time (5h)"],
                    range=["#1F4E78", "#52B788"],
                ),
                title="Mix Contrattuale",
            ),
            tooltip=["Contratto", "Ore"],
        )
        .properties(height=280, title="Mix Ore Lavorate (Full-Time vs Part-Time)")
    )
    return chart_eff, chart_mix


def grafico_prima_dopo_malattia(df_confronto_giorno, label_giorno):
    df_long = df_confronto_giorno.melt(
        id_vars=["Ora", "Fascia"],
        value_vars=["Fabbisogno", "Prima_Malattia", "Con_Buco_Malattia", "Dopo_Riparazione"],
        var_name="Curva",
        value_name="Operatrici",
    )
    mappa_curve = {
        "Fabbisogno": "1. Fabbisogno Target",
        "Prima_Malattia": "2. Prima della Malattia",
        "Con_Buco_Malattia": "3. Con Buco Malattia",
        "Dopo_Riparazione": "4. Dopo Riparazione",
    }
    df_long["Curva"] = df_long["Curva"].map(mappa_curve)

    scala = alt.Scale(
        domain=[
            "1. Fabbisogno Target",
            "2. Prima della Malattia",
            "3. Con Buco Malattia",
            "4. Dopo Riparazione",
        ],
        range=["#E45756", "#9E9E9E", "#F4A261", "#2A9D8F"],
    )

    return (
        alt.Chart(df_long)
        .mark_line(strokeWidth=3, point=True)
        .encode(
            x=alt.X("Fascia:N", sort=ETICHETTE_ORE, title="Fascia Oraria"),
            y=alt.Y("Operatrici:Q", title="Operatrici Attive"),
            color=alt.Color("Curva:N", scale=scala, title="Scenario"),
            strokeDash=alt.condition(
                alt.datum.Curva == "1. Fabbisogno Target",
                alt.value([5, 5]),
                alt.value([0]),
            ),
            tooltip=["Fascia", "Curva", "Operatrici"],
        )
        .properties(height=340, title=f"Impatto Malattia e Riparazione — {label_giorno}")
        .interactive()
    )


# ==========================================
# STEP 1: GENERATORE GRIGLIA EXCEL (1-4 MESI)
# ==========================================
def genera_griglia_excel_multimese(operatori, anno_inizio, mese_inizio, num_mesi):
    buffer = io.BytesIO()
    mesi = lista_mesi(anno_inizio, mese_inizio, num_mesi)

    fill_header = PatternFill("solid", fgColor="1F4E78")
    fill_we = PatternFill("solid", fgColor="FCE4D6")
    fill_fest = PatternFill("solid", fgColor="F8CBAD")
    fill_r = PatternFill("solid", fgColor="D9D9D9")
    font_header = Font(bold=True, color="FFFFFF")
    font_we = Font(bold=True, color="833C0C")

    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_prec = pd.DataFrame([
            {"ID": op["id"], "Operatore": op["nome"], "Tipo": op["tipo"], "Turno_Ultimo_Giorno_Prec": ""}
            for op in operatori
        ])
        df_prec.to_excel(writer, sheet_name="Ultimo_Giorno_Prec", index=False)
        ws_prec = writer.sheets["Ultimo_Giorno_Prec"]
        dv_prec = DataValidation(
            type="list",
            formula1='"N_22_06,S_16_24,P_14_22,M_06_14,M_07_15,C_08_16,C_09_17,PT_08_13,PT_15_20,PT_19_24,RIPOSO"',
            allow_blank=True,
        )
        ws_prec.add_data_validation(dv_prec)
        dv_prec.add(f"D2:D{len(operatori) + 1}")
        for col_idx, width in enumerate([8, 20, 8, 26], start=1):
            ws_prec.column_dimensions[get_column_letter(col_idx)].width = width

        for anno, mese in mesi:
            nome_foglio = f"{anno}-{mese:02d}"
            num_gg = calendar.monthrange(anno, mese)[1]
            festivi = festivi_italiani(anno)

            colonne_date = []
            info_giorni = []
            for g in range(1, num_gg + 1):
                dt = datetime.date(anno, mese, g)
                wd = dt.weekday()
                is_fest = dt in festivi
                label = f"{g:02d}/{mese:02d} {GIORNI[wd]}" + ("*" if is_fest else "")
                colonne_date.append(label)
                info_giorni.append((dt, wd, is_fest))

            righe = []
            for op in operatori:
                riga = {"ID": op["id"], "Operatore": op["nome"], "Tipo": op["tipo"]}
                for label, (_, wd, is_fest) in zip(colonne_date, info_giorni):
                    is_rip_sett = op.get("riposo_fisso") and (GIORNI[wd] in op.get("riposi_fissi_giorni", []))
                    is_rip_fest = is_fest and op.get("esenzione_festivi", False)
                    if is_rip_sett or is_rip_fest:
                        riga[label] = "R"
                    else:
                        riga[label] = ""
                righe.append(riga)

            df_mese = pd.DataFrame(righe)
            df_mese.to_excel(writer, sheet_name=nome_foglio, index=False)
            ws = writer.sheets[nome_foglio]

            for c_idx in range(1, 4):
                cell = ws.cell(row=1, column=c_idx)
                cell.fill = fill_header
                cell.font = font_header
                cell.alignment = Alignment(horizontal="center")

            for idx_g, (_, wd, is_fest) in enumerate(info_giorni):
                c_idx = 4 + idx_g
                cell = ws.cell(row=1, column=c_idx)
                cell.alignment = Alignment(horizontal="center")
                if is_fest:
                    cell.fill = fill_fest
                    cell.font = font_we
                elif wd >= 5:
                    cell.fill = fill_we
                    cell.font = font_we
                else:
                    cell.fill = fill_header
                    cell.font = font_header

                for r_idx in range(2, len(operatori) + 2):
                    c_val = ws.cell(row=r_idx, column=c_idx)
                    c_val.alignment = Alignment(horizontal="center")
                    if c_val.value == "R":
                        c_val.fill = fill_r

            dv = DataValidation(type="list", formula1='"F,P,R,M"', allow_blank=True)
            dv.error = "Usa solo i codici consentiti: F (Ferie), P (Permesso), R (Riposo), M (Malattia)."
            dv.errorTitle = "Codice non valido"
            ws.add_data_validation(dv)
            ultima_col = get_column_letter(3 + num_gg)
            dv.add(f"D2:{ultima_col}{len(operatori) + 1}")

            ws.column_dimensions["A"].width = 6
            ws.column_dimensions["B"].width = 18
            ws.column_dimensions["C"].width = 7
            for c_idx in range(4, 4 + num_gg):
                ws.column_dimensions[get_column_letter(c_idx)].width = 11
            ws.freeze_panes = "D2"

    return buffer.getvalue()


# ==========================================
# STEP 2: LETTURA GRIGLIA COMPILATA & PRE-CHECK
# ==========================================
def leggi_griglia_compilata(uploaded_file, operatori):
    xls = pd.ExcelFile(uploaded_file)
    fogli_mesi = sorted([s for s in xls.sheet_names if len(s) == 7 and s[4] == "-" and s[:4].isdigit()])
    if not fogli_mesi:
        raise ValueError("Nessun foglio mensile trovato (formato atteso: 'YYYY-MM', es. '2026-12').")

    stato_iniziale = {
        op["id"]: {"ora_fine_ieri": None, "notte_ieri": False, "lavorati_ultimi_6gg": []}
        for op in operatori
    }
    if "Ultimo_Giorno_Prec" in xls.sheet_names:
        df_prec = pd.read_excel(uploaded_file, sheet_name="Ultimo_Giorno_Prec")
        mappa_fine = {t[0]: t[3] for t in TUTTI_I_TURNI}
        for _, r in df_prec.iterrows():
            op_id = int(r["ID"])
            if op_id in stato_iniziale:
                cod = str(r.get("Turno_Ultimo_Giorno_Prec", "")).strip()
                cod_norm = MAPPA_INVERSA.get(cod, cod)
                if cod_norm in mappa_fine:
                    stato_iniziale[op_id]["ora_fine_ieri"] = mappa_fine[cod_norm]
                    stato_iniziale[op_id]["notte_ieri"] = (cod_norm == "N_22_06")
                    stato_iniziale[op_id]["lavorati_ultimi_6gg"] = [True]

    assenze_per_mese = {}
    for foglio in fogli_mesi:
        anno, mese = map(int, foglio.split("-"))
        num_gg = calendar.monthrange(anno, mese)[1]
        festivi = festivi_italiani(anno)
        df_m = pd.read_excel(uploaded_file, sheet_name=foglio)
        assenze_m = {}

        for op in operatori:
            for d in range(num_gg):
                dt = datetime.date(anno, mese, d + 1)
                wd_str = GIORNI[dt.weekday()]
                if op.get("riposo_fisso") and wd_str in op.get("riposi_fissi_giorni", []):
                    assenze_m[(op["id"], d)] = "R"
                elif dt in festivi and op.get("esenzione_festivi", False):
                    assenze_m[(op["id"], d)] = "R"

        for _, r in df_m.iterrows():
            if pd.isna(r["ID"]):
                continue
            op_id = int(r["ID"])
            for d in range(num_gg):
                col_idx = 3 + d
                if col_idx < len(df_m.columns):
                    val = r.iloc[col_idx]
                    if pd.notna(val) and str(val).strip() != "":
                        raw = str(val).strip().upper()
                        assenze_m[(op_id, d)] = CODICI_ASSENZA.get(raw, raw[:1])

        assenze_per_mese[foglio] = assenze_m

    return fogli_mesi, assenze_per_mese, stato_iniziale


def esegui_precheck(fogli_mesi, assenze_per_mese, operatori):
    errori = []
    avvisi = []
    ft_notte = [
        op for op in operatori
        if op["tipo"] == "FT"
        and not op["esenzione_notte"]
        and not (op.get("turno_fisso") and op.get("tipo_turno_fisso") != "N_22_06")
    ]

    for foglio in fogli_mesi:
        anno, mese = map(int, foglio.split("-"))
        num_gg = calendar.monthrange(anno, mese)[1]
        ass = assenze_per_mese[foglio]

        for d in range(num_gg):
            disp_notte = [op for op in ft_notte if (op["id"], d) not in ass]
            data_str = f"{d+1:02d}/{mese:02d}/{anno}"
            if len(disp_notte) == 0:
                errori.append(f"{data_str}: 0 operatori FT abilitati alla notte disponibili (controlla ferie/riposi/turni fissi/esenzioni festivi).")
            elif len(disp_notte) == 1:
                avvisi.append(f"{data_str}: solo 1 FT disponibile per la notte ({disp_notte[0]['nome']}).")

    return errori, avvisi


# ==========================================
# MOTORE MENSILE A CASCATA (STAGE 1 + BUFFER)
# ==========================================
def risolvi_singolo_mese(
    anno,
    mese,
    operatori,
    fabb_sett,
    assenze_mese,
    stato_prec,
    notti_cum,
    we_cum,
    mattine_cum,
    pomeriggi_cum,
    abilita_serali=True,
    serali_solo_ven_sab=False,
    usa_buffer_pause=True,
    peso_rotazione=800,
    peso_equita=2500,
    tempo_max=20.0,
    is_primo_mese=False,
):
    model = cp_model.CpModel()
    num_gg = calendar.monthrange(anno, mese)[1]
    festivi = festivi_italiani(anno)

    ha_fisso_ft_sera = any(op.get("turno_fisso") and op.get("tipo_turno_fisso") == "S_16_24" for op in operatori)
    ha_fisso_pt_sera = any(op.get("turno_fisso") and op.get("tipo_turno_fisso") == "PT_19_24" for op in operatori)

    includi_serali_ft = abilita_serali or serali_solo_ven_sab or ha_fisso_ft_sera
    includi_serali_pt = abilita_serali or serali_solo_ven_sab or ha_fisso_pt_sera
    turni_ft = TURNI_FT_BASE + ([TURNO_FT_SERA] if includi_serali_ft else [])
    turni_pt = TURNI_PT_BASE + ([TURNO_PT_SERA] if includi_serali_pt else [])

    fabb_mese = []
    giorni_we_fest = []
    date_mese = []
    for d in range(num_gg):
        dt = datetime.date(anno, mese, d + 1)
        date_mese.append(dt)
        wd = dt.weekday()
        is_fest = dt in festivi
        profilo_wd = 6 if is_fest else wd
        riga_f = list(fabb_sett[profilo_wd])
        if usa_buffer_pause:
            for h_p in ORE_BUFFER_PAUSE:
                riga_f[h_p] = riga_f[h_p] + 1
        fabb_mese.append(riga_f)
        if wd >= 5 or is_fest:
            giorni_we_fest.append(d)

    # 1. Variabili decisionali
    x = {}
    lavora = {}
    for op in operatori:
        lista_t = turni_ft if op["tipo"] == "FT" else turni_pt
        for d in range(num_gg):
            for t_idx in range(len(lista_t)):
                x[(op["id"], d, t_idx)] = model.NewBoolVar(f"x_{op['id']}_{d}_{t_idx}")
            lavora[(op["id"], d)] = model.NewBoolVar(f"lav_{op['id']}_{d}")
            model.Add(lavora[(op["id"], d)] == sum(x[(op["id"], d, t)] for t in range(len(lista_t))))

    scoperto = {(d, h): model.NewIntVar(0, 50, f"scop_{d}_{h}") for d in range(num_gg) for h in ORE}
    esubero = {(d, h): model.NewIntVar(0, 50, f"esub_{d}_{h}") for d in range(num_gg) for h in ORE}

    penalita_rotazione = []
    notti_cum_vars = []
    we_cum_vars = []

    # 2. Vincoli individuali
    for op in operatori:
        op_id = op["id"]
        lista_t = turni_ft if op["tipo"] == "FT" else turni_pt
        st_op = stato_prec[op_id]
        is_tf = op.get("turno_fisso", False)
        cod_tf = op.get("tipo_turno_fisso", None)

        for d in range(num_gg):
            if (op_id, d) in assenze_mese:
                model.Add(lavora[(op_id, d)] == 0)

            if is_tf and cod_tf is not None:
                for t_idx, (cod, _, _, _, _, _) in enumerate(lista_t):
                    if cod != cod_tf:
                        model.Add(x[(op_id, d, t_idx)] == 0)
            else:
                if not abilita_serali and not serali_solo_ven_sab:
                    for t_idx, (cod, _, _, _, _, _) in enumerate(lista_t):
                        if cod in ("S_16_24", "PT_19_24"):
                            model.Add(x[(op_id, d, t_idx)] == 0)
                elif serali_solo_ven_sab and date_mese[d].weekday() not in (4, 5):
                    for t_idx, (cod, _, _, _, _, _) in enumerate(lista_t):
                        if cod in ("S_16_24", "PT_19_24"):
                            model.Add(x[(op_id, d, t_idx)] == 0)

        if op["esenzione_notte"]:
            for d in range(num_gg):
                for t_idx, (_, _, _, _, tag, _) in enumerate(lista_t):
                    if tag == "Notte":
                        model.Add(x[(op_id, d, t_idx)] == 0)

        if st_op["ora_fine_ieri"] is not None:
            for t_idx, (_, _, inizio, _, _, _) in enumerate(lista_t):
                if (24 + inizio) - st_op["ora_fine_ieri"] < 11:
                    model.Add(x[(op_id, 0, t_idx)] == 0)

        for d in range(num_gg - 1):
            for t1, (_, _, _, fine1, _, _) in enumerate(lista_t):
                for t2, (_, _, inizio2, _, _, _) in enumerate(lista_t):
                    if (24 + inizio2) - fine1 < 11:
                        model.Add(x[(op_id, d, t1)] + x[(op_id, d + 1, t2)] <= 1)

        storico_6 = [1 if v else 0 for v in st_op["lavorati_ultimi_6gg"][-6:]]
        sequenza_lav = storico_6 + [lavora[(op_id, d)] for d in range(num_gg)]
        for start in range(len(sequenza_lav) - 6):
            model.Add(sum(sequenza_lav[start : start + 7]) <= op["max_giorni"])

        if peso_rotazione > 0 and not is_tf:
            v_matt = model.NewIntVar(0, 200, f"m_cum_{op_id}")
            v_pom = model.NewIntVar(0, 200, f"p_cum_{op_id}")
            diff_mp = model.NewIntVar(0, 200, f"diff_mp_{op_id}")

            model.Add(
                v_matt
                == mattine_cum[op_id]
                + sum(
                    x[(op_id, d, t_idx)]
                    for d in range(num_gg)
                    for t_idx, (_, _, _, _, tag, _) in enumerate(lista_t)
                    if tag == "Mattina"
                )
            )
            model.Add(
                v_pom
                == pomeriggi_cum[op_id]
                + sum(
                    x[(op_id, d, t_idx)]
                    for d in range(num_gg)
                    for t_idx, (_, _, _, _, tag, _) in enumerate(lista_t)
                    if tag == "Pomeriggio"
                )
            )
            model.AddAbsEquality(diff_mp, v_matt - v_pom)
            penalita_rotazione.append(diff_mp * peso_rotazione)

        if op["tipo"] == "FT" and not op["esenzione_notte"] and not (is_tf and cod_tf != "N_22_06"):
            v_notte = model.NewIntVar(0, 150, f"n_cum_{op_id}")
            model.Add(
                v_notte
                == notti_cum[op_id]
                + sum(
                    x[(op_id, d, t_idx)]
                    for d in range(num_gg)
                    for t_idx, (_, _, _, _, tag, _) in enumerate(lista_t)
                    if tag == "Notte"
                )
            )
            notti_cum_vars.append(v_notte)

        rip_gg = set(op.get("riposi_fissi_giorni", [])) if op.get("riposo_fisso") else set()
        if not ({"Sab", "Dom"}.issubset(rip_gg)):
            v_we = model.NewIntVar(0, 150, f"we_cum_{op_id}")
            model.Add(v_we == we_cum[op_id] + sum(lavora[(op_id, d)] for d in giorni_we_fest))
            we_cum_vars.append(v_we)

    # 3. Equità Cumulativa (Notti & Weekend)
    penalita_equita_vars = []
    if len(notti_cum_vars) >= 2 and peso_equita > 0:
        max_n = model.NewIntVar(0, 150, "max_notti_cum")
        min_n = model.NewIntVar(0, 150, "min_notti_cum")
        model.AddMaxEquality(max_n, notti_cum_vars)
        model.AddMinEquality(min_n, notti_cum_vars)
        penalita_equita_vars.append((max_n - min_n) * peso_equita)

    if len(we_cum_vars) >= 2 and peso_equita > 0:
        max_w = model.NewIntVar(0, 150, "max_we_cum")
        min_w = model.NewIntVar(0, 150, "min_we_cum")
        model.AddMaxEquality(max_w, we_cum_vars)
        model.AddMinEquality(min_w, we_cum_vars)
        penalita_equita_vars.append((max_w - min_w) * (peso_equita // 2))

    for d in range(num_gg):
        notti_sera_d = []
        for op in operatori:
            if op["tipo"] == "FT":
                for t_idx, (_, _, _, _, tag, _) in enumerate(turni_ft):
                    if tag == "Notte":
                        notti_sera_d.append(x[(op["id"], d, t_idx)])
        model.Add(sum(notti_sera_d) == 1)

    # 4. Copertura H24
    notte_prec_presente = any(stato_prec[op["id"]]["notte_ieri"] for op in operatori)

    for d in range(num_gg):
        for h in ORE:
            if d == 0 and h <= 5 and is_primo_mese and not notte_prec_presente:
                model.Add(scoperto[(d, h)] == 0)
                model.Add(esubero[(d, h)] == 0)
                continue

            attivi_dh = []
            if d == 0 and h <= 5 and notte_prec_presente:
                attivi_dh.append(sum(1 for op in operatori if stato_prec[op["id"]]["notte_ieri"]))

            for op in operatori:
                lista_t = turni_ft if op["tipo"] == "FT" else turni_pt
                for t_idx, (_, _, _, _, _, slot_list) in enumerate(lista_t):
                    for offset_g, ora_slot in slot_list:
                        if ora_slot == h:
                            d_ass = d - offset_g
                            if 0 <= d_ass < num_gg:
                                attivi_dh.append(x[(op["id"], d_ass, t_idx)])

            somma_attivi = sum(attivi_dh)
            model.Add(somma_attivi >= 1)
            if 0 <= h <= 5:
                model.Add(somma_attivi <= 1)

            target_h = min(fabb_mese[d][h], 1) if (0 <= h <= 5) else fabb_mese[d][h]
            model.Add(somma_attivi + scoperto[(d, h)] - esubero[(d, h)] == target_h)

    # 5. Funzione Obiettivo
    costo_cent = []
    for op in operatori:
        lista_t = turni_ft if op["tipo"] == "FT" else turni_pt
        tie_breaker = op["id"]
        for d in range(num_gg):
            for t_idx, (_, durata_h, _, _, _, _) in enumerate(lista_t):
                costo_cent.append(
                    x[(op["id"], d, t_idx)] * (int(round(op["costo_orario"] * durata_h * 100)) + tie_breaker)
                )

    tot_scop = sum(scoperto.values())
    tot_esub = sum(esubero.values())
    model.Minimize(
        100_000 * tot_scop
        + sum(costo_cent)
        + sum(penalita_rotazione)
        + sum(penalita_equita_vars)
        + 50 * tot_esub
    )

    solver = cp_model.CpSolver()
    solver.parameters.max_time_in_seconds = tempo_max
    solver.parameters.num_search_workers = 8
    status = solver.Solve(model)

    if status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        return {"errore_status": solver.StatusName(status)}

    # Estrazione risultati
    nuovo_stato = {}
    nuovi_notti_cum = dict(notti_cum)
    nuovi_we_cum = dict(we_cum)
    nuovi_mattine_cum = dict(mattine_cum)
    nuovi_pomeriggi_cum = dict(pomeriggi_cum)
    stats_op = {}
    righe_cal = []
    ore_ft_tot = 0
    ore_pt_tot = 0

    colonne_date = [
        f"{d+1:02d}/{mese:02d} {GIORNI[date_mese[d].weekday()]}" + ("*" if date_mese[d] in festivi else "")
        for d in range(num_gg)
    ]

    in_turno_gg = [0] * num_gg
    riposo_gg = [0] * num_gg
    assenze_fpm_gg = [0] * num_gg

    for op in operatori:
        op_id = op["id"]
        lista_t = turni_ft if op["tipo"] == "FT" else turni_pt
        riga = {"ID": op_id, "Operatore": op["nome"], "Tipo": op["tipo"]}

        ore_op, notti_op, we_op, matt_op, pom_op, ferie_op, riposi_op = 0, 0, 0, 0, 0, 0, 0
        lav_giorni = []
        fine_ultimo_gg = None
        notte_ultimo_gg = False

        for d in range(num_gg):
            col_name = colonne_date[d]
            if (op_id, d) in assenze_mese:
                cod_ass = assenze_mese[(op_id, d)]
                riga[col_name] = cod_ass
                lav_giorni.append(False)
                if cod_ass == "F":
                    ferie_op += 1
                    assenze_fpm_gg[d] += 1
                elif cod_ass in ("P", "M"):
                    assenze_fpm_gg[d] += 1
                else:
                    riposi_op += 1
                    riposo_gg[d] += 1
            else:
                assegnato = "R"
                ha_lavorato = False
                for t_idx, (cod, durata_h, _, fine_h, tag, _) in enumerate(lista_t):
                    if solver.Value(x[(op_id, d, t_idx)]) == 1:
                        assegnato = cod
                        ha_lavorato = True
                        ore_op += durata_h
                        if op["tipo"] == "FT":
                            ore_ft_tot += durata_h
                        else:
                            ore_pt_tot += durata_h
                        if tag == "Notte":
                            notti_op += 1
                        elif tag == "Mattina":
                            matt_op += 1
                        elif tag == "Pomeriggio":
                            pom_op += 1
                        if d in giorni_we_fest:
                            we_op += 1
                        if d == num_gg - 1:
                            fine_ultimo_gg = fine_h
                            notte_ultimo_gg = (tag == "Notte")
                        break
                riga[col_name] = assegnato
                lav_giorni.append(ha_lavorato)
                if ha_lavorato:
                    in_turno_gg[d] += 1
                else:
                    riposi_op += 1
                    riposo_gg[d] += 1

        riga["Ore_Mese"] = ore_op
        riga["Notti"] = notti_op
        riga["Weekend/Fest"] = we_op
        righe_cal.append(riga)

        nuovi_notti_cum[op_id] += notti_op
        nuovi_we_cum[op_id] += we_op
        nuovi_mattine_cum[op_id] += matt_op
        nuovi_pomeriggi_cum[op_id] += pom_op
        nuovo_stato[op_id] = {
            "ora_fine_ieri": fine_ultimo_gg,
            "notte_ieri": notte_ultimo_gg,
            "lavorati_ultimi_6gg": (stato_prec[op_id]["lavorati_ultimi_6gg"] + lav_giorni)[-6:],
        }
        stats_op[op_id] = {
            "Ore": ore_op,
            "Mattine": matt_op,
            "Pomeriggi": pom_op,
            "Notti": notti_op,
            "WE_Fest": we_op,
            "Ferie": ferie_op,
            "Riposi": riposi_op,
        }

    righe_cop_h24 = []
    for d in range(num_gg):
        g_sett_lbl = GIORNI[date_mese[d].weekday()]
        for h in ORE:
            target_h = min(fabb_mese[d][h], 1) if (0 <= h <= 5) else fabb_mese[d][h]
            if d == 0 and h <= 5 and is_primo_mese and not notte_prec_presente:
                att_h, scop_h, esub_h = 1, 0, 0
            else:
                scop_h = solver.Value(scoperto[(d, h)])
                esub_h = solver.Value(esubero[(d, h)])
                att_h = target_h - scop_h + esub_h
            righe_cop_h24.append({
                "Giorno_Label": colonne_date[d],
                "Giorno_Sett": g_sett_lbl,
                "Ora": h,
                "Fascia": ETICHETTE_ORE[h],
                "Fabbisogno": target_h,
                "Attivi": att_h,
                "Scoperto": scop_h,
                "Esubero": esub_h,
            })

    df_capacita_gg = pd.DataFrame({
        "Giorno_Num": list(range(1, num_gg + 1)),
        "Giorno_Label": colonne_date,
        "In_Turno": in_turno_gg,
        "Riposo": riposo_gg,
        "Assenze_FPM": assenze_fpm_gg,
    })

    fabb_tot = sum(
        (min(fabb_mese[d][h], 1) if 0 <= h <= 5 else fabb_mese[d][h])
        for d in range(num_gg)
        for h in ORE
        if not (d == 0 and h <= 5 and is_primo_mese and not notte_prec_presente)
    )
    ore_scop = solver.Value(tot_scop)
    ore_esub = solver.Value(tot_esub)
    costo_reale_euro = sum(
        solver.Value(x[(op["id"], d, t_idx)]) * op["costo_orario"] * durata_h
        for op in operatori
        for d in range(num_gg)
        for t_idx, (_, durata_h, _, _, _, _) in enumerate(turni_ft if op["tipo"] == "FT" else turni_pt)
    )

    kpi_mese = {
        "Mese": f"{anno}-{mese:02d}",
        "Stato": solver.StatusName(status),
        "Fabbisogno_h": fabb_tot,
        "Ore_Lavorate_h": fabb_tot - ore_scop + ore_esub,
        "Ore_FT_h": ore_ft_tot,
        "Ore_PT_h": ore_pt_tot,
        "Ore_Scoperte_h": ore_scop,
        "Ore_Esubero_h": ore_esub,
        "Copertura_pct": round(((fabb_tot - ore_scop) / max(1, fabb_tot)) * 100, 1),
        "Costo_Euro": round(costo_reale_euro, 2),
    }

    return {
        "df_cal": pd.DataFrame(righe_cal),
        "df_cop_h24": pd.DataFrame(righe_cop_h24),
        "df_capacita_gg": df_capacita_gg,
        "kpi": kpi_mese,
        "nuovo_stato": nuovo_stato,
        "nuovi_notti_cum": nuovi_notti_cum,
        "nuovi_we_cum": nuovi_we_cum,
        "nuovi_mattine_cum": nuovi_mattine_cum,
        "nuovi_pomeriggi_cum": nuovi_pomeriggi_cum,
        "stats_op": stats_op,
    }


# ==========================================
# STEP 3: EMERGENZA MALATTIA (PROTEZIONE R/F/P)
# ==========================================
def leggi_piano_pubblicato_mese(uploaded_file, nome_foglio):
    df = pd.read_excel(uploaded_file, sheet_name=nome_foglio)
    df = df[pd.to_numeric(df["ID"], errors="coerce").notna()].copy()
    df["ID"] = df["ID"].astype(int)

    colonne_fisse = {"ID", "Operatore", "Tipo", "Ore_Mese", "Notti", "Weekend/Fest"}
    colonne_date = [c for c in df.columns if c not in colonne_fisse]

    piano_orig = {}
    for _, r in df.iterrows():
        op_id = int(r["ID"])
        for d, col in enumerate(colonne_date):
            val = str(r[col]).strip() if pd.notna(r[col]) else "R"
            val_upper = val.upper()
            if val in MAPPA_INVERSA:
                piano_orig[(op_id, d)] = MAPPA_INVERSA[val]
            elif val_upper in CODICI_ASSENZA:
                piano_orig[(op_id, d)] = CODICI_ASSENZA[val_upper]
            else:
                piano_orig[(op_id, d)] = "R"

    return piano_orig, colonne_date


def calcola_attivi_da_piano(piano_dict, operatori, num_gg, escludi_op_giorni=None):
    attivi = [[0] * 24 for _ in range(num_gg)]
    escludi = escludi_op_giorni or set()
    for op in operatori:
        op_id = op["id"]
        for d in range(num_gg):
            if (op_id, d) in escludi:
                continue
            cod = piano_dict.get((op_id, d), "R")
            if cod in SLOTS_PER_CODICE:
                for off, h in SLOTS_PER_CODICE[cod]:
                    if 0 <= d + off < num_gg:
                        attivi[d + off][h] += 1
    return attivi


def ripara_emergenza_malattia(
    anno,
    mese,
    operatori,
    fabb_sett,
    piano_orig,
    colonne_date,
    id_malati,
    giorno_inizio_mal,
    giorno_fine_mal,
    modalita_riparazione="solo_critiche",
    consenti_richiamo_riposo=True,
    abilita_serali=True,
    serali_solo_ven_sab=False,
    usa_buffer_pause=True,
    tempo_max=15.0,
):
    model = cp_model.CpModel()
    num_gg = len(colonne_date)
    festivi = festivi_italiani(anno)

    ha_fisso_ft_sera = any(op.get("turno_fisso") and op.get("tipo_turno_fisso") == "S_16_24" for op in operatori)
    ha_fisso_pt_sera = any(op.get("turno_fisso") and op.get("tipo_turno_fisso") == "PT_19_24" for op in operatori)

    includi_serali_ft = abilita_serali or serali_solo_ven_sab or ha_fisso_ft_sera
    includi_serali_pt = abilita_serali or serali_solo_ven_sab or ha_fisso_pt_sera
    turni_ft = TURNI_FT_BASE + ([TURNO_FT_SERA] if includi_serali_ft else [])
    turni_pt = TURNI_PT_BASE + ([TURNO_PT_SERA] if includi_serali_pt else [])

    fabb_mese = []
    giorni_we_fest = []
    date_mese = []
    for d in range(num_gg):
        dt = datetime.date(anno, mese, d + 1)
        date_mese.append(dt)
        wd = dt.weekday()
        is_fest = dt in festivi
        riga_f = list(fabb_sett[6 if is_fest else wd])
        if usa_buffer_pause:
            for h_p in ORE_BUFFER_PAUSE:
                riga_f[h_p] = riga_f[h_p] + 1
        fabb_mese.append(riga_f)
        if wd >= 5 or is_fest:
            giorni_we_fest.append(d)

    d_start = giorno_inizio_mal - 1
    d_end = giorno_fine_mal - 1

    # 1. Variabili decisionali
    x = {}
    lavora = {}
    for op in operatori:
        lista_t = turni_ft if op["tipo"] == "FT" else turni_pt
        for d in range(num_gg):
            for t_idx in range(len(lista_t)):
                x[(op["id"], d, t_idx)] = model.NewBoolVar(f"x_{op['id']}_{d}_{t_idx}")
            lavora[(op["id"], d)] = model.NewBoolVar(f"lav_{op['id']}_{d}")
            model.Add(lavora[(op["id"], d)] == sum(x[(op["id"], d, t)] for t in range(len(lista_t))))

    scoperto = {(d, h): model.NewIntVar(0, 50, f"scop_{d}_{h}") for d in range(num_gg) for h in ORE}
    esubero = {(d, h): model.NewIntVar(0, 50, f"esub_{d}_{h}") for d in range(num_gg) for h in ORE}

    penalita_perturbazione = []

    # 2. Vincoli individuali e di congelamento
    for op in operatori:
        op_id = op["id"]
        lista_t = turni_ft if op["tipo"] == "FT" else turni_pt
        codici_t = [t[0] for t in lista_t]
        is_tf = op.get("turno_fisso", False)
        cod_tf = op.get("tipo_turno_fisso", None)

        for d in range(num_gg):
            orig = piano_orig.get((op_id, d), "R")
            dt_curr = date_mese[d]

            if d < d_start:
                if orig in codici_t:
                    idx_orig = codici_t.index(orig)
                    model.Add(x[(op_id, d, idx_orig)] == 1)
                else:
                    model.Add(lavora[(op_id, d)] == 0)
                continue

            # Protezione R, F, P durante la malattia: la malattia blocca solo i giorni lavorativi
            if op_id in id_malati and d_start <= d <= d_end:
                model.Add(lavora[(op_id, d)] == 0)
                continue

            is_riposo_fisso_gg = (
                op.get("riposo_fisso", False)
                and (GIORNI[dt_curr.weekday()] in op.get("riposi_fissi_giorni", []))
            )
            is_esente_festivo_gg = (dt_curr in festivi) and op.get("esenzione_festivi", False)

            if orig in ("F", "P", "M") or is_riposo_fisso_gg or is_esente_festivo_gg:
                model.Add(lavora[(op_id, d)] == 0)
                continue

            if orig == "R" and not consenti_richiamo_riposo:
                model.Add(lavora[(op_id, d)] == 0)
                continue

            if is_tf and cod_tf is not None:
                for t_idx, (cod, _, _, _, _, _) in enumerate(lista_t):
                    if cod != cod_tf:
                        model.Add(x[(op_id, d, t_idx)] == 0)
            else:
                if not abilita_serali and not serali_solo_ven_sab:
                    for t_idx, (cod, _, _, _, _, _) in enumerate(lista_t):
                        if cod in ("S_16_24", "PT_19_24"):
                            model.Add(x[(op_id, d, t_idx)] == 0)
                elif serali_solo_ven_sab and dt_curr.weekday() not in (4, 5):
                    for t_idx, (cod, _, _, _, _, _) in enumerate(lista_t):
                        if cod in ("S_16_24", "PT_19_24"):
                            model.Add(x[(op_id, d, t_idx)] == 0)

            if orig in codici_t:
                idx_orig = codici_t.index(orig)
                penalita_perturbazione.append((1 - x[(op_id, d, idx_orig)]) * 5_000)
            elif orig == "R":
                penalita_perturbazione.append(lavora[(op_id, d)] * 20_000)

        if op["esenzione_notte"]:
            for d in range(d_start, num_gg):
                for t_idx, (_, _, _, _, tag, _) in enumerate(lista_t):
                    if tag == "Notte":
                        model.Add(x[(op_id, d, t_idx)] == 0)

        for d in range(max(0, d_start - 1), num_gg - 1):
            for t1, (_, _, _, fine1, _, _) in enumerate(lista_t):
                for t2, (_, _, inizio2, _, _, _) in enumerate(lista_t):
                    if (24 + inizio2) - fine1 < 11:
                        model.Add(x[(op_id, d, t1)] + x[(op_id, d + 1, t2)] <= 1)

        for start in range(num_gg - 6):
            if start + 6 >= d_start:
                model.Add(sum(lavora[(op_id, d)] for d in range(start, start + 7)) <= op["max_giorni"])

    # 3. Vincoli H24 e Notte (da d_start in poi)
    for d in range(d_start, num_gg):
        notti_sera_d = []
        for op in operatori:
            if op["tipo"] == "FT":
                for t_idx, (_, _, _, _, tag, _) in enumerate(turni_ft):
                    if tag == "Notte":
                        notti_sera_d.append(x[(op["id"], d, t_idx)])
        model.Add(sum(notti_sera_d) == 1)

    for d in range(num_gg):
        for h in ORE:
            if d == 0 and h <= 5:
                model.Add(scoperto[(d, h)] == 0)
                model.Add(esubero[(d, h)] == 0)
                continue

            attivi_dh = []
            for op in operatori:
                lista_t = turni_ft if op["tipo"] == "FT" else turni_pt
                for t_idx, (_, _, _, _, _, slot_list) in enumerate(lista_t):
                    for offset_g, ora_slot in slot_list:
                        if ora_slot == h:
                            d_ass = d - offset_g
                            if 0 <= d_ass < num_gg:
                                attivi_dh.append(x[(op["id"], d_ass, t_idx)])

            somma_attivi = sum(attivi_dh)
            if d >= d_start:
                model.Add(somma_attivi >= 1)
                if 0 <= h <= 5:
                    model.Add(somma_attivi <= 1)

            target_h = min(fabb_mese[d][h], 1) if (0 <= h <= 5) else fabb_mese[d][h]
            model.Add(somma_attivi + scoperto[(d, h)] - esubero[(d, h)] == target_h)

    tot_scop_futuro = sum(scoperto[(d, h)] for d in range(d_start, num_gg) for h in ORE)
    tot_esub_futuro = sum(esubero[(d, h)] for d in range(d_start, num_gg) for h in ORE)
    peso_scop = 1_500 if modalita_riparazione == "solo_critiche" else 100_000

    model.Minimize(
        peso_scop * tot_scop_futuro
        + sum(penalita_perturbazione)
        + 10 * tot_esub_futuro
    )

    solver = cp_model.CpSolver()
    solver.parameters.max_time_in_seconds = tempo_max
    solver.parameters.num_search_workers = 8
    status = solver.Solve(model)

    if status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        return {"errore_status": solver.StatusName(status)}

    righe_cal = []
    elenco_modifiche = []
    colleghe_toccate = set()
    piano_nuovo = {}
    tot_slot_colleghe = 0

    for op in operatori:
        op_id = op["id"]
        lista_t = turni_ft if op["tipo"] == "FT" else turni_pt
        riga = {"ID": op_id, "Operatore": op["nome"], "Tipo": op["tipo"]}
        ore_op, notti_op, we_op = 0, 0, 0

        for d, col_name in enumerate(colonne_date):
            orig = piano_orig.get((op_id, d), "R")

            # Se il giorno selezionato per malattia era già R, F o P, NON viene sovrascritto con M
            if op_id in id_malati and d_start <= d <= d_end:
                if orig in ("R", "F", "P"):
                    nuovo_cod = orig
                else:
                    nuovo_cod = "M"
            elif orig in ("F", "P", "M"):
                nuovo_cod = orig
            else:
                nuovo_cod = "R"
                for t_idx, (cod, durata_h, _, _, tag, _) in enumerate(lista_t):
                    if solver.Value(x[(op_id, d, t_idx)]) == 1:
                        nuovo_cod = cod
                        ore_op += durata_h
                        if tag == "Notte":
                            notti_op += 1
                        if d in giorni_we_fest:
                            we_op += 1
                        break

            riga[col_name] = nuovo_cod
            piano_nuovo[(op_id, d)] = nuovo_cod

            if d >= d_start and not (op_id in id_malati and d_start <= d <= d_end):
                tot_slot_colleghe += 1

            if d >= d_start and nuovo_cod != orig:
                orig_lbl = MAPPA_ETICHETTE.get(orig, orig)
                nuovo_lbl = MAPPA_ETICHETTE.get(nuovo_cod, nuovo_cod)
                if op_id in id_malati and d_start <= d <= d_end and nuovo_cod == "M":
                    tipo_mod = "Malattia registrata"
                elif orig == "R" and nuovo_cod != "R":
                    tipo_mod = "Richiamo da Riposo"
                    colleghe_toccate.add(op["nome"])
                elif orig != "R" and nuovo_cod == "R":
                    tipo_mod = "Spostamento a Riposo"
                    colleghe_toccate.add(op["nome"])
                else:
                    tipo_mod = "Cambio fascia oraria"
                    colleghe_toccate.add(op["nome"])

                elenco_modifiche.append({
                    "Giorno": col_name,
                    "Operatore": op["nome"],
                    "Tipo": op["tipo"],
                    "Prima": orig_lbl,
                    "Dopo": nuovo_lbl,
                    "Azione": tipo_mod,
                })

        riga["Ore_Mese"] = ore_op
        riga["Notti"] = notti_op
        riga["Weekend/Fest"] = we_op
        righe_cal.append(riga)

    escludi_mal = {(op_id, d) for op_id in id_malati for d in range(d_start, d_end + 1)}
    att_prima = calcola_attivi_da_piano(piano_orig, operatori, num_gg)
    att_buco = calcola_attivi_da_piano(piano_orig, operatori, num_gg, escludi_op_giorni=escludi_mal)
    att_dopo = calcola_attivi_da_piano(piano_nuovo, operatori, num_gg)

    confronto_giorni = {}
    for d in range(d_start, min(num_gg, d_end + 3)):
        righe_g = []
        for h in ORE:
            target_h = min(fabb_mese[d][h], 1) if (0 <= h <= 5) else fabb_mese[d][h]
            righe_g.append({
                "Ora": h,
                "Fascia": ETICHETTE_ORE[h],
                "Fabbisogno": target_h,
                "Prima_Malattia": att_prima[d][h],
                "Con_Buco_Malattia": att_buco[d][h],
                "Dopo_Riparazione": att_dopo[d][h],
            })
        confronto_giorni[colonne_date[d]] = pd.DataFrame(righe_g)

    n_mod_colleghe = sum(1 for m in elenco_modifiche if m["Azione"] != "Malattia registrata")
    stabilita_pct = round(((tot_slot_colleghe - n_mod_colleghe) / max(1, tot_slot_colleghe)) * 100, 1)

    return {
        "df_cal": pd.DataFrame(righe_cal),
        "df_modifiche": pd.DataFrame(elenco_modifiche),
        "confronto_giorni": confronto_giorni,
        "colleghe_coinvolte": len(colleghe_toccate),
        "n_modifiche_colleghe": n_mod_colleghe,
        "stabilita_pct": stabilita_pct,
        "ore_scoperte_residue": solver.Value(tot_scop_futuro),
    }


# ==========================================
# ESPORTAZIONE EXCEL FORMATTATO + PAUSE + LEGENDA
# ==========================================
def scrivi_foglio_pause_formattato(writer, nome_foglio, df_pause):
    colonne_fisse = {"ID", "Operatore", "Tipo", "Tot_Pause_Mese"}
    colonne_giorni = [c for c in df_pause.columns if c not in colonne_fisse]

    bordo_sottile = Side(border_style="thin", color="BFBFBF")
    bordo = Border(left=bordo_sottile, right=bordo_sottile, top=bordo_sottile, bottom=bordo_sottile)

    fill_header = PatternFill("solid", fgColor="1E6B52")
    fill_pranzo = PatternFill("solid", fgColor="E2EFDA")
    fill_cena = PatternFill("solid", fgColor="FFF2CC")
    fill_vuoto = PatternFill("solid", fgColor="F2F2F2")
    font_header = Font(bold=True, color="FFFFFF", size=10)
    font_bold = Font(bold=True, color="000000", size=10)
    font_normale = Font(color="000000", size=9)
    font_vuoto = Font(color="808080", size=9)

    df_pause.to_excel(writer, sheet_name=nome_foglio, index=False)
    ws = writer.sheets[nome_foglio]
    ws.freeze_panes = "D2"
    ws.row_dimensions[1].height = 24

    for c_idx in range(1, ws.max_column + 1):
        cell = ws.cell(1, c_idx)
        cell.fill = fill_header
        cell.font = font_header
        cell.border = bordo
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        col_name = str(cell.value)
        if c_idx == 1:
            ws.column_dimensions[get_column_letter(c_idx)].width = 5
        elif c_idx == 2:
            ws.column_dimensions[get_column_letter(c_idx)].width = 18
        elif c_idx == 3:
            ws.column_dimensions[get_column_letter(c_idx)].width = 6
        elif col_name in colonne_giorni:
            ws.column_dimensions[get_column_letter(c_idx)].width = 11.5
        else:
            ws.column_dimensions[get_column_letter(c_idx)].width = 14

    for r_idx in range(2, ws.max_row + 1):
        ws.row_dimensions[r_idx].height = 19
        for c_idx in range(1, ws.max_column + 1):
            cell = ws.cell(r_idx, c_idx)
            val = str(cell.value or "").strip()
            cell.border = bordo
            cell.alignment = Alignment(horizontal="left" if c_idx == 2 else "center", vertical="center")
            if c_idx <= 3 or c_idx == ws.max_column:
                cell.font = font_bold if c_idx == 2 else font_normale
            elif val in SLOT_PRANZO:
                cell.fill = fill_pranzo
                cell.font = font_normale
            elif val in SLOT_CENA:
                cell.fill = fill_cena
                cell.font = font_normale
            else:
                cell.fill = fill_vuoto
                cell.font = font_vuoto

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def scrivi_foglio_legenda_turni(writer):
    bordo_sottile = Side(border_style="thin", color="BFBFBF")
    bordo = Border(left=bordo_sottile, right=bordo_sottile, top=bordo_sottile, bottom=bordo_sottile)

    fill_header = PatternFill("solid", fgColor="1F4E78")
    fill_mattina = PatternFill("solid", fgColor="DDEBF7")
    fill_pomeriggio = PatternFill("solid", fgColor="FFF2CC")
    fill_notte = PatternFill("solid", fgColor="203764")
    fill_ferie = PatternFill("solid", fgColor="F8CBAD")
    fill_riposo = PatternFill("solid", fgColor="F2F2F2")
    fill_malattia = PatternFill("solid", fgColor="F4CCCC")
    fill_permesso = PatternFill("solid", fgColor="E2EFDA")

    font_header = Font(bold=True, color="FFFFFF", size=10)
    font_notte = Font(bold=True, color="FFFFFF", size=10)
    font_riposo = Font(bold=True, color="808080", size=10)
    font_bold = Font(bold=True, color="000000", size=10)
    font_normale = Font(color="000000", size=10)

    righe_legenda = [
        {"Codice_Tabellone": "06-14", "Fascia": "Mattina", "Contratto": "Full-Time (8h)", "Orario_Inizio": "06:00", "Orario_Fine": "14:00", "Descrizione": "Turno mattina anticipato (pausa 30m in 12:00-14:00)"},
        {"Codice_Tabellone": "07-15", "Fascia": "Mattina", "Contratto": "Full-Time (8h)", "Orario_Inizio": "07:00", "Orario_Fine": "15:00", "Descrizione": "Turno mattina intermedio (pausa 30m in 12:00-14:00)"},
        {"Codice_Tabellone": "08-16", "Fascia": "Mattina", "Contratto": "Full-Time (8h)", "Orario_Inizio": "08:00", "Orario_Fine": "16:00", "Descrizione": "Turno centrale mattutino (pausa 30m in 12:00-14:00)"},
        {"Codice_Tabellone": "09-17", "Fascia": "Mattina", "Contratto": "Full-Time (8h)", "Orario_Inizio": "09:00", "Orario_Fine": "17:00", "Descrizione": "Turno centrale copertura picco (pausa 30m in 12:00-14:00)"},
        {"Codice_Tabellone": "08-13", "Fascia": "Mattina", "Contratto": "Part-Time (5h)", "Orario_Inizio": "08:00", "Orario_Fine": "13:00", "Descrizione": "Turno Part-Time mattina (nessuna pausa interna)"},
        {"Codice_Tabellone": "14-22", "Fascia": "Pomeriggio", "Contratto": "Full-Time (8h)", "Orario_Inizio": "14:00", "Orario_Fine": "22:00", "Descrizione": "Turno pomeriggio standard (pausa 30m in 19:00-20:30)"},
        {"Codice_Tabellone": "16-24", "Fascia": "Pomeriggio / Sera", "Contratto": "Full-Time (8h)", "Orario_Inizio": "16:00", "Orario_Fine": "24:00", "Descrizione": "Turno serale fino a mezzanotte (pausa 30m in 19:00-20:30)"},
        {"Codice_Tabellone": "15-20", "Fascia": "Pomeriggio", "Contratto": "Part-Time (5h)", "Orario_Inizio": "15:00", "Orario_Fine": "20:00", "Descrizione": "Turno Part-Time pomeriggio (nessuna pausa interna)"},
        {"Codice_Tabellone": "19-24", "Fascia": "Pomeriggio / Sera", "Contratto": "Part-Time (5h)", "Orario_Inizio": "19:00", "Orario_Fine": "24:00", "Descrizione": "Turno Part-Time serale (nessuna pausa interna)"},
        {"Codice_Tabellone": "22-06", "Fascia": "Notte", "Contratto": "Full-Time (8h)", "Orario_Inizio": "22:00", "Orario_Fine": "06:00 (+1g)", "Descrizione": "Presidio notturno H24 (1 operatrice dopo le 24:00)"},
        {"Codice_Tabellone": "R", "Fascia": "Assenza / Riposo", "Contratto": "Tutti", "Orario_Inizio": "-", "Orario_Fine": "-", "Descrizione": "Riposo settimanale o esenzione festività"},
        {"Codice_Tabellone": "F", "Fascia": "Assenza / Riposo", "Contratto": "Tutti", "Orario_Inizio": "-", "Orario_Fine": "-", "Descrizione": "Ferie approvate"},
        {"Codice_Tabellone": "P", "Fascia": "Assenza / Riposo", "Contratto": "Tutti", "Orario_Inizio": "-", "Orario_Fine": "-", "Descrizione": "Permesso"},
        {"Codice_Tabellone": "M", "Fascia": "Assenza / Riposo", "Contratto": "Tutti", "Orario_Inizio": "-", "Orario_Fine": "-", "Descrizione": "Malattia"},
    ]

    df_leg = pd.DataFrame(righe_legenda)
    df_leg.to_excel(writer, sheet_name="Legenda_Turni", index=False)
    ws = writer.sheets["Legenda_Turni"]
    ws.row_dimensions[1].height = 24

    larghezze = [18, 20, 18, 15, 16, 54]
    for c_idx, w in enumerate(larghezze, start=1):
        cell = ws.cell(1, c_idx)
        cell.fill = fill_header
        cell.font = font_header
        cell.border = bordo
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(c_idx)].width = w

    for r_idx in range(2, ws.max_row + 1):
        ws.row_dimensions[r_idx].height = 20
        cod_val = str(ws.cell(r_idx, 1).value).strip()
        for c_idx in range(1, ws.max_column + 1):
            cell = ws.cell(r_idx, c_idx)
            cell.border = bordo
            cell.alignment = Alignment(horizontal="left" if c_idx == 6 else "center", vertical="center")
            cell.font = font_bold if c_idx == 1 else font_normale
            if c_idx == 1:
                if cod_val == "22-06":
                    cell.fill = fill_notte
                    cell.font = font_notte
                elif cod_val in ("06-14", "07-15", "08-16", "09-17", "08-13"):
                    cell.fill = fill_mattina
                elif cod_val in ("14-22", "16-24", "15-20", "19-24"):
                    cell.fill = fill_pomeriggio
                elif cod_val == "R":
                    cell.fill = fill_riposo
                    cell.font = font_riposo
                elif cod_val == "F":
                    cell.fill = fill_ferie
                elif cod_val == "M":
                    cell.fill = fill_malattia
                elif cod_val == "P":
                    cell.fill = fill_permesso


def scrivi_foglio_turni_formattato(writer, nome_foglio, df_cal):
    colonne_fisse = {"ID", "Operatore", "Tipo", "Ore_Mese", "Notti", "Weekend/Fest"}

    bordo_sottile = Side(border_style="thin", color="BFBFBF")
    bordo = Border(left=bordo_sottile, right=bordo_sottile, top=bordo_sottile, bottom=bordo_sottile)

    fill_header = PatternFill("solid", fgColor="1F4E78")
    fill_we = PatternFill("solid", fgColor="FCE4D6")
    fill_fest = PatternFill("solid", fgColor="F4B084")
    fill_tot = PatternFill("solid", fgColor="E9EDF4")

    fill_mattina = PatternFill("solid", fgColor="DDEBF7")
    fill_pomeriggio = PatternFill("solid", fgColor="FFF2CC")
    fill_notte = PatternFill("solid", fgColor="203764")
    fill_ferie = PatternFill("solid", fgColor="F8CBAD")
    fill_riposo = PatternFill("solid", fgColor="F2F2F2")
    fill_malattia = PatternFill("solid", fgColor="F4CCCC")
    fill_altro = PatternFill("solid", fgColor="E2EFDA")

    font_header = Font(bold=True, color="FFFFFF", size=10)
    font_we = Font(bold=True, color="833C0C", size=10)
    font_notte = Font(bold=True, color="FFFFFF", size=10)
    font_riposo = Font(color="808080", size=10)
    font_normale = Font(color="000000", size=10)
    font_bold = Font(bold=True, color="000000", size=10)

    df_vis = df_cal.copy()
    colonne_giorni = [c for c in df_vis.columns if c not in colonne_fisse]
    for col in colonne_giorni:
        df_vis[col] = df_vis[col].replace(MAPPA_ETICHETTE)

    riga_tot = {"ID": "", "Operatore": "TOTALE PRESENTI", "Tipo": ""}
    for col in colonne_giorni:
        riga_tot[col] = int((~df_vis[col].isin(["R", "F", "P", "M", ""])).sum())
    riga_tot["Ore_Mese"] = int(df_vis["Ore_Mese"].sum())
    riga_tot["Notti"] = int(df_vis["Notti"].sum())
    riga_tot["Weekend/Fest"] = int(df_vis["Weekend/Fest"].sum())
    df_vis = pd.concat([df_vis, pd.DataFrame([riga_tot])], ignore_index=True)

    df_vis.to_excel(writer, sheet_name=nome_foglio, index=False)
    ws = writer.sheets[nome_foglio]
    ws.freeze_panes = "D2"
    ws.row_dimensions[1].height = 24

    for c_idx in range(1, ws.max_column + 1):
        col_name = str(ws.cell(1, c_idx).value)
        cell = ws.cell(1, c_idx)
        cell.border = bordo
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if "*" in col_name:
            cell.fill = fill_fest
            cell.font = font_we
        elif col_name in colonne_giorni and ("Sab" in col_name or "Dom" in col_name):
            cell.fill = fill_we
            cell.font = font_we
        else:
            cell.fill = fill_header
            cell.font = font_header

        if c_idx == 1:
            ws.column_dimensions[get_column_letter(c_idx)].width = 5
        elif c_idx == 2:
            ws.column_dimensions[get_column_letter(c_idx)].width = 18
        elif c_idx == 3:
            ws.column_dimensions[get_column_letter(c_idx)].width = 6
        elif col_name in colonne_giorni:
            ws.column_dimensions[get_column_letter(c_idx)].width = 8.5
        else:
            ws.column_dimensions[get_column_letter(c_idx)].width = 12

    ultima_riga = ws.max_row
    for r_idx in range(2, ultima_riga + 1):
        ws.row_dimensions[r_idx].height = 19
        is_totale = (r_idx == ultima_riga)
        for c_idx in range(1, ws.max_column + 1):
            cell = ws.cell(r_idx, c_idx)
            val = str(cell.value or "").strip()
            cell.border = bordo
            cell.alignment = Alignment(horizontal="left" if c_idx == 2 else "center", vertical="center")

            if is_totale:
                cell.fill = fill_tot
                cell.font = font_bold
            elif c_idx <= 3 or c_idx > 3 + len(colonne_giorni):
                cell.font = font_bold if c_idx == 2 else font_normale
            else:
                if val == "22-06":
                    cell.fill = fill_notte
                    cell.font = font_notte
                elif val in ("06-14", "07-15", "08-16", "09-17", "08-13"):
                    cell.fill = fill_mattina
                    cell.font = font_normale
                elif val in ("14-22", "16-24", "15-20", "19-24"):
                    cell.fill = fill_pomeriggio
                    cell.font = font_normale
                elif val == "F":
                    cell.fill = fill_ferie
                    cell.font = font_bold
                elif val == "M":
                    cell.fill = fill_malattia
                    cell.font = font_bold
                elif val == "R":
                    cell.fill = fill_riposo
                    cell.font = font_riposo
                elif val == "P":
                    cell.fill = fill_altro
                    cell.font = font_bold

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def esporta_piano_definitivo(df_kpi_mesi, df_equita, calendari_mesi, pause_mesi=None):
    buffer = io.BytesIO()
    bordo_sottile = Side(border_style="thin", color="BFBFBF")
    bordo = Border(left=bordo_sottile, right=bordo_sottile, top=bordo_sottile, bottom=bordo_sottile)
    fill_header = PatternFill("solid", fgColor="1F4E78")
    font_header = Font(bold=True, color="FFFFFF", size=10)

    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_kpi_mesi.to_excel(writer, sheet_name="Riepilogo_Mesi", index=False)
        df_equita.to_excel(writer, sheet_name="Equita_Operatori", index=False)

        for foglio_r in ("Riepilogo_Mesi", "Equita_Operatori"):
            ws_r = writer.sheets[foglio_r]
            ws_r.row_dimensions[1].height = 22
            for c_idx in range(1, ws_r.max_column + 1):
                cell = ws_r.cell(1, c_idx)
                cell.fill = fill_header
                cell.font = font_header
                cell.alignment = Alignment(horizontal="center", vertical="center")
                ws_r.column_dimensions[get_column_letter(c_idx)].width = 16
            for r_idx in range(2, ws_r.max_row + 1):
                ws_r.row_dimensions[r_idx].height = 18
                for c_idx in range(1, ws_r.max_column + 1):
                    c = ws_r.cell(r_idx, c_idx)
                    c.border = bordo
                    c.alignment = Alignment(horizontal="center" if c_idx > 1 else "left", vertical="center")

        for nome_mese, df_cal in calendari_mesi.items():
            scrivi_foglio_turni_formattato(writer, f"Turni_{nome_mese}", df_cal)
            if pause_mesi and nome_mese in pause_mesi:
                scrivi_foglio_pause_formattato(writer, f"Pause_{nome_mese}", pause_mesi[nome_mese])

        scrivi_foglio_legenda_turni(writer)

    return buffer.getvalue()


def esporta_piano_riparato(nome_mese, df_cal, df_modifiche, df_pause=None):
    buffer = io.BytesIO()
    bordo_sottile = Side(border_style="thin", color="BFBFBF")
    bordo = Border(left=bordo_sottile, right=bordo_sottile, top=bordo_sottile, bottom=bordo_sottile)
    fill_header = PatternFill("solid", fgColor="1F4E78")
    font_header = Font(bold=True, color="FFFFFF", size=10)

    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        scrivi_foglio_turni_formattato(writer, f"Turni_{nome_mese}", df_cal)
        if df_pause is not None:
            scrivi_foglio_pause_formattato(writer, f"Pause_{nome_mese}", df_pause)
        df_modifiche.to_excel(writer, sheet_name="Elenco_Modifiche", index=False)
        ws_m = writer.sheets["Elenco_Modifiche"]
        ws_m.row_dimensions[1].height = 22
        for c_idx in range(1, ws_m.max_column + 1):
            cell = ws_m.cell(1, c_idx)
            cell.fill = fill_header
            cell.font = font_header
            cell.alignment = Alignment(horizontal="center", vertical="center")
            ws_m.column_dimensions[get_column_letter(c_idx)].width = 18
        for r_idx in range(2, ws_m.max_row + 1):
            for c_idx in range(1, ws_m.max_column + 1):
                c = ws_m.cell(r_idx, c_idx)
                c.border = bordo
                c.alignment = Alignment(horizontal="center", vertical="center")

        scrivi_foglio_legenda_turni(writer)

    return buffer.getvalue()


# ==========================================
# INTERFACCIA STREAMLIT
# ==========================================
st.title("Pianificatore Turni H24 — Workflow Completo")
st.caption("Riposi & Turni Fissi → Ottimizzazione & Pause FT (Two-Stage) → Gestione Malattie")

with st.sidebar:
    st.header("File di Base")
    file_dim = st.file_uploader("1. Dimensionamento Turni (7x24)", type=["xlsx", "csv"])
    scenario_fabb = st.radio("Scenario Fabbisogno:", ["Invernale", "Estivo"])

    st.divider()
    st.download_button(
        label="Scarica Template Vuoto Anagrafica",
        data=genera_template_anagrafica(),
        file_name="template_anagrafica_vuoto.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        help="Scarica un modello Excel già impostato con i menu a tendina (inclusi Turno_Fisso_SN e Tipo_Turno_Fisso).",
    )
    file_anag = st.file_uploader("2. Anagrafica Operatori", type=["xlsx", "csv"])

    st.divider()
    st.header("Parametri Motore")
    abilita_serali = st.checkbox(
        "Abilita turni serali (S_16_24/PT_19_24) tutti i giorni (Scenario Estivo)",
        value=True,
    )
    serali_ven_sab_invernale = st.checkbox(
        "Attiva serali (S_16_24 / PT_19_24) solo Ven e Sab (Scenario Invernale)",
        value=False,
        help="Quando lo Scenario Fabbisogno è 'Invernale', limita i turni serali S_16_24 e PT_19_24 esclusivamente a Venerdì e Sabato.",
    )

    st.divider()
    st.header("Gestione Pause FT (30 min)")
    modalita_pause = st.radio(
        "Modalità pause (12:00-14:00 e 19:00-20:30):",
        [
            "Autogestione Pause",
            "Schedulazione fissa delle Pause",
        ],
        index=1,
        help="Le pause retribuite da 30 min riguardano solo i turni Full-Time (FT). 'Schedulazione fissa delle Pause' genera anche il foglio dedicato Pause_YYYY-MM nell'Excel finale.",
    )
    usa_buffer_pause = True
    genera_foglio_pause = (modalita_pause == "Schedulazione fissa delle Pause")

    st.divider()
    mappa_rotazione = {"Spenta": 0, "Bassa": 5, "Bilanciata": 15, "Alta": 30}
    livello_rot = st.select_slider(
        "Rotazione Mattina / Pomeriggio",
        options=list(mappa_rotazione.keys()),
        value="Bilanciata",
    )
    peso_rotazione = mappa_rotazione[livello_rot]

    mappa_equita = {"Spenta": 0, "Bassa": 10, "Bilanciata": 25, "Massima": 50}
    livello_eq = st.select_slider(
        "Equità Notti & Weekend",
        options=list(mappa_equita.keys()),
        value="Bilanciata",
    )
    peso_equita = mappa_equita[livello_eq]

    tempo_mese = st.slider("Tempo max calcolo per mese (sec)", 5, 60, 15)

# Risoluzione logica turni serali in base allo scenario selezionato
if scenario_fabb == "Invernale" and serali_ven_sab_invernale:
    usa_serali_eff = True
    serali_solo_ven_sab_eff = True
elif scenario_fabb == "Estivo":
    usa_serali_eff = abilita_serali
    serali_solo_ven_sab_eff = False
else:
    usa_serali_eff = False
    serali_solo_ven_sab_eff = False

if file_anag is None:
    st.info("Carica il file **Anagrafica Operatori** nella barra laterale (oppure scarica il template vuoto per compilarlo) per iniziare.")
else:
    try:
        operatori, df_anag_vis = carica_anagrafica(file_anag)
        tab1, tab2, tab3 = st.tabs([
            "STEP 1: Genera Griglia Excel",
            "STEP 2: Ottimizza Quadrimestre",
            "STEP 3: Emergenza Malattia",
        ])

        # --- TAB 1: GENERAZIONE GRIGLIA ---
        with tab1:
            st.subheader("Prepara il file Excel per la coordinatrice e le operatrici")
            n_fissi = sum(1 for op in operatori if op.get("turno_fisso"))
            st.write(
                f"Organico rilevato dal tuo file: **{len(operatori)} operatrici** "
                f"({sum(1 for op in operatori if op['tipo'] == 'FT')} FT, "
                f"{sum(1 for op in operatori if op['tipo'] == 'PT')} PT"
                + (f", di cui **{n_fissi}** con turno fisso contrattuale" if n_fissi > 0 else "")
                + "). La griglia generata precompila automaticamente i riposi fissi (`Riposo_1`, `Riposo_2`) e le esenzioni festivi."
            )
            c1, c2, c3 = st.columns(3)
            anno_in = c1.number_input("Anno di inizio", min_value=2025, max_value=2030, value=2026)
            mese_in = c2.selectbox(
                "Mese di inizio",
                list(range(1, 13)),
                index=11,
                format_func=lambda m: datetime.date(2000, m, 1).strftime("%B"),
            )
            durata_m = c3.slider("Numero di mesi da pianificare", 1, 4, 4)

            excel_griglia = genera_griglia_excel_multimese(operatori, int(anno_in), int(mese_in), int(durata_m))
            st.download_button(
                label=f"Scarica Griglia Excel ({durata_m} mesi da {mese_in:02d}/{anno_in})",
                data=excel_griglia,
                file_name=f"Griglia_Ferie_Riposi_{anno_in}_{mese_in:02d}_{durata_m}m.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )

        # --- TAB 2: OTTIMIZZAZIONE QUADRIMESTRALE ---
        with tab2:
            st.subheader("Carica la griglia compilata con `R` e `F` per generare i turni")
            if file_dim is None:
                st.warning("Carica anche il file **Dimensionamento Turni (7x24)** nella barra laterale per poter avviare l'ottimizzazione.")
            else:
                sc_key = "Medio" if scenario_fabb == "Invernale" else "P80"
                fabb_sett, _ = carica_matrice_7x24(file_dim, scenario=sc_key)

                if serali_solo_ven_sab_eff:
                    st.info("Modalità serali attiva: **S_16_24** e **PT_19_24** consentiti solo **Venerdì e Sabato** (Scenario Invernale).")

                file_griglia = st.file_uploader(
                    "Carica il file Griglia_Ferie_Riposi compilato (.xlsx)",
                    type=["xlsx"],
                    key="up_griglia",
                )

                if file_griglia is not None:
                    fogli_mesi, assenze_per_mese, stato_iniziale = leggi_griglia_compilata(file_griglia, operatori)
                    st.success(f"Griglia letta correttamente: {len(fogli_mesi)} mesi rilevati ({', '.join(fogli_mesi)}).")

                    errori, avvisi = esegui_precheck(fogli_mesi, assenze_per_mese, operatori)
                    if errori:
                        st.error("Pre-Check fallito — giorni impossibili da coprire:")
                        for e in errori:
                            st.write(f"- {e}")
                    elif avvisi:
                        with st.expander(f"Pre-Check: {len(avvisi)} giorni con margine stretto sulle notti (clicca per vedere)"):
                            for a in avvisi:
                                st.write(f"- {a}")
                    else:
                        st.info("Pre-Check superato: copertura notturna compatibile con riposi, turni fissi, esenzioni festivi e ferie.")

                    if st.button("Avvia Ottimizzazione Quadrimestrale", type="primary", disabled=bool(errori)):
                        stato_curr = stato_iniziale
                        notti_cum = {op["id"]: 0 for op in operatori}
                        we_cum = {op["id"]: 0 for op in operatori}
                        mattine_cum = {op["id"]: 0 for op in operatori}
                        pomeriggi_cum = {op["id"]: 0 for op in operatori}
                        tot_stats = {
                            op["id"]: {
                                "Operatore": op["nome"],
                                "Tipo": op["tipo"],
                                "Ore": 0,
                                "Mattine": 0,
                                "Pomeriggi": 0,
                                "Notti": 0,
                                "WE_Fest": 0,
                                "Ferie": 0,
                                "Riposi": 0,
                            }
                            for op in operatori
                        }

                        kpi_mesi = []
                        calendari_mesi = {}
                        pause_mesi = {}
                        coperture_h24_mesi = {}
                        capacita_gg_mesi = {}
                        barra = st.progress(0)
                        stato_txt = st.empty()
                        fallito = False

                        for idx_m, foglio in enumerate(fogli_mesi):
                            anno, mese = map(int, foglio.split("-"))
                            stato_txt.text(f"Ottimizzazione mese {foglio} ({idx_m + 1}/{len(fogli_mesi)})...")
                            ris = risolvi_singolo_mese(
                                anno=anno,
                                mese=mese,
                                operatori=operatori,
                                fabb_sett=fabb_sett,
                                assenze_mese=assenze_per_mese[foglio],
                                stato_prec=stato_curr,
                                notti_cum=notti_cum,
                                we_cum=we_cum,
                                mattine_cum=mattine_cum,
                                pomeriggi_cum=pomeriggi_cum,
                                abilita_serali=usa_serali_eff,
                                serali_solo_ven_sab=serali_solo_ven_sab_eff,
                                usa_buffer_pause=usa_buffer_pause,
                                peso_rotazione=peso_rotazione * 100,
                                peso_equita=peso_equita * 100,
                                tempo_max=float(tempo_mese),
                                is_primo_mese=(idx_m == 0),
                            )
                            if "errore_status" in ris:
                                st_err = ris["errore_status"]
                                if st_err == "UNKNOWN":
                                    st.error(
                                        f"Tempo scaduto ({tempo_mese}s) sul mese {foglio}. "
                                        "Aumenta lo slider 'Tempo max calcolo' o riduci i livelli di rotazione/equità."
                                    )
                                else:
                                    st.error(
                                        f"Vincoli incompatibili ({st_err}) sul mese {foglio}. "
                                        "Verifica le ferie sovrapposte o eventuali turni fissi in conflitto."
                                    )
                                fallito = True
                                break

                            kpi_mesi.append(ris["kpi"])
                            calendari_mesi[foglio] = ris["df_cal"]
                            if genera_foglio_pause:
                                pause_mesi[foglio] = calcola_piano_pause_mese(ris["df_cal"], operatori)
                            coperture_h24_mesi[foglio] = ris["df_cop_h24"]
                            capacita_gg_mesi[foglio] = ris["df_capacita_gg"]
                            stato_curr = ris["nuovo_stato"]
                            notti_cum = ris["nuovi_notti_cum"]
                            we_cum = ris["nuovi_we_cum"]
                            mattine_cum = ris["nuovi_mattine_cum"]
                            pomeriggi_cum = ris["nuovi_pomeriggi_cum"]
                            for op_id, s_op in ris["stats_op"].items():
                                for k in ("Ore", "Mattine", "Pomeriggi", "Notti", "WE_Fest", "Ferie", "Riposi"):
                                    tot_stats[op_id][k] += s_op[k]

                            barra.progress((idx_m + 1) / len(fogli_mesi))

                        stato_txt.empty()

                        if not fallito:
                            df_kpi_mesi = pd.DataFrame(kpi_mesi)
                            df_equita = pd.DataFrame(list(tot_stats.values()))
                            st.session_state["risultati_step2"] = {
                                "fogli_mesi": fogli_mesi,
                                "df_kpi_mesi": df_kpi_mesi,
                                "df_equita": df_equita,
                                "calendari_mesi": calendari_mesi,
                                "pause_mesi": pause_mesi,
                                "coperture_h24_mesi": coperture_h24_mesi,
                                "capacita_gg_mesi": capacita_gg_mesi,
                                "excel_out": esporta_piano_definitivo(
                                    df_kpi_mesi,
                                    df_equita,
                                    calendari_mesi,
                                    pause_mesi=pause_mesi if genera_foglio_pause else None,
                                ),
                            }

                if "risultati_step2" in st.session_state:
                    res2 = st.session_state["risultati_step2"]
                    df_kpi_mesi = res2["df_kpi_mesi"]
                    df_equita = res2["df_equita"]
                    calendari_mesi = res2["calendari_mesi"]
                    pause_mesi = res2.get("pause_mesi", {})
                    coperture_h24_mesi = res2["coperture_h24_mesi"]
                    capacita_gg_mesi = res2["capacita_gg_mesi"]
                    fogli_ris = res2["fogli_mesi"]

                    st.divider()
                    tot_fabb = df_kpi_mesi["Fabbisogno_h"].sum()
                    tot_scop = df_kpi_mesi["Ore_Scoperte_h"].sum()
                    tot_lav = df_kpi_mesi["Ore_Lavorate_h"].sum()
                    tot_costo = df_kpi_mesi["Costo_Euro"].sum()
                    cop_glob = round(((tot_fabb - tot_scop) / max(1, tot_fabb)) * 100, 1)
                    eff_glob = round(((tot_fabb - tot_scop) / max(1, tot_lav)) * 100, 1)

                    m1, m2, m3, m4, m5 = st.columns(5)
                    m1.metric("Copertura Globale", f"{cop_glob}%")
                    m2.metric("Efficienza Ore", f"{eff_glob}%")
                    m3.metric("Ore Scoperte", f"{tot_scop} h")
                    m4.metric("Costo Totale", f"€ {tot_costo:,.2f}")
                    m5.metric("Mesi Pianificati", f"{len(fogli_ris)}")

                    st.subheader("Analisi Efficienza e Mix Contrattuale (FT vs PT)")
                    ch_eff, ch_mix = grafici_mix_efficienza(df_kpi_mesi)
                    col_g1, col_g2 = st.columns(2)
                    col_g1.altair_chart(ch_eff, use_container_width=True)
                    col_g2.altair_chart(ch_mix, use_container_width=True)

                    st.divider()
                    st.subheader("Analisi Dettagliata per Mese")
                    mese_vis = st.selectbox("Seleziona il mese da analizzare:", fogli_ris, key="sel_mese_step2")

                    df_cop_sel = coperture_h24_mesi[mese_vis]
                    opzioni_giorno = (
                        ["Media Mensile (tutti i giorni)"]
                        + [f"Media {g}" for g in GIORNI]
                        + df_cop_sel["Giorno_Label"].unique().tolist()
                    )
                    filtro_g = st.selectbox(
                        "Filtra curva H24 (Fabbisogno in rosso vs Operatrici attive in blu):",
                        opzioni_giorno,
                        key="sel_giorno_h24",
                    )
                    st.altair_chart(grafico_h24_copertura(df_cop_sel, filtro_g), use_container_width=True)
                    st.altair_chart(grafico_radar_capacita(capacita_gg_mesi[mese_vis], mese_vis), use_container_width=True)

                    tabs_vis = [
                        f"Calendario Turni ({mese_vis})",
                        "Riepilogo Mensile",
                        "Tabella Rotazione & Equità",
                    ]
                    if mese_vis in pause_mesi:
                        tabs_vis.append(f"Pause FT 30m ({mese_vis})")
                    objs_tab = st.tabs(tabs_vis)
                    with objs_tab[0]:
                        st.dataframe(calendari_mesi[mese_vis], use_container_width=True, hide_index=True)
                    with objs_tab[1]:
                        st.dataframe(df_kpi_mesi, use_container_width=True, hide_index=True)
                    with objs_tab[2]:
                        st.dataframe(df_equita, use_container_width=True, hide_index=True)
                    if mese_vis in pause_mesi:
                        with objs_tab[3]:
                            st.dataframe(pause_mesi[mese_vis], use_container_width=True, hide_index=True)

                    st.divider()
                    st.download_button(
                        label="Scarica Piano Turni Definitivo (.xlsx)",
                        data=res2["excel_out"],
                        file_name=f"Piano_Turni_{fogli_ris[0]}_to_{fogli_ris[-1]}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True,
                    )

        # --- TAB 3: EMERGENZA MALATTIA ---
        with tab3:
            st.subheader("Gestione Emergenze Malattia (Ripianificazione a Minima Perturbazione)")
            st.write(
                "Carica il **Piano Turni Definitivo (.xlsx)** già pubblicato, indica chi è assente per malattia "
                "e in quali giorni: il motore congela il passato, **non sovrascrive mai `R`, `F` o `P` con la malattia** "
                "e ripara eventuali scoperti cambiando il minor numero possibile di turni alle colleghe."
            )

            if file_dim is None:
                st.warning("Carica il file **Dimensionamento Turni (7x24)** nella barra laterale per usare questo modulo.")
            else:
                sc_key = "Medio" if scenario_fabb == "Invernale" else "P80"
                fabb_sett, _ = carica_matrice_7x24(file_dim, scenario=sc_key)

                file_piano_pub = st.file_uploader(
                    "Carica il Piano Turni Definitivo già pubblicato (.xlsx)",
                    type=["xlsx"],
                    key="up_malattia",
                )

                if file_piano_pub is not None:
                    xls_pub = pd.ExcelFile(file_piano_pub)
                    fogli_turni = [s for s in xls_pub.sheet_names if s.startswith("Turni_")]

                    if not fogli_turni:
                        st.error("Nessun foglio 'Turni_YYYY-MM' trovato nel file caricato.")
                    else:
                        foglio_sel = st.selectbox("Seleziona il mese da riparare:", fogli_turni)
                        nome_mese_sel = foglio_sel.replace("Turni_", "")
                        anno_m, mese_m = map(int, nome_mese_sel.split("-"))
                        num_gg_m = calendar.monthrange(anno_m, mese_m)[1]

                        piano_orig, colonne_date = leggi_piano_pubblicato_mese(file_piano_pub, foglio_sel)

                        c1, c2, c3 = st.columns(3)
                        mappa_nomi = {op["nome"]: op["id"] for op in operatori}
                        nomi_malati = c1.multiselect(
                            "Operatrice/i in malattia:",
                            options=list(mappa_nomi.keys()),
                        )
                        gg_da = c2.number_input("Dal giorno del mese", min_value=1, max_value=num_gg_m, value=10)
                        gg_a = c3.number_input("Al giorno del mese", min_value=int(gg_da), max_value=num_gg_m, value=min(int(gg_da) + 2, num_gg_m))

                        col_opt1, col_opt2 = st.columns(2)
                        mod_rip = col_opt1.radio(
                            "Strategia di intervento:",
                            [
                                "Ripara solo emergenze critiche (Notti / Presidio H24)",
                                "Ripristina copertura 100% (anche picchi diurni)",
                            ],
                        )
                        consenti_r = col_opt2.checkbox(
                            "Consenti di richiamare chi è in Riposo non contrattuale (R) se indispensabile",
                            value=True,
                            help="I riposi fissi (Riposo_1/2), i turni fissi, le ferie (F) e l'esenzione festivi non vengono mai toccati.",
                        )

                        if st.button("Calcola Sostituzione Ottimale", type="primary", disabled=(len(nomi_malati) == 0)):
                            id_malati = {mappa_nomi[n] for n in nomi_malati}
                            mod_key = "solo_critiche" if "critiche" in mod_rip else "totale"

                            with st.spinner("Calcolo riparazione a minima perturbazione..."):
                                ris_rip = ripara_emergenza_malattia(
                                    anno=anno_m,
                                    mese=mese_m,
                                    operatori=operatori,
                                    fabb_sett=fabb_sett,
                                    piano_orig=piano_orig,
                                    colonne_date=colonne_date,
                                    id_malati=id_malati,
                                    giorno_inizio_mal=int(gg_da),
                                    giorno_fine_mal=int(gg_a),
                                    modalita_riparazione=mod_key,
                                    consenti_richiamo_riposo=consenti_r,
                                    abilita_serali=usa_serali_eff,
                                    serali_solo_ven_sab=serali_solo_ven_sab_eff,
                                    usa_buffer_pause=usa_buffer_pause,
                                    tempo_max=float(tempo_mese),
                                )

                            if "errore_status" in ris_rip:
                                st.error(
                                    f"Impossibile trovare una sostituzione valida ({ris_rip['errore_status']}). "
                                    "Verifica i vincoli di riposo 11h, i turni fissi o le esenzioni."
                                )
                            else:
                                df_pause_rip = calcola_piano_pause_mese(ris_rip["df_cal"], operatori) if genera_foglio_pause else None
                                st.session_state["risultati_step3"] = {
                                    "nome_mese": nome_mese_sel,
                                    "ris_rip": ris_rip,
                                    "df_pause_rip": df_pause_rip,
                                    "excel_rip": esporta_piano_riparato(
                                        nome_mese_sel,
                                        ris_rip["df_cal"],
                                        ris_rip["df_modifiche"],
                                        df_pause=df_pause_rip,
                                    ),
                                }

                if "risultati_step3" in st.session_state:
                    res3 = st.session_state["risultati_step3"]
                    ris_rip = res3["ris_rip"]
                    nome_mese_r = res3["nome_mese"]

                    st.divider()
                    k1, k2, k3, k4 = st.columns(4)
                    k1.metric("Stabilità Piano Reparto", f"{ris_rip['stabilita_pct']}%")
                    k2.metric("Colleghe Coinvolte", f"{ris_rip['colleghe_coinvolte']}")
                    k3.metric("Turni Modificati", f"{ris_rip['n_modifiche_colleghe']}")
                    k4.metric("Ore Scoperte Residue", f"{ris_rip['ore_scoperte_residue']} h")

                    st.subheader("Impatto Orario: Prima vs Buco Malattia vs Dopo Riparazione")
                    giorni_disp = list(ris_rip["confronto_giorni"].keys())
                    g_mal_sel = st.selectbox("Seleziona il giorno da ispezionare:", giorni_disp, key="sel_giorno_mal")
                    st.altair_chart(
                        grafico_prima_dopo_malattia(ris_rip["confronto_giorni"][g_mal_sel], g_mal_sel),
                        use_container_width=True,
                    )

                    st.subheader("Elenco Puntuale Modifiche da Comunicare")
                    if ris_rip["df_modifiche"].empty:
                        st.success("Nessuna modifica necessaria per le colleghe.")
                    else:
                        st.dataframe(ris_rip["df_modifiche"], use_container_width=True, hide_index=True)

                    st.subheader(f"Tabellone Aggiornato ({nome_mese_r})")
                    st.dataframe(ris_rip["df_cal"], use_container_width=True, hide_index=True)

                    st.divider()
                    st.download_button(
                        label=f"Scarica Piano Riparato {nome_mese_r} (.xlsx)",
                        data=res3["excel_rip"],
                        file_name=f"Piano_Riparato_{nome_mese_r}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True,
                    )

    except Exception as e:
        st.error(f"Errore: {e}")