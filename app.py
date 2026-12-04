import io
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
import gspread
from google.oauth2.service_account import Credentials

# ==============================================================================
# CONFIGURACIÓN DE PÁGINA Y TEMA VISUAL (AZUL OSCURO / CIAN NEÓN — C.O.N.)
# ==============================================================================
st.set_page_config(
    page_title="Operación Vértice 2 — Tablero Ejecutivo C.O.N.",
    page_icon="🛡️",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
        .stApp {
            background: linear-gradient(180deg, #071124 0%, #0B1930 100%);
            color: #E2E8F0;
        }
        .header-box {
            background: linear-gradient(90deg, #0D213F 0%, #112B52 60%, #0A1B36 100%);
            border: 1px solid #00D4FF55;
            border-left: 5px solid #00D4FF;
            border-radius: 10px;
            padding: 16px 22px;
            margin-bottom: 18px;
            box-shadow: 0 4px 18px rgba(0, 212, 255, 0.12);
        }
        .header-title {
            font-size: 24px;
            font-weight: 800;
            color: #FFFFFF;
            letter-spacing: 0.6px;
            margin: 0;
        }
        .header-sub {
            font-size: 13px;
            color: #93C5FD;
            margin-top: 4px;
        }
        .kpi-card {
            background: linear-gradient(145deg, #0E2240 0%, #09172E 100%);
            border: 1px solid #1E3A5F;
            border-top: 3px solid #00D4FF;
            border-radius: 10px;
            padding: 14px 12px;
            text-align: center;
            height: 100%;
            box-shadow: 0 4px 12px rgba(0, 0, 0, 0.35);
        }
        .kpi-card-warn {
            border-top: 3px solid #F59E0B;
        }
        .kpi-card-alert {
            border-top: 3px solid #EF4444;
        }
        .kpi-card-green {
            border-top: 3px solid #10B981;
        }
        .kpi-value {
            font-size: 32px;
            font-weight: 800;
            color: #FFFFFF;
            line-height: 1.1;
            margin-bottom: 4px;
        }
        .kpi-label {
            font-size: 11px;
            font-weight: 700;
            color: #38BDF8;
            letter-spacing: 0.8px;
            text-transform: uppercase;
            margin-bottom: 8px;
        }
        .kpi-sub {
            font-size: 11px;
            color: #CBD5E1;
            line-height: 1.35;
            background: rgba(2, 10, 24, 0.45);
            border-radius: 6px;
            padding: 6px 6px;
            border: 1px solid #1E3A5F88;
        }
        .section-panel {
            background: #0C1C36;
            border: 1px solid #1E3A5F;
            border-radius: 10px;
            padding: 16px;
            margin-bottom: 16px;
        }
        .panel-title {
            font-size: 14px;
            font-weight: 700;
            color: #00D4FF;
            text-transform: uppercase;
            letter-spacing: 0.8px;
            border-bottom: 1px solid #1E3A5F;
            padding-bottom: 6px;
            margin-bottom: 12px;
        }
        .novedad-box {
            background: #071326;
            border-left: 3px solid #00D4FF;
            border-radius: 6px;
            padding: 12px 14px;
            font-size: 13px;
            line-height: 1.55;
            color: #E2E8F0;
            white-space: pre-wrap;
        }
        div[data-testid="stTabs"] button {
            color: #93C5FD;
            font-weight: 600;
        }
        div[data-testid="stTabs"] button[aria-selected="true"] {
            color: #00D4FF !important;
            border-bottom-color: #00D4FF !important;
        }
    </style>
    """,
    unsafe_allow_html=True,
)


# ==============================================================================
# CONEXIÓN A GOOGLE SHEETS (CON CACHÉ PARA EVITAR ERROR 429)
# ==============================================================================
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets.readonly",
    "https://www.googleapis.com/auth/drive.readonly",
]


@st.cache_resource
def get_gspread_client():
    creds_dict = dict(st.secrets["gcp_service_account"])
    creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
    return gspread.authorize(creds)


def to_num(val) -> int:
    if val is None or val == "":
        return 0
    try:
        return int(float(str(val).replace(",", "").strip()))
    except Exception:
        return 0


def to_float(val):
    if val is None or val == "":
        return None
    try:
        return float(str(val).replace(",", ".").strip())
    except Exception:
        return None


def norm_estamento(val: str) -> str:
    s = str(val or "").strip().upper()
    if "SENAN" in s:
        return "SENAN"
    if "SNF" in s or "SENAFRONT" in s:
        return "SENAFRONT"
    if "PN" in s or "POLIC" in s or "COMANDO" in s:
        return "PN"
    return s


@st.cache_data(ttl=90, show_spinner="Sincronizando base de datos OPERACION VERTICE2.1...")
def cargar_datos():
    client = get_gspread_client()
    sheet_id = st.secrets["SPREADSHEET_ID"]
    sh = client.open_by_key(sheet_id)

    # 1. CUADRO NACIONAL (Personal, Puntos Instalados, Coordenadas)
    ws_cn = sh.worksheet("Cuadro nacional")
    raw_cn = ws_cn.get_all_values()
    # Buscar fila de encabezados ("N.º" y "Provincia")
    hdr_idx_cn = 0
    for i, row in enumerate(raw_cn[:10]):
        if len(row) > 2 and "N.º" in row[0] and "Provincia" in row[1]:
            hdr_idx_cn = i
            break

    cn_records = []
    for row in raw_cn[hdr_idx_cn + 1 :]:
        if len(row) < 15 or not str(row[0]).strip().isdigit():
            continue
        est_raw = str(row[6]).strip().upper()
        est_prin = norm_estamento(row[14] if len(row) > 14 and row[14].strip() else est_raw)
        unidades_turno = to_num(row[7])
        migracion = to_num(row[8])
        dij = to_num(row[9])
        dnip = to_num(row[10])
        transito = to_num(row[11])
        total_pers = to_num(row[12]) if to_num(row[12]) > 0 else (unidades_turno + migracion + dij + dnip + transito)

        cn_records.append(
            {
                "N": to_num(row[0]),
                "Provincia": row[1].strip(),
                "Punto": row[2].strip(),
                "Latitud": to_float(row[3]),
                "Longitud": to_float(row[4]),
                "Condicion": row[5].strip(),
                "Estamento_Texto": row[6].strip(),
                "Estamento": est_prin,
                "Unidades_Turno": unidades_turno,
                "PNP": unidades_turno if est_prin == "PN" else 0,
                "SENAN_Base": unidades_turno if est_prin == "SENAN" else 0,
                "SNF_Base": unidades_turno if est_prin == "SENAFRONT" else 0,
                "Migracion": migracion,
                "DIJ": dij,
                "DNIP": dnip,
                "Transito": transito,
                "Total_Personal": total_pers,
                "Camaras_CON": row[13].strip() if len(row) > 13 else "",
            }
        )
    df_cn = pd.DataFrame(cn_records)

    # 2. RESULTADOS POR PUNTO (Bloques H+6, H+12, H+18, H+24 y Consolidado 24 h)
    ws_rp = sh.worksheet("Resultados por punto")
    raw_rp = ws_rp.get_all_values()
    # Buscar primera fila de datos (N.º numérico)
    start_rp = 0
    for i, row in enumerate(raw_rp[:10]):
        if len(row) > 3 and str(row[0]).strip().isdigit():
            start_rp = i
            break

    # Mapa exacto de columnas por grupo de horas (índices 0-based)
    BLOQUES = {
        "H+6": (4, 5, 6, 7, 8, 9, 10, 11),
        "H+12": (12, 13, 14, 15, 16, 17, 18, 19),
        "H+18": (20, 21, 22, 23, 24, 25, 26, 27),
        "H+24": (28, 29, 30, 31, 32, 33, 34, 35),
    }

    rp_records = []
    for row in raw_rp[start_rp:]:
        if len(row) < 12 or not str(row[0]).strip().isdigit():
            continue
        padded = row + [""] * (45 - len(row))
        base = {
            "N": to_num(padded[0]),
            "Provincia": padded[1].strip(),
            "Punto": padded[2].strip(),
            "Estamento": norm_estamento(padded[3]),
        }
        for corte, (c_ver, c_rep, c_act_t, c_act_c, c_inf, c_gru, c_inc_t, c_inc_c) in BLOQUES.items():
            base[f"{corte}_Verif"] = to_num(padded[c_ver])
            base[f"{corte}_Reporte"] = padded[c_rep].strip()
            base[f"{corte}_Accion_Tipo"] = padded[c_act_t].strip()
            base[f"{corte}_Accion_Cant"] = to_num(padded[c_act_c])
            base[f"{corte}_Infracciones"] = to_num(padded[c_inf])
            base[f"{corte}_Gruas"] = to_num(padded[c_gru])
            base[f"{corte}_Incidente_Tipo"] = padded[c_inc_t].strip()
            base[f"{corte}_Incidente_Cant"] = to_num(padded[c_inc_c])

        # Consolidado 24 h calculado directamente sobre los 4 bloques
        base["24H_Verif"] = sum(base[f"{c}_Verif"] for c in BLOQUES)
        base["24H_Accion_Cant"] = sum(base[f"{c}_Accion_Cant"] for c in BLOQUES)
        base["24H_Infracciones"] = sum(base[f"{c}_Infracciones"] for c in BLOQUES)
        base["24H_Gruas"] = sum(base[f"{c}_Gruas"] for c in BLOQUES)
        base["24H_Incidente_Cant"] = sum(base[f"{c}_Incidente_Cant"] for c in BLOQUES)
        rp_records.append(base)
    df_rp = pd.DataFrame(rp_records)

    # 3. NOVEDADES
    ws_nov = sh.worksheet("Novedades")
    raw_nov = ws_nov.get_all_values()
    nov_dict = {}
    for row in raw_nov[1:]:
        if len(row) >= 2 and row[0].strip():
            clave = row[0].strip()
            nov_dict[clave] = {
                "novedades": row[1].strip() if len(row) > 1 else "",
                "decisiones": row[2].strip() if len(row) > 2 else "",
            }

    # 4. TABLA AUXILIAR DE PERSONAS VS VEHÍCULOS EN CALC (Calc!A65:I71)
    ws_calc = sh.worksheet("Calc")
    raw_pv = ws_calc.get("A65:I72")
    pv_dict = {}
    for row in raw_pv:
        if len(row) < 7:
            continue
        corte_lbl = row[0].strip()
        if corte_lbl in ("H+6", "H+12", "H+18", "H+24", "Consolidado 24 h"):
            pn_p, pn_v = to_num(row[1]), to_num(row[2])
            sn_p, sn_v = to_num(row[3]), to_num(row[4])
            sf_p, sf_v = to_num(row[5]), to_num(row[6])
            pv_dict[corte_lbl] = {
                "PN": (pn_p, pn_v),
                "SENAN": (sn_p, sn_v),
                "SENAFRONT": (sf_p, sf_v),
                "Total_P": pn_p + sn_p + sf_p,
                "Total_V": pn_v + sn_v + sf_v,
            }

    return df_cn, df_rp, nov_dict, pv_dict


# ==============================================================================
# FUNCIONES AUXILIARES DE CÁLCULO
# ==============================================================================
def metricas_por_estamento(df_rp: pd.DataFrame, col: str) -> dict:
    res = {"PN": 0, "SENAN": 0, "SENAFRONT": 0}
    if df_rp.empty or col not in df_rp.columns:
        return res
    grp = df_rp.groupby("Estamento")[col].sum()
    for k in res:
        res[k] = int(grp.get(k, 0))
    return res


def agrupar_tipos(df_rp: pd.DataFrame, corte: str, campo: str) -> pd.DataFrame:
    cortes = ["H+6", "H+12", "H+18", "H+24"] if corte == "Consolidado 24 h" else [corte]
    filas = []
    for c in cortes:
        col_t = f"{c}_{campo}_Tipo"
        col_n = f"{c}_{campo}_Cant"
        sub = df_rp[df_rp[col_n] > 0]
        for _, r in sub.iterrows():
            tipo = r[col_t] if r[col_t] else "Sin clasificar"
            filas.append({"Tipo": tipo, "Estamento": r["Estamento"], "Cantidad": int(r[col_n])})
    if not filas:
        return pd.DataFrame(columns=["Tipo", "Cantidad"])
    df_t = pd.DataFrame(filas)
    return df_t.groupby("Tipo", as_index=False)["Cantidad"].sum().sort_values("Cantidad", ascending=False)


# ==============================================================================
# CARGA Y ENCABEZADO PRINCIPAL
# ==============================================================================
col_hdr, col_btn = st.columns([6, 1])
with col_hdr:
    st.markdown(
        """
        <div class="header-box">
            <div class="header-title">🛡️ OPERACIÓN VÉRTICE 2 — TABLERO EJECUTIVO C.O.N.</div>
            <div class="header-sub">Centro de Operación Nacional · Ministerio de Seguridad Pública · Sincronizado en vivo con Google Sheets</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
with col_btn:
    st.write("")
    if st.button("🔄 Actualizar", use_container_width=True, type="primary"):
        st.cache_data.clear()
        st.rerun()

try:
    df_cn, df_rp, nov_dict, pv_dict = cargar_datos()
except Exception as e:
    st.error(
        "No se pudo conectar con Google Sheets. Verifica `SPREADSHEET_ID` y `gcp_service_account` en **Secrets** de Streamlit."
    )
    st.exception(e)
    st.stop()

# ==============================================================================
# SELECTORES DINÁMICOS (IGUALES AL TABLERO: S2 = GRUPO DE HORAS, S5 = ESTAMENTO)
# ==============================================================================
c_sel1, c_sel2, c_sel3 = st.columns([2, 2, 3])
with c_sel1:
    corte_sel = st.selectbox(
        "⏱️ GRUPO DE HORAS",
        ["H+6", "H+12", "H+18", "H+24", "Consolidado 24 h"],
        index=4,
    )
with c_sel2:
    est_sel = st.selectbox(
        "🏛️ ESTAMENTO",
        ["Todos", "PN", "SENAN", "SENAFRONT"],
        index=0,
    )
with c_sel3:
    st.write("")
    st.caption(
        f"Vista activa: **{corte_sel}** | Filtro: **{est_sel}** | "
        f"Puntos en matriz: **{len(df_cn)}**"
    )

# Filtrar bases según Estamento
df_cn_f = df_cn if est_sel == "Todos" else df_cn[df_cn["Estamento"] == est_sel]
df_rp_f = df_rp if est_sel == "Todos" else df_rp[df_rp["Estamento"] == est_sel]
pref = "24H" if corte_sel == "Consolidado 24 h" else corte_sel

# ==============================================================================
# PESTAÑAS PRINCIPALES
# ==============================================================================
tab_tablero, tab_puntos, tab_cuadro, tab_novedades = st.tabs(
    [
        "📊 Tablero Ejecutivo",
        "📍 Resultados por Punto",
        "🗺️ Cuadro Nacional (Personal y Puntos)",
        "📝 Novedades y Desglose P/V",
    ]
)

# ------------------------------------------------------------------------------
# TAB 1: TABLERO EJECUTIVO (IDÉNTICO AL DRIVE)
# ------------------------------------------------------------------------------
with tab_tablero:
    # 1) Cálculos de Personal (desde Cuadro nacional)
    tot_personal = int(df_cn_f["Total_Personal"].sum())
    pnp_n = int(df_cn_f["PNP"].sum())
    trans_n = int(df_cn_f["Transito"].sum())
    mig_n = int(df_cn_f["Migracion"].sum())
    dij_n = int(df_cn_f["DIJ"].sum())
    dnip_n = int(df_cn_f["DNIP"].sum())
    senan_n = int(df_cn_f["SENAN_Base"].sum())
    snf_n = int(df_cn_f["SNF_Base"].sum())

    if est_sel == "Todos":
        ley_pers = (
            f"PNP: <b>{pnp_n}</b> · DINOP/DNOT: <b>{trans_n}</b> · MIGR: <b>{mig_n}</b><br>"
            f"DIJ: <b>{dij_n}</b> · DNIP: <b>{dnip_n}</b> · SENAN: <b>{senan_n}</b> · SNF: <b>{snf_n}</b>"
        )
    else:
        base_est = pnp_n if est_sel == "PN" else (senan_n if est_sel == "SENAN" else snf_n)
        ley_pers = (
            f"Base {est_sel}: <b>{base_est}</b> · Tránsito: <b>{trans_n}</b><br>"
            f"Migr: <b>{mig_n}</b> · DIJ: <b>{dij_n}</b> · DNIP: <b>{dnip_n}</b>"
        )

    # 2) Cálculos de Puntos de Control (desde Cuadro nacional -> Instalado)
    df_inst_all = df_cn[df_cn["Condicion"].str.lower() == "instalado"]
    df_inst_f = df_cn_f[df_cn_f["Condicion"].str.lower() == "instalado"]
    pts_instalados = len(df_inst_f)
    pts_asignados = len(df_cn_f)
    pts_no_inst = pts_asignados - pts_instalados
    inst_pn = len(df_inst_all[df_inst_all["Estamento"] == "PN"])
    inst_sn = len(df_inst_all[df_inst_all["Estamento"] == "SENAN"])
    inst_sf = len(df_inst_all[df_inst_all["Estamento"] == "SENAFRONT"])

    if est_sel == "Todos":
        ley_pts = (
            f"Asignados: <b>{pts_asignados}</b> · No instalados: <b>{pts_no_inst}</b><br>"
            f"PN: <b>{inst_pn}</b> · SENAN: <b>{inst_sn}</b> · SNF: <b>{inst_sf}</b>"
        )
    else:
        ley_pts = f"Asignados {est_sel}: <b>{pts_asignados}</b><br>No instalados: <b>{pts_no_inst}</b>"

    # 3) Verificaciones (total desde Resultados por punto + desglose P/V desde Calc)
    tot_verif = int(df_rp_f[f"{pref}_Verif"].sum())
    pv_corte = pv_dict.get(corte_sel)
    if pv_corte:
        if est_sel == "Todos":
            pn_p, pn_v = pv_corte["PN"]
            sn_p, sn_v = pv_corte["SENAN"]
            sf_p, sf_v = pv_corte["SENAFRONT"]
            ley_verif = (
                f"Pers: <b>{pv_corte['Total_P']:,}</b> · Veh: <b>{pv_corte['Total_V']:,}</b><br>"
                f"PN: {pn_p:,}P/{pn_v:,}V · SENAN: {sn_p:,}P/{sn_v:,}V · SNF: {sf_p:,}P/{sf_v:,}V"
            )
        else:
            ep, ev = pv_corte[est_sel]
            ley_verif = f"Personas: <b>{ep:,}</b><br>Vehículos: <b>{ev:,}</b>"
    else:
        ver_est = metricas_por_estamento(df_rp, f"{pref}_Verif")
        ley_verif = f"PN: <b>{ver_est['PN']:,}</b> · SENAN: <b>{ver_est['SENAN']:,}</b> · SNF: <b>{ver_est['SENAFRONT']:,}</b>"

    # 4) Acciones, Incidentes, Infracciones y Grúas (desde Resultados por punto)
    def build_sub_leyenda(col_name: str):
        tot_v = int(df_rp_f[col_name].sum())
        por_e = metricas_por_estamento(df_rp, col_name)
        if est_sel == "Todos":
            txt = f"PN: <b>{por_e['PN']:,}</b> · SENAN: <b>{por_e['SENAN']:,}</b> · SNF: <b>{por_e['SENAFRONT']:,}</b>"
        else:
            txt = f"Acumulado {est_sel} ({corte_sel}): <b>{tot_v:,}</b>"
        return tot_v, txt

    tot_acc, ley_acc = build_sub_leyenda(f"{pref}_Accion_Cant")
    tot_inc, ley_inc = build_sub_leyenda(f"{pref}_Incidente_Cant")
    tot_inf, ley_inf = build_sub_leyenda(f"{pref}_Infracciones")
    tot_gru, ley_gru = build_sub_leyenda(f"{pref}_Gruas")

    # --- FILA 1 DE TARJETAS KPI (Personal, Puntos Instalados, Verificaciones) ---
    k1, k2, k3 = st.columns([1.3, 1.1, 1.6])
    with k1:
        st.markdown(
            f"""
            <div class="kpi-card">
                <div class="kpi-label">Personal Empeñado</div>
                <div class="kpi-value">{tot_personal:,}</div>
                <div class="kpi-sub">{ley_pers}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with k2:
        st.markdown(
            f"""
            <div class="kpi-card kpi-card-green">
                <div class="kpi-label">Puntos Instalados</div>
                <div class="kpi-value">{pts_instalados}</div>
                <div class="kpi-sub">{ley_pts}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with k3:
        st.markdown(
            f"""
            <div class="kpi-card">
                <div class="kpi-label">Verificaciones ({corte_sel})</div>
                <div class="kpi-value">{tot_verif:,}</div>
                <div class="kpi-sub">{ley_verif}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.write("")

    # --- FILA 2 DE TARJETAS KPI (Acciones, Incidentes, Infracciones, Grúas) ---
    s1, s2, s3, s4 = st.columns(4)
    with s1:
        st.markdown(
            f"""
            <div class="kpi-card">
                <div class="kpi-label">Acciones Policiales</div>
                <div class="kpi-value">{tot_acc:,}</div>
                <div class="kpi-sub">{ley_acc}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with s2:
        st.markdown(
            f"""
            <div class="kpi-card kpi-card-warn">
                <div class="kpi-label">Incidentes</div>
                <div class="kpi-value">{tot_inc:,}</div>
                <div class="kpi-sub">{ley_inc}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with s3:
        st.markdown(
            f"""
            <div class="kpi-card kpi-card-warn">
                <div class="kpi-label">Infracciones de Tránsito</div>
                <div class="kpi-value">{tot_inf:,}</div>
                <div class="kpi-sub">{ley_inf}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with s4:
        st.markdown(
            f"""
            <div class="kpi-card kpi-card-alert">
                <div class="kpi-label">Remolcados (Grúa)</div>
                <div class="kpi-value">{tot_gru:,}</div>
                <div class="kpi-sub">{ley_gru}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.write("")

    # --- FILA 3: GRÁFICOS + NOVEDADES RELEVANTES ---
    col_izq, col_der = st.columns([1.45, 1.0])

    with col_izq:
        st.markdown('<div class="section-panel"><div class="panel-title">Verificaciones por Estamento (Personas vs. Vehículos)</div>', unsafe_allow_html=True)
        if pv_corte:
            df_bar = pd.DataFrame(
                [
                    {"Estamento": "PN", "Personas": pv_corte["PN"][0], "Vehículos": pv_corte["PN"][1]},
                    {"Estamento": "SENAN", "Personas": pv_corte["SENAN"][0], "Vehículos": pv_corte["SENAN"][1]},
                    {"Estamento": "SENAFRONT", "Personas": pv_corte["SENAFRONT"][0], "Vehículos": pv_corte["SENAFRONT"][1]},
                ]
            )
            if est_sel != "Todos":
                df_bar = df_bar[df_bar["Estamento"] == est_sel]

            fig = go.Figure()
            fig.add_trace(
                go.Bar(
                    name="Personas",
                    x=df_bar["Estamento"],
                    y=df_bar["Personas"],
                    marker_color="#00D4FF",
                    text=df_bar["Personas"],
                    textposition="outside",
                )
            )
            fig.add_trace(
                go.Bar(
                    name="Vehículos",
                    x=df_bar["Estamento"],
                    y=df_bar["Vehículos"],
                    marker_color="#3B82F6",
                    text=df_bar["Vehículos"],
                    textposition="outside",
                )
            )
            fig.update_layout(
                barmode="group",
                paper_bgcolor="rgba(0,0,0,0)",
                plot_bgcolor="rgba(0,0,0,0)",
                font=dict(color="#E2E8F0"),
                height=300,
                margin=dict(l=10, r=10, t=20, b=10),
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
                yaxis=dict(gridcolor="#1E3A5F"),
            )
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.info("Sin desglose de Personas/Vehículos cargado para este corte.")
        st.markdown("</div>", unsafe_allow_html=True)

        # Desglose de Acciones Policiales e Incidentes por Tipo
        c_t1, c_t2 = st.columns(2)
        with c_t1:
            st.markdown('<div class="section-panel"><div class="panel-title">Acciones Policiales por Tipo</div>', unsafe_allow_html=True)
            df_acc_t = agrupar_tipos(df_rp_f, corte_sel, "Accion")
            if df_acc_t.empty:
                st.caption("Sin acciones policiales registradas en este filtro.")
            else:
                st.dataframe(df_acc_t, use_container_width=True, hide_index=True)
            st.markdown("</div>", unsafe_allow_html=True)
        with c_t2:
            st.markdown('<div class="section-panel"><div class="panel-title">Incidentes por Tipo</div>', unsafe_allow_html=True)
            df_inc_t = agrupar_tipos(df_rp_f, corte_sel, "Incidente")
            if df_inc_t.empty:
                st.caption("Sin incidentes registrados en este filtro.")
            else:
                st.dataframe(df_inc_t, use_container_width=True, hide_index=True)
            st.markdown("</div>", unsafe_allow_html=True)

    with col_der:
        st.markdown(f'<div class="section-panel"><div class="panel-title">Novedades Relevantes — {corte_sel}</div>', unsafe_allow_html=True)
        if corte_sel == "Consolidado 24 h":
            bloques_nov = []
            for c_k in ["H+6", "H+12", "H+18", "H+24"]:
                txt = nov_dict.get(c_k, {}).get("novedades", "")
                if txt:
                    bloques_nov.append(f"【 {c_k} 】\n{txt}")
            texto_nov = "\n\n".join(bloques_nov) if bloques_nov else "Sin novedades registradas."
        else:
            texto_nov = nov_dict.get(corte_sel, {}).get("novedades", "") or "Sin novedades registradas en este corte."

        st.markdown(f'<div class="novedad-box">{texto_nov}</div>', unsafe_allow_html=True)
        st.markdown("</div>", unsafe_allow_html=True)

    # --- FILA 4: MAPA DE PUNTOS DE CONTROL (SIN PARPADEO) ---
    st.markdown('<div class="section-panel"><div class="panel-title">Despliegue Territorial — Puntos de Control</div>', unsafe_allow_html=True)
    df_map = df_cn_f.merge(
        df_rp[["N", f"{pref}_Verif", f"{pref}_Infracciones", f"{pref}_Gruas"]],
        on="N",
        how="left",
    ).dropna(subset=["Latitud", "Longitud"])
    df_map["Verif_Size"] = df_map[f"{pref}_Verif"].fillna(0).clip(lower=10)

    if not df_map.empty:
        fig_map = px.scatter_mapbox(
            df_map,
            lat="Latitud",
            lon="Longitud",
            color="Estamento",
            size="Verif_Size",
            size_max=22,
            hover_name="Punto",
            hover_data={
                "Provincia": True,
                "Condicion": True,
                "Total_Personal": True,
                f"{pref}_Verif": True,
                f"{pref}_Infracciones": True,
                f"{pref}_Gruas": True,
                "Latitud": False,
                "Longitud": False,
                "Verif_Size": False,
            },
            color_discrete_map={"PN": "#3B82F6", "SENAN": "#00D4FF", "SENAFRONT": "#10B981"},
            zoom=6.4,
            center={"lat": 8.65, "lon": -80.1},
            mapbox_style="carto-darkmatter",
            height=420,
        )
        fig_map.update_layout(
            margin=dict(l=0, r=0, t=0, b=0),
            paper_bgcolor="rgba(0,0,0,0)",
            font=dict(color="#E2E8F0"),
            uirevision="mapa_vertice_fijo",
        )
        st.plotly_chart(fig_map, use_container_width=True)
    else:
        st.info("No hay coordenadas válidas para el filtro seleccionado.")
    st.markdown("</div>", unsafe_allow_html=True)

# ------------------------------------------------------------------------------
# TAB 2: BASE DE DATOS — RESULTADOS POR PUNTO
# ------------------------------------------------------------------------------
with tab_puntos:
    st.subheader(f"Base de Datos — Resultados por Punto ({corte_sel})")
    f1, f2 = st.columns([2, 2])
    with f1:
        busqueda = st.text_input("🔍 Buscar punto o provincia", "")
    with f2:
        solo_con_datos = st.checkbox("Mostrar solo puntos con actividad en este corte", value=False)

    cols_vista = [
        "N",
        "Provincia",
        "Punto",
        "Estamento",
        f"{pref}_Verif",
        f"{pref}_Accion_Cant",
        f"{pref}_Infracciones",
        f"{pref}_Gruas",
        f"{pref}_Incidente_Cant",
    ]
    df_vista = df_rp_f[cols_vista].copy()
    df_vista.columns = [
        "N.º",
        "Provincia",
        "Punto de Control",
        "Estamento",
        "Verificaciones",
        "Acciones Policiales",
        "Infracciones",
        "Grúas",
        "Incidentes",
    ]

    if busqueda.strip():
        mask = df_vista["Punto de Control"].str.contains(busqueda, case=False, na=False) | df_vista[
            "Provincia"
        ].str.contains(busqueda, case=False, na=False)
        df_vista = df_vista[mask]
    if solo_con_datos:
        df_vista = df_vista[
            (df_vista["Verificaciones"] > 0)
            | (df_vista["Infracciones"] > 0)
            | (df_vista["Grúas"] > 0)
            | (df_vista["Acciones Policiales"] > 0)
            | (df_vista["Incidentes"] > 0)
        ]

    st.dataframe(df_vista, use_container_width=True, hide_index=True, height=520)

    # Exportar vista actual a Excel
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_vista.to_excel(writer, index=False, sheet_name="Resultados")
    st.download_button(
        label="📥 Descargar tabla en Excel (.xlsx)",
        data=buf.getvalue(),
        file_name=f"Operacion_Vertice_{corte_sel.replace(' ', '_')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

# ------------------------------------------------------------------------------
# TAB 3: CUADRO NACIONAL
# ------------------------------------------------------------------------------
with tab_cuadro:
    st.subheader("Cuadro Nacional — Personal, Puntos y Cámaras C.O.N.")
    df_cn_show = df_cn_f[
        [
            "N",
            "Provincia",
            "Punto",
            "Condicion",
            "Estamento",
            "Unidades_Turno",
            "Migracion",
            "DIJ",
            "DNIP",
            "Transito",
            "Total_Personal",
            "Camaras_CON",
        ]
    ].rename(
        columns={
            "N": "N.º",
            "Condicion": "Condición",
            "Unidades_Turno": "Unidades Turno",
            "Migracion": "Migración",
            "Transito": "Tránsito",
            "Total_Personal": "Total Personal",
            "Camaras_CON": "Cámaras C.O.N.",
        }
    )
    st.dataframe(df_cn_show, use_container_width=True, hide_index=True, height=540)

# ------------------------------------------------------------------------------
# TAB 4: NOVEDADES Y TABLA AUXILIAR PERSONAS / VEHÍCULOS
# ------------------------------------------------------------------------------
with tab_novedades:
    st.subheader("Tabla de Desglose Personas vs. Vehículos (Calc!A65:I71)")
    if pv_dict:
        rows_pv = []
        for c_k in ["H+6", "H+12", "H+18", "H+24", "Consolidado 24 h"]:
            if c_k in pv_dict:
                d = pv_dict[c_k]
                rows_pv.append(
                    {
                        "Corte": c_k,
                        "PN Pers.": d["PN"][0],
                        "PN Veh.": d["PN"][1],
                        "SENAN Pers.": d["SENAN"][0],
                        "SENAN Veh.": d["SENAN"][1],
                        "SNF Pers.": d["SENAFRONT"][0],
                        "SNF Veh.": d["SENAFRONT"][1],
                        "Total Personas": d["Total_P"],
                        "Total Vehículos": d["Total_V"],
                        "Total Verif.": d["Total_P"] + d["Total_V"],
                    }
                )
        st.dataframe(pd.DataFrame(rows_pv), use_container_width=True, hide_index=True)

    st.subheader("Histórico de Novedades por Corte")
    for c_k in ["H+6", "H+12", "H+18", "H+24"]:
        txt = nov_dict.get(c_k, {}).get("novedades", "")
        if txt:
            with st.expander(f"📌 Corte {c_k}", expanded=True):
                st.markdown(f'<div class="novedad-box">{txt}</div>', unsafe_allow_html=True)
