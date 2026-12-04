import io
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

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
        .kpi-card-warn { border-top: 3px solid #F59E0B; }
        .kpi-card-alert { border-top: 3px solid #EF4444; }
        .kpi-card-green { border-top: 3px solid #10B981; }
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
# BASE DE DATOS INICIAL INTEGRADA (OPERACIÓN VÉRTICE 2 — 04/12/2026)
# SIN DEPENDENCIA DE GOOGLE DRIVE NI SECRETS
# ==============================================================================
BASE_PUNTOS = [
    (1, 'Bocas del Toro', 'Changuinola (Puente sobre el Río Changuinola)', 9.43, -82.52, 'Instalado', 'PN', 8, 0, 0, 0, 0, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (2, 'Bocas del Toro', 'Rambala', 9.31, -82.58, 'Instalado', 'SENAN', 5, 0, 0, 0, 0, 116, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (3, 'Bocas del Toro', 'Almirante (Entrada al puerto)', 9.3, -82.4, 'Instalado', 'PN', 5, 0, 1, 1, 0, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (4, 'Bocas del Toro', 'Guabito (Frontera)', 9.48, -82.63, 'Instalado', 'SENAFRONT', 6, 3, 0, 0, 0, 10, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (5, 'Bocas del Toro', 'Milla 21', 9.47598, -82.5721, 'Instalado', 'SENAFRONT', 6, 2, 0, 0, 0, 252, '', 0, 0, 0, '', 0, 4, '', 0, 0, 0, '', 0),
    (6, 'Chiriquí', 'Paso Canoas (Frontera)', 8.5356, -82.8349, 'Instalado', 'SENAFRONT', 8, 2, 0, 0, 0, 451, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (7, 'Chiriquí', 'Aeropuerto Enrique Malek (David)', 8.3913, -82.435, 'Instalado', 'SENAN', 8, 2, 0, 0, 0, 668, '', 0, 4, 1, '', 0, 2, '', 0, 1, 1, '', 0),
    (8, 'Chiriquí', 'David (Entrada principal)', 8.43, -82.43, 'Instalado', 'PN', 4, 0, 1, 1, 1, 5, '', 0, 1, 0, 'Falta administrativa', 1, 0, '', 0, 0, 0, '', 0),
    (9, 'Chiriquí', 'La Concepción (Entrada)', 8.5203, -82.6247, 'Instalado', 'PN', 3, 0, 1, 0, 1, 124, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (10, 'Chiriquí', 'Volcán (Entrada)', 8.7744, -82.6428, 'Instalado', 'PN', 3, 0, 1, 0, 0, 115, '', 0, 0, 0, '', 0, 41, '', 0, 0, 0, '', 0),
    (11, 'Chiriquí', 'Puente sobre el Río Chiriquí Viejo', 8.4544, -82.7983, 'Instalado', 'SENAFRONT', 8, 0, 0, 0, 0, 137, '', 0, 5, 0, '', 0, 1, '', 0, 1, 0, '', 0),
    (12, 'Chiriquí', 'Concepción (Salida hacia Costa Rica)', 8.5203, -82.6247, 'Instalado', 'PN', 4, 0, 1, 0, 0, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (13, 'Chiriquí', 'Guadalupe (David)', 8.4428, -82.4389, 'Instalado', 'PN', 3, 0, 1, 1, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (14, 'Chiriquí', 'Dolega (Entrada)', 8.5885, -82.5068, 'Instalado', 'PN', 3, 0, 1, 1, 1, 3, '', 0, 0, 0, '', 0, 2, '', 0, 0, 0, '', 0),
    (15, 'Chiriquí', 'Frontera Paso Canoas - Sector Bugaba', 8.49, -82.74, 'Instalado', 'SENAFRONT', 6, 2, 0, 0, 0, 0, '', 0, 1, 0, '', 0, 3, 'Persona solicitada', 1, 2, 0, '', 0),
    (16, 'Ngäbe-Buglé', 'Vigui (Límite comarcal en Vía Panamericana)', 8.41, -81.62, 'Instalado', 'PN', 8, 0, 1, 1, 1, 546, '', 0, 0, 0, '', 0, 114, '', 0, 2, 0, '', 0),
    (17, 'Veraguas', 'Santiago (Entrada principal)', 8.0983, -80.9772, 'Instalado', 'PN', 5, 0, 0, 0, 0, 312, '', 0, 3, 0, '', 0, 54, '', 0, 0, 0, '', 0),
    (18, 'Veraguas', 'Puente sobre el Río San Pablo', 8.1973, -81.0678, 'Instalado', 'PN', 6, 0, 0, 1, 1, 427, 'Persona solicitada', 1, 3, 2, '', 0, 192, '', 0, 2, 0, '', 0),
    (19, 'Veraguas', 'Atalaya (Entrada)', 8.1144, -80.9569, 'Instalado', 'PN', 6, 0, 0, 0, 1, 348, '', 0, 0, 0, '', 0, 291, '', 0, 0, 0, '', 0),
    (20, 'Veraguas', 'La Mata (Entrada)', 8.049, -81.113, 'Instalado', 'PN', 6, 0, 1, 0, 1, 56, '', 0, 2, 0, '', 0, 85, '', 0, 1, 0, '', 0),
    (21, 'Veraguas', 'Soná (Entrada)', 8.0167, -81.3167, 'Instalado', 'SENAN', 5, 0, 0, 0, 0, 92, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (22, 'Veraguas', 'Ponuga (Entrada)', 7.9889, -81.2125, 'Instalado', 'SENAN', 5, 0, 0, 0, 0, 68, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (23, 'Veraguas', 'Santiago (Salida hacia Chiriquí)', 8.09, -80.97, '', 'PN', 0, 0, 0, 0, 0, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (24, 'Herrera', 'Divisa (Entrada)', 8.0783, -80.9111, 'Instalado', 'PN', 5, 3, 1, 1, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (25, 'Herrera', 'Puente sobre el Río Santa María', 8.1119, -80.8292, 'Instalado', 'PN', 5, 3, 1, 0, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (26, 'Coclé', 'Antón (Entrada principal)', 8.4058, -80.2714, 'Instalado', 'PN', 5, 2, 0, 1, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (27, 'Coclé', 'Río Hato (Frente al Aeropuerto)', 8.3558, -80.1278, 'Instalado', 'SENAN', 8, 2, 0, 0, 0, 470, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (28, 'Coclé', 'Capellanía', 8.49, -80.32, 'Instalado', 'PN', 5, 0, 0, 0, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (29, 'Coclé', 'Natá de los Caballeros', 8.3325, -80.5244, 'Instalado', 'PN', 5, 0, 0, 0, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (30, 'Coclé', 'El Roble (Vía Interamericana)', 8.1645, -80.6546, 'Instalado', 'PN', 5, 0, 0, 0, 1, 0, '', 0, 2, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (31, 'Colón', 'Costa arriba (Nombre de Dios)', None, None, 'Instalado', 'SENAN', 6, 0, 0, 0, 0, 92, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (32, 'Colón', 'Coasta Abajo (Rio Indio)', None, None, 'Instalado', 'SENAN', 4, 0, 0, 0, 0, 30, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (33, 'Colón', 'Cuatro Altos', 9.34, -79.88, 'Instalado', 'PN', 4, 3, 1, 0, 0, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (34, 'Colón', 'Cativá', 9.36, -79.84, 'Instalado', 'PN', 3, 0, 0, 0, 0, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (35, 'Colón', 'Villa del Caribe', 9.37, -79.85, 'Instalado', 'PN', 3, 0, 0, 0, 0, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (36, 'Colón', 'Sabanitas', 9.34, -79.8, 'Instalado', 'PN', 3, 0, 0, 0, 0, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (37, 'Colón', 'Puerto Punta Rincón (Donoso)', 9.08, -80.0, 'Instalado', 'SENAN', 4, 0, 0, 0, 0, 11, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (38, 'Colón', 'Río Alejandro', 9.34, -79.81, 'Instalado', 'PN', 3, 0, 0, 0, 0, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (39, 'Colón', 'Transístmica (Sector Chilibre - Límite Panamá/Colón)', 9.25, -79.66, 'Instalado', 'PN', 12, 0, 0, 1, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (40, 'Panamá Oeste', 'La Espiga de La Chorrera', 8.8803, -79.7833, 'Instalado', 'PN', 5, 0, 0, 1, 2, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (41, 'Panamá Oeste', 'Capira (Pueblo)', 8.7467, -79.8833, 'Instalado', 'PN', 5, 0, 0, 1, 2, 0, '', 0, 1, 1, '', 0, 0, '', 0, 0, 0, '', 0),
    (42, 'Panamá Oeste', 'Quesos Mili (Capira)', 8.74, -79.89, 'Instalado', 'PN', 5, 0, 0, 1, 2, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (43, 'Panamá Oeste', 'Loma Cová (Arraiján)', 8.9431, -79.5356, 'Instalado', 'PN', 8, 0, 1, 1, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (44, 'Panamá Oeste', 'Puente de Arraiján', 8.9278, -79.5242, 'Instalado', 'PN', 8, 0, 1, 1, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (45, 'Panamá Oeste', 'Burunga', 8.9656, -79.6856, 'Instalado', 'PN', 8, 0, 1, 1, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (46, 'Panamá Oeste', 'Chame (Entrada principal)', 8.5806, -79.8858, 'Instalado', 'PN', 5, 0, 0, 1, 1, 60, '', 0, 0, 0, '', 0, 54, '', 0, 0, 0, '', 0),
    (47, 'Panamá Oeste', 'Coronado', 8.5486, -79.8894, 'Instalado', 'PN', 5, 0, 0, 1, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (48, 'Panamá Oeste', 'Capira (Pueblo)', 8.63, -79.92, 'Instalado', 'PN', 7, 0, 0, 0, 0, 16, '', 0, 1, 0, '', 0, 12, '', 0, 1, 0, '', 0),
    (49, 'Panamá Oeste', 'Los Uveros (Acceso a Río Indio)', 8.625, -79.925, '', 'PN', 0, 0, 0, 0, 0, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (50, 'Panamá', 'Vía Transístmica (Universidad de Panamá / UTP)', 9.0, -79.53, 'Instalado', 'PN', 6, 2, 1, 1, 2, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (51, 'Panamá', 'Tumba Muerto (Frente a la USMA / UTP)', 9.02, -79.51, 'Instalado', 'PN', 6, 0, 1, 1, 2, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (52, 'Panamá', 'Milla 8 (San Miguelito)', 9.05, -79.48, 'Instalado', 'PN', 4, 2, 0, 1, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (53, 'Panamá', 'Villa Lucre (Vía Domingo Díaz)', 9.03, -79.45, 'Instalado', 'PN', 4, 2, 0, 1, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (54, 'Panamá', 'Pacora (Puente sobre el Río Pacora)', 9.0833, -79.29, 'Instalado', 'PN', 5, 0, 0, 1, 1, 73, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (55, 'Panamá', 'Chepo (Entrada principal)', 9.1667, -79.1, 'Instalado', 'SENAFRONT', 8, 1, 0, 0, 0, 84, '', 0, 4, 0, '', 0, 22, '', 0, 3, 0, '', 0),
    (56, 'Panamá', 'Tanara', 9.14, -79.13, 'Instalado', 'SENAFRONT', 8, 2, 0, 0, 0, 74, '', 0, 2, 0, '', 0, 10, '', 0, 0, 0, '', 0),
    (57, 'Panamá', 'Corredor Norte (Entradas/Salidas clave)', 9.04, -79.46, '', 'PN', 0, 0, 0, 0, 0, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (58, 'Panamá', 'Corredor Sur (Entrada Llano Bonito)', 9.02, -79.43, 'Instalado', 'PN', 8, 0, 0, 0, 1, 151, 'Persona solicitada', 1, 1, 1, '', 0, 115, '', 0, 1, 0, '', 0),
    (59, 'Panamá', 'Calidonia (Cerca de la Asamblea Nacional)', 8.9751, -79.5319, 'Instalado', 'PN', 5, 0, 0, 0, 0, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (60, 'Panamá', '24 de Diciembre', 9.11, -79.34, 'Instalado', 'PN', 5, 0, 0, 1, 1, 134, '', 0, 0, 0, '', 0, 4, '', 0, 0, 0, '', 0),
    (61, 'Darién', 'Agua Fría (Darién - Punto de control)', 8.15, -77.69, 'Instalado', 'SENAFRONT', 8, 1, 0, 0, 0, 2, '', 0, 1, 0, '', 0, 1, '', 0, 0, 0, '', 0),
    (62, 'Darién', 'Metetí', None, None, 'Instalado', 'SENAFRONT', 8, 0, 0, 0, 0, 3, '', 0, 3, 0, '', 0, 7, '', 0, 0, 0, '', 0),
    (63, 'Darién', 'Arimae', None, None, 'Instalado', 'SENAFRONT', 6, 0, 0, 0, 0, 2, '', 0, 4, 1, '', 0, 0, '', 0, 0, 0, '', 0),
]

NOVEDADES_INICIALES = {
    "H+6": (
        "1. [07:39] PN - Corredor Sur (Llano Bonito): Oficio de Captura N.° 1008 (Pensión Alimenticia) a Guillermo Vázquez M. (8-902-872); 1 moto remolcada.\n"
        "2. [07:47] PN - Pte. Río San Pablo: Oficio de Conducción N.° 1170 (Pensión Alimenticia) a Nelson Martínez S. (9-720-489).\n"
        "3. [09:54] PN - Pte. Río San Pablo: 2 vehículos en grúa (Hyundai CK5660 sin licencia y Toyota 536730 sin seguro/licencia); 3 infracciones.\n"
        "4. [10:47] PN - David (La Pameda): Extranjero indocumentado (Ydelgar Fajardo A., VEN) conducido a Sala de Atención Ciudadana.\n"
        "5. [09:28] PN - Capira: Vehículo Nissan Frontier (AK1116) en grúa por Art. 132 (licencia vencida/cancelada).\n"
        "6. [08:46] SNF - Arimae: Camión International (634129) en grúa por Art. 132-B (licencia inadecuada); 4 infracciones.\n"
        "7. [11:49] SENAN - Aeropuerto E. Malek: 668 verificaciones, 4 infracciones y 1 motocicleta remolcada en grúa (placa MH-6174, Grúa 48 Horas)."
    ),
    "H+12": (
        "• Frontera Paso Canoas - Sector Bugaba (Portón, SENAFRONT, 12:53 p. m.): Oficio de Conducción N.° 938 (Contrabando, Aduanas) a Edward Stephen Caballero González (4-800-1327); 2 boletas (#70 y #14).\n"
        "• Aeropuerto Enrique Malek (David, SENAN, 12:05 p. m.): Vehículo Hyundai Elantra (placa AB2459) removido en grúa (Grúa Julio Gato) por conducir sin licencia.\n"
        "• Puente sobre el Río San Pablo (PN, 12:45 y 1:25 p. m.): 2 boletas por desacato (N.° 240) y 192 verificaciones en el corte.\n"
        "• Atalaya - Entrada (PN): Mayor volumen operativo del corte H+12 con 291 verificaciones (165 personas y 126 vehículos).\n"
        "• Chepo - Entrada principal (SENAFRONT): 22 verificaciones PDA (9 extranjeros SNM) y 3 infracciones (N.° 37, N.° 28 y N.° 16)."
    ),
    "H+18": "",
    "H+24": "",
}

PV_INICIAL = pd.DataFrame(
    [
        {"Corte": "H+6", "PN_Pers": 1366, "PN_Veh": 1004, "SENAN_Pers": 305, "SENAN_Veh": 1242, "SNF_Pers": 565, "SNF_Veh": 450},
        {"Corte": "H+12", "PN_Pers": 541, "PN_Veh": 423, "SENAN_Pers": 1, "SENAN_Veh": 1, "SNF_Pers": 48, "SNF_Veh": 0},
        {"Corte": "H+18", "PN_Pers": 0, "PN_Veh": 0, "SENAN_Pers": 0, "SENAN_Veh": 0, "SNF_Pers": 0, "SNF_Veh": 0},
        {"Corte": "H+24", "PN_Pers": 0, "PN_Veh": 0, "SENAN_Pers": 0, "SENAN_Veh": 0, "SNF_Pers": 0, "SNF_Veh": 0},
    ]
)


def init_dataframes():
    cn_cols = [
        "N", "Provincia", "Punto", "Latitud", "Longitud", "Condicion", "Estamento",
        "Unidades_Turno", "Migracion", "DIJ", "DNIP", "Transito",
    ]
    df_cn = pd.DataFrame([r[:12] for r in BASE_PUNTOS], columns=cn_cols)
    df_cn["Total_Personal"] = (
        df_cn["Unidades_Turno"] + df_cn["Migracion"] + df_cn["DIJ"] + df_cn["DNIP"] + df_cn["Transito"]
    )

    rp_rows = []
    for r in BASE_PUNTOS:
        rp_rows.append(
            {
                "N": r[0], "Provincia": r[1], "Punto": r[2], "Estamento": r[6],
                "H+6_Verif": r[12], "H+6_Accion_Tipo": r[13], "H+6_Accion_Cant": r[14],
                "H+6_Infracciones": r[15], "H+6_Gruas": r[16], "H+6_Incidente_Tipo": r[17], "H+6_Incidente_Cant": r[18],
                "H+12_Verif": r[19], "H+12_Accion_Tipo": r[20], "H+12_Accion_Cant": r[21],
                "H+12_Infracciones": r[22], "H+12_Gruas": r[23], "H+12_Incidente_Tipo": r[24], "H+12_Incidente_Cant": r[25],
                "H+18_Verif": 0, "H+18_Accion_Tipo": "", "H+18_Accion_Cant": 0,
                "H+18_Infracciones": 0, "H+18_Gruas": 0, "H+18_Incidente_Tipo": "", "H+18_Incidente_Cant": 0,
                "H+24_Verif": 0, "H+24_Accion_Tipo": "", "H+24_Accion_Cant": 0,
                "H+24_Infracciones": 0, "H+24_Gruas": 0, "H+24_Incidente_Tipo": "", "H+24_Incidente_Cant": 0,
            }
        )
    df_rp = pd.DataFrame(rp_rows)
    return df_cn, df_rp


if "df_cn" not in st.session_state:
    st.session_state.df_cn, st.session_state.df_rp = init_dataframes()
if "nov_dict" not in st.session_state:
    st.session_state.nov_dict = dict(NOVEDADES_INICIALES)
if "df_pv" not in st.session_state:
    st.session_state.df_pv = PV_INICIAL.copy()


def recalcular_consolidado(df_rp: pd.DataFrame) -> pd.DataFrame:
    df = df_rp.copy()
    for suf in ["Verif", "Accion_Cant", "Infracciones", "Gruas", "Incidente_Cant"]:
        df[f"24H_{suf}"] = (
            df[f"H+6_{suf}"].fillna(0).astype(int)
            + df[f"H+12_{suf}"].fillna(0).astype(int)
            + df[f"H+18_{suf}"].fillna(0).astype(int)
            + df[f"H+24_{suf}"].fillna(0).astype(int)
        )
    return df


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
            tipo = str(r[col_t]).strip() if str(r[col_t]).strip() else "Sin clasificar"
            filas.append({"Tipo": tipo, "Cantidad": int(r[col_n])})
    if not filas:
        return pd.DataFrame(columns=["Tipo", "Cantidad"])
    return pd.DataFrame(filas).groupby("Tipo", as_index=False)["Cantidad"].sum().sort_values("Cantidad", ascending=False)


def obtener_pv(df_pv: pd.DataFrame, corte: str) -> dict:
    if corte == "Consolidado 24 h":
        s = df_pv.drop(columns=["Corte"]).sum()
    else:
        sub = df_pv[df_pv["Corte"] == corte]
        if sub.empty:
            return {"PN": (0, 0), "SENAN": (0, 0), "SENAFRONT": (0, 0), "Total_P": 0, "Total_V": 0}
        s = sub.iloc[0]
    pn_p, pn_v = int(s["PN_Pers"]), int(s["PN_Veh"])
    sn_p, sn_v = int(s["SENAN_Pers"]), int(s["SENAN_Veh"])
    sf_p, sf_v = int(s["SNF_Pers"]), int(s["SNF_Veh"])
    return {
        "PN": (pn_p, pn_v),
        "SENAN": (sn_p, sn_v),
        "SENAFRONT": (sf_p, sf_v),
        "Total_P": pn_p + sn_p + sf_p,
        "Total_V": pn_v + sn_v + sf_v,
    }


# ==============================================================================
# ENCABEZADO Y SELECTORES
# ==============================================================================
col_hdr, col_rst = st.columns([6, 1])
with col_hdr:
    st.markdown(
        """
        <div class="header-box">
            <div class="header-title">🛡️ OPERACIÓN VÉRTICE 2 — TABLERO EJECUTIVO C.O.N.</div>
            <div class="header-sub">Centro de Operación Nacional · Modo Autónomo Editable (sin dependencia de Google Drive)</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
with col_rst:
    st.write("")
    if st.button("🔄 Restablecer", use_container_width=True):
        st.session_state.df_cn, st.session_state.df_rp = init_dataframes()
        st.session_state.nov_dict = dict(NOVEDADES_INICIALES)
        st.session_state.df_pv = PV_INICIAL.copy()
        st.rerun()

df_cn = st.session_state.df_cn.copy()
df_cn["Total_Personal"] = (
    df_cn["Unidades_Turno"] + df_cn["Migracion"] + df_cn["DIJ"] + df_cn["DNIP"] + df_cn["Transito"]
)
df_rp = recalcular_consolidado(st.session_state.df_rp)
df_pv = st.session_state.df_pv.copy()
nov_dict = st.session_state.nov_dict

c_sel1, c_sel2, c_sel3 = st.columns([2, 2, 3])
with c_sel1:
    corte_sel = st.selectbox("⏱️ GRUPO DE HORAS", ["H+6", "H+12", "H+18", "H+24", "Consolidado 24 h"], index=4)
with c_sel2:
    est_sel = st.selectbox("🏛️ ESTAMENTO", ["Todos", "PN", "SENAN", "SENAFRONT"], index=0)
with c_sel3:
    st.write("")
    st.caption(f"Vista activa: **{corte_sel}** | Filtro: **{est_sel}** | Puntos en matriz: **{len(df_cn)}**")

df_cn_f = df_cn if est_sel == "Todos" else df_cn[df_cn["Estamento"] == est_sel]
df_rp_f = df_rp if est_sel == "Todos" else df_rp[df_rp["Estamento"] == est_sel]
pref = "24H" if corte_sel == "Consolidado 24 h" else corte_sel

tab_tablero, tab_puntos, tab_cuadro, tab_novedades = st.tabs(
    [
        "📊 Tablero Ejecutivo",
        "📍 Resultados por Punto (Editable)",
        "🗺️ Cuadro Nacional (Editable)",
        "📝 Novedades y Desglose P/V (Editable)",
    ]
)

# ------------------------------------------------------------------------------
# TAB 1: TABLERO EJECUTIVO
# ------------------------------------------------------------------------------
with tab_tablero:
    tot_personal = int(df_cn_f["Total_Personal"].sum())
    pnp_n = int(df_cn_f.loc[df_cn_f["Estamento"] == "PN", "Unidades_Turno"].sum())
    senan_n = int(df_cn_f.loc[df_cn_f["Estamento"] == "SENAN", "Unidades_Turno"].sum())
    snf_n = int(df_cn_f.loc[df_cn_f["Estamento"] == "SENAFRONT", "Unidades_Turno"].sum())
    trans_n = int(df_cn_f["Transito"].sum())
    mig_n = int(df_cn_f["Migracion"].sum())
    dij_n = int(df_cn_f["DIJ"].sum())
    dnip_n = int(df_cn_f["DNIP"].sum())

    if est_sel == "Todos":
        ley_pers = (
            f"PNP: <b>{pnp_n}</b> · DINOP/DNOT: <b>{trans_n}</b> · MIGR: <b>{mig_n}</b><br>"
            f"DIJ: <b>{dij_n}</b> · DNIP: <b>{dnip_n}</b> · SENAN: <b>{senan_n}</b> · SNF: <b>{snf_n}</b>"
        )
    else:
        base_est = pnp_n if est_sel == "PN" else (senan_n if est_sel == "SENAN" else snf_n)
        ley_pers = f"Base {est_sel}: <b>{base_est}</b> · Tránsito: <b>{trans_n}</b><br>Migr: <b>{mig_n}</b> · DIJ: <b>{dij_n}</b> · DNIP: <b>{dnip_n}</b>"

    df_inst_all = df_cn[df_cn["Condicion"].str.lower() == "instalado"]
    df_inst_f = df_cn_f[df_cn_f["Condicion"].str.lower() == "instalado"]
    pts_instalados = len(df_inst_f)
    pts_asignados = len(df_cn_f)
    pts_no_inst = pts_asignados - pts_instalados

    if est_sel == "Todos":
        ley_pts = (
            f"Asignados: <b>{pts_asignados}</b> · No instalados: <b>{pts_no_inst}</b><br>"
            f"PN: <b>{len(df_inst_all[df_inst_all['Estamento']=='PN'])}</b> · "
            f"SENAN: <b>{len(df_inst_all[df_inst_all['Estamento']=='SENAN'])}</b> · "
            f"SNF: <b>{len(df_inst_all[df_inst_all['Estamento']=='SENAFRONT'])}</b>"
        )
    else:
        ley_pts = f"Asignados {est_sel}: <b>{pts_asignados}</b><br>No instalados: <b>{pts_no_inst}</b>"

    tot_verif = int(df_rp_f[f"{pref}_Verif"].sum())
    pv_corte = obtener_pv(df_pv, corte_sel)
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

    def build_sub(col_name: str):
        tot_v = int(df_rp_f[col_name].sum())
        por_e = metricas_por_estamento(df_rp, col_name)
        txt = (
            f"PN: <b>{por_e['PN']:,}</b> · SENAN: <b>{por_e['SENAN']:,}</b> · SNF: <b>{por_e['SENAFRONT']:,}</b>"
            if est_sel == "Todos"
            else f"Acumulado {est_sel} ({corte_sel}): <b>{tot_v:,}</b>"
        )
        return tot_v, txt

    tot_acc, ley_acc = build_sub(f"{pref}_Accion_Cant")
    tot_inc, ley_inc = build_sub(f"{pref}_Incidente_Cant")
    tot_inf, ley_inf = build_sub(f"{pref}_Infracciones")
    tot_gru, ley_gru = build_sub(f"{pref}_Gruas")

    k1, k2, k3 = st.columns([1.3, 1.1, 1.6])
    with k1:
        st.markdown(f'<div class="kpi-card"><div class="kpi-label">Personal Empeñado</div><div class="kpi-value">{tot_personal:,}</div><div class="kpi-sub">{ley_pers}</div></div>', unsafe_allow_html=True)
    with k2:
        st.markdown(f'<div class="kpi-card kpi-card-green"><div class="kpi-label">Puntos Instalados</div><div class="kpi-value">{pts_instalados}</div><div class="kpi-sub">{ley_pts}</div></div>', unsafe_allow_html=True)
    with k3:
        st.markdown(f'<div class="kpi-card"><div class="kpi-label">Verificaciones ({corte_sel})</div><div class="kpi-value">{tot_verif:,}</div><div class="kpi-sub">{ley_verif}</div></div>', unsafe_allow_html=True)

    st.write("")
    s1, s2, s3, s4 = st.columns(4)
    with s1:
        st.markdown(f'<div class="kpi-card"><div class="kpi-label">Acciones Policiales</div><div class="kpi-value">{tot_acc:,}</div><div class="kpi-sub">{ley_acc}</div></div>', unsafe_allow_html=True)
    with s2:
        st.markdown(f'<div class="kpi-card kpi-card-warn"><div class="kpi-label">Incidentes</div><div class="kpi-value">{tot_inc:,}</div><div class="kpi-sub">{ley_inc}</div></div>', unsafe_allow_html=True)
    with s3:
        st.markdown(f'<div class="kpi-card kpi-card-warn"><div class="kpi-label">Infracciones de Tránsito</div><div class="kpi-value">{tot_inf:,}</div><div class="kpi-sub">{ley_inf}</div></div>', unsafe_allow_html=True)
    with s4:
        st.markdown(f'<div class="kpi-card kpi-card-alert"><div class="kpi-label">Remolcados (Grúa)</div><div class="kpi-value">{tot_gru:,}</div><div class="kpi-sub">{ley_gru}</div></div>', unsafe_allow_html=True)

    st.write("")
    col_izq, col_der = st.columns([1.45, 1.0])
    with col_izq:
        st.markdown('<div class="section-panel"><div class="panel-title">Verificaciones por Estamento (Personas vs. Vehículos)</div>', unsafe_allow_html=True)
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
        fig.add_trace(go.Bar(name="Personas", x=df_bar["Estamento"], y=df_bar["Personas"], marker_color="#00D4FF", text=df_bar["Personas"], textposition="outside"))
        fig.add_trace(go.Bar(name="Vehículos", x=df_bar["Estamento"], y=df_bar["Vehículos"], marker_color="#3B82F6", text=df_bar["Vehículos"], textposition="outside"))
        fig.update_layout(
            barmode="group", paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
            font=dict(color="#E2E8F0"), height=290, margin=dict(l=10, r=10, t=20, b=10),
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
            yaxis=dict(gridcolor="#1E3A5F"),
        )
        st.plotly_chart(fig, use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)

        c_t1, c_t2 = st.columns(2)
        with c_t1:
            st.markdown('<div class="section-panel"><div class="panel-title">Acciones Policiales por Tipo</div>', unsafe_allow_html=True)
            df_acc_t = agrupar_tipos(df_rp_f, corte_sel, "Accion")
            st.dataframe(df_acc_t, use_container_width=True, hide_index=True) if not df_acc_t.empty else st.caption("Sin registros en este filtro.")
            st.markdown("</div>", unsafe_allow_html=True)
        with c_t2:
            st.markdown('<div class="section-panel"><div class="panel-title">Incidentes por Tipo</div>', unsafe_allow_html=True)
            df_inc_t = agrupar_tipos(df_rp_f, corte_sel, "Incidente")
            st.dataframe(df_inc_t, use_container_width=True, hide_index=True) if not df_inc_t.empty else st.caption("Sin registros en este filtro.")
            st.markdown("</div>", unsafe_allow_html=True)

    with col_der:
        st.markdown(f'<div class="section-panel"><div class="panel-title">Novedades Relevantes — {corte_sel}</div>', unsafe_allow_html=True)
        if corte_sel == "Consolidado 24 h":
            bloques = [f"【 {k} 】\n{nov_dict[k]}" for k in ["H+6", "H+12", "H+18", "H+24"] if nov_dict.get(k, "").strip()]
            texto_nov = "\n\n".join(bloques) if bloques else "Sin novedades registradas."
        else:
            texto_nov = nov_dict.get(corte_sel, "").strip() or "Sin novedades registradas en este corte."
        st.markdown(f'<div class="novedad-box">{texto_nov}</div>', unsafe_allow_html=True)
        st.markdown("</div>", unsafe_allow_html=True)

    st.markdown('<div class="section-panel"><div class="panel-title">Despliegue Territorial — Puntos de Control</div>', unsafe_allow_html=True)
    df_map = df_cn_f.merge(df_rp[["N", f"{pref}_Verif", f"{pref}_Infracciones", f"{pref}_Gruas"]], on="N", how="left").dropna(subset=["Latitud", "Longitud"])
    df_map["Verif_Size"] = df_map[f"{pref}_Verif"].fillna(0).clip(lower=10)
    if not df_map.empty:
        fig_map = px.scatter_mapbox(
            df_map, lat="Latitud", lon="Longitud", color="Estamento", size="Verif_Size", size_max=22,
            hover_name="Punto",
            hover_data={"Provincia": True, "Condicion": True, "Total_Personal": True, f"{pref}_Verif": True, f"{pref}_Infracciones": True, f"{pref}_Gruas": True, "Latitud": False, "Longitud": False, "Verif_Size": False},
            color_discrete_map={"PN": "#3B82F6", "SENAN": "#00D4FF", "SENAFRONT": "#10B981"},
            zoom=6.4, center={"lat": 8.65, "lon": -80.1}, mapbox_style="carto-darkmatter", height=420,
        )
        fig_map.update_layout(margin=dict(l=0, r=0, t=0, b=0), paper_bgcolor="rgba(0,0,0,0)", font=dict(color="#E2E8F0"), uirevision="mapa_vertice_fijo")
        st.plotly_chart(fig_map, use_container_width=True)
    st.markdown("</div>", unsafe_allow_html=True)

# ------------------------------------------------------------------------------
# TAB 2: RESULTADOS POR PUNTO (EDITABLE EN VIVO)
# ------------------------------------------------------------------------------
with tab_puntos:
    corte_edit = st.radio("Selecciona el corte a editar:", ["H+6", "H+12", "H+18", "H+24"], horizontal=True, index=1)
    cols_ed = ["N", "Provincia", "Punto", "Estamento", f"{corte_edit}_Verif", f"{corte_edit}_Accion_Tipo", f"{corte_edit}_Accion_Cant", f"{corte_edit}_Infracciones", f"{corte_edit}_Gruas", f"{corte_edit}_Incidente_Tipo", f"{corte_edit}_Incidente_Cant"]
    edited_rp = st.data_editor(
        st.session_state.df_rp[cols_ed],
        use_container_width=True,
        hide_index=True,
        height=520,
        disabled=["N", "Provincia", "Punto", "Estamento"],
        key=f"editor_rp_{corte_edit}",
    )
    if st.button("💾 Aplicar cambios al Tablero", type="primary", key="save_rp"):
        for col in cols_ed[4:]:
            st.session_state.df_rp[col] = edited_rp[col]
        st.success("Cambios aplicados. El Tablero Ejecutivo ya está actualizado.")
        st.rerun()

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        recalcular_consolidado(st.session_state.df_rp).to_excel(writer, index=False, sheet_name="Resultados_por_punto")
        df_cn.to_excel(writer, index=False, sheet_name="Cuadro_nacional")
        st.session_state.df_pv.to_excel(writer, index=False, sheet_name="Personas_Vehiculos")
    st.download_button("📥 Exportar toda la base a Excel (.xlsx)", data=buf.getvalue(), file_name="Operacion_Vertice_2_Backup.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ------------------------------------------------------------------------------
# TAB 3: CUADRO NACIONAL (EDITABLE EN VIVO)
# ------------------------------------------------------------------------------
with tab_cuadro:
    st.caption("Edita Condición (Instalado / No instalado) o cantidades de personal y guarda para recalcular el Tablero.")
    edited_cn = st.data_editor(
        st.session_state.df_cn.drop(columns=["Total_Personal"]),
        use_container_width=True,
        hide_index=True,
        height=520,
        disabled=["N", "Provincia", "Punto"],
        key="editor_cn",
    )
    if st.button("💾 Guardar cambios de Cuadro Nacional", type="primary", key="save_cn"):
        st.session_state.df_cn = edited_cn.copy()
        st.session_state.df_cn["Total_Personal"] = (
            edited_cn["Unidades_Turno"] + edited_cn["Migracion"] + edited_cn["DIJ"] + edited_cn["DNIP"] + edited_cn["Transito"]
        )
        st.success("Cuadro Nacional actualizado.")
        st.rerun()

# ------------------------------------------------------------------------------
# TAB 4: NOVEDADES Y DESGLOSE PERSONAS / VEHÍCULOS (EDITABLE EN VIVO)
# ------------------------------------------------------------------------------
with tab_novedades:
    st.subheader("Desglose Personas vs. Vehículos por Corte")
    edited_pv = st.data_editor(st.session_state.df_pv, use_container_width=True, hide_index=True, disabled=["Corte"], key="editor_pv")
    if st.button("💾 Guardar Personas / Vehículos", type="primary", key="save_pv"):
        st.session_state.df_pv = edited_pv.copy()
        st.success("Desglose actualizado en el Tablero.")
        st.rerun()

    st.subheader("Editar Novedades por Corte")
    corte_nov = st.selectbox("Corte de novedades:", ["H+6", "H+12", "H+18", "H+24"])
    nuevo_txt = st.text_area("Novedades relevantes:", value=st.session_state.nov_dict.get(corte_nov, ""), height=220)
    if st.button("💾 Guardar Novedades", type="primary", key="save_nov"):
        st.session_state.nov_dict[corte_nov] = nuevo_txt
        st.success(f"Novedades de {corte_nov} actualizadas.")
        st.rerun()
