import io
import re
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

try:
    import pypdf
except ImportError:
    pypdf = None

try:
    import docx
except ImportError:
    docx = None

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
# BASE DE DATOS INICIAL INTEGRADA (SINCRONIZADA AL CORTE 3:33 P.M. — 8,766 VERIF.)
# ==============================================================================
BASE_PUNTOS = [
    (1, 'Bocas del Toro', 'Changuinola (Puente sobre el Río Changuinola)', 9.43, -82.52, 'Instalado', 'PN', 8, 0, 0, 0, 0, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (2, 'Bocas del Toro', 'Rambala', 9.31, -82.58, 'Instalado', 'SENAN', 5, 0, 0, 0, 0, 202, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (3, 'Bocas del Toro', 'Almirante (Entrada al puerto)', 9.3, -82.4, 'Instalado', 'PN', 5, 0, 1, 1, 0, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (4, 'Bocas del Toro', 'Guabito (Frontera)', 9.48, -82.63, 'Instalado', 'SENAFRONT', 6, 3, 0, 0, 0, 10, '', 0, 0, 0, '', 0, 15, '', 0, 0, 0, '', 0),
    (5, 'Bocas del Toro', 'Milla 21', 9.47598, -82.5721, 'Instalado', 'SENAFRONT', 6, 2, 0, 0, 0, 252, '', 0, 0, 0, '', 0, 4, '', 0, 0, 0, '', 0),
    (6, 'Chiriquí', 'Paso Canoas (Frontera)', 8.5356, -82.8349, 'Instalado', 'SENAFRONT', 8, 2, 0, 0, 0, 451, '', 0, 0, 0, '', 0, 4, '', 0, 0, 0, '', 0),
    (7, 'Chiriquí', 'Aeropuerto Enrique Malek (David)', 8.3913, -82.435, 'Instalado', 'SENAN', 8, 2, 0, 0, 0, 1165, '', 0, 4, 1, '', 0, 3, '', 0, 1, 1, '', 0),
    (8, 'Chiriquí', 'David (Entrada principal)', 8.43, -82.43, 'Instalado', 'PN', 4, 0, 1, 1, 1, 5, '', 0, 1, 0, 'Falta administrativa', 1, 83, '', 0, 0, 0, '', 0),
    (9, 'Chiriquí', 'La Concepción (Entrada)', 8.5203, -82.6247, 'Instalado', 'PN', 3, 0, 1, 0, 1, 124, '', 0, 0, 0, '', 0, 73, '', 0, 0, 0, '', 0),
    (10, 'Chiriquí', 'Volcán (Entrada)', 8.7744, -82.6428, 'Instalado', 'PN', 3, 0, 1, 0, 0, 115, '', 0, 0, 0, '', 0, 41, '', 0, 0, 0, '', 0),
    (11, 'Chiriquí', 'Puente sobre el Río Chiriquí Viejo', 8.4544, -82.7983, 'Instalado', 'SENAFRONT', 8, 0, 0, 0, 0, 137, '', 0, 5, 0, '', 0, 3, '', 0, 1, 0, '', 0),
    (12, 'Chiriquí', 'Concepción (Salida hacia Costa Rica)', 8.5203, -82.6247, 'Instalado', 'PN', 4, 0, 1, 0, 0, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (13, 'Chiriquí', 'Guadalupe (David)', 8.4428, -82.4389, 'Instalado', 'PN', 3, 0, 1, 1, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (14, 'Chiriquí', 'Dolega (Entrada)', 8.5885, -82.5068, 'Instalado', 'PN', 3, 0, 1, 1, 1, 3, '', 0, 0, 0, '', 0, 2, '', 0, 0, 0, '', 0),
    (15, 'Chiriquí', 'Frontera Paso Canoas - Sector Bugaba', 8.49, -82.74, 'Instalado', 'SENAFRONT', 6, 2, 0, 0, 0, 0, '', 0, 1, 0, '', 0, 3, 'Persona solicitada', 1, 2, 0, '', 0),
    (16, 'Ngäbe-Buglé', 'Vigui (Límite comarcal en Vía Panamericana)', 8.41, -81.62, 'Instalado', 'PN', 8, 0, 1, 1, 1, 546, '', 0, 0, 0, '', 0, 282, 'Persona solicitada', 1, 4, 0, '', 0),
    (17, 'Veraguas', 'Santiago (Entrada principal)', 8.0983, -80.9772, 'Instalado', 'PN', 5, 0, 0, 0, 0, 312, '', 0, 3, 0, '', 0, 138, '', 0, 0, 0, '', 0),
    (18, 'Veraguas', 'Puente sobre el Río San Pablo', 8.1973, -81.0678, 'Instalado', 'PN', 6, 0, 0, 1, 1, 427, 'Persona solicitada', 1, 3, 2, '', 0, 195, 'Persona solicitada', 1, 2, 0, '', 0),
    (19, 'Veraguas', 'Atalaya (Entrada)', 8.1144, -80.9569, 'Instalado', 'PN', 6, 0, 0, 0, 1, 348, '', 0, 0, 0, '', 0, 401, '', 0, 4, 0, '', 0),
    (20, 'Veraguas', 'La Mata (Entrada)', 8.049, -81.113, 'Instalado', 'PN', 6, 0, 1, 0, 1, 56, '', 0, 2, 0, '', 0, 237, '', 0, 1, 0, '', 0),
    (21, 'Veraguas', 'Soná (Entrada)', 8.0167, -81.3167, 'Instalado', 'SENAN', 5, 0, 0, 0, 0, 160, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (22, 'Veraguas', 'Ponuga (Entrada)', 7.9889, -81.2125, 'Instalado', 'SENAN', 5, 0, 0, 0, 0, 118, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (23, 'Veraguas', 'Santiago (Salida hacia Chiriquí)', 8.09, -80.97, '', 'PN', 0, 0, 0, 0, 0, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (24, 'Herrera', 'Divisa (Entrada)', 8.0783, -80.9111, 'Instalado', 'PN', 5, 3, 1, 1, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (25, 'Herrera', 'Puente sobre el Río Santa María', 8.1119, -80.8292, 'Instalado', 'PN', 5, 3, 1, 0, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (26, 'Coclé', 'Antón (Entrada principal)', 8.4058, -80.2714, 'Instalado', 'PN', 5, 2, 0, 1, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (27, 'Coclé', 'Río Hato (Frente al Aeropuerto)', 8.3558, -80.1278, 'Instalado', 'SENAN', 8, 2, 0, 0, 0, 915, '', 0, 0, 0, '', 0, 712, '', 0, 0, 0, '', 0),
    (28, 'Coclé', 'Capellanía', 8.49, -80.32, 'Instalado', 'PN', 5, 0, 0, 0, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (29, 'Coclé', 'Natá de los Caballeros', 8.3325, -80.5244, 'Instalado', 'PN', 5, 0, 0, 0, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (30, 'Coclé', 'El Roble (Vía Interamericana)', 8.1645, -80.6546, 'Instalado', 'PN', 5, 0, 0, 0, 1, 0, '', 0, 2, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (31, 'Colón', 'Costa arriba (Nombre de Dios)', None, None, 'Instalado', 'SENAN', 6, 0, 0, 0, 0, 160, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (32, 'Colón', 'Coasta Abajo (Rio Indio)', None, None, 'Instalado', 'SENAN', 4, 0, 0, 0, 0, 50, '', 0, 0, 0, '', 0, 20, '', 0, 0, 0, '', 0),
    (33, 'Colón', 'Cuatro Altos', 9.34, -79.88, 'Instalado', 'PN', 4, 3, 1, 0, 0, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (34, 'Colón', 'Cativá', 9.36, -79.84, 'Instalado', 'PN', 3, 0, 0, 0, 0, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (35, 'Colón', 'Villa del Caribe', 9.37, -79.85, 'Instalado', 'PN', 3, 0, 0, 0, 0, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (36, 'Colón', 'Sabanitas', 9.34, -79.8, 'Instalado', 'PN', 3, 0, 0, 0, 0, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (37, 'Colón', 'Puerto Punta Rincón (Donoso)', 9.08, -80.0, 'Instalado', 'SENAN', 4, 0, 0, 0, 0, 19, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (38, 'Colón', 'Río Alejandro', 9.34, -79.81, 'Instalado', 'PN', 3, 0, 0, 0, 0, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (39, 'Colón', 'Transístmica (Sector Chilibre - Límite Panamá/Colón)', 9.25, -79.66, 'Instalado', 'PN', 12, 0, 0, 1, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (40, 'Panamá Oeste', 'La Espiga de La Chorrera', 8.8803, -79.7833, 'Instalado', 'PN', 5, 0, 0, 1, 2, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (41, 'Panamá Oeste', 'Capira (Pueblo)', 8.7467, -79.8833, 'Instalado', 'PN', 5, 0, 0, 1, 2, 0, '', 0, 1, 1, '', 0, 0, '', 0, 0, 0, '', 0),
    (42, 'Panamá Oeste', 'Quesos Mili (Capira)', 8.74, -79.89, 'Instalado', 'PN', 5, 0, 0, 1, 2, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (43, 'Panamá Oeste', 'Loma Cová (Arraiján)', 8.9431, -79.5356, 'Instalado', 'PN', 8, 0, 1, 1, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (44, 'Panamá Oeste', 'Puente de Arraiján', 8.9278, -79.5242, 'Instalado', 'PN', 8, 0, 1, 1, 1, 0, '', 0, 0, 0, '', 0, 1, '', 0, 0, 0, '', 0),
    (45, 'Panamá Oeste', 'Burunga', 8.9656, -79.6856, 'Instalado', 'PN', 8, 0, 1, 1, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (46, 'Panamá Oeste', 'Chame (Entrada principal)', 8.5806, -79.8858, 'Instalado', 'PN', 5, 0, 0, 1, 1, 60, '', 0, 0, 0, '', 0, 54, '', 0, 0, 0, '', 0),
    (47, 'Panamá Oeste', 'Coronado', 8.5486, -79.8894, 'Instalado', 'PN', 5, 0, 0, 1, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (48, 'Panamá Oeste', 'Capira (Pueblo)', 8.63, -79.92, 'Instalado', 'PN', 7, 0, 0, 0, 0, 16, '', 0, 1, 0, '', 0, 21, '', 0, 4, 0, '', 0),
    (49, 'Panamá Oeste', 'Los Uveros (Acceso a Río Indio)', 8.625, -79.925, '', 'PN', 0, 0, 0, 0, 0, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (50, 'Panamá', 'Vía Transístmica (Universidad de Panamá / UTP)', 9.0, -79.53, 'Instalado', 'PN', 6, 2, 1, 1, 2, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (51, 'Panamá', 'Tumba Muerto (Frente a la USMA / UTP)', 9.02, -79.51, 'Instalado', 'PN', 6, 0, 1, 1, 2, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (52, 'Panamá', 'Milla 8 (San Miguelito)', 9.05, -79.48, 'Instalado', 'PN', 4, 2, 0, 1, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (53, 'Panamá', 'Villa Lucre (Vía Domingo Díaz)', 9.03, -79.45, 'Instalado', 'PN', 4, 2, 0, 1, 1, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (54, 'Panamá', 'Pacora (Puente sobre el Río Pacora)', 9.0833, -79.29, 'Instalado', 'PN', 5, 0, 0, 1, 1, 73, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (55, 'Panamá', 'Chepo (Entrada principal)', 9.1667, -79.1, 'Instalado', 'SENAFRONT', 8, 1, 0, 0, 0, 84, '', 0, 4, 0, '', 0, 22, '', 0, 3, 0, '', 0),
    (56, 'Panamá', 'Tanara', 9.14, -79.13, 'Instalado', 'SENAFRONT', 8, 2, 0, 0, 0, 74, '', 0, 2, 0, '', 0, 17, 'Persona solicitada', 1, 0, 0, '', 0),
    (57, 'Panamá', 'Corredor Norte (Entradas/Salidas clave)', 9.04, -79.46, '', 'PN', 0, 0, 0, 0, 0, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (58, 'Panamá', 'Corredor Sur (Entrada Llano Bonito)', 9.02, -79.43, 'Instalado', 'PN', 8, 0, 0, 0, 1, 151, 'Persona solicitada', 1, 1, 1, '', 0, 115, '', 0, 1, 0, '', 0),
    (59, 'Panamá', 'Calidonia (Cerca de la Asamblea Nacional)', 8.9751, -79.5319, 'Instalado', 'PN', 5, 0, 0, 0, 0, 0, '', 0, 0, 0, '', 0, 0, '', 0, 0, 0, '', 0),
    (60, 'Panamá', '24 de Diciembre', 9.11, -79.34, 'Instalado', 'PN', 5, 0, 0, 1, 1, 134, '', 0, 0, 0, '', 0, 136, '', 0, 1, 0, '', 0),
    (61, 'Darién', 'Agua Fría (Darién - Punto de control)', 8.15, -77.69, 'Instalado', 'SENAFRONT', 8, 1, 0, 0, 0, 2, '', 0, 1, 0, '', 0, 1, '', 0, 0, 0, '', 0),
    (62, 'Darién', 'Metetí', None, None, 'Instalado', 'SENAFRONT', 8, 0, 0, 0, 0, 3, '', 0, 3, 0, '', 0, 9, '', 0, 0, 0, '', 0),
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
        "7. [11:49] SENAN - Aeropuerto E. Malek: 1,165 verificaciones, 4 infracciones y 1 motocicleta remolcada en grúa (placa MH-6174, Grúa 48 Horas)."
    ),
    "H+12": (
        "• Frontera Paso Canoas - Sector Bugaba (SENAFRONT, 12:53 p. m.): Oficio de Conducción N.° 938 (Contrabando, Aduanas) a Edward S. Caballero González (4-800-1327); 2 boletas (#70 y #14).\n"
        "• Puente sobre el Río San Pablo (PN, 2:48 p. m.): Oficio de Conducción N.° 1111 (Pensión Alimenticia, Juzgado Municipal Mixto de Chame) a Rigoberto Madure Navarro (9-186-137); 2 boletas por desacato (#240).\n"
        "• Vigui - Límite comarcal (PN, 2:58 p. m.): Oficio de Conducción N.° 872 (Propiedad Intelectual, Juzgado 1.° Liquidador) a Zhixiong Pan (E-8-92325, chino); 282 verificaciones y 4 infracciones.\n"
        "• Tanara (SENAFRONT, 3:08 p. m.): Oficio de Conducción N.° 12573 (Juzgado de Cumplimiento 1.er Circuito) a José Alberto Opua Cárdenas (5-715-2347).\n"
        "• Aeropuerto Enrique Malek (SENAN, 12:05 p. m.): Vehículo Hyundai Elantra (AB2459) removido en grúa (Grúa Julio Gato) por conducir sin licencia.\n"
        "• Atalaya - Entrada (PN): Mayor volumen del corte H+12 con 401 verificaciones y 4 boletas por desacato (#240).\n"
        "• Río Hato (SENAN): Incremento neto de 712 verificaciones en el corte de la tarde (con ajuste operacional +1 conductor/vehículo)."
    ),
    "H+18": "",
    "H+24": "",
}

PV_INICIAL = pd.DataFrame(
    [
        {"Corte": "H+6", "PN_Pers": 1366, "PN_Veh": 1004, "SENAN_Pers": 1547, "SENAN_Veh": 1242, "SNF_Pers": 565, "SNF_Veh": 450},
        {"Corte": "H+12", "PN_Pers": 1008, "PN_Veh": 771, "SENAN_Pers": 369, "SENAN_Veh": 366, "SNF_Pers": 75, "SNF_Veh": 3},
        {"Corte": "H+18", "PN_Pers": 0, "PN_Veh": 0, "SENAN_Pers": 0, "SENAN_Veh": 0, "SNF_Pers": 0, "SNF_Veh": 0},
        {"Corte": "H+24", "PN_Pers": 0, "PN_Veh": 0, "SENAN_Pers": 0, "SENAN_Veh": 0, "SNF_Pers": 0, "SNF_Veh": 0},
    ]
)

# Mapeo oficial de código BO-XX del chat al N.º exacto de Resultados por punto
BO_TO_N = {
    "BO-1": 1, "BO-2": 2, "BO-3": 3, "BO-4": 5, "BO-5": 4, "BO-6": 6,
    "BO-7": 7, "BO-8": 8, "BO-9": 9, "BO-10": 10, "BO-11": 11, "BO-12": 12,
    "BO-13": 13, "BO-14": 14, "BO-15": 15, "BO-16": 16, "BO-17": 17, "BO-18": 18,
    "BO-19": 19, "BO-20": 20, "BO-21": 21, "BO-22": 22, "BO-23": 23, "BO-24": 24,
    "BO-25": 25, "BO-26": 26, "BO-27": 27, "BO-28": 28, "BO-29": 29, "BO-30": 30,
    "BO-35": 37, "BO-38": 40, "BO-39": 41, "BO-42": 44, "BO-44": 46, "BO-46": 48,
    "BO-51": 53, "BO-52": 54, "BO-53": 55, "BO-54": 56, "BO-56": 58,
    "BO-58": 60, "BO-59": 61, "BO-60": 62, "BO-61": 63, "BO-62": 32, "BO-63": 31,
}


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
# PARSER MEJORADO DE PDF / WORD / CHAT (CON 4 REGLAS CORREGIDAS)
# ==============================================================================
def extraer_texto_archivo(uploaded_file) -> str:
    nombre = uploaded_file.name.lower()
    if nombre.endswith(".pdf"):
        if pypdf is None:
            raise RuntimeError("Falta instalar 'pypdf' en requirements.txt")
        reader = pypdf.PdfReader(uploaded_file)
        return "\n".join((p.extract_text() or "") for p in reader.pages)
    if nombre.endswith(".docx"):
        if docx is None:
            raise RuntimeError("Falta instalar 'python-docx' en requirements.txt")
        doc = docx.Document(uploaded_file)
        return "\n".join(p.text for p in doc.paragraphs)
    return uploaded_file.read().decode("utf-8", errors="replace")


def ts_a_minutos(ts: str) -> int:
    m = re.search(r"(\d{1,2}):(\d{2})(?::\d{2})?\s*([ap])\.?\s*m", ts, re.I)
    if not m:
        return -1
    hh, mm, ap = int(m.group(1)), int(m.group(2)), m.group(3).lower()
    if ap == "p" and hh != 12:
        hh += 12
    if ap == "a" and hh == 12:
        hh = 0
    return hh * 60 + mm


def normalizar_firma(bo_code: str, body: str) -> str:
    clean = re.sub(r"[^a-z0-9]", "", body.lower())
    # Usar ventana central para evitar diferencias menores de encabezado/hora
    return f"{bo_code}:{clean[:110]}:{clean[-60:]}"


def extraer_mensajes_pdf_o_chat(texto: str):
    """Extrae mensajes tanto del chat principal como de la sección de alertas ('Tomar foto') sin perder reportes exclusivos."""
    chat_part = texto
    alerts_part = ""
    if "Tomar foto" in texto:
        parts = texto.split("Tomar foto", 1)
        chat_part = parts[0]
        alerts_part = parts[1]

    mensajes = []

    # 1. Bloque de chat principal (timestamps tipo 12/04/26, 1:24 p. m.)
    ts_chat = re.compile(r"(\d{1,2}/\d{1,2}/\d{2,4},\s*\d{1,2}:\d{2}\s*[ap]\.\s*m\.)")
    tokens = ts_chat.split(chat_part)
    if len(tokens) > 2:
        for i in range(0, len(tokens) - 1, 2):
            body = re.sub(r"\s+", " ", tokens[i]).strip()
            ts = tokens[i + 1].strip()
            if len(body) >= 35:
                mensajes.append(("CHAT", ts, ts_a_minutos(ts), body))
    else:
        for p in re.split(r"(?=BO-\d+)", chat_part):
            body = re.sub(r"\s+", " ", p).strip()
            if len(body) >= 35:
                mensajes.append(("CHAT", "Sin hora", -1, body))

    # 2. Bloque de alertas filtradas (después de 'Tomar foto': BO-XX ... ESTAMENTO 12/04/2026, 1:22:34 p. m.)
    if alerts_part.strip():
        alert_pat = re.compile(
            r"(BO-\d+[^\n]{0,70}\s+(?:POLIC[IÍ]A|SENAFRONT|SENAN)\s+\d{1,2}/\d{1,2}/\d{2,4},\s*\d{1,2}:\d{2}:\d{2}\s*[ap]\.\s*m\.)",
            re.I,
        )
        a_tokens = alert_pat.split(alerts_part)
        for i in range(1, len(a_tokens) - 1, 2):
            hdr = re.sub(r"\s+", " ", a_tokens[i]).strip()
            body = re.sub(r"Frase identificada:.*$", "", a_tokens[i + 1], flags=re.I | re.S)
            body = re.sub(r"\s+", " ", body).strip()
            m_ts = re.search(r"(\d{1,2}/\d{1,2}/\d{2,4},\s*\d{1,2}:\d{2}:\d{2}\s*[ap]\.\s*m\.)", hdr, re.I)
            ts = m_ts.group(1) if m_ts else "Alerta"
            if len(body) >= 25:
                mensajes.append(("ALERTA", ts, ts_a_minutos(ts), f"{hdr} {body}"))

    return mensajes


def analizar_texto_chat(
    texto: str,
    df_rp_ref: pd.DataFrame,
    hora_min_str: str = "12:00",
    excluir_resumen_manana: bool = True,
    sumar_conductor_senan: bool = True,
):
    hh_min, mm_min = map(int, hora_min_str.split(":"))
    min_corte = hh_min * 60 + mm_min

    mensajes = extraer_mensajes_pdf_o_chat(texto)
    vistos_firma = set()
    cips_por_bo = {}
    oficios_vistos = set()
    boletas_vistas = set()
    acum = {}
    novedades_detectadas = []
    descartados_hora = 0
    descartados_dup = 0
    ref_map = {int(r["N"]): (r["Punto"], r["Estamento"]) for _, r in df_rp_ref.iterrows()}

    for origen, ts, mins, body in mensajes:
        # Filtro de hora mínima de corte
        if mins >= 0 and mins < min_corte:
            descartados_hora += 1
            continue

        m_bo = re.search(r"BO-(\d+)", body[:150])
        if not m_bo:
            continue
        bo_code = f"BO-{m_bo.group(1)}"
        n_punto = BO_TO_N.get(bo_code)
        if not n_punto:
            continue

        bl = body.lower()

        # Excluir resúmenes tardíos de la mañana (06:00 a 11:00 / 11:30) si está activo el filtro
        if excluir_resumen_manana and min_corte >= 720:
            if re.search(r"06:00\s*(?:hrs?|a|hasta)\s*(?:las\s*)?11:(?:00|30)", bl):
                descartados_hora += 1
                continue
            if re.search(r"041100dic26", bl):
                descartados_hora += 1
                continue

        # Evitar duplicados entre chat y alertas (o reenvíos idénticos)
        firma = normalizar_firma(bo_code, body)
        if firma in vistos_firma:
            descartados_dup += 1
            continue
        vistos_firma.add(firma)

        if n_punto not in acum:
            punto_nom, est_nom = ref_map.get(n_punto, (bo_code, "PN"))
            acum[n_punto] = {
                "N": n_punto,
                "BO": bo_code,
                "Punto": punto_nom,
                "Estamento": est_nom,
                "Personas": 0,
                "Vehiculos": 0,
                "Infracciones": 0,
                "Gruas": 0,
                "Acciones": 0,
            }

        # ------------------------------------------------------------------
        # 1. VERIFICACIONES (ambos órdenes: 'Personas: 50' y '50 Personas')
        # ------------------------------------------------------------------
        pers_encontradas = 0
        # Orden A: etiqueta antes del número
        for pat in [
            r"(?:total de personas verificadas|personas?\s*verificadas?|verificaci[oó]n\s*(?:de\s*)?personas?|verificaci[oó]n\s*pda|personas?)\s*[:\.\-\*\(\)\s]*?(?:aprox\.?\s*)?(\d{1,4})(?!\s*[-/])",
        ]:
            m = re.search(pat, bl)
            if m:
                pers_encontradas = max(pers_encontradas, int(m.group(1)))
        # Orden B: número antes de la etiqueta (ej. '80 Personas', '23 Verificaciones', '60 persona verificado')
        if pers_encontradas == 0:
            m_b = re.search(r"\*?\(?(\d{1,4})\)?\s*(?:personas?\s*(?:verificad\w*)?|verificaciones?\s*(?:por\s*pda)?)\b", bl)
            if m_b:
                pers_encontradas = int(m_b.group(1))

        # Si no hay conteo masivo, revisar si es verificación individual por CIP / Pasaporte
        if pers_encontradas == 0 and any(k in bl for k in ["persona verificada", "ciudadano verificado", "ciudadana verificada", "verificacion por pda", "verificación por pda"]):
            m_id = re.search(r"(?:c\.?\s*i\.?\s*p\.?|pasaporte|c[eé]dula)\*?\s*:?\s*\*?\s*([A-Z0-9\-]{4,16})", body, re.I)
            pid = m_id.group(1).strip().upper() if m_id else f"{ts}_{body[:40]}"
            cips_por_bo.setdefault(n_punto, set())
            if pid not in cips_por_bo[n_punto]:
                cips_por_bo[n_punto].add(pid)
                pers_encontradas = 1
            else:
                descartados_dup += 1
                continue

        acum[n_punto]["Personas"] += pers_encontradas

        # Vehículos, taxis, motos y buses (ambos órdenes)
        veh_sum = 0
        for etiqueta in [
            r"(?:total de veh[ií]culos verificados|veh[ií]culos?\s*(?:particulares|verificados|nacionales|tipo\s*bus)?|verificaci[oó]n\s*(?:de\s*)?veh[ií]culos?)",
            r"(?:veh[ií]culos?\s*tipo\s*)?taxis?",
            r"(?:total de motos verificadas|motos?|motocicletas?)",
            r"(?:verificaci[oó]n\s*de\s*)?buses?",
        ]:
            # Orden A: etiqueta -> número (soporta 'Aprox. 700', '----45', ': *22*')
            m_a = re.search(rf"{etiqueta}\s*[:\.\-\*\(\)\s]*?(?:aprox\.?\s*)?(\d{{1,4}})(?!\s*[-/])", bl)
            if m_a:
                veh_sum += int(m_a.group(1))
            else:
                # Orden B: número -> etiqueta (ej. '55 Vehículos', '08 Taxi', '02 Moto')
                m_b = re.search(rf"\*?\(?(\d{{1,4}})\)?\s*{etiqueta}\b", bl)
                if m_b:
                    veh_sum += int(m_b.group(1))

        acum[n_punto]["Vehiculos"] += veh_sum

        # ------------------------------------------------------------------
        # 2. INFRACCIONES / BOLETAS (sin el bug del '00' en horarios)
        # ------------------------------------------------------------------
        m_inf_zero = re.search(r"(?:infracciones?\s*(?:de\s*tr[aá]nsito)?\s*[:\.\-\*]*\s*0+\b|\b0+\s*infracciones?)", bl)
        if not m_inf_zero:
            m_inf_num = re.search(r"(?:infracciones?\s*(?:de\s*tr[aá]nsito)?|veh[ií]culos?\s*sancionados?)\s*[:\.\-\*\(]*\s*(\d{1,2})\b", bl)
            if not m_inf_num:
                m_inf_num = re.search(r"\*?\(?(\d{1,2})\)?\s*infracci[oó]n(?:es)?\s*(?:de\s*tr[aá]nsito)?\b", bl)
            if m_inf_num:
                cant_inf = int(m_inf_num.group(1))
                if cant_inf > 0:
                    acum[n_punto]["Infracciones"] += cant_inf
            elif any(k in bl for k in ["boleta", "infracción de tránsito", "infraccion de transito", "infracción n", "infraccion n", "sancionado", "sanción de tránsito"]):
                # Deduplicar por número de boleta o cédula si aparece repetida en alertas
                m_bol = re.search(r"(?:boleta\s*#?\s*|infracci[oó]n\s*n[°º\.]*\s*)(\d+)", bl)
                m_ced = re.search(r"(?:c\.?i\.?p\.?|c[eé]dula)\s*:?\s*([A-Z0-9\-]{4,16})", body, re.I)
                key_bol = (n_punto, m_bol.group(1) if m_bol else "", m_ced.group(1) if m_ced else ts)
                if key_bol not in boletas_vistas:
                    boletas_vistas.add(key_bol)
                    acum[n_punto]["Infracciones"] += 1

        # ------------------------------------------------------------------
        # 3. GRÚAS / REMOLCADOS
        # ------------------------------------------------------------------
        if any(k in bl for k in ["grúa", "grua", "remolque de veh", "vehículo remolcado", "removido en gr"]):
            acum[n_punto]["Gruas"] += 1
            novedades_detectadas.append(f"• [{ts}] {acum[n_punto]['Estamento']} - {acum[n_punto]['Punto']}: Vehículo removido en grúa.")

        # ------------------------------------------------------------------
        # 4. OFICIOS DE CAPTURA / CONDUCCIÓN (deduplicados por número/cédula)
        # ------------------------------------------------------------------
        if any(k in bl for k in ["oficio de captura", "oficio de conducci", "caso judicial pendiente"]) and not re.search(r"00\s*oficio", bl):
            m_of = re.search(r"oficio\s*(?:n\.?[°º]?|#)?\s*:?\s*(\d{2,6})", bl)
            m_ced = re.search(r"(?:c\.?i\.?p\.?|c[eé]dula)\s*:?\s*([A-Z0-9\-]{4,16})", body, re.I)
            key_of = (n_punto, m_of.group(1) if m_of else (m_ced.group(1) if m_ced else ts))
            if key_of not in oficios_vistos:
                oficios_vistos.add(key_of)
                acum[n_punto]["Acciones"] += 1
                novedades_detectadas.append(f"• [{ts}] {acum[n_punto]['Estamento']} - {acum[n_punto]['Punto']}: Oficio judicial detectado.")

    df_res = pd.DataFrame(list(acum.values()))
    if not df_res.empty:
        # Regla operacional opcional: en SENAN sumar 1 conductor por cada vehículo verificado
        if sumar_conductor_senan:
            mask_sn = df_res["Estamento"] == "SENAN"
            df_res.loc[mask_sn, "Personas"] = df_res.loc[mask_sn, "Personas"] + df_res.loc[mask_sn, "Vehiculos"]
        df_res["Total_Verif"] = df_res["Personas"] + df_res["Vehiculos"]
        df_res = df_res.sort_values("N")

    stats = {"descartados_hora": descartados_hora, "descartados_dup": descartados_dup, "total_bloques": len(mensajes)}
    return df_res, novedades_detectadas, stats


# ==============================================================================
# ENCABEZADO Y SELECTORES
# ==============================================================================
col_hdr, col_rst = st.columns([6, 1])
with col_hdr:
    st.markdown(
        """
        <div class="header-box">
            <div class="header-title">🛡️ OPERACIÓN VÉRTICE 2 — TABLERO EJECUTIVO C.O.N.</div>
            <div class="header-sub">Centro de Operación Nacional · Modo Autónomo con Carga Inteligente de PDF, Word y Chat</div>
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

tab_tablero, tab_cargar, tab_puntos, tab_cuadro, tab_novedades = st.tabs(
    [
        "📊 Tablero Ejecutivo",
        "📥 Cargar PDF / Word / Chat",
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
            if not df_acc_t.empty:
                st.dataframe(df_acc_t, use_container_width=True, hide_index=True)
            else:
                st.caption("Sin registros en este filtro.")
            st.markdown("</div>", unsafe_allow_html=True)
        with c_t2:
            st.markdown('<div class="section-panel"><div class="panel-title">Incidentes por Tipo</div>', unsafe_allow_html=True)
            df_inc_t = agrupar_tipos(df_rp_f, corte_sel, "Incidente")
            if not df_inc_t.empty:
                st.dataframe(df_inc_t, use_container_width=True, hide_index=True)
            else:
                st.caption("Sin registros en este filtro.")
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
        map_kwargs = dict(
            lat="Latitud", lon="Longitud", color="Estamento", size="Verif_Size", size_max=22,
            hover_name="Punto",
            hover_data={"Provincia": True, "Condicion": True, "Total_Personal": True, f"{pref}_Verif": True, f"{pref}_Infracciones": True, f"{pref}_Gruas": True, "Latitud": False, "Longitud": False, "Verif_Size": False},
            color_discrete_map={"PN": "#3B82F6", "SENAN": "#00D4FF", "SENAFRONT": "#10B981"},
            zoom=6.4, center={"lat": 8.65, "lon": -80.1}, height=420,
        )
        if hasattr(px, "scatter_map"):
            fig_map = px.scatter_map(df_map, map_style="carto-darkmatter", **map_kwargs)
        else:
            fig_map = px.scatter_mapbox(df_map, mapbox_style="carto-darkmatter", **map_kwargs)
        fig_map.update_layout(margin=dict(l=0, r=0, t=0, b=0), paper_bgcolor="rgba(0,0,0,0)", font=dict(color="#E2E8F0"), uirevision="mapa_vertice_fijo")
        st.plotly_chart(fig_map, use_container_width=True)
    st.markdown("</div>", unsafe_allow_html=True)

# ------------------------------------------------------------------------------
# TAB 2: CARGAR PDF / WORD / CHAT (CON SELECTOR DE HORA Y 4 REGLAS CORREGIDAS)
# ------------------------------------------------------------------------------
with tab_cargar:
    st.subheader("📥 Cargar Reportes desde PDF, Word (.docx) o Chat Pegado")
    c_in1, c_in2, c_in3 = st.columns([1, 1, 1.2])
    with c_in1:
        corte_dest = st.selectbox("Corte destino:", ["H+6", "H+12", "H+18", "H+24"], index=1)
    with c_in2:
        hora_min_sel = st.selectbox(
            "Hora mínima a procesar (24h):",
            ["00:00", "06:00", "12:00", "13:32", "15:33", "18:00"],
            index=2,
            help="Descarta automáticamente mensajes anteriores a esta hora para no duplicar cortes previos.",
        )
    with c_in3:
        modo_carga = st.radio("Modo de actualización:", ["Sumar a lo existente", "Reemplazar el corte"], horizontal=True)

    c_opt1, c_opt2 = st.columns(2)
    with c_opt1:
        chk_res_manana = st.checkbox("Excluir resúmenes tardíos de la mañana (06:00–11:30)", value=True)
    with c_opt2:
        chk_senan_cond = st.checkbox("Aplicar regla SENAN (+1 conductor por cada vehículo)", value=True)

    archivo_subido = st.file_uploader("Sube tu archivo de reporte (PDF, Word .docx o TXT)", type=["pdf", "docx", "txt"])
    chat_pegado = st.text_area("O pega aquí directamente los mensajes del chat:", height=160, placeholder="Pega aquí los bloques BO-XX del chat operativo...")

    if st.button("🔍 Analizar y Previsualizar Datos", type="primary"):
        texto_total = ""
        if archivo_subido is not None:
            try:
                texto_total += extraer_texto_archivo(archivo_subido) + "\n"
            except Exception as exc:
                st.error(f"Error al leer el archivo: {exc}")
        if chat_pegado.strip():
            texto_total += chat_pegado.strip()

        if not texto_total.strip():
            st.warning("Sube un archivo (PDF/Word/TXT) o pega texto del chat antes de analizar.")
        else:
            df_det, novs_det, stats_det = analizar_texto_chat(
                texto_total,
                st.session_state.df_rp,
                hora_min_str=hora_min_sel,
                excluir_resumen_manana=chk_res_manana,
                sumar_conductor_senan=chk_senan_cond,
            )
            st.session_state["preview_df"] = df_det
            st.session_state["preview_novs"] = novs_det
            st.session_state["preview_stats"] = stats_det
            st.session_state["preview_corte"] = corte_dest
            st.session_state["preview_modo"] = modo_carga

    if "preview_df" in st.session_state and not st.session_state["preview_df"].empty:
        df_prev = st.session_state["preview_df"]
        st_info = st.session_state.get("preview_stats", {})
        st.success(
            f"Detectados **{len(df_prev)} puntos** · "
            f"**{int(df_prev['Total_Verif'].sum()):,}** verificaciones "
            f"({int(df_prev['Personas'].sum()):,} pers. / {int(df_prev['Vehiculos'].sum()):,} veh.) · "
            f"**{int(df_prev['Infracciones'].sum())}** infracciones · "
            f"**{int(df_prev['Gruas'].sum())}** grúas · "
            f"**{int(df_prev['Acciones'].sum())}** oficios | "
            f"Depurados: {st_info.get('descartados_hora', 0)} por hora, {st_info.get('descartados_dup', 0)} duplicados"
        )
        st.dataframe(df_prev, use_container_width=True, hide_index=True)

        if st.button("✅ Aplicar estos resultados al Tablero", type="primary"):
            c_dst = st.session_state["preview_corte"]
            m_dst = st.session_state["preview_modo"]
            rp_upd = st.session_state.df_rp.copy()
            pv_upd = st.session_state.df_pv.copy()

            if m_dst == "Reemplazar el corte":
                rp_upd[f"{c_dst}_Verif"] = 0
                rp_upd[f"{c_dst}_Infracciones"] = 0
                rp_upd[f"{c_dst}_Gruas"] = 0
                rp_upd[f"{c_dst}_Accion_Cant"] = 0
                pv_upd.loc[pv_upd["Corte"] == c_dst, ["PN_Pers", "PN_Veh", "SENAN_Pers", "SENAN_Veh", "SNF_Pers", "SNF_Veh"]] = 0

            for _, r in df_prev.iterrows():
                idx = rp_upd.index[rp_upd["N"] == r["N"]]
                if len(idx) > 0:
                    rp_upd.loc[idx, f"{c_dst}_Verif"] += int(r["Total_Verif"])
                    rp_upd.loc[idx, f"{c_dst}_Infracciones"] += int(r["Infracciones"])
                    rp_upd.loc[idx, f"{c_dst}_Gruas"] += int(r["Gruas"])
                    if int(r["Acciones"]) > 0:
                        rp_upd.loc[idx, f"{c_dst}_Accion_Tipo"] = "Persona solicitada"
                        rp_upd.loc[idx, f"{c_dst}_Accion_Cant"] += int(r["Acciones"])

            for est_key, col_p, col_v in [
                ("PN", "PN_Pers", "PN_Veh"),
                ("SENAN", "SENAN_Pers", "SENAN_Veh"),
                ("SENAFRONT", "SNF_Pers", "SNF_Veh"),
            ]:
                sub_e = df_prev[df_prev["Estamento"] == est_key]
                pv_upd.loc[pv_upd["Corte"] == c_dst, col_p] += int(sub_e["Personas"].sum())
                pv_upd.loc[pv_upd["Corte"] == c_dst, col_v] += int(sub_e["Vehiculos"].sum())

            if st.session_state.get("preview_novs"):
                prev_txt = st.session_state.nov_dict.get(c_dst, "").strip()
                add_txt = "\n".join(st.session_state["preview_novs"])
                st.session_state.nov_dict[c_dst] = (prev_txt + "\n" + add_txt).strip() if prev_txt else add_txt

            st.session_state.df_rp = rp_upd
            st.session_state.df_pv = pv_upd
            del st.session_state["preview_df"]
            st.success(f"Datos aplicados correctamente al corte {c_dst}.")
            st.rerun()

# ------------------------------------------------------------------------------
# TAB 3: RESULTADOS POR PUNTO (EDITABLE EN VIVO)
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
# TAB 4: CUADRO NACIONAL (EDITABLE EN VIVO)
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
# TAB 5: NOVEDADES Y DESGLOSE PERSONAS / VEHÍCULOS (EDITABLE EN VIVO)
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
