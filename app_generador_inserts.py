"""
GENERADOR DE INSERTs - REQUERIMIENTO DE PERSONAL
Sistema: SISGOE - ONPE
Tabla destino: sisgoe.mae_requerimiento_personal
Uso: streamlit run app_generador_inserts.py
"""

import streamlit as st
import pandas as pd
import openpyxl
import html as html_mod
import unicodedata
from datetime import datetime

st.set_page_config(page_title="Inserts - mae_requerimiento_personal", layout="wide")

# ============================================================
# CSS
# ============================================================
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@400;600&family=Source+Sans+3:wght@400;600;700&display=swap');
    .main { font-family: 'Source Sans 3', sans-serif; }
    .header-box {
        background: linear-gradient(135deg, #eef2f7 0%, #dce4ef 50%, #cdd8ea 100%);
        padding: 1.4rem 2rem; border-radius: 10px; margin-bottom: 1.5rem;
        border-left: 5px solid #3f51b5;
    }
    .header-box h1 { color: #1a237e; font-size: 1.45rem; margin: 0 0 0.3rem 0; }
    .header-box p { color: #455a64; font-size: 0.88rem; margin: 0; }
    .header-box code {
        background: #ffffff88; padding: 1px 6px; border-radius: 4px;
        font-size: 0.82rem; color: #1a237e;
    }
    .stat-card {
        background: #f8f9fa; border: 1px solid #dee2e6; border-radius: 8px;
        padding: 0.7rem; text-align: center;
    }
    .stat-card h3 { margin: 0; font-size: 1.7rem; color: #1a237e; }
    .stat-card p { margin: 0; font-size: 0.78rem; color: #757575; }
    .sql-viewer {
        background: #1e1e1e; color: #d4d4d4;
        font-family: 'JetBrains Mono', monospace; font-size: 0.7rem;
        padding: 1rem; border-radius: 8px;
        max-height: 650px; overflow-y: auto;
        white-space: pre-wrap; word-break: break-all; line-height: 1.5;
    }
    .sql-kw { color: #569cd6; font-weight: bold; }
    .sql-fn { color: #dcdcaa; }
    .sql-cm { color: #6a9955; font-style: italic; }
</style>
""", unsafe_allow_html=True)

# ============================================================
# DATOS PRECARGADOS
# ============================================================

AMBITOS_RAW = """J00001;BAGUA
J00002;BONGARA
J00003;CHACHAPOYAS
J00004;HUARMEY
J00005;HUARAZ
J00006;HUARI
J00007;HUAYLAS
J00008;POMABAMBA
J00009;RECUAY
J00010;SANTA
J00011;ABANCAY
J00012;ANDAHUAYLAS
J00013;GRAU
J00014;AREQUIPA
J00015;CAMANA
J00016;CAYLLOMA
J00017;CERRO COLORADO
J00018;JOSE LUIS BUSTAMANTE Y RIVERO
J00019;CONDESUYOS
J00020;MOLLENDO
J00021;CANGALLO
J00022;HUAMANGA
J00023;HUANTA
J00024;LUCANAS
J00025;PARINACOCHAS
J00026;CAJAMARCA
J00027;CHOTA
J00028;CUTERVO
J00029;JAEN
J00030;SAN PABLO
J00031;CANCHIS
J00032;CUSCO
J00033;ESPINAR
J00034;LA CONVENCION
J00035;QUISPICANCHI
J00036;URUBAMBA
J00037;ANGARAES
J00038;HUANCAVELICA
J00039;HUAYTARA
J00040;TAYACAJA
J00041;HUAMALIES
J00042;HUANUCO
J00043;LEONCIO PRADO
J00044;PUERTO INCA
J00045;YAROWILCA
J00046;CHINCHA
J00047;ICA
J00048;CHANCHAMAYO
J00049;EL TAMBO
J00050;HUANCAYO
J00051;JAUJA
J00052;TARMA
J00053;LA ESPERANZA
J00054;PACASMAYO
J00055;PATAZ
J00056;SANCHEZ CARRION
J00057;TRUJILLO
J00058;VICTOR LARCO HERRERA
J00059;CHICLAYO
J00060;JOSE LEONARDO ORTIZ
J00061;LAMBAYEQUE
J00062;BREÑA
J00063;CAÑETE
J00064;CARABAYLLO
J00065;CHORRILLOS
J00066;HUARAL
J00067;HUAROCHIRI
J00068;HUAURA
J00069;INDEPENDENCIA
J00070;LA MOLINA
J00071;LA VICTORIA
J00072;LIMA CENTRO 2
J00073;LIMA CENTRO 3
J00074;LIMA ESTE 1
J00075;LIMA ESTE 2
J00076;LIMA NORTE 1
J00077;LIMA NORTE 2
J00078;LIMA NORTE 3
J00079;LIMA OESTE 1
J00080;LIMA OESTE 2
J00081;LIMA OESTE 3
J00082;LIMA SUR 1
J00083;LIMA SUR 2
J00084;LOS OLIVOS
J00085;LURIGANCHO
J00086;PUEBLO LIBRE
J00087;SAN BORJA
J00088;SAN JUAN DE LURIGANCHO
J00089;SAN JUAN DE MIRAFLORES
J00090;SAN MARTIN DE PORRES
J00091;SAN MIGUEL
J00092;SANTA ANITA
J00093;VILLA EL SALVADOR
J00094;YAUYOS
J00095;ALTO AMAZONAS
J00096;MARISCAL RAMON CASTILLA
J00097;MAYNAS
J00098;REQUENA
J00099;UCAYALI
J00100;TAMBOPATA
J00101;ILO
J00102;MARISCAL NIETO
J00103;OXAPAMPA
J00104;PASCO
J00105;CASTILLA
J00106;MORROPON
J00107;PAITA
J00108;PIURA
J00109;SULLANA
J00110;AZANGARO
J00111;CHUCUITO
J00112;HUANCANE
J00113;PUNO
J00114;SAN ANTONIO DE PUTINA
J00115;SAN ROMAN
J00116;MARISCAL CACERES
J00117;MOYOBAMBA
J00118;SAN MARTIN
J00119;TACNA
J00120;TUMBES
J00121;BELLAVISTA
J00122;CALLAO
J00123;VENTANILLA
J00124;ATALAYA
J00125;CORONEL PORTILLO
J00126;LIMA CENTRO 1"""

# Catalogo 33 (n_perfil_personal) - lookup via c_columna = 'n_perfil_personal'
CATALOGO_33 = [
    {"n_codigo": 1,  "c_codigo": "CD",      "c_nombre": "Coordinador Distrital"},
    {"n_codigo": 2,  "c_codigo": "CD-CCPP", "c_nombre": "Coordinador Distrital Centro Poblado"},
    {"n_codigo": 3,  "c_codigo": "CAP",     "c_nombre": "Capacitador"},
    {"n_codigo": 4,  "c_codigo": "CLV",     "c_nombre": "Coordinador de LV"},
    {"n_codigo": 5,  "c_codigo": "RLV",     "c_nombre": "Responsable de LV"},
    {"n_codigo": 6,  "c_codigo": "CM",      "c_nombre": "Coordinador Mesa"},
    {"n_codigo": 7,  "c_codigo": "CM-STAE", "c_nombre": "Coordinador STAE"},
    {"n_codigo": 8,  "c_codigo": "RCA",     "c_nombre": "Responsable de CA"},
    {"n_codigo": 9,  "c_codigo": "PT",      "c_nombre": "Punto de Transmision"},
    {"n_codigo": 10, "c_codigo": "",        "c_nombre": "Coordinador Distrital STAE"},
    {"n_codigo": 11, "c_codigo": "",        "c_nombre": "Capacitadores convencionales"},
]

# Mapeo: n_codigo -> columna Excel (1-based)
# n_codigo=3 (Capacitador) -> col 10 (COORDINADOR DE CAPACITACION)
# n_codigo=11 (Capac. convencionales) -> col 33 (CAPACITADORES CONVENCIONAL/S TAE/ CCPP)
# n_codigo=5 (Responsable de LV) -> None (comentado)
CARGO_EXCEL_MAP = {
    1:  {"excel_col": 30, "excel_header": "COORDINADOR DISTRITAL",                      "commented": False},
    2:  {"excel_col": 32, "excel_header": "COORDINADOR DE CENTRO POBLADO",              "commented": False},
    3:  {"excel_col": 10, "excel_header": "COORDINADOR DE CAPACITACION",                "commented": False},
    4:  {"excel_col": 34, "excel_header": "COORDINADOR DE LOCAL DE VOTACION",            "commented": False},
    5:  {"excel_col": None, "excel_header": None,                                         "commented": True},
    6:  {"excel_col": 37, "excel_header": "COORDINADOR DE MESA",                         "commented": False},
    7:  {"excel_col": 38, "excel_header": "COORDINAD OR TECNICO DE MESA STAE",           "commented": False},
    8:  {"excel_col": 35, "excel_header": "RESPONSABLE DE CENTRO DE ACOPIO",             "commented": False},
    9:  {"excel_col": 40, "excel_header": "TECNICO DE TRANSMISION DE LOCAL DE VOTACION", "commented": False},
    10: {"excel_col": 31, "excel_header": "COORDINADOR DISTRITAL STAE",                  "commented": False},
    11: {"excel_col": 33, "excel_header": "CAPACITADORES CONVENCIONAL/S TAE/ CCPP",      "commented": False},
}

ODPE_CORRECTIONS = {
    "JOSE LUIS BUSTAMANTE Y": "JOSE LUIS BUSTAMANTE Y RIVERO",
    "MARISCAL RAMON CASTILL": "MARISCAL RAMON CASTILLA",
}


# ============================================================
# FUNCIONES
# ============================================================

def normalize_text(text):
    if not text:
        return ""
    text = str(text).strip().upper()
    text = " ".join(text.split())
    nfkd = unicodedata.normalize('NFKD', text)
    return "".join(c for c in nfkd if not unicodedata.combining(c))


def load_ambitos():
    ambitos = {}
    for line in AMBITOS_RAW.strip().split("\n"):
        parts = line.strip().split(";")
        if len(parts) == 2:
            ambitos[parts[1].strip()] = parts[0].strip()
    return ambitos


def match_odpe(odpe_name, ambitos_dict):
    name = str(odpe_name).strip()
    if name in ODPE_CORRECTIONS:
        name = ODPE_CORRECTIONS[name]
    if name in ambitos_dict:
        return name, ambitos_dict[name], "exacto"
    norm = normalize_text(name)
    for amb_name, amb_code in ambitos_dict.items():
        if normalize_text(amb_name) == norm:
            return amb_name, amb_code, "normalizado"
    for amb_name, amb_code in ambitos_dict.items():
        if normalize_text(amb_name).startswith(norm) or norm.startswith(normalize_text(amb_name)):
            return amb_name, amb_code, "parcial"
    return None, None, "sin_match"


def read_excel(uploaded_file):
    wb = openpyxl.load_workbook(uploaded_file, read_only=True, data_only=True)
    ws = wb["Table 2"] if "Table 2" in wb.sheetnames else wb[wb.sheetnames[1]]
    headers = {}
    for row in ws.iter_rows(min_row=1, max_row=1, values_only=False):
        for cell in row:
            if cell.value:
                headers[cell.column] = str(cell.value).strip()
    data_rows = []
    for row in ws.iter_rows(min_row=2, values_only=False):
        nro = row[0].value
        odpe = row[1].value
        if odpe is None:
            continue
        odpe_str = str(odpe).strip()
        if odpe_str.isdigit() or odpe_str == "":
            continue
        row_data = {"nro": nro, "odpe": odpe_str, "cantidades": {}}
        for col_idx in range(3, len(row) + 1):
            if col_idx - 1 < len(row):
                val = row[col_idx - 1].value
                if val is not None:
                    try:
                        row_data["cantidades"][col_idx] = int(val)
                    except (ValueError, TypeError):
                        row_data["cantidades"][col_idx] = 0
        data_rows.append(row_data)
    wb.close()
    return data_rows, headers


def generate_sql(acronimo, odpe_data, ambitos, cargo_map, catalogo):
    """
    Genera INSERTs agrupados por cargo, cada cargo con 126 ambitos ordenados por c_codigo.
    Formato fiel al query original con COALESCE y c_columna = 'n_perfil_personal'.
    Solo campos: c_acronimo_proceso, n_configuracion_proceso_electoral, n_ambito,
                 n_locador_cargo, n_cantidad_requerida, c_aud_usuario_creacion
    """
    lines = []
    lines.append("-- ==========================================================================")
    lines.append(f"-- SCRIPT: INSERTs para sisgoe.mae_requerimiento_personal")
    lines.append(f"-- Acronimo: {acronimo}")
    lines.append(f"-- Fecha generacion: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    lines.append(f"-- Total ODPEs: {len(odpe_data)}")
    lines.append("-- ==========================================================================")
    lines.append("")

    # Preparar ODPEs matched y ordenadas por c_codigo
    odpe_matched = []
    for row in odpe_data:
        amb_name, amb_code, mt = match_odpe(row["odpe"], ambitos)
        if amb_name:
            odpe_matched.append({"row": row, "amb_name": amb_name, "amb_code": amb_code})
    odpe_matched.sort(key=lambda x: x["amb_code"])

    total_active = 0
    total_commented = 0

    for cat_item in catalogo:
        n_codigo = cat_item["n_codigo"]
        c_nombre = cat_item["c_nombre"]
        c_codigo_cat = cat_item["c_codigo"]
        mapping = cargo_map[n_codigo]
        excel_col = mapping["excel_col"]
        is_commented = mapping["commented"]

        lines.append("-- --------------------------------------------------")
        if is_commented:
            lines.append(f"-- CARGO {n_codigo}: {c_nombre} (c_codigo: {c_codigo_cat or 'N/A'})")
            lines.append(f"-- [SIN COLUMNA EN EXCEL - PENDIENTE DE DEFINIR]")
        else:
            lines.append(f"-- CARGO {n_codigo}: {c_nombre} (c_codigo: {c_codigo_cat or 'N/A'})")
            lines.append(f"-- Columna Excel: col {excel_col} = {mapping['excel_header']}")
        lines.append("-- --------------------------------------------------")

        for odpe_item in odpe_matched:
            row = odpe_item["row"]
            amb_name = odpe_item["amb_name"]

            cantidad = 0
            if excel_col and excel_col in row["cantidades"]:
                cantidad = row["cantidades"][excel_col]

            insert = (
                f"INSERT INTO sisgoe.mae_requerimiento_personal "
                f"(c_acronimo_proceso, n_configuracion_proceso_electoral, n_ambito, "
                f"n_locador_cargo, n_cantidad_requerida, c_aud_usuario_creacion) "
                f"VALUES ('{acronimo}', "
                f"(SELECT n_configuracion_proceso_electoral_pk "
                f"FROM sisgoe.tab_configuracion_proceso_electoral "
                f"WHERE c_acronimo = '{acronimo}'), "
                f"COALESCE((SELECT n_ambito_electoral_pk "
                f"FROM sisgoe.mae_ambito_electoral "
                f"WHERE c_nombre = '{amb_name}' "
                f"AND n_configuracion_proceso_electoral = "
                f"(SELECT n_configuracion_proceso_electoral_pk "
                f"FROM sisgoe.tab_configuracion_proceso_electoral "
                f"WHERE c_acronimo = '{acronimo}')), "
                f"NULL), "
                f"COALESCE((SELECT n_codigo "
                f"FROM sisgoe.det_catalogo_estructura "
                f"WHERE c_columna = 'n_perfil_personal' "
                f"AND c_nombre = '{c_nombre}'), "
                f"NULL), "
                f"{cantidad}, 'ADMIN');"
            )

            if is_commented:
                lines.append(f"-- {insert}")
                total_commented += 1
            else:
                lines.append(insert)
                total_active += 1

        lines.append("")

    lines.append("-- ==========================================================================")
    lines.append(f"-- RESUMEN: {total_active} INSERTs activos, {total_commented} comentados")
    lines.append("-- ==========================================================================")

    return "\n".join(lines), total_active, total_commented


def colorize_sql(sql_text):
    escaped = html_mod.escape(sql_text)
    result_lines = []
    for line in escaped.split("\n"):
        if line.strip().startswith("--"):
            result_lines.append(f'<span class="sql-cm">{line}</span>')
        else:
            for kw in ["INSERT INTO", "SELECT", "FROM", "WHERE", "AND", "VALUES"]:
                line = line.replace(kw, f'<span class="sql-kw">{kw}</span>')
            for fn in ["COALESCE"]:
                line = line.replace(fn, f'<span class="sql-fn">{fn}</span>')
            result_lines.append(line)
    return "\n".join(result_lines)


# ============================================================
# INTERFAZ
# ============================================================

st.markdown("""
<div class="header-box">
    <h1>Generador de INSERTs &mdash; Requerimiento de Personal</h1>
    <p>Sistema SISGOE &middot; Tabla: <code>sisgoe.mae_requerimiento_personal</code> &middot;
    Lookup cargo: <code>c_columna = 'n_perfil_personal'</code></p>
</div>
""", unsafe_allow_html=True)

ambitos = load_ambitos()

col_a, col_b = st.columns([1, 2])
with col_a:
    acronimo = st.text_input("Acronimo del proceso electoral", placeholder="Ej: EG2026")
with col_b:
    uploaded_file = st.file_uploader("Sube el Excel de Requerimiento de Locadores", type=["xlsx"])

if not uploaded_file or not acronimo:
    st.info("Ingresa el acronimo y sube el Excel para comenzar.")
    st.stop()

try:
    odpe_data, excel_headers = read_excel(uploaded_file)
except Exception as e:
    st.error(f"Error leyendo el Excel: {e}")
    st.stop()

# ============================================================
# SECCION 1: MATCH AMBITOS
# ============================================================
st.markdown("---")
st.subheader("Match de Ambitos Electorales (ODPEs)")

match_results = []
for row in odpe_data:
    amb_name, amb_code, match_type = match_odpe(row["odpe"], ambitos)
    match_results.append({
        "c_codigo [BD: sisgoe.mae_ambito_electoral]": amb_code or "-",
        "c_nombre [BD: sisgoe.mae_ambito_electoral]": amb_name or "SIN MATCH",
        "N [Excel: Hoja Table 2]": row["nro"],
        "ODPE [Excel: Hoja Table 2]": row["odpe"],
        "Tipo match": match_type
    })

match_results.sort(key=lambda x: x["c_codigo [BD: sisgoe.mae_ambito_electoral]"])
df_match = pd.DataFrame(match_results)

def color_match(val):
    if val == "exacto":
        return "background-color: #d4edda; color: #155724;"
    elif val in ("normalizado", "parcial"):
        return "background-color: #fff3cd; color: #856404;"
    elif val == "sin_match":
        return "background-color: #f8d7da; color: #721c24;"
    return ""

styled_df = df_match.style.applymap(color_match, subset=["Tipo match"])
st.dataframe(styled_df, use_container_width=True, height=400)

n_exacto = sum(1 for r in match_results if r["Tipo match"] == "exacto")
n_corregido = sum(1 for r in match_results if r["Tipo match"] in ("normalizado", "parcial"))
n_sin_match = sum(1 for r in match_results if r["Tipo match"] == "sin_match")

c1, c2, c3, c4 = st.columns(4)
with c1:
    st.markdown(f'<div class="stat-card"><h3>{len(odpe_data)}</h3><p>ODPEs en Excel</p></div>', unsafe_allow_html=True)
with c2:
    st.markdown(f'<div class="stat-card"><h3 style="color:#2e7d32">{n_exacto}</h3><p>Match exacto</p></div>', unsafe_allow_html=True)
with c3:
    st.markdown(f'<div class="stat-card"><h3 style="color:#e65100">{n_corregido}</h3><p>Corregidos</p></div>', unsafe_allow_html=True)
with c4:
    st.markdown(f'<div class="stat-card"><h3 style="color:#c62828">{n_sin_match}</h3><p>Sin match</p></div>', unsafe_allow_html=True)


# ============================================================
# SECCION 2: MATCH CARGOS
# ============================================================
st.markdown("---")
st.subheader("Match de Cargos (Catalogo 33 vs Columnas Excel)")

cargo_rows = []
for cat_item in CATALOGO_33:
    n_codigo = cat_item["n_codigo"]
    mapping = CARGO_EXCEL_MAP[n_codigo]
    if mapping["commented"]:
        estado = "COMENTADO (sin columna Excel)"
        excel_info = "---"
        col_num = "---"
    else:
        estado = "OK"
        excel_info = mapping["excel_header"]
        col_num = mapping["excel_col"]
    cargo_rows.append({
        "n_codigo": cat_item["n_codigo"],
        "c_codigo [Catalogo 33]": cat_item["c_codigo"] or "---",
        "c_nombre [BD: sisgoe.det_catalogo_estructura]": cat_item["c_nombre"],
        "Col": col_num,
        "Header [Excel: Hoja Table 2]": excel_info,
        "Estado": estado
    })

df_cargo = pd.DataFrame(cargo_rows)

def color_estado(val):
    if val == "OK":
        return "background-color: #d4edda; color: #155724;"
    elif "COMENTADO" in str(val):
        return "background-color: #e8daef; color: #6c3483;"
    return ""

styled_cargo = df_cargo.style.applymap(color_estado, subset=["Estado"])
st.dataframe(styled_cargo, use_container_width=True, height=430)


# ============================================================
# SECCION 3: GENERAR Y DESCARGAR
# ============================================================
st.markdown("---")
st.subheader("Generacion del Script SQL")

n_cargos_activos = sum(1 for c in CARGO_EXCEL_MAP.values() if not c["commented"])
n_odpes_validos = len(odpe_data) - n_sin_match

st.markdown(
    f"**Estimacion:** {n_odpes_validos} ODPEs x {n_cargos_activos} cargos activos = "
    f"**{n_odpes_validos * n_cargos_activos} INSERTs activos** + "
    f"{n_odpes_validos} comentados (Responsable de LV)"
)

generate_btn = st.button("Crear Script y Descargar", type="primary")

if generate_btn:
    with st.spinner("Generando..."):
        sql_content, total_active, total_commented = generate_sql(
            acronimo, odpe_data, ambitos, CARGO_EXCEL_MAP, CATALOGO_33
        )

    st.success(f"Script generado: {total_active} INSERTs activos, {total_commented} comentados.")

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"inserts_req_personal_{acronimo}_{timestamp}.sql"

    st.download_button(
        label=f"Descargar {filename}",
        data=sql_content.encode("utf-8"),
        file_name=filename,
        mime="text/plain",
        type="primary"
    )

    colored = colorize_sql(sql_content)
    st.markdown(f'<div class="sql-viewer">{colored}</div>', unsafe_allow_html=True)

    st.session_state["sql_generated"] = sql_content
    st.session_state["sql_filename"] = filename

elif "sql_generated" in st.session_state:
    st.download_button(
        label=f"Descargar {st.session_state['sql_filename']}",
        data=st.session_state["sql_generated"].encode("utf-8"),
        file_name=st.session_state["sql_filename"],
        mime="text/plain"
    )
    colored = colorize_sql(st.session_state["sql_generated"])
    st.markdown(f'<div class="sql-viewer">{colored}</div>', unsafe_allow_html=True)