import streamlit as st
import pandas as pd
from datetime import datetime, date
import io
import gspread
from google.oauth2.service_account import Credentials

# Configuración de página optimizada para celular
st.set_page_config(
    page_title="Gestión Estética",
    page_icon="💅",
    layout="centered",
    initial_sidebar_state="collapsed"
)

# Estilos CSS para botones grandes, tarjetas con colores de estado y vista móvil limpia
st.markdown("""
<style>
    .block-container {
        padding-top: 1.2rem;
        padding-bottom: 3rem;
        max-width: 650px;
    }
    .stButton > button {
        width: 100%;
        border-radius: 10px;
        height: 2.8rem;
        font-weight: 600;
    }
    .kpi-card {
        background-color: #F9F5F7;
        border: 1px solid #D8C8D2;
        border-radius: 12px;
        padding: 12px;
        text-align: center;
        margin-bottom: 8px;
    }
    .kpi-label {
        font-size: 0.78rem;
        font-weight: 700;
        color: #7B506F;
        text-transform: uppercase;
    }
    .kpi-value {
        font-size: 1.45rem;
        font-weight: 800;
        color: #4A2C40;
    }
    .badge-finalizado {
        background-color: #D4EDDA;
        color: #155724;
        padding: 3px 10px;
        border-radius: 12px;
        font-weight: 700;
        font-size: 0.82rem;
    }
    .badge-reservado {
        background-color: #FFF3CD;
        color: #856404;
        padding: 3px 10px;
        border-radius: 12px;
        font-weight: 700;
        font-size: 0.82rem;
    }
    .badge-cancelado {
        background-color: #F8D7DA;
        color: #721C24;
        padding: 3px 10px;
        border-radius: 12px;
        font-weight: 700;
        font-size: 0.82rem;
    }
</style>
""", unsafe_allow_html=True)

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

SERVICIOS_INICIALES = [
    [1, "Esmaltado Semipermanente Manos", "Manos", 15000.0],
    [2, "Kapping Gel", "Manos", 18000.0],
    [3, "Uñas Esculpidas (Soft Gel / Acrílico)", "Manos", 24000.0],
    [4, "Service / Mantenimiento Esculpidas", "Manos", 19000.0],
    [5, "Retiro de Semipermanente / Kapping", "Manos", 7000.0],
    [6, "Belleza de Pies Tradicional", "Pies", 14000.0],
    [7, "Belleza de Pies + Semipermanente", "Pies", 20000.0],
    [8, "Combo Manos + Pies Semipermanente", "Combos", 32000.0],
    [9, "Lifting de Pestañas + Tinte", "Pestañas", 22000.0],
    [10, "Extensiones de Pestañas Clásicas", "Pestañas", 28000.0],
    [11, "Extensiones Volumen Ruso / Tecnológico", "Pestañas", 34000.0],
    [12, "Perfilado y Laminado de Cejas", "Cejas", 16000.0],
]

TURNOS_HEADERS = [
    "id", "fecha", "hora", "clienta", "profesional",
    "servicio", "monto", "comision_andrea", "neto_duena", "medio_pago", "estado"
]
SERVICIOS_HEADERS = ["id", "nombre", "categoria", "precio"]
CONFIG_HEADERS = ["clave", "valor"]


@st.cache_resource
def get_spreadsheet():
    if "gcp_service_account" not in st.secrets or "sheets" not in st.secrets:
        return None
    sa_info = dict(st.secrets["gcp_service_account"])
    if isinstance(sa_info.get("private_key"), str):
        sa_info["private_key"] = sa_info["private_key"].replace("\\n", "\n")
    creds = Credentials.from_service_account_info(sa_info, scopes=SCOPES)
    client = gspread.authorize(creds)
    sheet_id = st.secrets["sheets"]["spreadsheet_id"]
    return client.open_by_key(sheet_id)


@st.cache_data(ttl=3600, show_spinner=False)
def _get_sheet_ids(sheet_key: str):
    sh = get_spreadsheet()
    if sh is None:
        return {}
    meta = sh.fetch_sheet_metadata()
    return {
        s["properties"]["title"]: s["properties"]["sheetId"]
        for s in meta.get("sheets", [])
    }


def _ensure_ws(sh, title, headers):
    try:
        return sh.worksheet(title)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=title, rows=500, cols=max(10, len(headers) + 2))
        ws.append_row(headers)
        _get_sheet_ids.clear()
        return ws


@st.cache_data(ttl=300, show_spinner=False)
def _leer_tabla_raw(sheet_key: str, ws_title: str):
    sh = get_spreadsheet()
    if sh is None:
        return []
    res = sh.values_get(f"'{ws_title}'!A:Z")
    return res.get("values", [])


@st.cache_data(ttl=3600, show_spinner=False)
def init_sheets(sheet_key: str):
    sh = get_spreadsheet()
    if sh is None:
        return False, "Falta configurar Secrets en Streamlit Cloud (gcp_service_account y sheets.spreadsheet_id)."

    ws_serv = _ensure_ws(sh, "servicios", SERVICIOS_HEADERS)
    _ensure_ws(sh, "turnos", TURNOS_HEADERS)
    ws_cfg = _ensure_ws(sh, "config", CONFIG_HEADERS)

    cfg_vals = sh.values_get("'config'!A:B").get("values", [])
    if len(cfg_vals) <= 1:
        ws_cfg.append_row(["porcentaje_andrea", 0.40])

    serv_vals = sh.values_get("'servicios'!A:D").get("values", [])
    if len(serv_vals) <= 1:
        ws_serv.append_rows(SERVICIOS_INICIALES, value_input_option="USER_ENTERED")

    return True, None


def _sheet_key():
    try:
        return str(st.secrets["sheets"]["spreadsheet_id"])
    except Exception:
        return ""


def _rows_to_records(values, headers):
    if not values or len(values) < 2:
        return []
    records = []
    for row in values[1:]:
        padded = row + [""] * (len(headers) - len(row))
        records.append(dict(zip(headers, padded[:len(headers)])))
    return records


def load_servicios():
    if "cache_servicios" not in st.session_state:
        vals = _leer_tabla_raw(_sheet_key(), "servicios")
        st.session_state["cache_servicios"] = _rows_to_records(vals, SERVICIOS_HEADERS)
    records = st.session_state["cache_servicios"]
    if not records:
        return pd.DataFrame(columns=SERVICIOS_HEADERS)
    df = pd.DataFrame(records)
    df["id"] = pd.to_numeric(df["id"], errors="coerce").fillna(0).astype(int)
    df["precio"] = pd.to_numeric(df["precio"], errors="coerce").fillna(0.0).astype(float)
    df["nombre"] = df["nombre"].astype(str).str.strip()
    df["categoria"] = df["categoria"].astype(str).str.strip()
    return df[df["nombre"] != ""]


def load_turnos():
    if "cache_turnos" not in st.session_state:
        vals = _leer_tabla_raw(_sheet_key(), "turnos")
        st.session_state["cache_turnos"] = _rows_to_records(vals, TURNOS_HEADERS)
    records = st.session_state["cache_turnos"]
    if not records:
        return pd.DataFrame(columns=TURNOS_HEADERS)
    df = pd.DataFrame(records)
    df["id"] = pd.to_numeric(df["id"], errors="coerce").fillna(0).astype(int)
    for col in ["monto", "comision_andrea", "neto_duena"]:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0).astype(float)
    for col in ["fecha", "hora", "clienta", "profesional", "servicio", "medio_pago", "estado"]:
        df[col] = df[col].astype(str).str.strip()
    return df[df["id"] > 0]


def get_porcentaje_andrea():
    if "cache_config" not in st.session_state:
        vals = _leer_tabla_raw(_sheet_key(), "config")
        st.session_state["cache_config"] = _rows_to_records(vals, CONFIG_HEADERS)
    for r in st.session_state["cache_config"]:
        if str(r.get("clave", "")).strip() == "porcentaje_andrea":
            try:
                return float(r.get("valor", 0.40))
            except (TypeError, ValueError):
                return 0.40
    return 0.40


def set_porcentaje_andrea(nuevo_pct_decimal):
    sh = get_spreadsheet()
    vals = sh.values_get("'config'!A:B").get("values", [])
    for idx, r in enumerate(vals[1:], start=2):
        if len(r) >= 1 and str(r[0]).strip() == "porcentaje_andrea":
            sh.values_update(
                f"'config'!B{idx}",
                params={"valueInputOption": "USER_ENTERED"},
                body={"values": [[float(nuevo_pct_decimal)]]}
            )
            st.session_state.pop("cache_config", None)
            _leer_tabla_raw.clear()
            return
    sh.values_append(
        "'config'!A:B",
        params={"valueInputOption": "USER_ENTERED"},
        body={"values": [["porcentaje_andrea", float(nuevo_pct_decimal)]]}
    )
    st.session_state.pop("cache_config", None)
    _leer_tabla_raw.clear()


def insertar_turno(fecha_str, hora_str, clienta, profesional, servicio, monto, comision_andrea, neto_duena, medio_pago, estado):
    sh = get_spreadsheet()
    df = load_turnos()
    next_id = int(df["id"].max()) + 1 if not df.empty else 1
    nueva_fila = [
        next_id, fecha_str, hora_str, clienta, profesional,
        servicio, float(monto), float(comision_andrea), float(neto_duena),
        medio_pago, estado
    ]
    sh.values_append("'turnos'!A:K", params={"valueInputOption": "USER_ENTERED"}, body={"values": [nueva_fila]})
    st.session_state["cache_turnos"].append(dict(zip(TURNOS_HEADERS, nueva_fila)))
    _leer_tabla_raw.clear()


def actualizar_turno_estado(turno_id, nuevo_estado, comision_andrea, neto_duena):
    sh = get_spreadsheet()
    vals = sh.values_get("'turnos'!A:A").get("values", [])
    for idx, r in enumerate(vals[1:], start=2):
        if len(r) >= 1 and str(r[0]).strip() == str(turno_id):
            sh.values_update(
                f"'turnos'!H{idx}:K{idx}",
                params={"valueInputOption": "USER_ENTERED"},
                body={"values": [[float(comision_andrea), float(neto_duena), None, nuevo_estado]]}
            )
            for item in st.session_state.get("cache_turnos", []):
                if str(item.get("id")) == str(turno_id):
                    item["comision_andrea"] = float(comision_andrea)
                    item["neto_duena"] = float(neto_duena)
                    item["estado"] = nuevo_estado
            _leer_tabla_raw.clear()
            return


def borrar_turno(turno_id):
    sh = get_spreadsheet()
    sheet_ids = _get_sheet_ids(_sheet_key())
    turnos_gid = sheet_ids.get("turnos")
    vals = sh.values_get("'turnos'!A:A").get("values", [])
    for idx, r in enumerate(vals[1:], start=2):
        if len(r) >= 1 and str(r[0]).strip() == str(turno_id):
            if turnos_gid is not None:
                sh.batch_update({
                    "requests": [{
                        "deleteDimension": {
                            "range": {
                                "sheetId": turnos_gid,
                                "dimension": "ROWS",
                                "startIndex": idx - 1,
                                "endIndex": idx
                            }
                        }
                    }]
                })
            else:
                sh.worksheet("turnos").delete_rows(idx)
            st.session_state["cache_turnos"] = [
                item for item in st.session_state.get("cache_turnos", [])
                if str(item.get("id")) != str(turno_id)
            ]
            _leer_tabla_raw.clear()
            return


def upsert_servicio(nombre, categoria, precio):
    sh = get_spreadsheet()
    df = load_servicios()
    vals = sh.values_get("'servicios'!A:D").get("values", [])
    nombre_clean = nombre.strip()
    for idx, r in enumerate(vals[1:], start=2):
        if len(r) >= 2 and str(r[1]).strip().lower() == nombre_clean.lower():
            sh.values_update(
                f"'servicios'!C{idx}:D{idx}",
                params={"valueInputOption": "USER_ENTERED"},
                body={"values": [[categoria, float(precio)]]}
            )
            st.session_state.pop("cache_servicios", None)
            _leer_tabla_raw.clear()
            return
    next_id = int(df["id"].max()) + 1 if not df.empty else 1
    sh.values_append(
        "'servicios'!A:D",
        params={"valueInputOption": "USER_ENTERED"},
        body={"values": [[next_id, nombre_clean, categoria, float(precio)]]}
    )
    st.session_state.pop("cache_servicios", None)
    _leer_tabla_raw.clear()


def calcular_reparto(profesional, monto, estado, pct_andrea):
    if estado != "Finalizado":
        return 0.0, 0.0, 0.0
    if profesional == "Andrea":
        andrea = round(monto * pct_andrea, 2)
        duena = round(monto - andrea, 2)
    else:
        andrea = 0.0
        duena = round(monto, 2)
    return monto, andrea, duena


ok_conn, err_msg = init_sheets(_sheet_key())
if not ok_conn:
    st.markdown("### 💅 Gestión de Estética")
    st.warning("Esta versión guarda todo en **Google Sheets** para que no se pierda ningún dato al usarla desde el celular.")
    st.error(err_msg)
    st.markdown("""
    **Pasos rápidos para conectarla:**
1. Creá una planilla en **Google Sheets** y copiá su ID (la parte larga de la URL entre `/d/` y `/edit`).
2. Creá una *Service Account* en **Google Cloud Console**, activá *Google Sheets API* y *Google Drive API*, descargá su archivo JSON y compartí la planilla con el correo `client_email` de ese JSON (como **Editor**).
3. En **Streamlit Cloud** -> *App settings* -> *Secrets*, cargá `[gcp_service_account]` y `[sheets]` con tu `spreadsheet_id`.
    """)
    st.stop()

pct_andrea = get_porcentaje_andrea()

st.markdown("### 💅 Gestión de Estética")
st.caption(f"Comisión Andrea configurada: **{int(pct_andrea*100)}%** | Dueña: **{int((1-pct_andrea)*100)}%** · Guardado en Google Sheets")

tab1, tab2, tab3, tab4 = st.tabs([
    "➕ Cargar",
    "📋 Turnos y Caja",
    "📊 Resumen",
    "⚙️ Servicios"
])

# ==============================================================================
# TAB 1: CARGAR TURNO O COBRO RÁPIDO (SIN TURNO)
# ==============================================================================
with tab1:
    df_serv = load_servicios()

    if df_serv.empty:
        st.warning("Agregá al menos un servicio en la pestaña 'Servicios'.")
    else:
        df_serv = df_serv.sort_values(["categoria", "nombre"])
        st.subheader("Nuevo registro")
        modo = st.radio(
            "Tipo de atención:",
            ["⚡ Cobro rápido (Sin turno / Ya atendida)", "📅 Agendar turno (Reservado)"],
            horizontal=True
        )
        es_cobro_rapido = modo.startswith("⚡")

        col_f, col_h = st.columns(2)
        with col_f:
            fecha_sel = st.date_input("Fecha", value=date.today(), format="DD/MM/YYYY")
        with col_h:
            hora_sel = st.text_input("Hora (opcional)", value="" if es_cobro_rapido else "10:00", placeholder="Ej: 15:30")

        clienta = st.text_input("Nombre de la clienta", placeholder="Ej: Laura (o dejar como Clienta)")
        profesional = st.radio("¿Quién atiende?", ["Dueña", "Andrea"], horizontal=True)

        opciones_serv = dict(zip(df_serv["nombre"], df_serv["precio"]))
        servicio_sel = st.selectbox("Servicio realizado", list(opciones_serv.keys()))
        precio_sugerido = float(opciones_serv[servicio_sel])

        precio_final = st.number_input(
            "Monto ($)",
            min_value=0.0,
            value=precio_sugerido,
            step=500.0
        )

        medio_pago = st.selectbox("Medio de pago", ["Efectivo", "Transferencia", "Mercado Pago"])
        estado_inicial = "Finalizado" if es_cobro_rapido else "Reservado"

        if profesional == "Andrea":
            est_andrea = precio_final * pct_andrea
            st.info(f"Si se finaliza: **${est_andrea:,.0f}** para Andrea ({int(pct_andrea*100)}%) y **${precio_final - est_andrea:,.0f}** para Dueña.")
        else:
            st.info(f"Si se finaliza: **${precio_final:,.0f}** completos para Dueña.")

        if st.button("✅ GUARDAR REGISTRO", type="primary"):
            nombre_cli = clienta.strip() if clienta.strip() else "Clienta"
            monto_calc, andrea_calc, duena_calc = calcular_reparto(
                profesional, precio_final, estado_inicial, pct_andrea
            )
            insertar_turno(
                fecha_sel.strftime("%Y-%m-%d"),
                hora_sel.strip(),
                nombre_cli,
                profesional,
                servicio_sel,
                precio_final,
                andrea_calc,
                duena_calc,
                medio_pago,
                estado_inicial
            )
            st.success(f"Guardado: {nombre_cli} — {servicio_sel} ({estado_inicial})")
            st.rerun()

# ==============================================================================
# TAB 2: LISTADO DE TURNOS Y CAMBIO DE ESTADO CON UN TOQUE
# ==============================================================================
with tab2:
    st.subheader("Movimientos y Turnos")
    filtro_fecha = st.radio("Ver:", ["Hoy", "Todos los días"], horizontal=True)

    df_turnos = load_turnos()
    if not df_turnos.empty:
        if filtro_fecha == "Hoy":
            hoy_str = date.today().strftime("%Y-%m-%d")
            df_turnos = df_turnos[df_turnos["fecha"] == hoy_str].sort_values("id", ascending=False)
        else:
            df_turnos = df_turnos.sort_values(["fecha", "id"], ascending=[False, False])

    if df_turnos.empty:
        st.info("No hay registros cargados para este filtro.")
    else:
        for _, row in df_turnos.iterrows():
            est = row["estado"]
            badge_class = (
                "badge-finalizado" if est == "Finalizado"
                else "badge-reservado" if est == "Reservado"
                else "badge-cancelado"
            )
            try:
                fecha_fmt = datetime.strptime(row["fecha"], "%Y-%m-%d").strftime("%d/%m")
            except ValueError:
                fecha_fmt = row["fecha"]
            hora_txt = f" · {row['hora']}" if row["hora"] else ""

            with st.container(border=True):
                c1, c2 = st.columns([3, 1])
                with c1:
                    st.markdown(f"**{row['clienta']}** ({fecha_fmt}{hora_txt})")
                    st.caption(f"{row['servicio']} | Atiende: **{row['profesional']}** | {row['medio_pago']}")
                with c2:
                    st.markdown(f"<div style='text-align:right'><span class='{badge_class}'>{est}</span></div>", unsafe_allow_html=True)
                    st.markdown(f"<div style='text-align:right; font-weight:700; margin-top:4px;'>${row['monto']:,.0f}</div>", unsafe_allow_html=True)

                if est == "Finalizado" and row["profesional"] == "Andrea":
                    st.caption(f"💜 Andrea ({int(pct_andrea*100)}%): **${row['comision_andrea']:,.0f}** | 💚 Dueña: **${row['neto_duena']:,.0f}**")

                b1, b2, b3 = st.columns(3)
                with b1:
                    if est != "Finalizado":
                        if st.button("✅ Finalizar", key=f"fin_{row['id']}"):
                            _, a_c, d_c = calcular_reparto(row["profesional"], row["monto"], "Finalizado", pct_andrea)
                            actualizar_turno_estado(row["id"], "Finalizado", a_c, d_c)
                            st.rerun()
                with b2:
                    if est != "Cancelado":
                        if st.button("❌ Cancelar", key=f"can_{row['id']}"):
                            actualizar_turno_estado(row["id"], "Cancelado", 0.0, 0.0)
                            st.rerun()
                with b3:
                    if st.button("🗑️ Borrar", key=f"del_{row['id']}"):
                        borrar_turno(row["id"])
                        st.rerun()

# ==============================================================================
# TAB 3: RESUMEN DE CAJA Y DESCARGA DE EXCEL
# ==============================================================================
with tab3:
    st.subheader("Cierre de Caja y Comisiones")
    periodo = st.selectbox("Período a consultar:", ["Hoy", "Mes actual", "Histórico completo"])

    df_all = load_turnos()

    if not df_all.empty:
        if periodo == "Hoy":
            df_filt = df_all[df_all["fecha"] == date.today().strftime("%Y-%m-%d")]
        elif periodo == "Mes actual":
            mes_actual = date.today().strftime("%Y-%m")
            df_filt = df_all[df_all["fecha"].str.startswith(mes_actual)]
        else:
            df_filt = df_all
    else:
        df_filt = df_all

    df_fin = df_filt[df_filt["estado"] == "Finalizado"] if not df_filt.empty else pd.DataFrame()

    tot_cobrado = df_fin["monto"].sum() if not df_fin.empty else 0.0
    tot_andrea = df_fin["comision_andrea"].sum() if not df_fin.empty else 0.0
    tot_duena = df_fin["neto_duena"].sum() if not df_fin.empty else 0.0

    k1, k2, k3 = st.columns(3)
    with k1:
        st.markdown(f"<div class='kpi-card'><div class='kpi-label'>Total Caja</div><div class='kpi-value'>${tot_cobrado:,.0f}</div></div>", unsafe_allow_html=True)
    with k2:
        st.markdown(f"<div class='kpi-card'><div class='kpi-label'>Andrea ({int(pct_andrea*100)}%)</div><div class='kpi-value' style='color:#6B2D5C;'>${tot_andrea:,.0f}</div></div>", unsafe_allow_html=True)
    with k3:
        st.markdown(f"<div class='kpi-card'><div class='kpi-label'>Neto Dueña</div><div class='kpi-value' style='color:#1E6B43;'>${tot_duena:,.0f}</div></div>", unsafe_allow_html=True)

    if not df_fin.empty:
        st.markdown("**Por Medio de Pago (Finalizados)**")
        res_pago = df_fin.groupby("medio_pago", as_index=False)["monto"].sum()
        res_pago.columns = ["Medio de Pago", "Total ($)"]
        st.dataframe(res_pago, hide_index=True, width="stretch")

        st.markdown("**Por Profesional (Finalizados)**")
        res_prof = df_fin.groupby("profesional", as_index=False).agg(
            Servicios=("id", "count"),
            Generado=("monto", "sum"),
            Andrea=("comision_andrea", "sum"),
            Duena=("neto_duena", "sum")
        )
        st.dataframe(res_prof, hide_index=True, width="stretch")

    if not df_filt.empty:
        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
            df_filt.to_excel(writer, index=False, sheet_name="Registros")
        st.download_button(
            label="📥 Descargar reporte en Excel",
            data=buffer.getvalue(),
            file_name=f"Caja_Estetica_{date.today().strftime('%Y-%m-%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

# ==============================================================================
# TAB 4: CONFIGURAR SERVICIOS, PRECIOS Y % DE COMISIÓN
# ==============================================================================
with tab4:
    st.subheader("Porcentaje de Comisión")
    nuevo_pct = st.number_input(
        "Porcentaje para Andrea (%)",
        min_value=0,
        max_value=100,
        value=int(pct_andrea * 100),
        step=5
    )
    if st.button("Guardar porcentaje"):
        set_porcentaje_andrea(nuevo_pct / 100.0)
        st.success(f"Porcentaje actualizado al {nuevo_pct}%.")
        st.rerun()

    st.divider()
    st.subheader("Agregar o actualizar servicio")
    with st.form("form_servicio"):
        nom_s = st.text_input("Nombre del servicio", placeholder="Ej: Soft Gel con diseño")
        cat_s = st.selectbox("Categoría", ["Manos", "Pies", "Pestañas", "Cejas", "Combos"])
        pre_s = st.number_input("Precio ($)", min_value=0.0, value=15000.0, step=500.0)
        if st.form_submit_button("Guardar / Actualizar Precio"):
            if nom_s.strip():
                upsert_servicio(nom_s, cat_s, pre_s)
                st.success(f"Servicio '{nom_s}' guardado a ${pre_s:,.0f}.")
                st.rerun()

    st.markdown("**Lista actual de precios**")
    df_s = load_servicios()
    if not df_s.empty:
        df_s_view = df_s.sort_values(["categoria", "nombre"])[["nombre", "categoria", "precio"]].rename(
            columns={"nombre": "Servicio", "categoria": "Categoría", "precio": "Precio"}
        )
        st.dataframe(df_s_view, hide_index=True, width="stretch")
