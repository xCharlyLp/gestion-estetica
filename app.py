import io
from datetime import date, datetime

import gspread
import pandas as pd
import streamlit as st
from google.oauth2.service_account import Credentials

st.set_page_config(
    page_title="Gestion Estetica",
    page_icon="G",
    layout="centered",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
<style>
    .block-container { padding-top: 1.2rem; padding-bottom: 3rem; max-width: 650px; }
    .stButton > button { width: 100%; border-radius: 10px; height: 2.8rem; font-weight: 600; }
    .kpi-card {
        background-color: #F9F5F7; border: 1px solid #D8C8D2;
        border-radius: 12px; padding: 12px; text-align: center; margin-bottom: 8px;
    }
    .kpi-label { font-size: 0.78rem; font-weight: 700; color: #7B506F; text-transform: uppercase; }
    .kpi-value { font-size: 1.45rem; font-weight: 800; color: #4A2C40; }
    .badge { padding: 3px 10px; border-radius: 12px; font-weight: 700; font-size: 0.82rem; }
    .badge-finalizado { background-color: #D4EDDA; color: #155724; }
    .badge-reservado { background-color: #FFF3CD; color: #856404; }
    .badge-cancelado { background-color: #F8D7DA; color: #721C24; }
</style>
""",
    unsafe_allow_html=True,
)

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

SERVICIOS_INICIALES = [
    [1, "Esmaltado Semipermanente Manos", "Manos", 15000.0],
    [2, "Kapping Gel", "Manos", 18000.0],
    [3, "Unas Esculpidas (Soft Gel / Acrilico)", "Manos", 24000.0],
    [4, "Service / Mantenimiento Esculpidas", "Manos", 19000.0],
    [5, "Retiro de Semipermanente / Kapping", "Manos", 7000.0],
    [6, "Belleza de Pies Tradicional", "Pies", 14000.0],
    [7, "Belleza de Pies + Semipermanente", "Pies", 20000.0],
    [8, "Combo Manos + Pies Semipermanente", "Combos", 32000.0],
    [9, "Lifting de Pestanas + Tinte", "Pestanas", 22000.0],
    [10, "Extensiones de Pestanas Clasicas", "Pestanas", 28000.0],
    [11, "Extensiones Volumen Ruso / Tecnologico", "Pestanas", 34000.0],
    [12, "Perfilado y Laminado de Cejas", "Cejas", 16000.0],
]

TURNOS_HEADERS = [
    "id", "fecha", "hora", "clienta", "profesional",
    "servicio", "monto", "comision_andrea", "neto_duena", "medio_pago", "estado",
]
SERVICIOS_HEADERS = ["id", "nombre", "categoria", "precio"]
CONFIG_HEADERS = ["clave", "valor"]


def _sheet_key():
    try:
        return str(st.secrets["sheets"]["spreadsheet_id"])
    except Exception:
        return ""


@st.cache_resource
def get_spreadsheet():
    if "gcp_service_account" not in st.secrets or "sheets" not in st.secrets:
        return None
    sa_info = dict(st.secrets["gcp_service_account"])
    if isinstance(sa_info.get("private_key"), str):
        sa_info["private_key"] = sa_info["private_key"].replace("\\n", "\n")
    creds = Credentials.from_service_account_info(sa_info, scopes=SCOPES)
    return gspread.authorize(creds).open_by_key(st.secrets["sheets"]["spreadsheet_id"])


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


@st.cache_data(ttl=600, show_spinner=False)
def _leer_tabla_raw(sheet_key: str, ws_title: str):
    sh = get_spreadsheet()
    if sh is None:
        return []
    return sh.values_get(f"'{ws_title}'!A:Z").get("values", [])


@st.cache_data(ttl=3600, show_spinner=False)
def init_sheets(sheet_key: str):
    sh = get_spreadsheet()
    if sh is None:
        return False, "Falta configurar Secrets en Streamlit Cloud (gcp_service_account y sheets.spreadsheet_id)."
    try:
        cfg_vals = sh.values_get("'config'!A:B").get("values", [])
        if len(cfg_vals) <= 1:
            _ensure_ws(sh, "config", CONFIG_HEADERS).append_row(["porcentaje_andrea", 0.40])

        serv_vals = sh.values_get("'servicios'!A:D").get("values", [])
        if len(serv_vals) <= 1:
            _ensure_ws(sh, "servicios", SERVICIOS_HEADERS).append_rows(
                SERVICIOS_INICIALES, value_input_option="USER_ENTERED"
            )
    except gspread.exceptions.WorksheetNotFound:
        _ensure_ws(sh, "servicios", SERVICIOS_HEADERS)
        _ensure_ws(sh, "turnos", TURNOS_HEADERS)
        _ensure_ws(sh, "config", CONFIG_HEADERS)
    except Exception as e:
        return False, f"Error al conectar con Google Sheets: {e}"
    return True, None


def _rows_to_records(values, headers):
    if not values or len(values) < 2:
        return []
    return [
        dict(zip(headers, (row + [""] * (len(headers) - len(row)))[: len(headers)]))
        for row in values[1:]
    ]


def _cargar_cache(cache_key, ws_title, headers):
    if cache_key not in st.session_state:
        try:
            vals = _leer_tabla_raw(_sheet_key(), ws_title)
            st.session_state[cache_key] = _rows_to_records(vals, headers)
        except Exception:
            return []
    return st.session_state.get(cache_key, [])


def load_servicios():
    records = _cargar_cache("cache_servicios", "servicios", SERVICIOS_HEADERS)
    if not records:
        return pd.DataFrame(columns=SERVICIOS_HEADERS)
    df = pd.DataFrame(records)
    df["id"] = pd.to_numeric(df["id"], errors="coerce").fillna(0).astype(int)
    df["precio"] = pd.to_numeric(df["precio"], errors="coerce").fillna(0.0).astype(float)
    df["nombre"] = df["nombre"].astype(str).str.strip()
    df["categoria"] = df["categoria"].astype(str).str.strip()
    return df[df["nombre"] != ""]


def load_turnos():
    records = _cargar_cache("cache_turnos", "turnos", TURNOS_HEADERS)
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
    for r in _cargar_cache("cache_config", "config", CONFIG_HEADERS):
        if str(r.get("clave", "")).strip() == "porcentaje_andrea":
            try:
                return float(r.get("valor", 0.40))
            except (TypeError, ValueError):
                return 0.40
    return 0.40


def set_porcentaje_andrea(nuevo_pct_decimal):
    sh = get_spreadsheet()
    if sh is None:
        return False, "Sin conexion con Google Sheets."
    try:
        vals = sh.values_get("'config'!A:B").get("values", [])
        for idx, r in enumerate(vals[1:], start=2):
            if r and str(r[0]).strip() == "porcentaje_andrea":
                sh.values_update(
                    f"'config'!B{idx}",
                    params={"valueInputOption": "USER_ENTERED"},
                    body={"values": [[float(nuevo_pct_decimal)]]},
                )
                break
        else:
            sh.values_append(
                "'config'!A:B",
                params={"valueInputOption": "USER_ENTERED"},
                body={"values": [["porcentaje_andrea", float(nuevo_pct_decimal)]]},
            )
        st.session_state.pop("cache_config", None)
        _leer_tabla_raw.clear()
        return True, None
    except Exception as e:
        return False, f"No se pudo guardar el porcentaje: {e}"


def insertar_turno(fecha_str, hora_str, clienta, profesional, servicio, monto, comision_andrea, neto_duena, medio_pago, estado):
    sh = get_spreadsheet()
    if sh is None:
        return False, "Sin conexion con Google Sheets."
    try:
        df = load_turnos()
        next_id = int(df["id"].max()) + 1 if not df.empty else 1
        nueva_fila = [
            next_id, fecha_str, hora_str, clienta, profesional,
            servicio, float(monto), float(comision_andrea), float(neto_duena),
            medio_pago, estado,
        ]
        sh.values_append("'turnos'!A:K", params={"valueInputOption": "USER_ENTERED"}, body={"values": [nueva_fila]})
        if not isinstance(st.session_state.get("cache_turnos"), list):
            st.session_state["cache_turnos"] = []
        st.session_state["cache_turnos"].append(dict(zip(TURNOS_HEADERS, nueva_fila)))
        _leer_tabla_raw.clear()
        return True, None
    except Exception as e:
        return False, f"No se pudo guardar el registro: {e}"


def actualizar_turno_estado(turno_id, nuevo_estado, comision_andrea, neto_duena):
    sh = get_spreadsheet()
    if sh is None:
        return False, "Sin conexion con Google Sheets."
    try:
        vals = sh.values_get("'turnos'!A:A").get("values", [])
        for idx, r in enumerate(vals[1:], start=2):
            if r and str(r[0]).strip() == str(turno_id).strip():
                sh.values_update(
                    f"'turnos'!H{idx}:K{idx}",
                    params={"valueInputOption": "USER_ENTERED"},
                    body={"values": [[float(comision_andrea), float(neto_duena), None, nuevo_estado]]},
                )
                for item in st.session_state.get("cache_turnos", []):
                    if str(item.get("id")).strip() == str(turno_id).strip():
                        item["comision_andrea"] = float(comision_andrea)
                        item["neto_duena"] = float(neto_duena)
                        item["estado"] = nuevo_estado
                _leer_tabla_raw.clear()
                return True, None
        return False, "No se encontro el turno en la planilla."
    except Exception as e:
        return False, f"No se pudo actualizar el estado: {e}"


def borrar_turno(turno_id):
    sh = get_spreadsheet()
    if sh is None:
        return False, "Sin conexion con Google Sheets."
    try:
        turnos_gid = _get_sheet_ids(_sheet_key()).get("turnos")
        vals = sh.values_get("'turnos'!A:A").get("values", [])
        for idx, r in enumerate(vals[1:], start=2):
            if r and str(r[0]).strip() == str(turno_id).strip():
                try:
                    if turnos_gid is not None:
                        sh.batch_update(
                            {
                                "requests": [
                                    {
                                        "deleteDimension": {
                                            "range": {
                                                "sheetId": turnos_gid,
                                                "dimension": "ROWS",
                                                "startIndex": idx - 1,
                                                "endIndex": idx,
                                            }
                                        }
                                    }
                                ]
                            }
                        )
                    else:
                        sh.worksheet("turnos").delete_rows(idx)
                except Exception:
                    _get_sheet_ids.clear()
                    sh.worksheet("turnos").delete_rows(idx)

                st.session_state["cache_turnos"] = [
                    item for item in st.session_state.get("cache_turnos", [])
                    if str(item.get("id")).strip() != str(turno_id).strip()
                ]
                _leer_tabla_raw.clear()
                return True, None
        return False, "El turno ya no figuraba en la planilla."
    except Exception as e:
        st.session_state.pop("cache_turnos", None)
        _leer_tabla_raw.clear()
        return False, f"No se pudo borrar el turno: {e}"


def upsert_servicio(nombre, categoria, precio):
    sh = get_spreadsheet()
    if sh is None:
        return False, "Sin conexion con Google Sheets."
    try:
        df = load_servicios()
        vals = sh.values_get("'servicios'!A:D").get("values", [])
        nombre_clean = nombre.strip()
        for idx, r in enumerate(vals[1:], start=2):
            if len(r) >= 2 and str(r[1]).strip().lower() == nombre_clean.lower():
                sh.values_update(
                    f"'servicios'!C{idx}:D{idx}",
                    params={"valueInputOption": "USER_ENTERED"},
                    body={"values": [[categoria, float(precio)]]},
                )
                break
        else:
            next_id = int(df["id"].max()) + 1 if not df.empty else 1
            sh.values_append(
                "'servicios'!A:D",
                params={"valueInputOption": "USER_ENTERED"},
                body={"values": [[next_id, nombre_clean, categoria, float(precio)]]},
            )
        st.session_state.pop("cache_servicios", None)
        _leer_tabla_raw.clear()
        return True, None
    except Exception as e:
        return False, f"No se pudo guardar el servicio: {e}"


def calcular_reparto(profesional, monto, estado, pct_andrea):
    if estado != "Finalizado":
        return 0.0, 0.0, 0.0
    if profesional == "Andrea":
        andrea = round(monto * pct_andrea, 2)
        return monto, andrea, round(monto - andrea, 2)
    return monto, 0.0, round(monto, 2)


st.markdown("### Gestion de Estetica")

ok_conn, err_msg = init_sheets(_sheet_key())
if not ok_conn:
    st.error(err_msg)
    st.stop()

try:
    pct_andrea = get_porcentaje_andrea()
except Exception as e:
    st.error(f"Error al leer configuracion: {e}")
    pct_andrea = 0.40

st.caption(f"Comision Andrea: **{int(pct_andrea * 100)}%** | Duena: **{int((1 - pct_andrea) * 100)}%**")

tab1, tab2, tab3, tab4 = st.tabs(["Cargar", "Turnos y Caja", "Resumen", "Servicios"])

with tab1:
    df_serv = load_servicios()
    if df_serv.empty:
        st.warning("Agrega al menos un servicio en la pestana 'Servicios'.")
    else:
        df_serv = df_serv.sort_values(["categoria", "nombre"])
        st.subheader("Nuevo registro")
        modo = st.radio(
            "Tipo de atencion:",
            ["Cobro rapido (Sin turno / Ya atendida)", "Agendar turno (Reservado)"],
            horizontal=True,
        )
        es_cobro_rapido = modo.startswith("Cobro rapido")

        col_f, col_h = st.columns(2)
        with col_f:
            fecha_sel = st.date_input("Fecha", value=date.today(), format="DD/MM/YYYY")
        with col_h:
            hora_sel = st.text_input("Hora (opcional)", value="" if es_cobro_rapido else "10:00", placeholder="Ej: 15:30")

        clienta = st.text_input("Nombre de la clienta", placeholder="Ej: Laura (o dejar como Clienta)")
        profesional = st.radio("Quien atiende?", ["Dueña", "Andrea"], horizontal=True)

        opciones_serv = dict(zip(df_serv["nombre"], df_serv["precio"]))
        servicio_sel = st.selectbox("Servicio realizado", list(opciones_serv.keys()))
        precio_final = st.number_input("Monto ($)", min_value=0.0, value=float(opciones_serv[servicio_sel]), step=500.0)
        medio_pago = st.selectbox("Medio de pago", ["Efectivo", "Transferencia", "Mercado Pago"])
        estado_inicial = "Finalizado" if es_cobro_rapido else "Reservado"

        if profesional == "Andrea":
            est_andrea = precio_final * pct_andrea
            st.info(f"Si se finaliza: **${est_andrea:,.0f}** para Andrea ({int(pct_andrea * 100)}%) y **${precio_final - est_andrea:,.0f}** para Duena.")
        else:
            st.info(f"Si se finaliza: **${precio_final:,.0f}** completos para Duena.")

        if st.button("GUARDAR REGISTRO", type="primary"):
            nombre_cli = clienta.strip() if clienta.strip() else "Clienta"
            _, andrea_calc, duena_calc = calcular_reparto(profesional, precio_final, estado_inicial, pct_andrea)
            ok_ins, err_ins = insertar_turno(
                fecha_sel.strftime("%Y-%m-%d"),
                hora_sel.strip(),
                nombre_cli,
                profesional,
                servicio_sel,
                precio_final,
                andrea_calc,
                duena_calc,
                medio_pago,
                estado_inicial,
            )
            if ok_ins:
                st.success(f"Guardado: {nombre_cli} — {servicio_sel} ({estado_inicial})")
                st.rerun()
            else:
                st.error(err_ins)

with tab2:
    st.subheader("Movimientos y Turnos")
    filtro_fecha = st.radio("Ver:", ["Hoy", "Todos los dias"], horizontal=True)
    df_turnos = load_turnos()

    if not df_turnos.empty:
        if filtro_fecha == "Hoy":
            df_turnos = df_turnos[df_turnos["fecha"] == date.today().strftime("%Y-%m-%d")].sort_values("id", ascending=False)
        else:
            df_turnos = df_turnos.sort_values(["fecha", "id"], ascending=[False, False])

    if df_turnos.empty:
        st.info("No hay registros cargados para este filtro.")
    else:
        for _, row in df_turnos.iterrows():
            est = row["estado"]
            badge_cls = {
                "Finalizado": "badge-finalizado",
                "Reservado": "badge-reservado",
            }.get(est, "badge-cancelado")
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
                    st.markdown(f"<div style='text-align:right'><span class='badge {badge_cls}'>{est}</span></div>", unsafe_allow_html=True)
                    st.markdown(f"<div style='text-align:right; font-weight:700; margin-top:4px;'>${row['monto']:,.0f}</div>", unsafe_allow_html=True)

                if est == "Finalizado" and row["profesional"] == "Andrea":
                    st.caption(f"Andrea ({int(pct_andrea * 100)}%): **${row['comision_andrea']:,.0f}** | Duena: **${row['neto_duena']:,.0f}**")

                b1, b2, b3 = st.columns(3)
                with b1:
                    if est != "Finalizado" and st.button("Finalizar", key=f"fin_{row['id']}"):
                        _, a_c, d_c = calcular_reparto(row["profesional"], row["monto"], "Finalizado", pct_andrea)
                        ok_act, err_act = actualizar_turno_estado(row["id"], "Finalizado", a_c, d_c)
                        if ok_act:
                            st.rerun()
                        else:
                            st.error(err_act)
                with b2:
                    if est != "Cancelado" and st.button("Cancelar", key=f"can_{row['id']}"):
                        ok_act, err_act = actualizar_turno_estado(row["id"], "Cancelado", 0.0, 0.0)
                        if ok_act:
                            st.rerun()
                        else:
                            st.error(err_act)
                with b3:
                    if st.button("Borrar", key=f"del_{row['id']}"):
                        ok_del, err_del = borrar_turno(row["id"])
                        if ok_del:
                            st.rerun()
                        else:
                            st.error(err_del)

with tab3:
    st.subheader("Cierre de Caja y Comisiones")
    periodo = st.selectbox("Periodo a consultar:", ["Hoy", "Mes actual", "Historico completo"])
    df_all = load_turnos()

    if df_all.empty:
        df_filt = df_all
    elif periodo == "Hoy":
        df_filt = df_all[df_all["fecha"] == date.today().strftime("%Y-%m-%d")]
    elif periodo == "Mes actual":
        df_filt = df_all[df_all["fecha"].str.startswith(date.today().strftime("%Y-%m"))]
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
        st.markdown(f"<div class='kpi-card'><div class='kpi-label'>Andrea ({int(pct_andrea * 100)}%)</div><div class='kpi-value' style='color:#6B2D5C;'>${tot_andrea:,.0f}</div></div>", unsafe_allow_html=True)
    with k3:
        st.markdown(f"<div class='kpi-card'><div class='kpi-label'>Neto Duena</div><div class='kpi-value' style='color:#1E6B43;'>${tot_duena:,.0f}</div></div>", unsafe_allow_html=True)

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
            Duena=("neto_duena", "sum"),
        )
        st.dataframe(res_prof, hide_index=True, width="stretch")

    if not df_filt.empty:
        try:
            buffer = io.BytesIO()
            with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
                df_filt.to_excel(writer, index=False, sheet_name="Registros")
            st.download_button(
                label="Descargar reporte en Excel",
                data=buffer.getvalue(),
                file_name=f"Caja_Estetica_{date.today().strftime('%Y-%m-%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        except Exception as e:
            st.warning(f"No se pudo generar el Excel en este momento: {e}")

with tab4:
    st.subheader("Porcentaje de Comision")
    nuevo_pct = st.number_input(
        "Porcentaje para Andrea (%)",
        min_value=0,
        max_value=100,
        value=int(pct_andrea * 100),
        step=5,
    )
    if st.button("Guardar porcentaje"):
        ok_pct, err_pct = set_porcentaje_andrea(nuevo_pct / 100.0)
        if ok_pct:
            st.success(f"Porcentaje actualizado al {nuevo_pct}%.")
            st.rerun()
        else:
            st.error(err_pct)

    st.divider()
    st.subheader("Agregar o actualizar servicio")
    with st.form("form_servicio"):
        nom_s = st.text_input("Nombre del servicio", placeholder="Ej: Soft Gel con diseno")
        cat_s = st.selectbox("Categoria", ["Manos", "Pies", "Pestanas", "Cejas", "Combos", "Corporal"])
        pre_s = st.number_input("Precio ($)", min_value=0.0, value=15000.0, step=500.0)
        if st.form_submit_button("Guardar / Actualizar Precio") and nom_s.strip():
            ok_srv, err_srv = upsert_servicio(nom_s, cat_s, pre_s)
            if ok_srv:
                st.success(f"Servicio '{nom_s}' guardado a ${pre_s:,.0f}.")
                st.rerun()
            else:
                st.error(err_srv)

    df_s = load_servicios()
    if not df_s.empty:
        st.markdown("**Lista actual de precios**")
        df_s_view = df_s.sort_values(["categoria", "nombre"])[["nombre", "categoria", "precio"]].rename(
            columns={"nombre": "Servicio", "categoria": "Categoria", "precio": "Precio"}
        )
        st.dataframe(df_s_view, hide_index=True, width="stretch")
