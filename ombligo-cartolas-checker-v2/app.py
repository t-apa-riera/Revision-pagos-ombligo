"""Aplicación Streamlit para conciliación rigurosa de cuotas y cartolas (v2)."""

from __future__ import annotations

import pandas as pd
import streamlit as st

from conciliador import (
    ConfigPagos,
    cargar_cartola,
    cargar_listado_participantes,
    conciliar,
)
from excel_export import generar_excel_bytes


st.set_page_config(
    page_title="Conciliación de Cuotas y Cartolas",
    page_icon="💳",
    layout="wide",
)

st.markdown(
    """
    <style>
      .stMetric {background-color: #f7f9fc; border-radius: 10px; padding: 10px; border: 1px solid #e6ecf5;}
      h1 {color: #0b3d6b;}
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("Conciliación de Cuotas y Cartolas Bancarias")
st.caption(
    "Detecta los 3 métodos de pago (al contado directo, 1 cuota + diferencia al contado en mes 2, "
    "o 8 cuotas) con matching riguroso anti-falsos positivos y control de multas por atraso."
)

if "aprobaciones_manuales" not in st.session_state:
    st.session_state["aprobaciones_manuales"] = {}

with st.sidebar:
    st.header("Parámetros de Pago")
    col_i1, col_i2 = st.columns(2)
    with col_i1:
        cuota_int = st.number_input("Cuota interno ($)", value=17500, step=500)
        contado_int = st.number_input("Contado interno ($)", value=128000, step=1000)
    with col_i2:
        cuota_ext = st.number_input("Cuota externo ($)", value=19500, step=500)
        contado_ext = st.number_input("Contado externo ($)", value=144000, step=1000)

    st.caption(
        f"Diferencia mes 2 al contado: **Interno** ${int(contado_int - cuota_int):,} · "
        f"**Externo** ${int(contado_ext - cuota_ext):,}".replace(",", ".")
    )

    multa_diaria = st.number_input("Multa por día de atraso ($)", value=1000, step=500)
    max_dias_multa = st.number_input("Máx. días de multa reconocibles por abono", value=30, min_value=0, max_value=60)
    max_mes_dif = st.number_input(
        "Mes límite esperado para diferencia al contado",
        value=2,
        min_value=2,
        max_value=8,
        help="Si la diferencia al contado llega después de este mes, igual se marca pero con alerta para revisar.",
    )

    st.divider()
    st.header("Rigor de Coincidencia")
    umbral_auto = st.slider("Umbral mínimo automático (%)", min_value=80, max_value=98, value=90, step=1)
    umbral_rev = st.slider("Umbral mínimo para Revisión Manual (%)", min_value=60, max_value=89, value=72, step=1)
    margen_amb = st.slider("Margen de ambigüedad (%)", min_value=1, max_value=10, value=5, step=1)

    if st.session_state["aprobaciones_manuales"]:
        st.divider()
        st.info(f"Aprobaciones manuales activas: {len(st.session_state['aprobaciones_manuales'])}")
        if st.button("Limpiar aprobaciones manuales"):
            st.session_state["aprobaciones_manuales"] = {}
            st.rerun()

cfg = ConfigPagos(
    cuota_interno=int(cuota_int),
    contado_interno=int(contado_int),
    cuota_externo=int(cuota_ext),
    contado_externo=int(contado_ext),
    multa_diaria=int(multa_diaria),
    max_dias_multa_auto=int(max_dias_multa),
    umbral_auto=float(umbral_auto),
    umbral_revision=float(umbral_rev),
    margen_ambiguedad=float(margen_amb),
    max_mes_dif_contado=int(max_mes_dif),
)

st.subheader("1. Subir archivos")
c1, c2 = st.columns(2)
with c1:
    file_cupos = st.file_uploader("Listado oficial de participantes (ID y Nombre)", type=["xlsx", "xls", "csv"])
    file_internos = st.file_uploader("Internos 8 cuotas (opcional pero recomendado)", type=["xlsx", "xls", "csv"])
with c2:
    file_externos = st.file_uploader("Externos 8 cuotas (opcional pero recomendado)", type=["xlsx", "xls", "csv"])
    files_cartolas = st.file_uploader(
        "Cartolas mensuales (1 por mes, hasta 8 archivos)",
        type=["xls", "xlsx", "csv"],
        accept_multiple_files=True,
    )

if not file_cupos or not files_cartolas:
    st.info("Sube al menos el **listado oficial de participantes** y **una cartola mensual** para comenzar.")
    st.stop()

st.subheader("2. Asignar cada cartola a su cuota (mes)")
cartolas_asignadas: list[tuple[int, pd.DataFrame]] = []
errores_carga = []

cols_map = st.columns(min(4, len(files_cartolas)))
for idx, f_cart in enumerate(files_cartolas):
    default_cuota = min(idx + 1, 8)
    with cols_map[idx % len(cols_map)]:
        cuota_sel = st.selectbox(
            f"{f_cart.name}",
            options=list(range(1, 9)),
            index=default_cuota - 1,
            format_func=lambda n: f"Cuota {n}",
            key=f"map_{f_cart.name}_{idx}",
        )
    try:
        df_c = cargar_cartola(f_cart, etiqueta_mes=f"Cuota {cuota_sel} ({f_cart.name})")
        cartolas_asignadas.append((cuota_sel, df_c))
    except Exception as exc:
        errores_carga.append(f"{f_cart.name}: {exc}")

if errores_carga:
    for e in errores_carga:
        st.error(e)
    st.stop()

try:
    df_part, df_alertas = cargar_listado_participantes(file_cupos, file_internos, file_externos)
except Exception as exc:
    st.error(f"Error leyendo el listado de participantes: {exc}")
    st.stop()

if not df_alertas.empty:
    with st.expander(f"Alertas detectadas en los listados ({len(df_alertas)})", expanded=False):
        st.dataframe(df_alertas, use_container_width=True, hide_index=True)

resultado = conciliar(
    df_participantes=df_part,
    cartolas_asignadas=cartolas_asignadas,
    cfg=cfg,
    aprobaciones_manuales=st.session_state["aprobaciones_manuales"],
)

st.subheader("3. Resultado de la conciliación")
st_data = resultado.stats
est_counts = st_data["conteo_estados"]
mod_counts = st_data.get("conteo_modalidades", {})

m1, m2, m3, m4, m5 = st.columns(5)
m1.metric("Participantes", st_data["total_participantes"])
m2.metric("Pagado al contado", est_counts.get("Entrada pagada completamente al contado", 0))
m3.metric("Pagado en cuotas", est_counts.get("Entrada pagada completamente en cuotas", 0))
m4.metric("Pagado parcialmente", est_counts.get("Entrada pagada parcialmente", 0))
m5.metric("No encontrado", est_counts.get("Participante no encontrado", 0))

b1, b2, b3, b4 = st.columns(4)
b1.metric("Al contado (pago único)", mod_counts.get("Al contado (pago único)", 0))
b2.metric("1 cuota + dif. al contado", mod_counts.get("1 cuota + diferencia al contado", 0))
b3.metric("Abonos en Revisión Manual", st_data["abonos_por_revisar"], f"${st_data['monto_por_revisar']:,}".replace(",", "."))
b4.metric("No identificados (terceros)", st_data["abonos_no_identificados"], f"${st_data['monto_no_identificado']:,}".replace(",", "."))

excel_bytes = generar_excel_bytes(resultado, alertas_listado=df_alertas)
st.download_button(
    label="Descargar Excel completo (.xlsx)",
    data=excel_bytes,
    file_name="conciliacion_ombligo_2027.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    type="primary",
)

tab_res, tab_rev, tab_nid, tab_det, tab_aud = st.tabs(
    [
        "Resumen (12 columnas)",
        f"Revisión Manual ({len(resultado.revision_manual_df)})",
        f"No Identificados ({len(resultado.no_identificados_df)})",
        "Detalle Movimientos",
        "Auditoría (Modalidad y Multas)",
    ]
)

with tab_res:
    f1, f2 = st.columns([2, 1])
    with f1:
        q = st.text_input("Buscar por ID o nombre", placeholder="Ej. 16 o Trinidad")
    with f2:
        filtro_est = st.multiselect(
            "Filtrar estado",
            options=[
                "Entrada pagada completamente al contado",
                "Entrada pagada completamente en cuotas",
                "Entrada pagada parcialmente",
                "Participante no encontrado",
            ],
        )
    df_view = resultado.resumen_df.copy()
    if q:
        qn = q.strip().lower()
        df_view = df_view[
            df_view["ID"].astype(str).str.contains(qn)
            | df_view["Nombre"].str.lower().str.contains(qn, na=False)
        ]
    if filtro_est:
        df_view = df_view[df_view["Estado"].isin(filtro_est)]
    st.dataframe(df_view, use_container_width=True, hide_index=True)

with tab_rev:
    if resultado.revision_manual_df.empty:
        st.success("No hay coincidencias dudosas pendientes de revisión.")
    else:
        st.write(
            "Estos abonos **NO fueron sumados** al resumen todavía para evitar falsos positivos. "
            "Puedes aprobarlos o descartarlos abajo y el Excel se recalculará al instante."
        )
        st.dataframe(
            resultado.revision_manual_df.drop(columns=["CleanName"], errors="ignore"),
            use_container_width=True,
            hide_index=True,
        )
        st.markdown("**Aprobar o descartar por nombre en cartola:**")
        unicos_rev = resultado.revision_manual_df.drop_duplicates(subset=["CleanName"])
        for _, r in unicos_rev.iterrows():
            rc1, rc2, rc3 = st.columns([3, 1, 1])
            with rc1:
                st.write(
                    f"**{r['Nombre en Cartola']}** → Sugerido: ID {r['Sugerido ID']} — "
                    f"{r['Sugerido Nombre']} ({r['Puntaje %']}%) · *{r['Motivo Revision']}*"
                )
            with rc2:
                if st.button("Aprobar", key=f"ok_{r['CleanName']}"):
                    st.session_state["aprobaciones_manuales"][r["CleanName"]] = int(r["Sugerido ID"])
                    st.rerun()
            with rc3:
                if st.button("Descartar", key=f"no_{r['CleanName']}"):
                    st.session_state["aprobaciones_manuales"][r["CleanName"]] = -1
                    st.rerun()

with tab_nid:
    if resultado.no_identificados_df.empty:
        st.success("Todos los abonos fueron identificados.")
    else:
        st.write("Abonos de terceros, apoderados o glosas 'Sin Informacion' sin coincidencia confiable.")
        st.dataframe(resultado.no_identificados_df, use_container_width=True, hide_index=True)

with tab_det:
    st.dataframe(resultado.detalle_movimientos_df, use_container_width=True, hide_index=True)

with tab_aud:
    st.write(
        "Muestra el tipo oficial o inferido, la modalidad detectada (pago único al contado, "
        "1 cuota + diferencia al contado, u 8 cuotas) y el descuento de multas estimadas ($1.000/día)."
    )
    st.dataframe(resultado.auditoria_participantes_df, use_container_width=True, hide_index=True)
