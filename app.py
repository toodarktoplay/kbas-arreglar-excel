# -*- coding: utf-8 -*-
"""Arreglar Excel del ERP — Kbas Office"""

import os
import pandas as pd
import streamlit as st

import arreglar_excel as ae

st.set_page_config(page_title="Arreglar Excel del ERP · Kbas", page_icon="🩹", layout="wide")
st.title("🩹 Arreglar Excel del ERP")
st.caption(f"Versión: {ae.VERSION}")
st.caption("Cuando la composición (u otro texto) lleva comas, el ERP la parte en varias celdas y la fila "
           "se corre. Aquí se vuelve a unir el texto en su columna y el resto de la fila vuelve a su sitio. "
           "No se borra nada. Las filas arregladas salen en naranja.")


def secreto(nombre):
    try:
        return st.secrets.get(nombre, "")
    except Exception:
        return ""


_pw = secreto("app_password")
if _pw and not st.session_state.get("_auth_ok"):
    _in = st.text_input("Contraseña", type="password")
    if _in == _pw:
        st.session_state["_auth_ok"] = True
    else:
        if _in:
            st.error("Contraseña incorrecta.")
        st.stop()

archivos = st.file_uploader("Excel exportado del ERP (puedes subir varios)", type=["xlsx"],
                            accept_multiple_files=True)
if not archivos:
    st.info("Sube uno o varios Excel del ERP.")
    st.stop()

for archivo in archivos:
    st.subheader(archivo.name)
    try:
        datos, res = ae.arreglar(archivo.getvalue())
    except Exception as e:
        st.error(f"No he podido leer este Excel: {e}")
        continue
    if res.arregladas:
        st.success(f"{len({r for r, *_ in res.arregladas})} filas arregladas de {res.filas}.")
        st.dataframe(pd.DataFrame([{"Fila": r, "Ref.": ref, "Columna": col, "Texto unido": t, "Trozos": n}
                                   for r, ref, col, t, n in res.arregladas]),
                     use_container_width=True, hide_index=True)
    else:
        st.info(f"Las {res.filas} filas estaban bien: no había nada que arreglar.")
    if res.sin_arreglar:
        st.warning("Estas filas no las he podido arreglar (revísalas a mano):")
        st.dataframe(pd.DataFrame([{"Fila": r, "Ref.": ref, "Motivo": m} for r, ref, m in res.sin_arreglar]),
                     use_container_width=True, hide_index=True)
    base, _ = os.path.splitext(archivo.name)
    st.download_button("⬇ Descargar Excel arreglado", datos, f"{base}_arreglado.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       key=f"dl_{archivo.name}", type="primary")
