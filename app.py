import random
from io import BytesIO
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Sorteo de Torneo", page_icon="♟️", layout="centered"
)
st.title("♟️ Sorteo de Números de Torneo en Torneos Cerrados")
st.write("Sube el archivo Excel del ranking inicial para realizar el sorteo.")

archivo_subido = st.file_uploader(
    "Selecciona el archivo Excel", type=["xlsx", "xls"]
)

if archivo_subido is not None:
    try:
        df_raw = pd.read_excel(archivo_subido, header=None, engine="openpyxl")

        if df_raw.empty:
            st.error("El archivo Excel está vacío.")
            st.stop()

        # Nombre del torneo en la primera fila (primera celda no vacía)
        fila_0 = df_raw.iloc[0].dropna()
        nombre_torneo = (
            str(fila_0.iloc[0]).strip()
            if not fila_0.empty
            else "Torneo sin nombre"
        )

        # Buscar la fila donde está la cabecera de jugadores y las columnas de título y nombre
        fila_cabecera = None
        col_nombre_idx = None
        col_titulo_idx = None

        for idx, row in df_raw.iterrows():
            for col_idx, val in enumerate(row):
                if pd.notna(val):
                    texto = str(val).strip().lower()
                    if texto in ["name", "nombre", "jugador"]:
                        fila_cabecera = idx
                        col_nombre_idx = col_idx
                    elif texto in ["tit.", "tit", "title", "título", "titulo"]:
                        col_titulo_idx = col_idx
            if fila_cabecera is not None:
                break

        if fila_cabecera is None or col_nombre_idx is None:
            st.error(
                "No se encontró la columna de nombres de jugadores ('Name')."
            )
            st.dataframe(df_raw.head(10))
            st.stop()

        cabeceras = [
            str(c).strip() if pd.notna(c) else f"Col_{i}"
            for i, c in enumerate(df_raw.iloc[fila_cabecera])
        ]
        df_jugadores = df_raw.iloc[fila_cabecera + 1 :].copy()
        df_jugadores.columns = cabeceras

        nombre_col = cabeceras[col_nombre_idx]
        titulo_col = (
            cabeceras[col_titulo_idx] if col_titulo_idx is not None else None
        )

        # Filtrar filas con nombre válido y excluir enlaces o notas finales
        df_jugadores = df_jugadores[df_jugadores[nombre_col].notna()].copy()
        df_jugadores[nombre_col] = (
            df_jugadores[nombre_col].astype(str).str.strip()
        )
        df_jugadores = df_jugadores[
            (df_jugadores[nombre_col] != "")
            & (~df_jugadores[nombre_col].str.contains("http", case=False))
        ]

        if "Ran." in df_jugadores.columns:
            df_jugadores = df_jugadores[
                pd.to_numeric(df_jugadores["Ran."], errors="coerce").notna()
            ]

        def formatear_jugador(fila):
            nombre = str(fila[nombre_col]).strip()
            if titulo_col is not None and pd.notna(fila[titulo_col]):
                titulo = str(fila[titulo_col]).strip()
                if titulo and titulo.lower() != "nan":
                    return f"{titulo} {nombre}"
            return nombre

        df_jugadores["Jugador_Formateado"] = df_jugadores.apply(
            formatear_jugador, axis=1
        )
        jugadores = df_jugadores["Jugador_Formateado"].tolist()
        n_jugadores = len(jugadores)

        if n_jugadores == 0:
            st.warning("No se encontraron jugadores válidos en la tabla.")
            st.stop()

        st.header(f"🏆 {nombre_torneo}")
        st.info(f"Total de jugadores inscritos: **{n_jugadores}**")

        if (
            "torneo_actual" not in st.session_state
            or st.session_state.torneo_actual != nombre_torneo
        ):
            st.session_state.torneo_actual = nombre_torneo
            st.session_state.resultado_sorteo = None

        cols_mostrar = [
            c
            for c in ["Ran.", titulo_col, nombre_col, "Fed.", "FIDE"]
            if c and c in df_jugadores.columns
        ]
        with st.expander("Ver lista de jugadores cargados", expanded=True):
            st.dataframe(
                df_jugadores[cols_mostrar].reset_index(drop=True),
                use_container_width=True,
                hide_index=True,
            )

        if st.button("🎲 Asignar números aleatorios", type="primary"):
            numeros_asignados = random.sample(
                range(1, n_jugadores + 1), n_jugadores
            )
            df_resultado = (
                pd.DataFrame(
                    {"Número Asignado": numeros_asignados, "Jugador": jugadores}
                )
                .sort_values(by="Número Asignado")
                .reset_index(drop=True)
            )
            st.session_state.resultado_sorteo = df_resultado

        if st.session_state.resultado_sorteo is not None:
            st.subheader("📋 Resultado del Sorteo")
            st.dataframe(
                st.session_state.resultado_sorteo,
                use_container_width=True,
                hide_index=True,
            )

            buffer = BytesIO()
            with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
                st.session_state.resultado_sorteo.to_excel(
                    writer, index=False, sheet_name="Sorteo"
                )

            st.download_button(
                label="📥 Descargar resultado en Excel",
                data=buffer.getvalue(),
                file_name=f"Sorteo_{nombre_torneo[:25].replace(' ', '_')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

    except Exception as e:
        st.error(f"Error al leer o procesar el archivo: {type(e).__name__} - {e}")
