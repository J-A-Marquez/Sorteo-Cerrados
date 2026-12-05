import random
from io import BytesIO
import pandas as pd
import streamlit as st

# Configuración de la página
st.set_page_config(page_title="Sorteo de Torneo", page_icon="♟️", layout="centered")

st.title("♟️ Sorteo de Números de Torneo")
st.write(
    "Sube el archivo Excel del ranking inicial (formato Info64) para realizar el sorteo."
)

# 1. Solicitar el archivo Excel
archivo_subido = st.file_uploader("Selecciona el archivo Excel", type=["xlsx", "xls"])

if archivo_subido is not None:
    try:
        # Leemos el Excel completo sin cabecera para extraer primero el nombre del torneo
        df_raw = pd.read_excel(archivo_subido, header=None)

        # Extraer el nombre del torneo de la primera fila (fila 0, columna 0)
        nombre_torneo = str(df_raw.iloc[0, 0]).strip()

        # Buscar dinámicamente en qué fila está la cabecera 'Name' (en tu archivo es la fila 5 / índice 4)
        fila_cabecera = None
        for idx, row in df_raw.iterrows():
            if "Name" in row.values:
                fila_cabecera = idx
                break

        if fila_cabecera is None:
            st.error(
                "No se encontró la columna 'Name' en el archivo Excel. Verifica el formato."
            )
        else:
            # Volver a leer el archivo usando la fila encontrada como cabecera
            archivo_subido.seek(0)
            df_jugadores = pd.read_excel(archivo_subido, header=fila_cabecera)

            # Limpiar filas vacías y el pie de página de Info64
            # Nos quedamos solo con las filas donde 'Ran.' sea un número válido
            df_jugadores = df_jugadores[
                pd.to_numeric(df_jugadores["Ran."], errors="coerce").notna()
            ].copy()

            # Extraer la lista limpia de nombres de jugadores
            jugadores = df_jugadores["Name"].dropna().astype(str).tolist()
            n_jugadores = len(jugadores)

            # Mostrar información del torneo
            st.header(f"🏆 {nombre_torneo}")
            st.info(f"Total de jugadores inscritos: **{n_jugadores}**")

            # Inicializar o reiniciar el estado del sorteo si se cambia de archivo
            if (
                "torneo_actual" not in st.session_state
                or st.session_state.torneo_actual != nombre_torneo
            ):
                st.session_state.torneo_actual = nombre_torneo
                st.session_state.resultado_sorteo = None

            # Mostrar lista inicial de jugadores
            with st.expander("Ver lista de jugadores cargados", expanded=True):
                st.dataframe(
                    df_jugadores[["Ran.", "Tit.", "Name", "Fed.", "FIDE"]].reset_index(
                        drop=True
                    ),
                    use_container_width=True,
                    hide_index=True,
                )

            # 2. Botón para asignar un número aleatorio único entre 1 y n
            if st.button("🎲 Asignar números aleatorios", type="primary"):
                # random.sample genera una lista con los números del 1 al n sin repeticiones
                numeros_asignados = random.sample(
                    range(1, n_jugadores + 1), n_jugadores
                )

                df_resultado = pd.DataFrame(
                    {"Número Asignado": numeros_asignados, "Jugador": jugadores}
                )

                # Ordenar la tabla por el número asignado (del 1 al n)
                df_resultado = df_resultado.sort_values(
                    by="Número Asignado"
                ).reset_index(drop=True)
                st.session_state.resultado_sorteo = df_resultado

            # Mostrar los resultados si ya se pulsó el botón
            if st.session_state.resultado_sorteo is not None:
                st.subheader("📋 Resultado del Sorteo")
                st.dataframe(
                    st.session_state.resultado_sorteo,
                    use_container_width=True,
                    hide_index=True,
                )

                # Opción extra: descargar el resultado en Excel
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
        st.error(f"Ocurrió un error al procesar el archivo: {e}")
