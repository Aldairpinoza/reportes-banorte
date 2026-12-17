import streamlit as st
from generador import generar_reporte

st.set_page_config(page_title="Reportes Banorte", layout="centered")

st.title("Generador de Reporte - Players y Playlists")
st.write("Sube los dos archivos para generar el reporte final con el formato oficial.")

col1, col2 = st.columns(2)
with col1:
    archivo_pantallas = st.file_uploader(
        "1. Pantallas y Playlist (.xlsx)", type=["xlsx", "xls"]
    )
with col2:
    archivo_estado = st.file_uploader(
        "2. Informe Estado Conexión (.xls / .xlsx)", type=["xls", "xlsx"]
    )

if archivo_pantallas and archivo_estado:
    if st.button("Generar Reporte", type="primary", use_container_width=True):
        with st.spinner("Cruzando datos y aplicando diseño..."):
            excel_bytes, df_final, nombre_archivo = generar_reporte(
                archivo_pantallas, archivo_estado
            )

        st.success(f"¡Reporte generado! Total de players: {len(df_final)}")

        # Resumen rápido de estados
        conteo = df_final["CONEXION DEL PLAYER"].value_counts()
        c1, c2, c3 = st.columns(3)
        c1.metric("Activos", int(conteo.get("Activo", 0)))
        c2.metric("Sin conexión", int(conteo.get("Sin conexión", 0)))
        c3.metric("No aparece en informe", int(conteo.get("No aparece en informe", 0)))

        st.download_button(
            label=f"Descargar {nombre_archivo}",
            data=excel_bytes,
            file_name=nombre_archivo,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )