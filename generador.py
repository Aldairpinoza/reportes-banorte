import io
import re
from datetime import datetime
import pandas as pd


def _extraer_fecha_informe(archivo_estado):
    """Lee las primeras filas del .xls para sacar la fecha del informe."""
    archivo_estado.seek(0)
    df_meta = pd.read_excel(archivo_estado, sheet_name=0, header=None, nrows=5)
    for val in df_meta.values.flatten():
        if isinstance(val, str):
            match = re.search(r"(\d{2}/\d{2}/\d{4})", val)
            if match:
                return match.group(1)
    return datetime.now().strftime("%d/%m/%Y")


def _leer_pantallas(archivo_pantallas):
    """Encuentra dinámicamente la fila de encabezados en 'pantallas y playlist'."""
    archivo_pantallas.seek(0)
    df_raw = pd.read_excel(archivo_pantallas, sheet_name=0, header=None)
    header_row = 0
    for idx, row in df_raw.iterrows():
        valores = [str(v).strip().upper() for v in row.values]
        if any("NOMBRE DE PLAYER" in v for v in valores):
            header_row = idx
            break

    archivo_pantallas.seek(0)
    df = pd.read_excel(archivo_pantallas, sheet_name=0, skiprows=header_row)
    df.columns = [str(c).strip() for c in df.columns]

    col_player = next(c for c in df.columns if "NOMBRE" in c.upper() and "PLAYER" in c.upper())
    col_playlist = next(c for c in df.columns if "PLAYLIST" in c.upper())

    df = df[[col_player, col_playlist]].copy()
    df.columns = ["NOMBRE DE PLAYER", "PLAYLIST"]
    df = df.dropna(subset=["NOMBRE DE PLAYER"])
    df["NOMBRE DE PLAYER"] = df["NOMBRE DE PLAYER"].astype(str).str.strip()
    df["PLAYLIST"] = df["PLAYLIST"].fillna("").astype(str).str.strip()
    df = df[df["NOMBRE DE PLAYER"] != ""].reset_index(drop=True)
    return df


def _leer_estado(archivo_estado):
    """Encuentra dinámicamente la fila de encabezados en el informe de estado (.xls)."""
    archivo_estado.seek(0)
    df_raw = pd.read_excel(archivo_estado, sheet_name=0, header=None)
    header_row = 0
    for idx, row in df_raw.iterrows():
        valores = [str(v).strip().upper() for v in row.values]
        if any("NOMBRE DEL PLAYER" in v for v in valores):
            header_row = idx
            break

    archivo_estado.seek(0)
    df = pd.read_excel(archivo_estado, sheet_name=0, skiprows=header_row)
    df.columns = [str(c).strip() for c in df.columns]

    col_player = next(c for c in df.columns if "NOMBRE" in c.upper() and "PLAYER" in c.upper())
    col_estado = next(c for c in df.columns if "ESTADO" in c.upper())

    df = df[[col_player, col_estado]].copy()
    df.columns = ["NOMBRE DE PLAYER", "CONEXION DEL PLAYER"]
    df = df.dropna(subset=["NOMBRE DE PLAYER"])
    df["NOMBRE DE PLAYER"] = df["NOMBRE DE PLAYER"].astype(str).str.strip()
    df["CONEXION DEL PLAYER"] = df["CONEXION DEL PLAYER"].fillna("No aparece en informe").astype(str).str.strip()
    df = df.drop_duplicates(subset=["NOMBRE DE PLAYER"], keep="first")
    return df


def generar_reporte(archivo_pantallas, archivo_estado):
    fecha_informe = _extraer_fecha_informe(archivo_estado)
    df_pantallas = _leer_pantallas(archivo_pantallas)
    df_estado = _leer_estado(archivo_estado)

    # Cruce manteniendo el orden de 'pantallas y playlist'
    df_final = df_pantallas.merge(df_estado, on="NOMBRE DE PLAYER", how="left")
    df_final["CONEXION DEL PLAYER"] = df_final["CONEXION DEL PLAYER"].fillna("No aparece en informe")

    # Generar Excel en memoria con cuadrícula visible y filas alternadas
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        workbook = writer.book
        ws = workbook.add_worksheet("Players")

        # Estilos de encabezado
        fmt_titulo = workbook.add_format({
            "font_name": "Helvetica Neue",
            "font_size": 14,
            "bold": True,
            "font_color": "#135334",
        })
        fmt_subtitulo = workbook.add_format({
            "font_name": "Helvetica Neue",
            "font_size": 10,
            "font_color": "#668774",
        })
        fmt_fecha = workbook.add_format({
            "font_name": "Helvetica Neue",
            "font_size": 10,
            "font_color": "#547661",
        })
        fmt_header = workbook.add_format({
            "font_name": "Helvetica Neue",
            "font_size": 10,
            "bold": True,
            "font_color": "#FFFFFF",
            "bg_color": "#1C6545",
            "align": "center",
            "valign": "vcenter",
            "right": 1,
            "right_color": "#FFFFFF",
        })

        # Estilos para filas alternadas (gris claro y blanco)
        fmt_texto_gris = workbook.add_format({
            "font_name": "Helvetica Neue",
            "font_size": 10,
            "font_color": "#203D30",
            "bg_color": "#D9D9D9",
            "align": "left",
            "valign": "vcenter",
        })
        fmt_centro_gris = workbook.add_format({
            "font_name": "Helvetica Neue",
            "font_size": 10,
            "font_color": "#203D30",
            "bg_color": "#D9D9D9",
            "align": "center",
            "valign": "vcenter",
        })
        fmt_texto_blanco = workbook.add_format({
            "font_name": "Helvetica Neue",
            "font_size": 10,
            "font_color": "#203D30",
            "bg_color": "#FFFFFF",
            "align": "left",
            "valign": "vcenter",
        })
        fmt_centro_blanco = workbook.add_format({
            "font_name": "Helvetica Neue",
            "font_size": 10,
            "font_color": "#203D30",
            "bg_color": "#FFFFFF",
            "align": "center",
            "valign": "vcenter",
        })

        # Anchos de columna exactos
        ws.set_column("A:A", 2.83)
        ws.set_column("B:B", 53.66)
        ws.set_column("C:C", 44.33)
        ws.set_column("D:D", 27.50)

        # Encabezados superiores
        ws.set_row(1, 21)
        ws.write("B2", "Control de players y playlists", fmt_titulo)
        ws.write("B3", "Players", fmt_subtitulo)
        ws.write("B5", f"Fecha del informe: {fecha_informe}", fmt_fecha)

        # Encabezados de tabla (Fila 6 -> índice 5)
        ws.set_row(5, 18)
        headers = ["NOMBRE DE PLAYER", "PLAYLIST", "CONEXION DEL PLAYER"]
        for idx, text in enumerate(headers):
            ws.write(5, idx + 1, text, fmt_header)

        # Escribir filas de datos alternando gris y blanco
        for row_idx, row in df_final.iterrows():
            excel_row = row_idx + 6
            ws.set_row(excel_row, 15)

            es_gris = (row_idx % 2 == 0)
            f_txt = fmt_texto_gris if es_gris else fmt_texto_blanco
            f_ctr = fmt_centro_gris if es_gris else fmt_centro_blanco

            ws.write(excel_row, 1, row["NOMBRE DE PLAYER"], f_txt)
            ws.write(excel_row, 2, row["PLAYLIST"], f_txt)
            ws.write(excel_row, 3, row["CONEXION DEL PLAYER"], f_ctr)

        # Autofiltro sobre la tabla
        if not df_final.empty:
            ws.autofilter(5, 1, 5 + len(df_final), 3)

    # Nombre sugerido: Reporte DD-MM-YY.xlsx
    fecha_corta = fecha_informe.replace("/", "-")
    partes = fecha_corta.split("-")
    if len(partes) == 3 and len(partes[2]) == 4:
        fecha_corta = f"{partes[0]}-{partes[1]}-{partes[2][2:]}"
    nombre_archivo = f"Reporte {fecha_corta}.xlsx"

    return output.getvalue(), df_final, nombre_archivo