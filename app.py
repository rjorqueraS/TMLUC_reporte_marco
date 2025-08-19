import io
from datetime import datetime
import unicodedata

import streamlit as st
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill, Font, Border, Side, Alignment
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="Coloreador de estados", layout="centered")
st.title("TMLUC – Coloreador de Estados (Streamlit)")

st.write(
    "Esta app reproduce **el mismo resultado** del script original: "
    "leyenda en filas 1–6, título en fila 8, encabezados en fila 10, datos desde fila 11, "
    "colores por estado, bordes finos y autofiltro."
)

# ======= Configuración de colores y estilos (idénticos) =======
COLORES = {
    "NO RECIBIDO": "FFFF0000",        # Rojo
    "EN REVISION": "FF00B0F0",        # Celeste
    "CON OBSERVACIONES": "FFFFFF00",  # Amarillo
    "REENVIADA": "FFFFA500",          # Naranja
    "CERTIFICADO": "FF337131",        # Verde oscuro
}

BORDE_FIN0 = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

LEYENDA = [
    ["ESTADO", "COMENTARIO", "RESPONSABLE"],
    ["NO RECIBIDO", "Sin documentación recibida.", "Contratista"],
    ["EN REVISION", "En proceso de revisión.", "Serres"],
    ["CON OBSERVACIONES", "Inconsistencias detectadas que deben ser subsanadas.", "Contratista"],
    ["REENVIADA", "Revisión de inconsistencias detectadas", "Serres"],
    ["CERTIFICADO", "Certificado emitido y disponible", "Serres"]
]

def normaliza_texto(x) -> str:
    """Convierte a string, hace strip y upper. (Sin eliminar tildes para mantener el mismo resultado)."""
    if x is None:
        return ""
    return str(x).strip().upper()

def procesar_wb(archivo_bytes: bytes, nombre_hoja: str | None = None) -> bytes:
    """
    Reproduce la misma lógica del script original:
    - Toma la hoja activa (o la elegida)
    - Crea libro nuevo
    - Escribe leyenda filas 1–6
    - Título en (8,2) y fecha en (8,3)
    - Copia encabezados en fila 10 y datos desde fila 11
    - Colorea celdas desde columna 4 si el valor coincide con estados
    - Aplica bordes finos y ajusta anchos
    - Autofiltro A10:última_col x última_fila
    - Devuelve XLSX en bytes
    """
    # Cargar workbook original desde bytes
    wb_original = load_workbook(io.BytesIO(archivo_bytes))
    hoja_original = wb_original[nombre_hoja] if (nombre_hoja and nombre_hoja in wb_original.sheetnames) else wb_original.active

    # Crear nuevo workbook
    wb = Workbook()
    hoja = wb.active

    # ---- Escribir leyenda (filas 1–6) ----
    for fila_idx, fila in enumerate(LEYENDA, start=1):
        for col_idx, valor in enumerate(fila, start=1):
            c = hoja.cell(row=fila_idx, column=col_idx, value=valor)
            if fila_idx == 1:
                c.font = Font(bold=True)
                c.alignment = Alignment(horizontal="center")
            else:
                estado = normaliza_texto(fila[0])
                if col_idx == 1 and estado in COLORES:
                    c.fill = PatternFill(
                        start_color=COLORES[estado],
                        end_color=COLORES[estado],
                        fill_type="solid"
                    )
            c.border = BORDE_FIN0

    # ---- Título con fecha (fila 8) ----
    hoja.cell(row=8, column=2, value="ESTATUS ACTUALIZADO").font = Font(bold=True)
    hoja.cell(row=8, column=3, value=datetime.now().strftime("%Y-%m-%d"))

    # ---- Copiar encabezados originales a fila 10 ----
    for col_idx, col in enumerate(hoja_original.iter_cols(min_row=1, max_row=1), start=1):
        c = hoja.cell(row=10, column=col_idx, value=col[0].value)
        c.font = Font(bold=True)
        c.border = BORDE_FIN0

    # ---- Copiar datos y colorear (desde fila 11) ----
    for row_idx, row in enumerate(hoja_original.iter_rows(min_row=2), start=11):
        for col_idx, cell in enumerate(row, start=1):
            valor_original = cell.value
            c_nuevo = hoja.cell(row=row_idx, column=col_idx, value=valor_original)

            # MISMA REGLA: desde la 4ta columna, colorear si coincide con un estado
            if col_idx >= 4:
                text_norm = normaliza_texto(valor_original)
                if text_norm in COLORES:
                    c_nuevo.fill = PatternFill(
                        start_color=COLORES[text_norm],
                        end_color=COLORES[text_norm],
                        fill_type="solid"
                    )
            c_nuevo.border = BORDE_FIN0

    # ---- Ajustar anchos de columna (misma lógica) ----
    for col_idx in range(1, hoja.max_column + 1):
        max_length = 0
        col_letter = get_column_letter(col_idx)
        for row in hoja.iter_rows(min_row=1, max_row=hoja.max_row, min_col=col_idx, max_col=col_idx):
            for cell in row:
                try:
                    if cell.value is not None:
                        length = len(str(cell.value))
                        if length > max_length:
                            max_length = length
                except Exception:
                    pass
        hoja.column_dimensions[col_letter].width = (max_length + 2)

    # ---- Autofiltro (idéntico criterio) ----
    ultima_columna = hoja_original.max_column
    hoja.auto_filter.ref = f"A10:{get_column_letter(ultima_columna)}{hoja.max_row}"

    # ---- Guardar a bytes con timestamp en nombre sugerido ----
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()

# ================== UI ==================
st.subheader("1) Cargar archivo de entrada (.xlsx)")
up = st.file_uploader("Selecciona el archivo", type=["xlsx"])

sheet_to_use = None
if up is not None:
    try:
        # Pre-lee para ofrecer selector de hoja (opcional)
        wb_tmp = load_workbook(up, read_only=True)
        sheets = wb_tmp.sheetnames
        sheet_to_use = st.selectbox("Hoja a procesar", sheets, index=sheets.index(wb_tmp.active.title))
        # reset file pointer after read_only load
        up.seek(0)
    except Exception as e:
        st.warning(f"No fue posible listar hojas ({e}). Se usará la hoja activa por defecto.")
        sheet_to_use = None

if up is not None:
    if st.button("Procesar y generar Excel coloreado"):
        try:
            out_bytes = procesar_wb(up.read(), nombre_hoja=sheet_to_use)
            timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M")
            suggested_name = f"TMLUC_CONQUISTADORES_EVOLUTIVO_CERTIFICACION_COLOREADO_{timestamp}.xlsx"
            st.success("¡Archivo generado!")
            st.download_button(
                "⤓ Descargar archivo",
                data=out_bytes,
                file_name=suggested_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        except Exception as e:
            st.error(f"Ocurrió un error al procesar: {e}")
else:
    st.info("Sube un archivo .xlsx para habilitar el procesamiento.")
