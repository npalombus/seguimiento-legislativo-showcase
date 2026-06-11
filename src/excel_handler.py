"""
excel_handler.py
================
Seguimiento Legislativo
Lector y Escritor de Excel

Lee los boletines desde la planilla, llama a senado_core.py
para obtener el estado actualizado, y escribe los resultados
de vuelta en la hoja 'Boletines'.

Siempre crea un respaldo con timestamp antes de modificar el archivo.
"""

import openpyxl
import shutil
import sys
import os
from datetime import datetime
from pathlib import Path
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter

sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..'))
from src.senado_core import fetch_bill_status


# ---------------------------------------------------------------------------
# CONSTANTES — columnas de la hoja 'Boletines'
# ---------------------------------------------------------------------------

COL_BOLETIN        = 1   # A — leemos esto
COL_CAMARA_ACTUAL  = 5   # E — actualizamos
COL_ESTADO         = 6   # F — actualizamos
COL_COMISION       = 7   # G — actualizamos
COL_URGENCIA       = 8   # H — actualizamos
COL_ACTUALIZACION  = 13  # M — ponemos la fecha de hoy

HOJA_BOLETINES     = "Boletines"
FILA_INICIO        = 3   # Las primeras 2 filas son título y encabezados

# Encabezados esperados en la fila 2 — si no coinciden, la planilla fue
# modificada estructuralmente y no es seguro escribir en ella
ENCABEZADOS_ESPERADOS = {
    COL_BOLETIN:        "Boletín",
    COL_CAMARA_ACTUAL:  "Cámara Actual",
    COL_ESTADO:         "Estado",
    COL_COMISION:       "Comisión Actual",
    COL_URGENCIA:       "Urgencia",
    COL_ACTUALIZACION:  "Últ. Actualización",
}

# Fill colors para urgencia
FILL_ROJO    = PatternFill(start_color="C00000", end_color="C00000", fill_type="solid")
FILL_BLANCO  = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
FILL_GRIS    = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")

# Fonts — Arial 9 with explicit color so a prior white-text-on-red cell
# doesn't become invisible when the fill changes back to white/gray
FONT_ROJO    = Font(name="Arial", size=9, color="FFFFFF")   # white on dark red
FONT_DEFAULT = Font(name="Arial", size=9, color="000000")   # black on white/gray


# ---------------------------------------------------------------------------
# EXCEPCIONES
# ---------------------------------------------------------------------------

class ArchivoBloqueadoError(Exception):
    """El archivo Excel no se puede escribir (abierto en Excel o no existe)."""
    pass


class EstructuraInvalidaError(Exception):
    """La planilla no tiene la hoja o los encabezados esperados."""
    pass


# ---------------------------------------------------------------------------
# VERIFICACIÓN: el archivo debe ser escribible antes de empezar
# ---------------------------------------------------------------------------

def verificar_archivo_escribible(filepath: str) -> None:
    """
    Verifica que el archivo se pueda abrir para escritura.
    Windows bloquea los archivos abiertos en Excel, así que esto
    detecta el problema antes de gastar tiempo en llamadas a la API.
    """
    try:
        with open(filepath, "r+b"):
            pass
    except PermissionError:
        raise ArchivoBloqueadoError(
            "El archivo está abierto en Excel. Por favor ciérrelo y presione "
            "'Actualizar Planilla' nuevamente."
        )
    except FileNotFoundError:
        raise ArchivoBloqueadoError(
            "No se encontró el archivo. Verifique que no haya sido movido o "
            "renombrado."
        )


# ---------------------------------------------------------------------------
# VALIDACIÓN: la estructura de la planilla debe coincidir con lo esperado
# ---------------------------------------------------------------------------

def validar_estructura(filepath: str) -> None:
    """
    Verifica que exista la hoja 'Boletines' y que los encabezados de la
    fila 2 coincidan con lo esperado. Si alguien agregó, movió o renombró
    columnas, fallamos con un mensaje claro ANTES de escribir datos en
    columnas equivocadas.
    """
    wb = openpyxl.load_workbook(filepath, read_only=True)
    try:
        if HOJA_BOLETINES not in wb.sheetnames:
            hojas = ", ".join(wb.sheetnames)
            raise EstructuraInvalidaError(
                f"No se encontró la hoja '{HOJA_BOLETINES}'. "
                f"Hojas disponibles: {hojas}. "
                "Verifique que seleccionó el archivo correcto."
            )

        ws = wb[HOJA_BOLETINES]
        fila_encabezados = next(
            ws.iter_rows(min_row=2, max_row=2, values_only=True), None
        )

        for col, esperado in ENCABEZADOS_ESPERADOS.items():
            valor = None
            if fila_encabezados and col <= len(fila_encabezados):
                valor = fila_encabezados[col - 1]
            encontrado = str(valor).strip() if valor is not None else ""

            if encontrado.lower() != esperado.lower():
                letra = get_column_letter(col)
                mostrado = encontrado if encontrado else "(vacío)"
                raise EstructuraInvalidaError(
                    f"La estructura de la planilla no coincide: la columna "
                    f"{letra} debería decir '{esperado}' pero dice "
                    f"'{mostrado}'. Verifique que seleccionó el archivo "
                    "correcto y que no se han agregado, movido o "
                    "renombrado columnas."
                )
    finally:
        wb.close()


# ---------------------------------------------------------------------------
# BACKUP: Crear copia de seguridad antes de modificar
# ---------------------------------------------------------------------------

def crear_backup(filepath: str) -> str:
    original = Path(filepath)
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M")
    backup_name = f"{original.stem}_respaldo_{timestamp}{original.suffix}"
    backup_path = original.parent / backup_name
    shutil.copy2(filepath, backup_path)
    return str(backup_path)


# ---------------------------------------------------------------------------
# LEER: Extraer boletines y estado actual desde la planilla
# ---------------------------------------------------------------------------

def leer_boletines(filepath: str) -> list:
    """
    Lee boletín, estado y urgencia actuales desde la hoja 'Boletines'.
    Retorna lista de tuplas (fila, boletin, estado_anterior, urgencia_anterior).
    """
    wb = openpyxl.load_workbook(filepath)
    ws = wb[HOJA_BOLETINES]

    boletines = []
    for row in ws.iter_rows(min_row=FILA_INICIO, values_only=False):
        cell = row[COL_BOLETIN - 1]
        if cell.value and str(cell.value).strip():
            estado_anterior   = row[COL_ESTADO - 1].value or ""
            urgencia_anterior = row[COL_URGENCIA - 1].value or ""
            boletines.append((
                cell.row,
                str(cell.value).strip(),
                str(estado_anterior).strip(),
                str(urgencia_anterior).strip(),
            ))

    wb.close()
    return boletines


# ---------------------------------------------------------------------------
# HELPER: Extraer cámara desde el texto de etapa
# ---------------------------------------------------------------------------

def _extraer_camara(etapa: str) -> str:
    if not etapa:
        return ""
    if "C.Diputados" in etapa:
        return "Cámara de Diputados"
    if "Senado" in etapa:
        return "Senado"
    return etapa


# ---------------------------------------------------------------------------
# ESCRIBIR: Actualizar la planilla con los datos de la API
# ---------------------------------------------------------------------------

def escribir_resultados(filepath: str, resultados: list, filas: list) -> None:
    wb = openpyxl.load_workbook(filepath)
    ws = wb[HOJA_BOLETINES]
    hoy = datetime.now().strftime("%d/%m/%Y")

    for fila, data in zip(filas, resultados):
        if data["success"]:
            urgencia = data["urgencia_actual"] or ""

            # Rojo solo si es Suma urgencia, blanco para todo lo demás
            urgencia_cell       = ws.cell(row=fila, column=COL_URGENCIA)
            urgencia_cell.value = urgencia
            if urgencia == "Suma urgencia":
                urgencia_cell.fill = FILL_ROJO
                urgencia_cell.font = FONT_ROJO
            elif fila % 2 == 0:
                urgencia_cell.fill = FILL_GRIS
                urgencia_cell.font = FONT_DEFAULT
            else:
                urgencia_cell.fill = FILL_BLANCO
                urgencia_cell.font = FONT_DEFAULT

            ws.cell(row=fila, column=COL_ESTADO).value        = data["etapa"]
            ws.cell(row=fila, column=COL_CAMARA_ACTUAL).value = _extraer_camara(data["etapa"])
            ws.cell(row=fila, column=COL_COMISION).value      = data["subetapa"]
            ws.cell(row=fila, column=COL_ACTUALIZACION).value = hoy
        # Si la consulta falló, la fila se deja intacta: se conserva el
        # último dato bueno en vez de sobreescribirlo con un error.

    try:
        wb.save(filepath)
    except PermissionError:
        raise ArchivoBloqueadoError(
            "El archivo fue abierto en Excel durante la actualización. "
            "Ciérrelo y presione 'Actualizar Planilla' nuevamente."
        )
    finally:
        wb.close()


# ---------------------------------------------------------------------------
# FUNCIÓN PRINCIPAL — soporta callbacks del GUI
# ---------------------------------------------------------------------------

def actualizar_planilla(filepath: str, log_callback=None, progress_callback=None) -> dict:
    """
    Función principal que el GUI llamará al presionar "Actualizar".
    log_callback(msg)        — envía texto al log del GUI en tiempo real.
    progress_callback(float) — actualiza la barra de progreso (0.0 a 1.0).
    """
    verificar_archivo_escribible(filepath)
    validar_estructura(filepath)

    def log(msg):
        print(msg)
        if log_callback:
            log_callback(msg)

    log("[1/4] Creando respaldo...")
    backup_path = crear_backup(filepath)
    log(f"  Respaldo creado: {os.path.basename(backup_path)}")

    log("[2/4] Leyendo boletines desde la planilla...")
    filas_boletines      = leer_boletines(filepath)
    filas                = [f[0] for f in filas_boletines]
    numeros              = [f[1] for f in filas_boletines]
    estados_anteriores   = [f[2] for f in filas_boletines]
    urgencias_anteriores = [f[3] for f in filas_boletines]
    log(f"  {len(numeros)} boletines encontrados.")

    log("[3/4] Consultando API del Senado...")
    total = len(numeros)
    resultados = []
    for index, boletin in enumerate(numeros, start=1):
        log(f"  [{index}/{total}] Consultando boletín {boletin} ...")
        data = fetch_bill_status(boletin)
        if data["success"]:
            log(f"    OK  ->  {data['etapa']}")
        else:
            log(f"    ERROR  ->  {data['error']}")
        resultados.append(data)
        if progress_callback:
            progress_callback(index / total * 0.9)

    log("[4/4] Escribiendo resultados en la planilla...")
    escribir_resultados(filepath, resultados, filas)

    # Comparar antes y después para el resumen visual
    cambios = []
    for i, data in enumerate(resultados):
        if not data["success"]:
            continue
        estado_nuevo   = (data["etapa"] or "").strip()
        urgencia_nueva = (data["urgencia_actual"] or "").strip()
        hubo_cambio = (
            estado_nuevo   != estados_anteriores[i].strip() or
            urgencia_nueva != urgencias_anteriores[i].strip()
        )
        cambios.append({
            "boletin":           numeros[i],
            "titulo":            data["titulo"],
            "estado_anterior":   estados_anteriores[i],
            "estado_nuevo":      estado_nuevo,
            "urgencia_anterior": urgencias_anteriores[i],
            "urgencia_nueva":    urgencia_nueva,
            "cambio":            hubo_cambio,
        })

    # Boletines cuya consulta falló (la fila quedó sin tocar en la planilla)
    fallidos = [
        {"boletin": numeros[i], "error": r["error"]}
        for i, r in enumerate(resultados)
        if not r["success"]
    ]

    exitosos = sum(1 for r in resultados if r["success"])
    errores  = len(resultados) - exitosos
    log(f"  {exitosos} actualizados, {errores} errores.")

    return {
        "total":     total,
        "exitosos":  exitosos,
        "errores":   errores,
        "backup":    backup_path,
        "cambios":   cambios,
        "fallidos":  fallidos,
        "timestamp": datetime.now().isoformat(timespec="seconds"),
    }


# ---------------------------------------------------------------------------
# DIAGNÓSTICO: Prueba de Fase 2
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    ARCHIVO = "sample_tracker.xlsx"
    actualizar_planilla(ARCHIVO)