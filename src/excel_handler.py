"""
excel_handler.py
================
Seguimiento Legislativo
Fase 2: Lector y Escritor de Excel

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
COL_NOMBRE         = 2   # B — rellenamos solo si está vacío (campo estático)
COL_TIPO           = 3   # C — rellenamos solo si está vacío (campo estático)
COL_CAMARA_ORIGEN  = 4   # D — rellenamos solo si está vacío (campo estático)
COL_CAMARA_ACTUAL  = 5   # E — actualizamos
COL_ESTADO         = 6   # F — actualizamos
COL_COMISION       = 7   # G — actualizamos
COL_URGENCIA       = 8   # H — actualizamos
COL_ACTUALIZACION  = 13  # M — fecha del último movimiento del proyecto

HOJA_BOLETINES     = "Boletines"
FILA_INICIO        = 3   # Las primeras 2 filas son título y encabezados

# Encabezados esperados en la fila 2 — si no coinciden, la planilla fue
# modificada estructuralmente y no es seguro escribir en ella
ENCABEZADOS_ESPERADOS = {
    COL_BOLETIN:        "Boletín",
    COL_NOMBRE:         "Nombre Proyecto",
    COL_TIPO:           "Tipo",
    COL_CAMARA_ORIGEN:  "Cámara Origen",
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
# CONSTANTES — retención de respaldos
# ---------------------------------------------------------------------------

RESPALDOS_A_CONSERVAR = 20   # cuántos respaldos por planilla se conservan (los más nuevos)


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
    # Resolución a SEGUNDOS: dos respaldos en el mismo minuto ya no colisionan
    # (mismo nombre -> shutil.copy2 sobrescribiría y se perdería un respaldo).
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    backup_name = f"{original.stem}_respaldo_{timestamp}{original.suffix}"

    # Guardar el respaldo en una subcarpeta "Respaldos_Seguimiento" para no saturar la
    # carpeta del archivo original. Si la subcarpeta no se puede crear (por
    # permisos u otra razón), se usa la carpeta del archivo como alternativa.
    try:
        carpeta_respaldos = original.parent / "Respaldos_Seguimiento"
        carpeta_respaldos.mkdir(exist_ok=True)
    except Exception:
        carpeta_respaldos = original.parent

    backup_path = carpeta_respaldos / backup_name
    shutil.copy2(filepath, backup_path)
    podar_respaldos(carpeta_respaldos, original.stem, original.suffix, proteger=backup_path)
    return str(backup_path)


# ---------------------------------------------------------------------------
# BACKUP: Podar respaldos antiguos (conservar solo los más recientes)
# ---------------------------------------------------------------------------

def podar_respaldos(carpeta, stem, suffix, keep=RESPALDOS_A_CONSERVAR, proteger=None):
    """
    Elimina los respaldos más antiguos de UNA sola carpeta, conservando los
    `keep` más recientes. Función aislada y aditiva: no toca la lógica de
    crear_backup. Nunca lanza: ante cualquier error registra en stderr y retorna.

    - Busca SOLO dentro de `carpeta`, con el MISMO patrón que usa restaurar:
      f"{stem}_respaldo_*{suffix}". Nunca recorre varias carpetas ni la raíz.
    - Ordena por NOMBRE de archivo descendente (el timestamp del nombre ordena
      cronológicamente; mtime no sirve porque shutil.copy2 copia el mtime del
      origen y OneDrive lo reescribe).
    - Conserva los `keep` más nuevos y borra el resto (la cola = los más viejos).
    """
    try:
        carpeta = Path(carpeta)
        patron = f"{stem}_respaldo_*{suffix}"
        candidatos = list(carpeta.glob(patron))

        # Guarda: sin coincidencias, o sin excedente sobre el tope -> no borrar nada.
        if not candidatos or len(candidatos) <= keep:
            return

        # Path resuelto del respaldo recién creado, para no borrarlo jamás.
        proteger_resuelto = Path(proteger).resolve() if proteger else None

        # Orden por NOMBRE descendente = del más reciente al más antiguo.
        candidatos.sort(key=lambda p: p.name, reverse=True)

        # Se conservan los primeros `keep`; la cola (los más viejos) se borra.
        for ruta in candidatos[keep:]:
            try:
                # Guarda: nunca borrar el respaldo recién creado (el protegido).
                if proteger_resuelto is not None and ruta.resolve() == proteger_resuelto:
                    continue
                # Guarda (cinturón y tirantes): solo borrar archivos de respaldo.
                if "_respaldo_" not in ruta.name:
                    continue
                # Guarda: solo archivos regulares; nunca carpetas ni symlinks.
                if ruta.is_symlink() or not ruta.is_file():
                    continue
                ruta.unlink()
            except PermissionError as exc:
                # Archivo bloqueado o en uso (p.ej. sincronizando en la nube):
                # se registra y se continúa con el resto.
                print(f"[excel_handler] podar_respaldos no pudo borrar {ruta.name}: {exc}", file=sys.stderr)
                continue
            except Exception as exc:
                print(f"[excel_handler] podar_respaldos error con {ruta.name}: {exc}", file=sys.stderr)
                continue
    except Exception as exc:
        # Ninguna falla de poda debe romper crear_backup ni la aplicación.
        print(f"[excel_handler] podar_respaldos falló: {exc}", file=sys.stderr)


# ---------------------------------------------------------------------------
# LEER: Extraer boletines y estado actual desde la planilla
# ---------------------------------------------------------------------------

def leer_boletines(filepath: str) -> list:
    """
    Lee boletín, estado, urgencia, cámara actual y comisión actuales desde la
    hoja 'Boletines'.
    Retorna lista de tuplas (fila, boletin, estado_anterior, urgencia_anterior,
    camara_anterior, comision_anterior).
    """
    wb = openpyxl.load_workbook(filepath)
    ws = wb[HOJA_BOLETINES]

    boletines = []
    for row in ws.iter_rows(min_row=FILA_INICIO, values_only=False):
        cell = row[COL_BOLETIN - 1]
        if cell.value and str(cell.value).strip():
            estado_anterior   = row[COL_ESTADO - 1].value or ""
            urgencia_anterior = row[COL_URGENCIA - 1].value or ""
            camara_anterior   = row[COL_CAMARA_ACTUAL - 1].value or ""
            comision_anterior = row[COL_COMISION - 1].value or ""
            boletines.append((
                cell.row,
                str(cell.value).strip(),
                str(estado_anterior).strip(),
                str(urgencia_anterior).strip(),
                str(camara_anterior).strip(),
                str(comision_anterior).strip(),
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

def escribir_una_fila(ws, fila: int, data: dict) -> None:
    """
    Escribe los datos de UN boletín en UNA fila ya identificada, usando el
    MISMO mapeo campo->columna que escribir_resultados (campos dinámicos +
    relleno-solo-si-vacío para los estáticos). NO abre ni guarda el archivo:
    el llamador es dueño de load/save (igual que el patrón por lotes).

    OJO MANTENIMIENTO: este mapeo es un espejo del bloque por-fila dentro de
    escribir_resultados. Si cambias columnas o campos en uno, actualiza el otro.
    """
    if not data["success"]:
        # Consulta fallida: no se escribe nada (se conserva el dato bueno).
        return

    # Urgencia (H): dinámico, solo si la API entrega valor.
    urgencia = data["urgencia_actual"]
    if urgencia and str(urgencia).strip():
        ws.cell(row=fila, column=COL_URGENCIA).value = urgencia

    # Estado (F) + Cámara Actual (E): derivan de etapa; solo si viene etapa.
    etapa = data["etapa"]
    if etapa and str(etapa).strip():
        ws.cell(row=fila, column=COL_ESTADO).value        = etapa
        ws.cell(row=fila, column=COL_CAMARA_ACTUAL).value = _extraer_camara(etapa)

    # Comisión (G): dinámico, solo si viene valor.
    subetapa = data["subetapa"]
    if subetapa and str(subetapa).strip():
        ws.cell(row=fila, column=COL_COMISION).value = subetapa

    # Últ. Actualización (M): fecha del último movimiento, verbatim (sin reformatear).
    ultimo_mov = data["ultimo_tramite_fecha"]
    if ultimo_mov and str(ultimo_mov).strip():
        ws.cell(row=fila, column=COL_ACTUALIZACION).value = ultimo_mov

    # Tipo (C): estático, relleno-solo-si-vacío.
    tipo_cell = ws.cell(row=fila, column=COL_TIPO)
    if tipo_cell.value is None or str(tipo_cell.value).strip() == "":
        tipo = data["iniciativa"]
        if tipo and str(tipo).strip():
            tipo_cell.value = tipo

    # Cámara Origen (D): estático, relleno-solo-si-vacío.
    camara_origen_cell = ws.cell(row=fila, column=COL_CAMARA_ORIGEN)
    if camara_origen_cell.value is None or str(camara_origen_cell.value).strip() == "":
        camara_origen = _extraer_camara(data["camara_origen"])
        if camara_origen and str(camara_origen).strip():
            camara_origen_cell.value = camara_origen

    # Nombre Proyecto (B): estático, relleno-solo-si-vacío.
    nombre_cell = ws.cell(row=fila, column=COL_NOMBRE)
    if nombre_cell.value is None or str(nombre_cell.value).strip() == "":
        titulo = data["titulo"]
        if titulo and str(titulo).strip():
            nombre_cell.value = titulo


# OJO MANTENIMIENTO: el bloque por-fila de abajo es espejo de escribir_una_fila. Si cambias el mapeo, actualiza ambos.
def escribir_resultados(filepath: str, resultados: list, filas: list) -> None:
    wb = openpyxl.load_workbook(filepath)
    ws = wb[HOJA_BOLETINES]

    for fila, data in zip(filas, resultados):
        if data["success"]:
            # Urgencia: campo dinámico. Solo se escribe si la API entrega un valor;
            # si falta, se deja la celda intacta (conserva el último dato bueno).
            # (El coloreo rojo/zebra se eliminó: ya no se usa; las celdas rojas
            # existentes se dejan tal cual.)
            urgencia = data["urgencia_actual"]
            if urgencia and str(urgencia).strip():
                ws.cell(row=fila, column=COL_URGENCIA).value = urgencia

            # Estado y Cámara Actual derivan de data["etapa"]. Si la API no entrega
            # etapa, se dejan ambas celdas intactas (no se borra el dato bueno).
            etapa = data["etapa"]
            if etapa and str(etapa).strip():
                ws.cell(row=fila, column=COL_ESTADO).value        = etapa
                ws.cell(row=fila, column=COL_CAMARA_ACTUAL).value = _extraer_camara(etapa)

            # Comisión: dinámico. Solo se escribe si viene valor; si falta, intacta.
            subetapa = data["subetapa"]
            if subetapa and str(subetapa).strip():
                ws.cell(row=fila, column=COL_COMISION).value = subetapa

            # Últ. Actualización: fecha del último movimiento del proyecto
            # (string dd/mm/yyyy, tal como venía de la API). Es dinámica: se
            # actualiza en cada corrida. Pero si la API no entrega fecha, se
            # deja la celda intacta para conservar el último valor bueno.
            ultimo_mov = data["ultimo_tramite_fecha"]
            if ultimo_mov and str(ultimo_mov).strip():
                ws.cell(row=fila, column=COL_ACTUALIZACION).value = ultimo_mov

            # Campos estáticos (Tipo, Cámara Origen): a diferencia de los
            # campos de arriba, NO se sobreescriben en cada corrida. Se
            # rellenan una sola vez, solo si la celda está vacía. Si ya
            # tienen un valor, se respeta lo que escribió el usuario.
            tipo_cell = ws.cell(row=fila, column=COL_TIPO)
            if tipo_cell.value is None or str(tipo_cell.value).strip() == "":
                tipo = data["iniciativa"]
                if tipo and str(tipo).strip():
                    tipo_cell.value = tipo

            camara_origen_cell = ws.cell(row=fila, column=COL_CAMARA_ORIGEN)
            if camara_origen_cell.value is None or str(camara_origen_cell.value).strip() == "":
                camara_origen = _extraer_camara(data["camara_origen"])
                if camara_origen and str(camara_origen).strip():
                    camara_origen_cell.value = camara_origen

            # Nombre Proyecto: mismo criterio fill-blank-only que Tipo/Cámara
            # Origen — se rellena solo si la celda está vacía, nunca se
            # sobreescribe el nombre curado por el usuario.
            nombre_cell = ws.cell(row=fila, column=COL_NOMBRE)
            if nombre_cell.value is None or str(nombre_cell.value).strip() == "":
                titulo = data["titulo"]
                if titulo and str(titulo).strip():
                    nombre_cell.value = titulo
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

def actualizar_planilla(filepath: str, log_callback=None, progress_callback=None, crear_respaldo=True) -> dict:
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

    backup_path = None
    if crear_respaldo:
        log("[1/4] Creando respaldo...")
        backup_path = crear_backup(filepath)
        log(f"  Respaldo creado: {os.path.basename(backup_path)}")

    log("[2/4] Leyendo boletines desde la planilla...")
    filas_boletines      = leer_boletines(filepath)
    filas                = [f[0] for f in filas_boletines]
    numeros              = [f[1] for f in filas_boletines]
    estados_anteriores   = [f[2] for f in filas_boletines]
    urgencias_anteriores = [f[3] for f in filas_boletines]
    camaras_anteriores    = [f[4] for f in filas_boletines]
    comisiones_anteriores = [f[5] for f in filas_boletines]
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
        # Valores nuevos de cámara y comisión, calculados IGUAL que en la escritura.
        camara_cruda   = (data["etapa"] or "").strip()
        camara_nueva   = _extraer_camara(camara_cruda) if camara_cruda else ""
        comision_nueva = (data["subetapa"] or "").strip()
        # Un campo "cambió" solo si el valor nuevo viene PRESENTE (no vacío) y difiere
        # del anterior. Refleja el guard de escritura: si la API no entrega el campo,
        # la celda no se toca, así que no es un cambio real (evita falsos "a blanco").
        cambio_estado   = bool(estado_nuevo)   and estado_nuevo   != estados_anteriores[i].strip()
        cambio_urgencia = bool(urgencia_nueva) and urgencia_nueva != urgencias_anteriores[i].strip()
        cambio_camara   = bool(camara_nueva)   and camara_nueva   != camaras_anteriores[i].strip()
        cambio_comision = bool(comision_nueva) and comision_nueva != comisiones_anteriores[i].strip()
        hubo_cambio = cambio_estado or cambio_urgencia or cambio_camara or cambio_comision
        cambios.append({
            "boletin":           numeros[i],
            "titulo":            data["titulo"],
            "estado_anterior":   estados_anteriores[i],
            "estado_nuevo":      estado_nuevo,
            "urgencia_anterior": urgencias_anteriores[i],
            "urgencia_nueva":    urgencia_nueva,
            "camara_anterior":   camaras_anteriores[i],
            "camara_nueva":      camara_nueva,
            "comision_anterior": comisiones_anteriores[i],
            "comision_nueva":    comision_nueva,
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
# AGREGAR: Escribir un nuevo boletín en la columna A
# ---------------------------------------------------------------------------

def agregar_boletin_a_planilla(filepath: str, numero: str) -> int:
    """
    Escribe `numero` (string, ej. "16552-12") en la fila SIGUIENTE a la última
    con cualquier dato (A..M), a partir de FILA_INICIO. Devuelve la fila escrita.
    NO valida ni deduplica — eso lo hace el bridge antes de llamar aquí.
    Hace su propia guarda de archivo bloqueado, igual que escribir_resultados.
    """
    wb = openpyxl.load_workbook(filepath)
    ws = wb[HOJA_BOLETINES]

    # Punto de inserción = fila SIGUIENTE a la ÚLTIMA fila con CUALQUIER dato en
    # A..M (no la primera con A vacía). Una fila con datos en B–M pero A vacía está
    # OCUPADA; escribir el número ENCIMA lo asociaría a datos ajenos (corrupción
    # silenciosa). Mismo criterio que agregar_boletines_a_planilla (lote).
    ultima_con_dato = FILA_INICIO - 1
    for fila in range(FILA_INICIO, ws.max_row + 1):
        tiene_dato = any(
            str(ws.cell(row=fila, column=c).value or "").strip() != ""
            for c in range(COL_BOLETIN, COL_ACTUALIZACION + 1)
        )
        if tiene_dato:
            ultima_con_dato = fila
    fila_destino = ultima_con_dato + 1

    # Escribir el número TAL CUAL (sin quitar el sufijo: la columna A guarda la
    # forma con sufijo, ej. "16552-12").
    ws.cell(row=fila_destino, column=COL_BOLETIN).value = numero

    # Guardar con la MISMA guarda que escribir_resultados: si el archivo está
    # abierto en Excel, avisar en español y cerrar el libro pase lo que pase.
    try:
        wb.save(filepath)
    except PermissionError:
        raise ArchivoBloqueadoError(
            "El archivo fue abierto en Excel al agregar el boletín. "
            "Ciérrelo e intente nuevamente."
        )
    finally:
        wb.close()

    return fila_destino


# ---------------------------------------------------------------------------
# AGREGAR (LOTE): Escribir varios boletines en la columna A de una sola vez
# ---------------------------------------------------------------------------

def agregar_boletines_a_planilla(filepath: str, numeros: list) -> list:
    """
    Escribe una LISTA de números de boletín en la columna A, en UNA sola
    apertura → escribe todos → UN solo guardado. Versión por lotes de
    agregar_boletin_a_planilla (que abre/guarda en CADA llamada). NO valida
    ni deduplica — eso lo hace el bridge antes de llamar aquí. Devuelve la
    lista de filas escritas (en el mismo orden que `numeros`).
    """
    # Nada que escribir: ni siquiera abrimos el libro.
    if not numeros:
        return []

    wb = openpyxl.load_workbook(filepath)
    ws = wb[HOJA_BOLETINES]

    filas_escritas = []

    # Punto de inserción = fila SIGUIENTE a la ÚLTIMA fila con CUALQUIER dato (no
    # la primera con A vacía, ni solo la última con A llena). Una fila está OCUPADA
    # aunque su columna A esté vacía: p.ej. tiene Nombre/Estado en B–M pero el
    # usuario borró el número, o aún no se rellenó. Escribir un número nuevo ENCIMA
    # de esa fila lo asociaría a datos B–M ajenos (corrupción silenciosa). Por eso
    # "ocupada" = algún dato en CUALQUIER columna A..M, no solo en A.
    # Se escanea UNA sola vez; ws.max_row no cambia hasta guardar.
    ultima_con_dato = FILA_INICIO - 1
    for f in range(FILA_INICIO, ws.max_row + 1):
        tiene_dato = any(
            str(ws.cell(row=f, column=c).value or "").strip() != ""
            for c in range(COL_BOLETIN, COL_ACTUALIZACION + 1)
        )
        if tiene_dato:
            ultima_con_dato = f
    fila = ultima_con_dato + 1

    # Escribir consecutivamente desde la primera fila libre tras la última entrada
    # (fila, fila+1, …). Cada número se escribe TAL CUAL (sin quitar el sufijo,
    # igual que el singular).
    for numero in numeros:
        ws.cell(row=fila, column=COL_BOLETIN).value = numero
        filas_escritas.append(fila)
        fila += 1

    # Guardar UNA sola vez, con la MISMA guarda que el singular: si el archivo
    # está abierto en Excel, avisar en español y cerrar el libro pase lo que pase.
    try:
        wb.save(filepath)
    except PermissionError:
        raise ArchivoBloqueadoError(
            "El archivo fue abierto en Excel al agregar los boletines. "
            "Ciérrelo e intente nuevamente."
        )
    finally:
        wb.close()

    return filas_escritas