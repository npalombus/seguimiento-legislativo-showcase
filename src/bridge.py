"""
bridge.py
=========
Seguimiento Legislativo (pywebview)
Capa puente (js_api) entre la UI web (index.html + app.js) y el motor Python.

NO toca el motor: importa y llama actualizar_planilla con el CONTRATO EXACTO.

JS -> Python (la página llama window.pywebview.api.<nombre>):
  - seleccionar_archivo, abrir_planilla, iniciar_actualizacion, obtener_config.
  - La actualización corre en un hilo daemon (la llamada es bloqueante) para
    que la webview nunca se congele.

Python -> JS (empujado vía _push / window.evaluate_js):
  - onLog, onProgress, onDone, onError, onConfig. Cada argumento se serializa
    SIEMPRE con json.dumps (comillas/saltos/acentos en títulos o errores no
    pueden romper la llamada JS).

Config: la página la PIDE (pull) llamando obtener_config() en pywebviewready;
ya no se empuja en el evento `loaded`. El logo va embebido en base64 en
index.html (no hay método de logo en el puente).

app.py crea la ventana, inyecta esta Api como js_api y le pasa la ventana
(set_window).
"""

import os
import sys
import json
import base64
import threading
import subprocess
import shutil
from pathlib import Path
from datetime import datetime

import webview
import openpyxl

# El motor importa como paquete (from src...). Aseguramos que la raíz del repo
# esté en sys.path para que la importación resuelva sin importar el CWD.
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from src.excel_handler import (
    actualizar_planilla,
    ArchivoBloqueadoError,
    EstructuraInvalidaError,
    crear_backup,
    verificar_archivo_escribible,
    validar_estructura,
    agregar_boletines_a_planilla,
    escribir_una_fila,
    HOJA_BOLETINES,
    leer_boletines,
)
from src.senado_core import fetch_bill_status, extract_numeric_boletin


# ---------------------------------------------------------------------------
# CONFIGURACIÓN — recordar el último archivo
# ---------------------------------------------------------------------------
# Se guarda en el HOME del usuario: el .exe y _MEIPASS son de solo lectura.

CONFIG_PATH = Path.home() / ".seguimiento_tracker_config.json"


# ---------------------------------------------------------------------------
# ASSETS — resolución de rutas (empaquetado PyInstaller _MEIPASS y desde el código)
# ---------------------------------------------------------------------------

def resource_path(relative_path):
    """
    Ruta correcta al recurso en desarrollo y empaquetado con PyInstaller
    (que extrae a sys._MEIPASS en runtime).
    """
    if hasattr(sys, "_MEIPASS"):
        base = sys._MEIPASS
    else:
        base = os.path.join(os.path.dirname(__file__), "..")
    return os.path.join(base, relative_path)


# ---------------------------------------------------------------------------
# API — clase pasada como js_api a la ventana de pywebview
# ---------------------------------------------------------------------------

class Api:
    """
    Métodos públicos (sin guion bajo) quedan expuestos a JS como
    window.pywebview.api.<nombre>. Los métodos con guion bajo son internos.
    """

    def __init__(self, window=None):
        self._window = window        # referencia a la ventana (para evaluate_js / diálogos)
        self.filepath = None        # ruta absoluta del .xlsx seleccionado/recordado
        self._running = False       # hay una actualización en curso

    # -- ventana ------------------------------------------------------------

    def set_window(self, window):
        """app.py llama esto tras crear la ventana."""
        self._window = window

    def icon_path(self):
        """Ruta del ícono para que app.py la use al crear la ventana (no aquí)."""
        return resource_path("assets/app_icon.ico")

    # =======================================================================
    # PUSH Python -> JS  (siempre desde aquí; cada arg pasa por json.dumps)
    # =======================================================================

    def _push(self, js):
        """
        Ejecuta JS en la página, tolerando que la ventana aún no exista o no
        esté lista. Nunca lanza: si falla, solo registra en stderr.
        """
        win = self._window
        if win is None:
            print("[bridge] window no disponible; push omitido:", js[:80], file=sys.stderr)
            return
        try:
            win.evaluate_js(js)
        except Exception as exc:
            print(f"[bridge] evaluate_js falló: {exc}", file=sys.stderr)

    def _log(self, msg):
        """log_callback del motor -> window.onLog(str). Recibe UN str; solo se muestra."""
        self._push(f"window.onLog({json.dumps(msg)})")

    def _progress(self, v):
        """progress_callback del motor -> window.onProgress(float). 0.0-0.9 (tope del motor)."""
        self._push(f"window.onProgress({json.dumps(v)})")

    # =======================================================================
    # WORKER — corre el motor en un hilo daemon (la llamada es BLOQUEANTE)
    # =======================================================================

    def _run_update(self, crear_respaldo=True):
        """
        Hilo daemon. Llama al motor con el CONTRATO EXACTO y marshalea todo
        resultado/error de vuelta a JS vía evaluate_js. Captura las dos
        excepciones propias por separado y luego un genérico; NUNCA deja
        escapar una excepción del hilo, y siempre baja la bandera _running.
        """
        try:
            resultado = actualizar_planilla(
                self.filepath,
                log_callback=self._log,
                progress_callback=self._progress,
                crear_respaldo=crear_respaldo,
            )
            # dict completo SIN tocar: total/exitosos/errores/backup/cambios/
            # fallidos/timestamp. La UI fija el 100% final (no lo hacemos aquí).
            self._push(f"window.onDone({json.dumps(resultado)})")

        except ArchivoBloqueadoError as exc:
            # Mensaje en español orientado al usuario — se muestra tal cual (str(exc)).
            self._push(f"window.onError({json.dumps(str(exc))})")

        except EstructuraInvalidaError as exc:
            self._push(f"window.onError({json.dumps(str(exc))})")

        except Exception as exc:
            # senado_core nunca lanza (sus fallos llegan dentro del dict); esto
            # cubre cualquier imprevisto. NUNCA se re-lanza.
            self._push(f"window.onError({json.dumps(f'Error inesperado: {exc}')})")

        finally:
            self._running = False

    def _run_agregar_rellenar(self, numeros):
        """
        Hilo daemon. Escribe los números (lote), luego abre la planilla UNA vez y
        por cada fila nueva: consulta el boletín y rellena esa fila. Empuja progreso
        por boletín, guarda y avisa el resumen a la UI. NO hace respaldo POST-escritura:
        el único respaldo es el PREVIO (en agregar_y_rellenar), así "Restaurar último
        respaldo" devuelve la planilla al estado anterior a la acción (deshace el
        agregado), igual que las demás rutas de escritura. NUNCA re-lanza; baja _running
        en finally.
        """
        try:
            # A. Escribir los números (una apertura/guardado del motor) -> filas.
            try:
                filas = agregar_boletines_a_planilla(self.filepath, numeros)
            except ArchivoBloqueadoError as exc:
                self._push(f"window.onError({json.dumps(str(exc))})")
                return
            if not filas:
                self._push(f"window.onError({json.dumps('No se agregó ningún boletín (sin filas disponibles).')})")
                return

            total = len(filas)
            self._log(f"Agregando y rellenando {total} boletín(es)...")

            # B. Abrir la planilla UNA vez para rellenar todas las filas nuevas.
            wb = openpyxl.load_workbook(self.filepath)
            ws = wb[HOJA_BOLETINES]

            agregados = []   # resumen para la UI
            try:
                for index, (fila, numero) in enumerate(zip(filas, numeros), start=1):
                    self._log(f"  [{index}/{total}] Consultando boletín {numero} ...")
                    data = fetch_bill_status(numero)
                    escribir_una_fila(ws, fila, data)
                    # Resumen mínimo por boletín (lo que se mostrará en el panel).
                    agregados.append({
                        "boletin": numero,
                        "titulo": data.get("titulo") or "",
                        "estado": data.get("etapa") or "",
                        "ok": bool(data.get("success")),
                    })
                    # Progreso topado a 0.9 (la UI fija el 100% al terminar), igual
                    # que el contrato del motor.
                    self._progress(index / total * 0.9)
                # C. Guardar UNA sola vez (misma guarda de archivo bloqueado).
                try:
                    wb.save(self.filepath)
                except PermissionError:
                    raise ArchivoBloqueadoError(
                        "El archivo fue abierto en Excel al rellenar los boletines. "
                        "Ciérrelo e intente nuevamente."
                    )
            finally:
                wb.close()

            # D. Avisar el resumen a la UI (panel de confirmación).
            resumen = {
                "total": total,
                "agregados": agregados,
                "timestamp": datetime.now().strftime("%H:%M"),
            }
            self._push(f"window.onAgregarRellenado({json.dumps(resumen)})")

        except ArchivoBloqueadoError as exc:
            self._push(f"window.onError({json.dumps(str(exc))})")
        except EstructuraInvalidaError as exc:
            self._push(f"window.onError({json.dumps(str(exc))})")
        except Exception as exc:
            self._push(f"window.onError({json.dumps(f'Error inesperado al agregar y rellenar: {exc}')})")
        finally:
            self._running = False

    # =======================================================================
    # MÉTODOS EXPUESTOS A JS
    # =======================================================================

    def seleccionar_archivo(self):
        """
        Abre el diálogo nativo de archivo. En selección: guarda self.filepath
        (absoluta), persiste config y retorna {"path","name"}. En cancelar:
        retorna None (no-op).
        """
        if self._window is None:
            return None
        try:
            result = self._window.create_file_dialog(
                webview.FileDialog.OPEN,
                file_types=("Excel (*.xlsx;*.xls)",),
            )
        except Exception as exc:
            print(f"[bridge] create_file_dialog falló: {exc}", file=sys.stderr)
            return None

        if not result:                 # None o tupla/lista vacía -> cancelado
            return None
        # create_file_dialog devuelve una tupla/lista de rutas; tomamos la primera.
        path = result[0] if isinstance(result, (list, tuple)) else result

        self.filepath = path
        self._guardar_config(path)
        return {"path": path, "name": os.path.basename(path)}

    def abrir_planilla(self):
        """
        Abre el archivo actual en la app predeterminada del SO. Sin archivo: no-op.
        Falla suave: cualquier error se registra vía onLog, NUNCA se lanza.
        """
        if not self.filepath:
            return
        try:
            if sys.platform == "win32":
                os.startfile(self.filepath)
            elif sys.platform == "darwin":
                subprocess.run(["open", self.filepath])
        except Exception as exc:
            self._log(f"X {exc}")

    def iniciar_actualizacion(self):
        """
        Lanza la actualización en un hilo daemon y retorna de inmediato
        (no bloquea la UI). Sin archivo: empuja onError y retorna. Si ya hay
        una corrida en curso, no inicia otra.
        """
        if not self.filepath:
            self._push(
                f"window.onError({json.dumps('Seleccione un archivo Excel antes de actualizar.')})"
            )
            return
        if self._running:
            return
        self._running = True
        threading.Thread(target=self._run_update, daemon=True).start()

    def obtener_config(self):
        """Devuelve el archivo recordado como {path, name}, o None si no hay
        (o si ya no existe en disco). PULL: la página lo pide en pywebviewready.
        Retorno puro — sin evaluate_js (eso es lo que colgaba en Windows)."""
        try:
            last_file = self._cargar_config()
            if not last_file:
                return None
            self.filepath = last_file   # el motor necesita la ruta (igual que seleccionar_archivo)
            return {"path": last_file, "name": os.path.basename(last_file)}
        except Exception as exc:
            print(f"[bridge] obtener_config falló: {exc}", file=sys.stderr)
            return None

    # =======================================================================
    # RESTAURAR — volver la planilla al último respaldo (rápido; corre inline)
    # =======================================================================

    def _buscar_ultimo_respaldo(self):
        """
        Retorna el Path del respaldo más reciente para self.filepath, o None si
        no hay ninguno. Busca en TRES lugares: la subcarpeta nueva, la vieja
        (respaldos previos al rename) y la carpeta del propio archivo (a donde
        crear_backup cae si no logra crear la subcarpeta). El timestamp con
        formato "%Y-%m-%d_%H-%M" ordena alfabéticamente == cronológicamente, así
        que el más reciente es el max() por NOMBRE de archivo (no por mtime).
        Nunca lanza: ante cualquier error registra en stderr y retorna None.
        """
        if not self.filepath:
            return None
        try:
            original = Path(self.filepath)
            prefijo = f"{original.stem}_respaldo_"
            patron = f"{prefijo}*{original.suffix}"
            carpetas = [
                original.parent / "Respaldos_Seguimiento",
                original.parent / "Respaldos",   # respaldos viejos, antes del rename
                original.parent,                 # crear_backup cae aquí si no pudo crear la subcarpeta
            ]
            candidatos = []
            for carpeta in carpetas:
                if carpeta.exists():
                    candidatos.extend(carpeta.glob(patron))
            if not candidatos:
                return None
            # Orden por NOMBRE = orden cronológico (por el formato del timestamp).
            return max(candidatos, key=lambda p: p.name)
        except Exception as exc:
            print(f"[bridge] _buscar_ultimo_respaldo falló: {exc}", file=sys.stderr)
            return None

    def _fecha_desde_respaldo(self, backup_path):
        """
        Extrae una fecha legible del nombre del respaldo para la UI. El nombre
        termina en "_respaldo_YYYY-MM-DD_HH-MM"; se devuelve "DD/MM/YYYY HH:MM".
        Parseo defensivo: ante CUALQUIER fallo se retorna la parte cruda sin
        cambios (nunca lanza).
        """
        parte = backup_path.stem.split("_respaldo_")[-1]
        try:
            # El nombre ahora trae segundos; el display sigue siendo dd/mm/aaaa HH:MM.
            return datetime.strptime(parte, "%Y-%m-%d_%H-%M-%S").strftime("%d/%m/%Y %H:%M")
        except Exception:
            return parte

    def restaurar_ultimo_respaldo(self, idioma="es"):
        """
        Restaura la planilla actual desde su respaldo más reciente. Es rápido
        (solo copias de archivo) y necesita el diálogo de confirmación nativo en
        línea, así que corre INLINE (no en un hilo, a diferencia de _run_update).
        Empuja el resultado a window.onRestored, o un mensaje a window.onError.
        """
        # 1. Sin planilla seleccionada: nada que restaurar.
        if not self.filepath:
            self._push(
                f"window.onError({json.dumps('Seleccione una planilla antes de restaurar.')})"
            )
            return

        # 1b. No restaurar mientras una corrida (actualización/agregado) escribe el
        #     MISMO archivo: dos escritores a la vez lo corrompen. Se rechaza con
        #     aviso; el usuario reintenta al terminar.
        if self._running:
            self._push(
                f"window.onError({json.dumps('Hay una operación en curso. Espere a que termine antes de restaurar.')})"
            )
            return

        # 2. Buscar el respaldo ANTES de confirmar: si no hay, no tiene sentido
        #    preguntar.
        respaldo = self._buscar_ultimo_respaldo()
        if respaldo is None:
            self._push(
                f"window.onError({json.dumps('No hay respaldos disponibles para esta planilla.')})"
            )
            return

        # 3. Confirmación nativa. Solo se continúa si el usuario acepta.
        titulo = "Restaurar último respaldo"
        if idioma == "en":
            mensaje = "This will replace the current spreadsheet with the latest backup. Continue?"
        else:
            mensaje = "Esto reemplazará la planilla actual con el último respaldo guardado. ¿Desea continuar?"
        confirmado = self._window.create_confirmation_dialog(titulo, mensaje)
        if not confirmado:
            return   # el usuario canceló — no se hace nada

        # 4-7. Restauración, con captura genérica que convierte cualquier
        #      imprevisto en un onError limpio en español (misma disciplina que
        #      el catch genérico de _run_update).
        # Tomar _running durante la escritura: ningún worker (actualización/agregado)
        # puede arrancar sobre el MISMO archivo mientras restauramos. El finally lo
        # libera SIEMPRE (éxito, retorno temprano por guarda, o excepción).
        self._running = True
        try:
            # 4. Misma guarda de archivo escribible que usa una corrida normal:
            #    si la planilla está abierta en Excel, abortar con su mensaje.
            try:
                verificar_archivo_escribible(self.filepath)
            except ArchivoBloqueadoError as exc:
                self._push(f"window.onError({json.dumps(str(exc))})")
                return

            # 4b. Validar el respaldo ANTES de aplicarlo: si está corrupto/truncado
            #     (load_workbook falla) o no tiene la estructura esperada, NO se
            #     aplica. Restaurar es el último recurso; jamás debe reemplazar una
            #     planilla buena por un respaldo dañado y reportar "éxito".
            try:
                validar_estructura(str(respaldo))
            except EstructuraInvalidaError as exc:
                self._push(f"window.onError({json.dumps(str(exc))})")
                return
            except Exception:
                self._push(f"window.onError({json.dumps('El respaldo está dañado o ilegible; no se aplicó para no reemplazar la planilla actual por una copia mala.')})")
                return

            # 5. Respaldar el estado ACTUAL primero, para que la restauración sea
            #    reversible. Si este respaldo de seguridad falla, NO se aborta: la
            #    restauración sigue siendo recuperable desde el MISMO respaldo que
            #    estamos a punto de aplicar. Solo se registra en stderr.
            try:
                crear_backup(self.filepath)
            except Exception as exc:
                print(f"[bridge] respaldo previo a restaurar falló: {exc}", file=sys.stderr)

            # 6. Copiar el respaldo elegido SOBRE la planilla original.
            shutil.copy2(str(respaldo), self.filepath)

            # 7. Éxito: empujar el resultado al nuevo canal window.onRestored.
            resultado = {
                "backup_name": respaldo.name,
                "fecha":       self._fecha_desde_respaldo(respaldo),
            }
            self._push(f"window.onRestored({json.dumps(resultado)})")

        except Exception as exc:
            # 8. Cualquier error inesperado -> onError limpio en español.
            self._push(f"window.onError({json.dumps(f'No se pudo restaurar: {exc}')})")
        finally:
            # 9. Liberar el flag SIEMPRE: éxito, retorno temprano (archivo bloqueado /
            #    respaldo inválido) o excepción. Si no, la app queda trabada.
            self._running = False

    # =======================================================================
    # AGREGAR — validar/escribir un boletín nuevo y luego actualizar
    # =======================================================================

    def _boletin_ya_existe(self, numero_nuevo):
        """
        ¿El boletín ya está en la planilla? Compara por PREFIJO numérico
        (extract_numeric_boletin), así "16552-12" y "16552" cuentan como el mismo.
        Solo responde "es duplicado"; el formato lo valida el caller aparte.
        Nunca lanza: ante cualquier error de lectura retorna False (no bloquea el
        agregado — la validación del motor sigue protegiendo la escritura).
        """
        prefijo_nuevo = extract_numeric_boletin(numero_nuevo)
        if prefijo_nuevo is None:
            return False
        try:
            existentes = leer_boletines(self.filepath)
        except Exception as exc:
            print(f"[bridge] _boletin_ya_existe: lectura falló: {exc}", file=sys.stderr)
            return False
        for entrada in existentes:
            # leer_boletines retorna tuplas (fila, boletin, ...); el string de la
            # columna A es el índice 1 (igual que numeros=[f[1] ...] en el motor).
            boletin_existente = entrada[1]
            if extract_numeric_boletin(boletin_existente) == prefijo_nuevo:
                return True
        return False

    def validar_boletin(self, chip_id, numero_raw):
        """
        Valida UN boletín para el flujo de chips. NO bloquea el hilo principal
        (el chip late en ámbar durante la llamada a la API ~1-2s): lanza un hilo
        daemon y retorna de inmediato. NO toca self._running — los chips validan
        en paralelo y son independientes del candado de actualización.
        """
        threading.Thread(
            target=self._validar_boletin_worker,
            args=(chip_id, numero_raw),
            daemon=True,
        ).start()

    def _validar_boletin_worker(self, chip_id, numero_raw):
        """
        Hilo daemon. Valida el número y empuja EXACTAMENTE un veredicto por
        window.onChipValidado(chip_id, verdict). No escribe nada. NUNCA deja
        escapar una excepción del hilo.
        """
        try:
            # 1. Limpiar la entrada.
            numero = (numero_raw or "").strip()
            if not numero:
                verdict = {"estado": "invalido", "msg": "Escriba un número."}
            # 2. Formato parseable ANTES de cualquier llamada a la API.
            elif extract_numeric_boletin(numero) is None:
                verdict = {
                    "estado": "invalido",
                    "msg": f"'{numero}' no parece un número de boletín válido.",
                }
            # 3. Deduplicar contra lo que ya está en la planilla.
            elif self._boletin_ya_existe(numero):
                verdict = {
                    "estado": "duplicado",
                    "msg": f"El boletín {numero} ya está en la lista.",
                }
            else:
                # 4. Pre-validar contra la API del Senado. No escribe nada.
                result = fetch_bill_status(numero)
                if not result.get("success"):
                    verdict = {
                        "estado": "error",
                        "msg": result.get("error") or "No se pudo verificar el boletín.",
                    }
                else:
                    # 5. Válido: devolver el número y el título (para mostrarlo).
                    verdict = {
                        "estado": "valido",
                        "numero": numero,
                        "titulo": result.get("titulo") or "",
                    }
        except Exception as exc:
            # 6. Imprevisto: veredicto de error limpio en español.
            verdict = {"estado": "error", "msg": f"No se pudo verificar: {exc}"}

        # Empujar SIEMPRE un único veredicto; chip_id se devuelve tal cual para
        # que JS enrute el resultado al chip correcto.
        self._push(
            f"window.onChipValidado({json.dumps(chip_id)}, {json.dumps(verdict)})"
        )

    def agregar_lote(self, numeros, auto_update):
        """
        Escribe una LISTA de boletines (ya validados en JS) en UNA sola
        operación: un respaldo + una escritura por lotes vía el motor. Si
        auto_update es True, corre la actualización normal una vez por el MISMO
        camino que el botón. Avisa el resultado por window.onLoteAgregado(count).
        """
        # 1. Sin planilla seleccionada.
        if not self.filepath:
            self._push(f"window.onError({json.dumps('Seleccione una planilla antes de agregar boletines.')})")
            return

        # 2. No iniciar en medio de una actualización en curso.
        if self._running:
            self._push(f"window.onError({json.dumps('Espere a que termine la actualización en curso.')})")
            return

        # 3. Limpiar la lista (descartar vacíos/espacios).
        numeros_limpios = [(n or "").strip() for n in (numeros or []) if (n or "").strip()]
        if not numeros_limpios:
            self._push(f"window.onError({json.dumps('No hay boletines para agregar.')})")
            return

        # 3b. Validar la ESTRUCTURA de la planilla ANTES de respaldar o escribir
        #     (mismo orden que actualizar_planilla: validar -> respaldar -> escribir).
        #     agregar_boletines_a_planilla confía en que la hoja/estructura existe;
        #     si está mal, se aborta con mensaje claro en vez de un KeyError crudo.
        try:
            validar_estructura(self.filepath)
        except EstructuraInvalidaError as exc:
            self._push(f"window.onError({json.dumps(str(exc))})")
            return
        except Exception:
            self._push(f"window.onError({json.dumps('La planilla no se pudo leer para validar su estructura; no se agregó nada. Verifique que el archivo no esté dañado ni bloqueado.')})")
            return

        # 4-8. Captura genérica: cualquier imprevisto se vuelve onError limpio y,
        #      si quedó _running en True, se baja (paso 8).
        try:
            # 4. Respaldar el estado actual ANTES de escribir. Si el respaldo NO se
            #    puede crear, NO se escribe nada: sin respaldo previo, una escritura
            #    que corrompa la planilla sería irrecuperable (la única corrupción que
            #    no se puede deshacer). Se aborta con aviso en vez de arriesgarla.
            try:
                crear_backup(self.filepath)
            except Exception as exc:
                print(f"[bridge] respaldo previo al lote falló: {exc}", file=sys.stderr)
                self._push(f"window.onError({json.dumps('No se pudo crear un respaldo de seguridad, así que no se agregó nada para no arriesgar la planilla. Verifique que haya espacio en disco y que el archivo no esté abierto o bloqueado, y reintente.')})")
                return

            # 5. Escribir TODO el lote en una sola apertura/guardado (string tal
            #    cual, con sufijo). En archivo bloqueado: avisar y NO actualizar.
            try:
                filas = agregar_boletines_a_planilla(self.filepath, numeros_limpios)
            except ArchivoBloqueadoError as exc:
                self._push(f"window.onError({json.dumps(str(exc))})")
                return

            # 6. Avisar a la UI cuántos se agregaron (limpia chips + confirma).
            self._push(f"window.onLoteAgregado({json.dumps(len(filas))})")

            # 7. Si corresponde, correr la actualización normal por el MISMO
            #    camino que el botón (levantar _running + hilo daemon sobre
            #    _run_update). Sin auto_update no se empuja nada más: las filas
            #    quedan escritas y se poblarán en la próxima actualización.
            if auto_update:
                self._running = True
                threading.Thread(target=self._run_update, args=(False,), daemon=True).start()

        except Exception as exc:
            # 8. Imprevisto: onError limpio y bajar _running por si se alcanzó a
            #    levantar (no dejar la app trabada).
            self._push(f"window.onError({json.dumps(f'No se pudo agregar el lote: {exc}')})")
            self._running = False

    def agregar_y_rellenar(self, numeros):
        """
        "Solo agregar y rellenar": escribe los números Y consulta+rellena los datos
        de cada boletín nuevo en el MISMO acto, sin tocar las demás filas. Corre en
        un hilo daemon (N llamadas a la API) para que la ventana NUNCA se congele;
        empuja progreso por boletín y, al terminar, un resumen por
        window.onAgregarRellenado(...). Modela el pre-vuelo de agregar_lote y el
        marshalling de _run_update. El motor NO se toca: solo compone funciones
        existentes (agregar_boletines_a_planilla + fetch_bill_status + escribir_una_fila).
        """
        # 1. Sin planilla seleccionada.
        if not self.filepath:
            self._push(f"window.onError({json.dumps('Seleccione una planilla antes de agregar boletines.')})")
            return
        # 2. No iniciar en medio de una corrida.
        if self._running:
            self._push(f"window.onError({json.dumps('Espere a que termine la actualización en curso.')})")
            return
        # 3. Limpiar la lista (descartar vacíos/espacios). Confiamos en la validación
        #    por-chip de JS (igual que agregar_lote): aquí solo se limpia whitespace.
        numeros_limpios = [(n or "").strip() for n in (numeros or []) if (n or "").strip()]
        if not numeros_limpios:
            self._push(f"window.onError({json.dumps('No hay boletines para agregar.')})")
            return

        # 3b. Validar la ESTRUCTURA de la planilla ANTES de respaldar o escribir
        #     (mismo orden que actualizar_planilla: validar -> respaldar -> escribir).
        #     El worker confía en que la hoja/estructura existe; si está mal, se
        #     aborta con mensaje claro en vez de un KeyError crudo.
        try:
            validar_estructura(self.filepath)
        except EstructuraInvalidaError as exc:
            self._push(f"window.onError({json.dumps(str(exc))})")
            return
        except Exception:
            self._push(f"window.onError({json.dumps('La planilla no se pudo leer para validar su estructura; no se agregó nada. Verifique que el archivo no esté dañado ni bloqueado.')})")
            return

        # 4. Respaldo PREVIO. Si NO se puede crear, NO se escribe ni se rellena:
        #    sin respaldo previo, una escritura que corrompa la planilla sería
        #    irrecuperable (la única corrupción que no se puede deshacer). Se aborta
        #    con aviso en vez de arriesgarla.
        try:
            crear_backup(self.filepath)
        except Exception as exc:
            print(f"[bridge] respaldo previo a agregar+rellenar falló: {exc}", file=sys.stderr)
            self._push(f"window.onError({json.dumps('No se pudo crear un respaldo de seguridad, así que no se agregó nada para no arriesgar la planilla. Verifique que haya espacio en disco y que el archivo no esté abierto o bloqueado, y reintente.')})")
            return
        # 5. Levantar _running y correr en hilo daemon (la fila de envío ya quedó
        #    cubierta; el worker baja _running en su finally).
        self._running = True
        try:
            threading.Thread(target=self._run_agregar_rellenar, args=(numeros_limpios,), daemon=True).start()
        except Exception as exc:
            self._running = False
            self._push(f"window.onError({json.dumps(f'No se pudo iniciar el proceso: {exc}')})")
            return

    # =======================================================================
    # CONFIG — leer/escribir el último archivo (todo envuelto en try/except)
    # =======================================================================

    def _cargar_config(self):
        """Retorna la ruta recordada SOLO si aún existe en disco; si no, None."""
        try:
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
            last_file = data.get("last_file")
            if last_file and os.path.exists(last_file):
                return last_file
        except Exception:
            pass
        return None

    def _guardar_config(self, path):
        """Persiste {"last_file": path}. Conveniencia: nunca rompe la app."""
        try:
            with open(CONFIG_PATH, "w", encoding="utf-8") as f:
                json.dump({"last_file": path}, f)
        except Exception:
            pass
