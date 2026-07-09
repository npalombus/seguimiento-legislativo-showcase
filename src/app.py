"""
app.py
======
Seguimiento Legislativo (pywebview)
Punto de entrada: crea la ventana, inyecta el puente Api, fija el ícono,
conecta el evento `loaded` y arranca webview.

No toca el motor (excel_handler.py / senado_core.py). Construido contra la API
real de pywebview 6.2.1 (confirmada por introspección).
"""

import os
import sys

# Raíz del repo en sys.path para que `from src.bridge import ...` resuelva desde el código.
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

def _mostrar_error_inicio(mensaje):
    """Muestra un error de ARRANQUE de forma visible aunque la GUI no haya podido
    iniciar. Sin esto, un .exe empaquetado (--windowed, sin consola) que falla al
    arrancar simplemente desaparece: el usuario no técnico no ve NADA que reportar.
    1) Escribe un log junto al ejecutable (para diagnóstico remoto posterior).
    2) Muestra un cuadro nativo (MessageBox en Windows; stderr en otros SO).
    Todo es best-effort: el propio manejador de error NUNCA debe relanzar.
    Se define ARRIBA, antes de los imports de webview/bridge, a propósito: usa solo
    stdlib (os, sys, e imports internos de datetime/ctypes/traceback), así que
    sobrevive aunque esos imports fallen y puede reportar el fallo."""
    # 1. Log a archivo (best-effort).
    try:
        import datetime
        if sys.platform == "darwin":
            # En un .app empaquetado, junto-al-ejecutable = DENTRO del bundle, que
            # bajo App Translocation (app en cuarentena) es un montaje de SOLO LECTURA
            # → el open() falla y el log se pierde. ~/Library/Logs/ siempre es escribible.
            ruta_log = os.path.join(
                os.path.expanduser("~/Library/Logs"), "error_inicio.log"
            )
        else:
            base = sys.executable if getattr(sys, "frozen", False) else __file__
            ruta_log = os.path.join(os.path.dirname(base), "error_inicio.log")
        with open(ruta_log, "a", encoding="utf-8") as f:
            f.write(f"\n--- {datetime.datetime.now():%Y-%m-%d %H:%M:%S} ---\n{mensaje}\n")
    except Exception:
        pass
    # 2. Cuadro visible (best-effort).
    try:
        if sys.platform == "win32":
            import ctypes
            # 0x10 = MB_ICONERROR
            ctypes.windll.user32.MessageBoxW(
                0, mensaje, "Seguimiento Legislativo — Error al iniciar", 0x10
            )
        elif sys.platform == "darwin":
            # En un .app (--windowed) stderr no se ve; osascript muestra un cuadro
            # nativo. json.dumps escapa comillas/acentos/saltos del traceback para
            # que la cadena AppleScript nunca se rompa. ensure_ascii=False: AppleScript
            # no entiende \uXXXX (probado con osascript), pero sí UTF-8 literal.
            import json, subprocess
            script = (
                "display dialog " + json.dumps(mensaje, ensure_ascii=False) +
                ' with title "Seguimiento Legislativo — Error al iniciar"'
                ' buttons {"OK"} with icon stop'
            )
            subprocess.run(["osascript", "-e", script])
        else:
            print(mensaje, file=sys.stderr)
    except Exception:
        print(mensaje, file=sys.stderr)


# --- WebView2 runtime fijo (solo Windows) -----------------------------------
# En Windows, la app usa un runtime WebView2 de "versión fija" empaquetado dentro
# del .exe, en vez del runtime Evergreen del sistema (que se auto-actualiza solo).
# Esto evita que una actualización automática de WebView2 rompa la app en una
# máquina que antes funcionaba — clave para software sin mantención.
# El backend EdgeChromium de pywebview lee WEBVIEW2_RUNTIME_PATH y apunta el
# WebView2 a esta carpeta. Se usa resource_path() (ruta ABSOLUTA, con _MEIPASS)
# para que funcione tanto en el .exe empaquetado como desde el código.
# Debe fijarse ANTES de create_window/start (el backend lo lee en el init).
# En Mac la carpeta no existe: el backend registra un aviso y usa WebKit del
# sistema, que es exactamente lo deseado.
# Estos imports (webview/bridge) y la línea de runtime van ENVUELTOS: si alguno
# falla en una máquina Windows (DLL faltante, antivirus en cuarentena, archivos
# incompletos), se muestra el error visible + log en vez de morir en silencio,
# igual que el cuerpo de main().
try:
    import webview
    from src.bridge import Api, resource_path   # se reutiliza el resource_path del puente; NO redefinir
    if sys.platform == "win32":
        webview.settings["WEBVIEW2_RUNTIME_PATH"] = resource_path("assets/webview2_runtime")
except Exception:
    import traceback
    _mostrar_error_inicio(
        "La aplicación no pudo iniciarse (error al cargar componentes).\n\n"
        "Posibles causas: archivos del programa incompletos, un antivirus "
        "puso en cuarentena un archivo, o falta un componente del sistema.\n\n"
        "Detalle técnico (para soporte):\n" + traceback.format_exc()
    )
    sys.exit(1)


def main():
    # Todo el arranque va envuelto: cualquier fallo (WebView2, assets incompletos,
    # ruta inválida) se convierte en un mensaje visible + log, en vez de una muerte
    # silenciosa o una ventana en blanco sin explicación.
    try:
        api = Api()
        window = webview.create_window(
            title="Seguimiento Legislativo",
            url=resource_path("src/web/index.html"),   # ruta absoluta (confirmado correcto)
            js_api=api,
            width=980,
            height=720,
            min_size=(620, 560),                        # el layout no puede romperse bajo esto (Face Spec)
            resizable=True,
            background_color="#080B22",                 # fondo navy (hero) — sin destello blanco antes del splash
        )
        api.set_window(window)                          # darle al puente su referencia de ventana PRIMERO
        webview.start(icon=api.icon_path())             # icon= es un parámetro real de start() en 6.2.1
    except Exception:
        import traceback
        detalle = traceback.format_exc()
        _mostrar_error_inicio(
            "La aplicación no pudo iniciarse.\n\n"
            "Posibles causas: falta el runtime WebView2, archivos del programa "
            "incompletos, o se está ejecutando desde una carpeta sincronizada "
            "(OneDrive / Google Drive). Pruebe copiar el programa al Escritorio y "
            "abrirlo desde ahí.\n\n"
            "Detalle técnico (para soporte):\n" + detalle
        )
        sys.exit(1)


if __name__ == "__main__":
    main()