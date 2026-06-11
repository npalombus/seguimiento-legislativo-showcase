"""
gui_app.py
==========
Seguimiento Legislativo
Interfaz Gráfica (CustomTkinter)

Ventana principal de la aplicación. Permite al usuario seleccionar
la planilla Excel y ejecutar la actualización con un solo clic.
"""

import customtkinter as ctk
from tkinter import filedialog
import threading
import sys
import os

sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..'))
from src.excel_handler import actualizar_planilla, ArchivoBloqueadoError, EstructuraInvalidaError


# ---------------------------------------------------------------------------
# COLORES — paleta institucional (azul marino)
# ---------------------------------------------------------------------------

COLOR_NAVY      = "#0A0F3D"
COLOR_NAVY_DARK = "#060A2E"
COLOR_WHITE     = "#FFFFFF"
COLOR_GRAY      = "#E8E9EF"
COLOR_RED       = "#FF1744"
COLOR_SUCCESS   = "#2ECC71"
COLOR_ERROR     = "#FF1744"


# ---------------------------------------------------------------------------
# HELPER: ruta compatible con PyInstaller y desarrollo local
# ---------------------------------------------------------------------------

def resource_path(relative_path: str) -> str:
    """
    Retorna la ruta correcta al recurso tanto en desarrollo
    como cuando la app está empaquetada con PyInstaller.
    PyInstaller extrae archivos a sys._MEIPASS en runtime.
    """
    if hasattr(sys, '_MEIPASS'):
        base = sys._MEIPASS
    else:
        base = os.path.join(os.path.dirname(__file__), '..')
    return os.path.join(base, relative_path)


# ---------------------------------------------------------------------------
# VENTANA PRINCIPAL
# ---------------------------------------------------------------------------

class App(ctk.CTk):

    def __init__(self):
        super().__init__()

        self.title("Seguimiento Legislativo")
        self.geometry("680x620")
        self.resizable(False, False)

        # Ícono de la ventana (barra de tareas y barra de título en Windows)
        try:
            icon_path = resource_path("assets/app_icon.ico")
            if os.path.exists(icon_path):
                self.iconbitmap(icon_path)
        except Exception:
            pass

        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")

        self.filepath = None
        self._build_ui()

    def _build_ui(self):

        # --- Header ---
        header = ctk.CTkFrame(self, fg_color=COLOR_NAVY, corner_radius=0, height=120)
        header.pack(fill="x")
        header.pack_propagate(False)

        # Text — bottom left
        title_frame = ctk.CTkFrame(header, fg_color="transparent")
        title_frame.place(x=24, y=108, anchor="sw")

        ctk.CTkLabel(
            title_frame,
            text="Seguimiento Legislativo",
            font=ctk.CTkFont(family="Helvetica", size=20, weight="bold"),
            text_color=COLOR_WHITE,
        ).pack(anchor="w")

        ctk.CTkLabel(
            title_frame,
            text="Actualización automática desde el Senado de Chile",
            font=ctk.CTkFont(family="Helvetica", size=12),
            text_color="#A0A8CC",
        ).pack(anchor="w")

        # --- Contenido principal ---
        main = ctk.CTkFrame(self, fg_color=COLOR_GRAY, corner_radius=0)
        main.pack(fill="both", expand=True)

        content = ctk.CTkFrame(main, fg_color="transparent")
        content.pack(fill="both", expand=True, padx=32, pady=24)

        # --- Selector de archivo ---
        ctk.CTkLabel(
            content,
            text="Planilla Excel",
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color=COLOR_NAVY,
        ).pack(anchor="w", pady=(0, 6))

        file_row = ctk.CTkFrame(content, fg_color="transparent")
        file_row.pack(fill="x", pady=(0, 20))

        self.file_label = ctk.CTkLabel(
            file_row,
            text="Ningún archivo seleccionado",
            font=ctk.CTkFont(size=12),
            text_color="#666888",
            fg_color=COLOR_WHITE,
            corner_radius=6,
            width=440,
            height=36,
            anchor="w",
            padx=12,
        )
        self.file_label.pack(side="left", padx=(0, 10))

        ctk.CTkButton(
            file_row,
            text="Examinar",
            width=100,
            height=36,
            fg_color=COLOR_NAVY,
            hover_color=COLOR_NAVY_DARK,
            font=ctk.CTkFont(size=12),
            command=self._browse_file,
        ).pack(side="left")

        # --- Botón principal ---
        self.run_button = ctk.CTkButton(
            content,
            text="Actualizar Planilla",
            height=48,
            fg_color=COLOR_NAVY,
            hover_color=COLOR_NAVY_DARK,
            font=ctk.CTkFont(size=15, weight="bold"),
            command=self._run_update,
        )
        self.run_button.pack(fill="x", pady=(0, 16))

        # --- Barra de progreso ---
        self.progress = ctk.CTkProgressBar(
            content,
            height=8,
            fg_color="#D0D3E8",
            progress_color=COLOR_NAVY,
        )
        self.progress.set(0)
        self.progress.pack(fill="x", pady=(0, 20))

        # --- Log de estado ---
        ctk.CTkLabel(
            content,
            text="Registro de actividad",
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color=COLOR_NAVY,
        ).pack(anchor="w", pady=(0, 6))

        self.log_box = ctk.CTkTextbox(
            content,
            height=200,
            font=ctk.CTkFont(family="Courier", size=12),
            fg_color=COLOR_NAVY_DARK,
            text_color=COLOR_WHITE,
            corner_radius=8,
        )
        self.log_box.pack(fill="both", expand=True)
        self._log("Listo. Seleccione la planilla Excel y presione 'Actualizar Planilla'.")

    # -----------------------------------------------------------------------
    # ACCIONES
    # -----------------------------------------------------------------------

    def _browse_file(self):
        path = filedialog.askopenfilename(
            title="Seleccionar planilla Excel",
            filetypes=[("Archivos Excel", "*.xlsx *.xls")],
        )
        if path:
            self.filepath = path
            filename = os.path.basename(path)
            self.file_label.configure(text=filename, text_color=COLOR_NAVY)
            self._log(f"Archivo seleccionado: {filename}")

    def _run_update(self):
        if not self.filepath:
            self._log("⚠ Por favor seleccione un archivo Excel primero.")
            return

        self.run_button.configure(state="disabled", text="Actualizando...")
        self.progress.set(0)
        self.progress.start()
        thread = threading.Thread(target=self._update_worker, daemon=True)
        thread.start()

    def _update_worker(self):
        try:
            self._log("Iniciando actualización...")

            resumen = actualizar_planilla(
                self.filepath,
                log_callback=self._log,
                progress_callback=self._set_progress,
            )

            # --- Resumen visual por boletín ---
            self._log("\n" + "-" * 52)
            self._log("  RESUMEN DE CAMBIOS")
            self._log("-" * 52)

            for c in resumen["cambios"]:
                boletin = c["boletin"]
                titulo  = (c["titulo"] or "")[:45]
                if c["cambio"]:
                    self._log(f"\n  ● {boletin} — {titulo}")
                    self._log(f"    Estado:   {c['estado_anterior']}")
                    self._log(f"           →  {c['estado_nuevo']}")
                    if c["urgencia_anterior"] != c["urgencia_nueva"]:
                        self._log(f"    Urgencia: {c['urgencia_anterior']}")
                        self._log(f"           →  {c['urgencia_nueva']}")
                else:
                    self._log(f"  ✓ {boletin} — Al día")

            for f in resumen["fallidos"]:
                self._log(f"  !  {f['boletin']} — No actualizado: {f['error']}")

            self._log("\n" + "-" * 52)
            con_cambios = sum(1 for c in resumen["cambios"] if c["cambio"])
            al_dia      = resumen["exitosos"] - con_cambios
            self._log(f"  {con_cambios} con cambios  |  {al_dia} al día  |  {resumen['errores']} errores")
            self._log("-" * 52)

        except ArchivoBloqueadoError as exc:
            self._log(f"X {exc}")

        except EstructuraInvalidaError as exc:
            self._log(f"X {exc}")

        except Exception as exc:
            self._log(f"X Error inesperado: {exc}")

        finally:
            self.progress.stop()
            self.progress.set(1)
            self.run_button.configure(state="normal", text="Actualizar Planilla")

    def _log(self, message: str, color: str = None):
        def _insert():
            self.log_box.configure(state="normal")
            self.log_box.insert("end", message + "\n")
            self.log_box.see("end")
            self.log_box.configure(state="disabled")
        self.after(0, _insert)

    def _set_progress(self, value: float):
        self.after(0, lambda: self.progress.set(value))


# ---------------------------------------------------------------------------
# ENTRY POINT
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    app = App()
    app.mainloop()