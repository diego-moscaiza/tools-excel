# Importaciones principales
import tkinter as tk
import importlib
from tkinter import messagebox
import os
import sys

# Importar los módulos de cada app desde la estructura de paquetes
from app.combinar_excel import combinar_excel
from app.conversor_excel_csv import conversor_excel_csv
from app.divisor_excel import divisor_excel

# Variable global para la versión de la aplicación
APP_VERSION = "1.0.0"

# Deshabilitar el uso de watchdog en producción
if getattr(sys, "frozen", False):  # Si está ejecutándose como ejecutable
    WATCHDOG_ENABLED = False
else:
    WATCHDOG_ENABLED = True

if WATCHDOG_ENABLED:
    from watchdog.observers import Observer
    from watchdog.events import FileSystemEventHandler
else:
    print("Watchdog deshabilitado en producción.")


class AppUnificada(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"Excel Pro Apps - {APP_VERSION}")
        self.geometry("900x600")
        self.minsize(800, 500)
        self.configure(bg="#f8f9fa")

        self.sidebar = tk.Frame(self, width=180, bg="#343a40")
        self.sidebar.pack(side="left", fill="y")
        self.main_area = tk.Frame(self, bg="#fff")
        self.main_area.pack(side="right", fill="both", expand=True)

        # Título de la barra lateral
        tk.Label(
            self.sidebar,
            text="Excel Pro Apps",
            font=("Arial", 14, "bold"),
            bg="#343a40",
            fg="#ffffff",
        ).pack(pady=(20, 10))

        # Botones de la barra lateral
        self.btn_combinar = tk.Button(
            self.sidebar,
            text="Combinar Excel",
            command=self.mostrar_combinar,
            bg="#007bff",
            fg="white",
            font=("Arial", 10),
            relief="flat",
        )
        self.btn_combinar.pack(fill="x", pady=(10, 5), padx=10)

        self.btn_convertir = tk.Button(
            self.sidebar,
            text="Convertir CSV/Excel",
            command=self.mostrar_convertir,
            bg="#007bff",
            fg="white",
            font=("Arial", 10),
            relief="flat",
        )
        self.btn_convertir.pack(fill="x", pady=5, padx=10)

        self.btn_dividir = tk.Button(
            self.sidebar,
            text="Dividir Excel",
            command=self.mostrar_dividir,
            bg="#007bff",
            fg="white",
            font=("Arial", 10),
            relief="flat",
        )
        self.btn_dividir.pack(fill="x", pady=5, padx=10)

        # Botón para mostrar la versión
        self.version_button = tk.Button(
            self.sidebar,
            text="Versión",
            command=self.mostrar_version,
            bg="#007bff",
            fg="white",
            font=("Arial", 10),
            relief="flat",
        )
        self.version_button.pack(side="bottom", pady=10)

        self.frames = {}
        self.mostrar_combinar()

    def limpiar_main(self):
        for widget in self.main_area.winfo_children():
            widget.destroy()

    def mostrar_combinar(self):
        self.limpiar_main()
        importlib.reload(combinar_excel)
        combinar_excel.crear_interfaz(self.main_area)

    def mostrar_convertir(self):
        self.limpiar_main()
        importlib.reload(conversor_excel_csv)
        conversor_excel_csv.crear_interfaz(self.main_area)

    def mostrar_dividir(self):
        self.limpiar_main()
        importlib.reload(divisor_excel)
        divisor_excel.crear_interfaz(self.main_area)

    def mostrar_version(self):
        messagebox.showinfo("Versión", f"Excel Pro Apps - Versión {APP_VERSION}")


# Definir ReloadHandler para recargar la interfaz al detectar cambios en los archivos
if WATCHDOG_ENABLED:
    class ReloadHandler(FileSystemEventHandler):
        def __init__(self, app):
            super().__init__()
            self.app = app

        def on_modified(self, event):
            # Recargar la interfaz principal al detectar cambios en los archivos de la carpeta app
            self.app.limpiar_main()
            self.app.mostrar_combinar()

if __name__ == "__main__":
    app = AppUnificada()

    if WATCHDOG_ENABLED:
        # Configurar Watchdog para monitorear cambios
        observer = Observer()
        event_handler = ReloadHandler(app)
        observer.schedule(event_handler, path="./app", recursive=True)
        observer.start()

        try:
            app.mainloop()
        except KeyboardInterrupt:
            observer.stop()
        observer.join()
    else:
        app.mainloop()
