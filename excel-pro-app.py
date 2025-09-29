# Reestructuración del proyecto utilizando CustomTkinter
import customtkinter as ctk
from tkinter import messagebox
from app.combinar_excel import combinar_excel
from app.conversor_excel_csv import conversor_excel_csv
from app.divisor_excel import divisor_excel
import platform

# Configuración de fuentes multiplataforma
SYSTEM = platform.system()
if SYSTEM == "Windows":
    FONT_FAMILY = "Arial"
elif SYSTEM == "Darwin":  # macOS
    FONT_FAMILY = "SF Pro Display"
else:  # Linux y otros
    FONT_FAMILY = "Ubuntu"

APP_VERSION = "1.1.0"


class AppUnificada(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title(f"Excel Pro Apps - {APP_VERSION}")
        self.geometry("900x600")
        self.minsize(800, 500)

        # Configuración de colores y estilos globales
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")

        # Barra lateral
        self.sidebar = ctk.CTkFrame(
            self, width=200, corner_radius=0, fg_color="#031e46"
        )
        self.sidebar.pack(side="left", fill="y")

        self.btn_combinar = ctk.CTkButton(
            self.sidebar,
            text="Combinar Excel",
            font=(FONT_FAMILY, 14, "bold"),
            command=self.mostrar_combinar,
        )
        self.btn_combinar.pack(pady=10, padx=10, fill="x")

        self.btn_convertir = ctk.CTkButton(
            self.sidebar,
            text="Convertir CSV/Excel",
            font=(FONT_FAMILY, 14, "bold"),
            command=self.mostrar_convertir,
        )
        self.btn_convertir.pack(pady=10, padx=10, fill="x")

        self.btn_dividir = ctk.CTkButton(
            self.sidebar,
            text="Dividir Excel",
            font=(FONT_FAMILY, 14, "bold"),
            command=self.mostrar_dividir,
        )
        self.btn_dividir.pack(pady=10, padx=10, fill="x")

        self.btn_version = ctk.CTkButton(
            self.sidebar,
            text="Versión",
            font=(FONT_FAMILY, 14, "bold"),
            command=self.mostrar_version,
        )
        self.btn_version.pack(side="bottom", pady=10, padx=10, fill="x")

        # Área principal
        self.main_area = ctk.CTkFrame(self, corner_radius=10)
        self.main_area.pack(side="right", fill="both", expand=True, padx=10, pady=10)

        # Mostrar la primera vista por defecto
        self.mostrar_combinar()

    def limpiar_main(self):
        """Limpia todos los widgets del área principal"""
        for widget in self.main_area.winfo_children():
            widget.destroy()

    def mostrar_combinar(self):
        """Muestra la interfaz de Combinar Excel"""
        self.limpiar_main()
        combinar_excel.crear_interfaz(self.main_area)

    def mostrar_convertir(self):
        """Muestra la interfaz de Conversor Excel/CSV"""
        self.limpiar_main()
        conversor_excel_csv.crear_interfaz(self.main_area)

    def mostrar_dividir(self):
        """Muestra la interfaz de Divisor de Excel"""
        self.limpiar_main()
        divisor_excel.crear_interfaz(self.main_area)

    def mostrar_version(self):
        """Muestra información de la versión"""
        messagebox.showinfo(
            "Versión",
            f"Excel Pro Apps\nVersión {APP_VERSION}\n\n"
            "Herramientas para procesamiento de archivos Excel",
        )


if __name__ == "__main__":
    app = AppUnificada()
    app.mainloop()
