# Reestructuración del proyecto utilizando CustomTkinter
import customtkinter as ctk
from tkinter import messagebox
from app.combinar_excel.combinar_excel import CombinarExcelApp
from app.conversor_excel_csv import conversor_excel_csv
from app.divisor_excel import divisor_excel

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
        self.sidebar = ctk.CTkFrame(self, width=200, corner_radius=0)
        self.sidebar.pack(side="left", fill="y")

        self.btn_combinar = ctk.CTkButton(
            self.sidebar, text="Combinar Excel", command=self.mostrar_combinar
        )
        self.btn_combinar.pack(pady=10, padx=10, fill="x")

        self.btn_convertir = ctk.CTkButton(
            self.sidebar, text="Convertir CSV/Excel", command=self.mostrar_convertir
        )
        self.btn_convertir.pack(pady=10, padx=10, fill="x")

        self.btn_dividir = ctk.CTkButton(
            self.sidebar, text="Dividir Excel", command=self.mostrar_dividir
        )
        self.btn_dividir.pack(pady=10, padx=10, fill="x")

        self.btn_version = ctk.CTkButton(
            self.sidebar, text="Versión", command=self.mostrar_version
        )
        self.btn_version.pack(side="bottom", pady=10, padx=10, fill="x")

        # Área principal
        self.main_area = ctk.CTkFrame(self, corner_radius=10)
        self.main_area.pack(side="right", fill="both", expand=True, padx=10, pady=10)

        self.frames = {}
        self.mostrar_combinar()

    def limpiar_main(self):
        for widget in self.main_area.winfo_children():
            widget.destroy()

    def mostrar_combinar(self):
        self.limpiar_main()
        combinar_app = CombinarExcelApp(self.main_area)
        combinar_app.pack(fill="both", expand=True)
        self.main_area.update()

    def mostrar_convertir(self):
        self.limpiar_main()
        conversor_excel_csv.crear_interfaz(self.main_area)

    def mostrar_dividir(self):
        self.limpiar_main()
        divisor_excel.crear_interfaz(self.main_area)

    def mostrar_version(self):
        messagebox.showinfo("Versión", "Excel Pro Apps - Versión 1.0.0")


if __name__ == "__main__":
    app = AppUnificada()
    app.mainloop()
