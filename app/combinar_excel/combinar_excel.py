# --- Refactor para integración en app unificada ---
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
import os

# Ajustar la interfaz de "Combinar Archivos Excel" para reflejar el diseño proporcionado
import customtkinter as ctk
from tkinterdnd2 import TkinterDnD, DND_FILES


# Ajustar la inicialización de TkinterDnD para evitar la creación de una ventana separada
class CombinarExcelApp(ctk.CTkFrame):
    def __init__(self, parent):
        super().__init__(parent, corner_radius=10)

        # Eliminar inicialización de TkinterDnD como ventana independiente
        self.crear_interfaz()

    def crear_interfaz(self):
        global entry_carpeta_entrada, entry_carpeta_salida, entry_nombre_salida, var_verificar
        global lbl_info, progress_bar, lbl_progress_pct

        # Limpiar área principal
        for widget in self.winfo_children():
            widget.destroy()

        # Título
        ctk.CTkLabel(
            self,
            text="Combinar Archivos Excel",
            font=("Arial", 20, "bold"),
            text_color="#343a40",
        ).pack(pady=10)

        ctk.CTkLabel(
            self,
            text="Une múltiples archivos Excel en uno solo",
            font=("Arial", 14),
            text_color="#6c757d",
        ).pack(pady=5)

        # Carpeta con archivos
        ctk.CTkLabel(
            self,
            text="Carpeta con archivos .xlsx (no incluye subcarpetas):",
            font=("Arial", 12),
            text_color="#343a40",
        ).pack(anchor="w", padx=20, pady=(12, 0))
        frame_ent = ctk.CTkFrame(self)
        frame_ent.pack(fill="x", padx=20, pady=6)
        entry_carpeta_entrada = ctk.CTkEntry(
            frame_ent,
            width=300,
            placeholder_text="Selecciona la carpeta con archivos Excel",
        )
        entry_carpeta_entrada.pack(side="left", padx=(0, 8))
        ctk.CTkButton(
            frame_ent,
            text="Seleccionar",
            command=self.seleccionar_carpeta_entrada,
        ).pack(side="left")

        lbl_info = ctk.CTkLabel(
            self,
            text="Archivos detectados: 0",
            font=("Arial", 10),
            text_color="#6c757d",
        )
        lbl_info.pack(anchor="w", padx=20)

        # Carpeta de destino
        ctk.CTkLabel(
            self,
            text="Carpeta de destino:",
            font=("Arial", 12),
            text_color="#343a40",
        ).pack(anchor="w", padx=20, pady=(12, 0))
        frame_sal = ctk.CTkFrame(self)
        frame_sal.pack(fill="x", padx=20, pady=6)
        entry_carpeta_salida = ctk.CTkEntry(
            frame_sal, width=300, placeholder_text="Selecciona la carpeta de destino"
        )
        entry_carpeta_salida.pack(side="left", padx=(0, 8))
        ctk.CTkButton(
            frame_sal,
            text="Seleccionar",
            command=self.seleccionar_carpeta_salida,
        ).pack(side="left")

        # Nombre archivo de salida
        ctk.CTkLabel(
            self,
            text="Nombre archivo de salida (.xlsx):",
            font=("Arial", 12),
            text_color="#343a40",
        ).pack(anchor="w", padx=20, pady=(8, 0))
        entry_nombre_salida = ctk.CTkEntry(
            self, width=300, placeholder_text="Concatenado.xlsx"
        )
        entry_nombre_salida.pack(anchor="w", padx=20, pady=(4, 6))

        var_verificar = ctk.IntVar(value=1)
        ctk.CTkCheckBox(
            self,
            text="Verificar que todas las columnas coincidan (mismo orden y nombres). Si hay diferencias preguntar.",
            variable=var_verificar,
        ).pack(anchor="w", padx=20, pady=(6, 0))

        frame_botones = ctk.CTkFrame(self)
        frame_botones.pack(pady=12)
        ctk.CTkButton(
            frame_botones,
            text="Concatenar",
            command=self.concatenar,
        ).pack(side="left", padx=8)
        ctk.CTkButton(
            frame_botones,
            text="Limpiar",
            command=self.limpiar_campos,
        ).pack(side="left", padx=8)

        progress_bar = ctk.CTkProgressBar(self)
        progress_bar.pack(pady=(6, 2))
        lbl_progress_pct = ctk.CTkLabel(
            self,
            text="",
            anchor="e",
            font=("Arial", 10),
            text_color="#343a40",
        )
        lbl_progress_pct.pack(anchor="e", padx=20)

    def archivo_arrastrado(self, event):
        archivos = event.data.split()
        messagebox.showinfo("Archivos arrastrados", f"Archivos: {', '.join(archivos)}")

    def seleccionar_archivo(self):
        path = filedialog.askopenfilename(
            title="Selecciona un archivo",
            filetypes=[("Archivos Excel", "*.xlsx")],
        )
        if path:
            messagebox.showinfo("Archivo seleccionado", f"Archivo: {path}")

    def seleccionar_carpeta_entrada(self):
        carpeta = filedialog.askdirectory(
            title="Seleccionar carpeta con archivos .xlsx (no incluye subcarpetas)"
        )
        if carpeta:
            entry_carpeta_entrada.delete(0, tk.END)
            entry_carpeta_entrada.insert(0, carpeta)
            self.actualizar_info_archivos(carpeta)

    def seleccionar_carpeta_salida(self):
        carpeta = filedialog.askdirectory(title="Seleccionar carpeta de destino")
        if carpeta:
            entry_carpeta_salida.delete(0, tk.END)
            entry_carpeta_salida.insert(0, carpeta)

    def limpiar_campos(self):
        entry_carpeta_entrada.delete(0, tk.END)
        lbl_info.config(text="Archivos detectados: 0")
        entry_carpeta_salida.delete(0, tk.END)
        entry_nombre_salida.delete(0, tk.END)
        entry_nombre_salida.insert(0, "Concatenado.xlsx")
        var_verificar.set(1)
        progress_bar["value"] = 0
        lbl_progress_pct.config(text="")

    def actualizar_info_archivos(self, carpeta):
        archivos = [
            f
            for f in os.listdir(carpeta)
            if f.lower().endswith(".xlsx") and not f.startswith("~$")
        ]
        lbl_info.config(text=f"Archivos detectados: {len(archivos)}")

    def concatenar(self):
        carpeta_entrada = entry_carpeta_entrada.get().strip()
        carpeta_salida = entry_carpeta_salida.get().strip()
        nombre_salida = entry_nombre_salida.get().strip() or "Concatenado.xlsx"
        verificar_columnas = var_verificar.get() == 1

        if not carpeta_entrada or not os.path.isdir(carpeta_entrada):
            messagebox.showerror(
                "Error", "Selecciona una carpeta válida con archivos .xlsx."
            )
            return
        if not carpeta_salida or not os.path.isdir(carpeta_salida):
            messagebox.showerror("Error", "Selecciona una carpeta válida de destino.")
            return

        archivos = [
            os.path.join(carpeta_entrada, f)
            for f in os.listdir(carpeta_entrada)
            if f.lower().endswith(".xlsx") and not f.startswith("~$")
        ]
        if not archivos:
            messagebox.showinfo(
                "Info", "No se encontraron archivos .xlsx en la carpeta seleccionada."
            )
            return

        # Corrección de errores en la función concatenar
        try:
            dfs = []
            for archivo in archivos:
                df = pd.read_excel(archivo)
                dfs.append(df)

            resultado = pd.concat(dfs, ignore_index=True)
            ruta_salida = os.path.join(carpeta_salida, nombre_salida)
            resultado.to_excel(ruta_salida, index=False)
            messagebox.showinfo("Éxito", f"Archivos concatenados en: {ruta_salida}")
        except Exception as e:
            messagebox.showerror("Error", f"Ocurrió un problema:\n{str(e)}")


# Si se ejecuta como script, mostrar la interfaz clásica
if __name__ == "__main__":
    root = ctk.CTk()
    root.title("Combinar Excel")
    root.geometry("800x500")
    root.minsize(700, 400)

    app = CombinarExcelApp(root)
    app.pack(fill="both", expand=True, padx=10, pady=10)

    root.mainloop()
