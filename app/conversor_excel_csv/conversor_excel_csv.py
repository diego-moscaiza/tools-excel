# --- Refactor para homogeneidad en estructura y diseño ---
import os
import pandas as pd
import tkinter as tk
import customtkinter as ctk
from tkinter import filedialog, messagebox

# Configuración de fuentes multiplataforma
import platform

SYSTEM = platform.system()
if SYSTEM == "Windows":
    FONT_FAMILY = "Arial"
elif SYSTEM == "Darwin":  # macOS
    FONT_FAMILY = "SF Pro Display"
else:  # Linux y otros
    FONT_FAMILY = "Ubuntu"

# Funciones de lógica


def limpiar_campos():
    """Limpia los campos de entrada y oculta la barra de progreso."""
    try:
        entry_path.delete(0, tk.END)
        entry_output.delete(0, tk.END)
        progress_bar.set(0)
        progress_bar.pack_forget()
        lbl_progress_pct.pack_forget()
    except Exception:
        pass


def seleccionar_archivo():
    archivo = filedialog.askopenfilename(
        filetypes=[("Archivos Excel/CSV", "*.csv;*.xlsx")], title="Seleccionar archivo"
    )
    if archivo:
        entry_path.delete(0, tk.END)
        entry_path.insert(0, archivo)


def seleccionar_carpeta():
    carpeta = filedialog.askdirectory(title="Seleccionar carpeta")
    if carpeta:
        entry_path.delete(0, tk.END)
        entry_path.insert(0, carpeta)


def seleccionar_carpeta_salida():
    carpeta = filedialog.askdirectory(title="Seleccionar carpeta de destino")
    if carpeta:
        entry_output.delete(0, tk.END)
        entry_output.insert(0, carpeta)


def convertir_csv_a_excel(file_path, output_folder):
    try:
        if os.path.isdir(file_path):
            for f in os.listdir(file_path):
                if f.endswith(".csv"):
                    input_file = os.path.join(file_path, f)
                    df = pd.read_csv(input_file)
                    out_file = os.path.join(
                        output_folder, f"{os.path.splitext(f)[0]}.xlsx"
                    )
                    df.to_excel(out_file, index=False, engine="openpyxl")
            messagebox.showinfo("Éxito", "Todos los CSV se han convertido a Excel.")
        else:
            df = pd.read_csv(file_path)
            out_file = os.path.join(
                output_folder,
                f"{os.path.splitext(os.path.basename(file_path))[0]}.xlsx",
            )
            df.to_excel(out_file, index=False, engine="openpyxl")
            messagebox.showinfo("Éxito", f"Archivo convertido: {out_file}")
    except Exception as e:
        messagebox.showerror("Error", str(e))


def convertir_excel_a_csv(file_path, output_folder):
    try:
        if os.path.isdir(file_path):
            for f in os.listdir(file_path):
                if f.endswith(".xlsx"):
                    input_file = os.path.join(file_path, f)
                    df = pd.read_excel(input_file, engine="openpyxl")
                    out_file = os.path.join(
                        output_folder, f"{os.path.splitext(f)[0]}.csv"
                    )
                    df.to_csv(out_file, index=False, encoding="utf-8-sig")
            messagebox.showinfo("Éxito", "Todos los Excel se han convertido a CSV.")
        else:
            df = pd.read_excel(file_path, engine="openpyxl")
            out_file = os.path.join(
                output_folder, f"{os.path.splitext(os.path.basename(file_path))[0]}.csv"
            )
            df.to_csv(out_file, index=False, encoding="utf-8-sig")
            messagebox.showinfo("Éxito", f"Archivo convertido: {out_file}")
    except Exception as e:
        messagebox.showerror("Error", str(e))


# Interfaz de usuario


def crear_interfaz(parent):
    global entry_path, entry_output, progress_bar, lbl_progress_pct

    # Limpiar parent
    for w in parent.winfo_children():
        w.destroy()

    # Título
    ctk.CTkLabel(
        parent,
        text="Conversor CSV ↔ Excel",
        font=(FONT_FAMILY, 28, "bold"),
        text_color="#1976d2",
    ).pack(pady=(18, 2))

    ctk.CTkLabel(
        parent,
        text="Convierte fácilmente entre formatos CSV y Excel. Rápido, seguro y sin límites de tamaño.",
        font=(FONT_FAMILY, 16),
        text_color="#5c6b7a",
    ).pack(pady=(0, 12))

    # Contenedor para alinear a la izquierda
    frame_left = ctk.CTkFrame(parent, fg_color="transparent", corner_radius=10)
    frame_left.pack(pady=10, padx=20, anchor="w")

    # Campo para seleccionar archivo o carpeta
    ctk.CTkLabel(
        frame_left,
        text="Selecciona un archivo o carpeta:",
        font=(FONT_FAMILY, 12, "bold"),
        text_color="#222",
    ).pack(pady=(0, 2), anchor="w")

    entry_path = ctk.CTkEntry(
        frame_left,
        width=300,
        fg_color="#ecf0f1",
        text_color="#2c3e50",
        corner_radius=0,
    )
    entry_path.pack(pady=5, anchor="w")

    # Botones para seleccionar archivo o carpeta, uno al lado del otro
    frame_select = ctk.CTkFrame(frame_left, fg_color="transparent", corner_radius=10)
    frame_select.pack(pady=(0, 8), anchor="w")
    ctk.CTkButton(
        frame_select,
        text="Seleccionar archivo",
        command=seleccionar_archivo,
        fg_color="#1976d2",
        hover_color="#115293",
        text_color="white",
        font=(FONT_FAMILY, 12, "bold"),
        corner_radius=8,
        width=140,
    ).pack(side="left", padx=5)
    ctk.CTkButton(
        frame_select,
        text="Seleccionar carpeta",
        command=seleccionar_carpeta,
        fg_color="#1976d2",
        hover_color="#115293",
        text_color="white",
        font=(FONT_FAMILY, 12, "bold"),
        corner_radius=8,
        width=140,
    ).pack(side="left", padx=5)

    # Campo para seleccionar carpeta de salida
    ctk.CTkLabel(
        frame_left,
        text="Selecciona la carpeta de salida:",
        font=(FONT_FAMILY, 12, "bold"),
        text_color="#222",
    ).pack(pady=(0, 2), anchor="w")

    entry_output = ctk.CTkEntry(
        frame_left,
        width=300,
        fg_color="#ecf0f1",
        text_color="#2c3e50",
        corner_radius=0,
    )
    entry_output.pack(pady=5, anchor="w")

    ctk.CTkButton(
        frame_left,
        text="Seleccionar carpeta de salida",
        command=seleccionar_carpeta_salida,
        fg_color="#1976d2",
        hover_color="#115293",
        text_color="white",
        font=(FONT_FAMILY, 12, "bold"),
        corner_radius=8,
    ).pack(pady=(0, 8), anchor="w")

    # Botones de conversión
    frame_buttons = ctk.CTkFrame(frame_left, fg_color="transparent", corner_radius=10)
    frame_buttons.pack(pady=20, anchor="w")
    ctk.CTkButton(
        frame_buttons,
        text="CSV → Excel",
        command=lambda: convertir_csv_a_excel(entry_path.get(), entry_output.get()),
        fg_color="#388e3c",
        hover_color="#256029",
        text_color="white",
        font=(FONT_FAMILY, 13, "bold"),
        corner_radius=8,
    ).pack(side="left", padx=10)
    ctk.CTkButton(
        frame_buttons,
        text="Excel → CSV",
        command=lambda: convertir_excel_a_csv(entry_path.get(), entry_output.get()),
        fg_color="#c62828",
        hover_color="#8e0000",
        text_color="white",
        font=(FONT_FAMILY, 13, "bold"),
        corner_radius=8,
    ).pack(side="left", padx=10)

    ctk.CTkButton(
        frame_left,
        text="Limpiar Campos",
        command=limpiar_campos,
        fg_color="#1976d2",
        hover_color="#115293",
        text_color="white",
        font=(FONT_FAMILY, 12, "bold"),
        corner_radius=8,
    ).pack(pady=(0, 8), anchor="w")

    # Barra de progreso
    progress_bar = ctk.CTkProgressBar(frame_left, corner_radius=10)
    progress_bar.pack(pady=(10, 2), anchor="w")
    progress_bar.set(0)  # Inicializar en 0
    progress_bar.pack_forget()  # Ocultar por defecto

    lbl_progress_pct = ctk.CTkLabel(
        frame_left,
        text="",
        anchor="w",
        font=(FONT_FAMILY, 12),
        text_color="#1976d2",
    )
    lbl_progress_pct.pack(anchor="w", padx=20)
    lbl_progress_pct.pack_forget()  # Ocultar por defecto


# Si se ejecuta como script, mostrar la interfaz clásica
if __name__ == "__main__":
    root = ctk.CTk()
    root.title("Conversor CSV ↔ Excel")
    root.geometry("800x500")
    root.minsize(700, 400)
    root.configure(fg_color="#f5f5f5")  # Configuración del fondo claro

    crear_interfaz(root)

    root.mainloop()
