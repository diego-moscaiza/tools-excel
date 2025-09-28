import os
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox

# Ajustar el archivo para compatibilidad con CustomTkinter
import customtkinter as ctk


def crear_interfaz(parent):
    global entry_path, entry_output
    # Limpiar parent
    for w in parent.winfo_children():
        w.destroy()

    # Título
    ctk.CTkLabel(
        parent,
        text="Conversor CSV ↔ Excel",
        font=("Arial", 16, "bold"),
        text_color="#343a40",
    ).pack(pady=10)

    # Contenedor principal alineado a la izquierda
    container = ctk.CTkFrame(parent)
    container.pack(anchor="w", padx=20, pady=10)

    # Archivo o carpeta de entrada
    ctk.CTkLabel(
        container,
        text="Archivo o carpeta de entrada:",
        font=("Arial", 12),
        text_color="#343a40",
    ).pack(anchor="w", pady=5)
    frame_path = ctk.CTkFrame(container)
    frame_path.pack(fill="x", pady=5)
    entry_path = ctk.CTkEntry(frame_path, width=300)
    entry_path.pack(side=ctk.LEFT, padx=5)
    ctk.CTkButton(
        frame_path,
        text="Seleccionar archivo",
        command=select_file,
    ).pack(side=ctk.LEFT, padx=5)
    ctk.CTkButton(
        frame_path,
        text="Seleccionar carpeta",
        command=select_folder,
    ).pack(side=ctk.LEFT, padx=5)

    # Carpeta de salida
    ctk.CTkLabel(
        container,
        text="Carpeta de salida:",
        font=("Arial", 12),
        text_color="#343a40",
    ).pack(anchor="w", pady=5)
    frame_output = ctk.CTkFrame(container)
    frame_output.pack(fill="x", pady=5)
    entry_output = ctk.CTkEntry(frame_output, width=300)
    entry_output.pack(side=ctk.LEFT, padx=5)
    ctk.CTkButton(
        frame_output,
        text="Seleccionar carpeta",
        command=select_output_folder,
    ).pack(side=ctk.LEFT)

    # Botones
    frame_buttons = ctk.CTkFrame(container)
    frame_buttons.pack(anchor="w", pady=10)
    ctk.CTkButton(
        frame_buttons,
        text="CSV → Excel",
        command=lambda: run_conversion(to_excel=True),
    ).pack(side=ctk.LEFT, padx=8)
    ctk.CTkButton(
        frame_buttons,
        text="Excel → CSV",
        command=lambda: run_conversion(to_excel=False),
    ).pack(side=ctk.LEFT, padx=8)
    ctk.CTkButton(
        container,
        text="Limpiar campos",
        command=limpiar_campos,
    ).pack(anchor="w", pady=10)


def select_file():
    path = filedialog.askopenfilename(
        title="Selecciona un archivo",
        filetypes=[("Archivos Excel/CSV", "*.csv;*.xlsx")],
    )
    if path:
        entry_path.delete(0, tk.END)
        entry_path.insert(0, path)


def select_folder():
    folder = filedialog.askdirectory(title="Selecciona una carpeta")
    if folder:
        entry_path.delete(0, tk.END)
        entry_path.insert(0, folder)


def select_output_folder():
    folder = filedialog.askdirectory(title="Selecciona una carpeta")
    if folder:
        entry_output.delete(0, tk.END)
        entry_output.insert(0, folder)


def run_conversion(to_excel=True):
    file_path = entry_path.get()
    output_folder = entry_output.get()
    if not file_path or not output_folder:
        messagebox.showwarning(
            "Advertencia", "Debes seleccionar archivo/carpeta y carpeta de salida."
        )
        return
    if to_excel:
        convert_csv_to_excel(file_path, output_folder)
    else:
        convert_excel_to_csv(file_path, output_folder)


def convert_csv_to_excel(file_path, output_folder):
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


def convert_excel_to_csv(file_path, output_folder):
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


def limpiar_campos():
    entry_path.delete(0, tk.END)
    entry_output.delete(0, tk.END)


# Si se ejecuta como script, mostrar la interfaz clásica
if __name__ == "__main__":
    root = tk.Tk()
    root.title("Conversor CSV ↔ Excel")
    root.geometry("500x200")
    crear_interfaz(root)
    root.mainloop()
