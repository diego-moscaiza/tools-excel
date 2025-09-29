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


def seleccionar_carpeta_entrada():
    carpeta = filedialog.askdirectory(
        title="Seleccionar carpeta con archivos .xlsx (no incluye subcarpetas)"
    )
    if carpeta:
        entry_path.delete(0, tk.END)
        entry_path.insert(0, carpeta)
        actualizar_info_archivos(carpeta)


def seleccionar_carpeta_salida():
    carpeta = filedialog.askdirectory(title="Seleccionar carpeta de destino")
    if carpeta:
        entry_output.delete(0, tk.END)
        entry_output.insert(0, carpeta)


def actualizar_info_archivos(carpeta):
    archivos = [
        f
        for f in os.listdir(carpeta)
        if f.lower().endswith(".xlsx") and not f.startswith("~$")
    ]
    messagebox.showinfo(
        "Archivos detectados",
        f"Se encontraron {len(archivos)} archivos .xlsx en la carpeta seleccionada.",
    )


def concatenar():
    carpeta_entrada = entry_path.get().strip()
    carpeta_salida = entry_output.get().strip()
    nombre_salida = entry_nombre_salida.get().strip() or "Concatenado.xlsx"
    verificar_columnas = checkbox_verificar_columnas.get()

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

    try:
        # Configurar barra de progreso
        progress_bar.set(0)
        progress_bar.pack()
        lbl_progress_pct.pack()

        dfs = []
        total_archivos = len(archivos)
        for i, archivo in enumerate(archivos):
            dfs.append(pd.read_excel(archivo))
            progress_bar.set((i + 1) / total_archivos * 0.5)
            lbl_progress_pct.configure(text=f"{(i+1)/total_archivos*50:.2f}%")
            root.update_idletasks()

        # Verificar columnas si está activado
        if verificar_columnas:
            columnas_coinciden = all(
                dfs[0].columns.equals(df.columns) for df in dfs[1:]
            )
            if not columnas_coinciden:
                respuesta = messagebox.askyesno(
                    "Advertencia",
                    "Las columnas no coinciden en todos los archivos. ¿Deseas continuar?",
                )
                if not respuesta:
                    progress_bar.set(0)
                    progress_bar.pack_forget()
                    lbl_progress_pct.pack_forget()
                    return

        progress_bar.set(0.75)
        lbl_progress_pct.configure(text="75.00%")
        root.update_idletasks()

        resultado = pd.concat(dfs, ignore_index=True)
        ruta_salida = os.path.join(carpeta_salida, nombre_salida)
        resultado.to_excel(ruta_salida, index=False)

        progress_bar.set(1.0)
        lbl_progress_pct.configure(text="100.00%")
        root.update_idletasks()

        # Resetear barra al terminar
        progress_bar.set(0)
        progress_bar.pack_forget()
        lbl_progress_pct.pack_forget()

        messagebox.showinfo("Éxito", f"Archivos concatenados en:\n{ruta_salida}")
    except Exception as e:
        messagebox.showerror("Error", f"Ocurrió un problema:\n{str(e)}")
        progress_bar.set(0)
        progress_bar.pack_forget()
        lbl_progress_pct.pack_forget()


def limpiar_campos():
    """Limpia todos los campos de entrada y oculta la barra de progreso."""
    entry_path.delete(0, tk.END)
    entry_output.delete(0, tk.END)
    entry_nombre_salida.delete(0, tk.END)
    entry_nombre_salida.insert(0, "Concatenado.xlsx")
    checkbox_verificar_columnas.deselect()
    progress_bar.set(0)
    progress_bar.pack_forget()
    lbl_progress_pct.pack_forget()


# Interfaz de usuario


def crear_interfaz(parent):
    global entry_path, entry_output, entry_nombre_salida, checkbox_verificar_columnas
    global progress_bar, lbl_progress_pct
    # Limpiar parent
    for w in parent.winfo_children():
        w.destroy()

    # Título
    ctk.CTkLabel(
        parent,
        text="Combinar Archivos Excel",
        font=(FONT_FAMILY, 28, "bold"),
        text_color="#1976d2",
    ).pack(pady=(18, 2))

    ctk.CTkLabel(
        parent,
        text="Une múltiples archivos Excel en uno solo",
        font=(FONT_FAMILY, 16),
        text_color="#5c6b7a",
    ).pack(pady=(0, 12))

    # Contenedor para alinear a la izquierda
    frame_left = ctk.CTkFrame(parent, fg_color="transparent", corner_radius=10)
    frame_left.pack(pady=10, padx=20, anchor="w")

    # Campo para seleccionar carpeta de entrada
    ctk.CTkLabel(
        frame_left,
        text="Selecciona la carpeta de entrada:",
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

    ctk.CTkButton(
        frame_left,
        text="Seleccionar carpeta",
        command=seleccionar_carpeta_entrada,
        fg_color="#1976d2",
        hover_color="#115293",
        text_color="white",
        font=(FONT_FAMILY, 12, "bold"),
        corner_radius=8,
    ).pack(pady=(0, 8), anchor="w")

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

    # Campo para ingresar nombre de archivo de salida
    ctk.CTkLabel(
        frame_left,
        text="Nombre archivo de salida (.xlsx):",
        font=(FONT_FAMILY, 12, "bold"),
        text_color="#222",
    ).pack(pady=(0, 2), anchor="w")

    entry_nombre_salida = ctk.CTkEntry(
        frame_left,
        width=300,
        fg_color="#ecf0f1",
        text_color="#2c3e50",
        corner_radius=0,
    )
    entry_nombre_salida.insert(0, "Concatenado.xlsx")
    entry_nombre_salida.pack(pady=5, anchor="w")

    # Checkbox para verificar columnas
    checkbox_verificar_columnas = ctk.CTkCheckBox(
        frame_left,
        text="Verificar que todas las columnas coincidan (mismo orden y nombres). Si hay diferencias preguntar.",
        text_color="#444",
        font=(FONT_FAMILY, 12),
    )
    checkbox_verificar_columnas.pack(pady=5, anchor="w")

    # Botones de acción
    frame_buttons = ctk.CTkFrame(frame_left, fg_color="transparent", corner_radius=10)
    frame_buttons.pack(pady=20, anchor="w")

    ctk.CTkButton(
        frame_buttons,
        text="Combinar Archivos",
        command=concatenar,
        fg_color="#388e3c",
        hover_color="#256029",
        text_color="white",
        font=(FONT_FAMILY, 13, "bold"),
        corner_radius=8,
    ).pack(side="left", padx=10)

    ctk.CTkButton(
        frame_buttons,
        text="Limpiar Campos",
        command=limpiar_campos,
        fg_color="#c62828",
        hover_color="#8e0000",
        text_color="white",
        font=(FONT_FAMILY, 13, "bold"),
        corner_radius=8,
    ).pack(side="left", padx=10)

    # Barra de progreso
    progress_bar = ctk.CTkProgressBar(frame_left, corner_radius=10)
    progress_bar.pack(pady=(10, 2), anchor="w")
    progress_bar.set(0)
    progress_bar.pack_forget()

    lbl_progress_pct = ctk.CTkLabel(
        frame_left,
        text="",
        anchor="w",
        font=(FONT_FAMILY, 12),
        text_color="#1976d2",
    )
    lbl_progress_pct.pack(anchor="w", padx=20)
    lbl_progress_pct.pack_forget()


# Si se ejecuta como script, mostrar la interfaz clásica
if __name__ == "__main__":
    root = ctk.CTk()
    root.title("Combinar Archivos Excel")
    root.geometry("800x500")
    root.minsize(700, 400)
    root.configure(fg_color="#f5f5f5")

    crear_interfaz(root)

    root.mainloop()
