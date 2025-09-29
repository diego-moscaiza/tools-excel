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


def seleccionar_archivo():
    archivo = filedialog.askopenfilename(
        filetypes=[("Archivos Excel", "*.xlsx")], title="Seleccionar archivo Excel"
    )
    if archivo:
        entry_archivo.delete(0, tk.END)
        entry_archivo.insert(0, archivo)


def seleccionar_carpeta():
    carpeta = filedialog.askdirectory(title="Seleccionar carpeta de destino")
    if carpeta:
        entry_carpeta.delete(0, tk.END)
        entry_carpeta.insert(0, carpeta)


def dividir_archivo():
    ruta_archivo = entry_archivo.get()
    filas_por_archivo = entry_filas.get()
    carpeta_destino = entry_carpeta.get()
    sufijo = entry_sufijo.get().strip() or "parte"
    if not ruta_archivo or not filas_por_archivo.isdigit() or not carpeta_destino:
        messagebox.showerror(
            "Error", "Por favor, completa todos los campos correctamente."
        )
        return
    filas_por_archivo = int(filas_por_archivo)
    try:
        df = pd.read_excel(ruta_archivo)
        nombre_base = os.path.splitext(os.path.basename(ruta_archivo))[0]
        total_filas = len(df)
        total_archivos = (total_filas // filas_por_archivo) + (
            1 if total_filas % filas_por_archivo != 0 else 0
        )
        # Configurar barra de progreso
        progress_bar.set(0)
        progress_bar.pack()  # Mostrar barra
        lbl_progress_pct.pack()  # Mostrar etiqueta
        for i in range(total_archivos):
            inicio = i * filas_por_archivo
            fin = inicio + filas_por_archivo
            df_parte = df.iloc[inicio:fin]
            nombre_salida = f"{nombre_base}_{sufijo}_{i+1}.xlsx"
            ruta_salida = os.path.join(carpeta_destino, nombre_salida)
            df_parte.to_excel(ruta_salida, index=False)
            progress_bar.set((i + 1) / total_archivos)
            lbl_progress_pct.configure(text=f"{(i+1)/total_archivos*100:.2f}%")
            root.update_idletasks()
        # Resetear barra al terminar
        progress_bar.set(0)
        progress_bar.pack_forget()  # Ocultar barra
        lbl_progress_pct.pack_forget()  # Ocultar etiqueta
        messagebox.showinfo(
            "Proceso finalizado",
            f"Se generaron {total_archivos} archivos en:\n{carpeta_destino}",
        )
    except Exception as e:
        messagebox.showerror("Error", f"Ocurrió un problema:\n{str(e)}")
        progress_bar.set(0)
        progress_bar.pack_forget()  # Ocultar barra
        lbl_progress_pct.pack_forget()  # Ocultar etiqueta


def limpiar_campos():
    """Limpia todos los campos de entrada y oculta la barra de progreso."""
    entry_archivo.delete(0, tk.END)
    entry_carpeta.delete(0, tk.END)
    entry_filas.delete(0, tk.END)
    entry_sufijo.delete(0, tk.END)
    entry_sufijo.insert(0, "parte")
    progress_bar.set(0)
    progress_bar.pack_forget()  # Ocultar barra
    lbl_progress_pct.pack_forget()  # Ocultar etiqueta


# Interfaz de usuario


def crear_interfaz(parent):
    global entry_archivo, entry_filas, entry_carpeta, entry_sufijo, progress_bar, lbl_progress_pct
    # Limpiar parent
    for w in parent.winfo_children():
        w.destroy()

    # Título
    ctk.CTkLabel(
        parent,
        text="Divisor de Excel",
        font=(FONT_FAMILY, 28, "bold"),
        text_color="#1976d2",
    ).pack(pady=(18, 2))

    ctk.CTkLabel(
        parent,
        text="Divide un archivo Excel en múltiples partes según el número de filas especificado.",
        font=(FONT_FAMILY, 16),
        text_color="#5c6b7a",
    ).pack(pady=(0, 12))

    # Contenedor para alinear a la izquierda
    frame_left = ctk.CTkFrame(parent, fg_color="transparent", corner_radius=10)
    frame_left.pack(pady=10, padx=20, anchor="w")

    # Campo para seleccionar archivo
    ctk.CTkLabel(
        frame_left,
        text="Selecciona un archivo Excel:",
        font=(FONT_FAMILY, 12, "bold"),
        text_color="#222",
    ).pack(pady=(0, 2), anchor="w")

    entry_archivo = ctk.CTkEntry(
        frame_left,
        width=300,
        fg_color="#ecf0f1",
        text_color="#2c3e50",
        corner_radius=0,
    )
    entry_archivo.pack(pady=5, anchor="w")

    ctk.CTkButton(
        frame_left,
        text="Seleccionar archivo",
        command=seleccionar_archivo,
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

    entry_carpeta = ctk.CTkEntry(
        frame_left,
        width=300,
        fg_color="#ecf0f1",
        text_color="#2c3e50",
        corner_radius=0,
    )
    entry_carpeta.pack(pady=5, anchor="w")

    ctk.CTkButton(
        frame_left,
        text="Seleccionar carpeta de salida",
        command=seleccionar_carpeta,
        fg_color="#1976d2",
        hover_color="#115293",
        text_color="white",
        font=(FONT_FAMILY, 12, "bold"),
        corner_radius=8,
    ).pack(pady=(0, 8), anchor="w")

    # Campo para ingresar número de filas por archivo
    ctk.CTkLabel(
        frame_left,
        text="Número de filas por archivo:",
        font=(FONT_FAMILY, 12, "bold"),
        text_color="#222",
    ).pack(pady=(0, 2), anchor="w")

    entry_filas = ctk.CTkEntry(
        frame_left,
        width=300,
        fg_color="#ecf0f1",
        text_color="#2c3e50",
        corner_radius=0,
    )
    entry_filas.pack(pady=5, anchor="w")

    # Sufijo personalizado
    ctk.CTkLabel(
        frame_left,
        text="Sufijo para archivos (opcional):",
        font=(FONT_FAMILY, 12, "bold"),
        text_color="#222",
    ).pack(pady=(0, 2), anchor="w")

    entry_sufijo = ctk.CTkEntry(
        frame_left,
        width=300,
        fg_color="#ecf0f1",
        text_color="#2c3e50",
        corner_radius=0,
    )
    entry_sufijo.insert(0, "parte")
    entry_sufijo.pack(pady=5, anchor="w")

    # Botones de acción
    frame_buttons = ctk.CTkFrame(frame_left, fg_color="transparent", corner_radius=10)
    frame_buttons.pack(pady=20, anchor="w")

    ctk.CTkButton(
        frame_buttons,
        text="Dividir Excel",
        command=dividir_archivo,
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
    root.title("Divisor de Archivos Excel")
    root.geometry("800x500")
    root.minsize(700, 400)
    root.configure(fg_color="#f5f5f5")  # Configuración del fondo

    crear_interfaz(root)

    root.mainloop()
