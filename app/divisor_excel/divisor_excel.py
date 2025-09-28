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
        progress_bar["maximum"] = total_archivos
        progress_bar["value"] = 0
        root.update_idletasks()
        for i in range(total_archivos):
            inicio = i * filas_por_archivo
            fin = inicio + filas_por_archivo
            df_parte = df.iloc[inicio:fin]
            nombre_salida = f"{nombre_base}_{sufijo}_{i+1}.xlsx"
            ruta_salida = os.path.join(carpeta_destino, nombre_salida)
            df_parte.to_excel(ruta_salida, index=False)
            progress_bar["value"] = i + 1
            root.update_idletasks()
        # Resetear barra al terminar
        progress_bar["value"] = 0
        messagebox.showinfo(
            "Proceso finalizado",
            f"Se generaron {total_archivos} archivos en:\n{carpeta_destino}",
        )
    except Exception as e:
        messagebox.showerror("Error", f"Ocurrió un problema:\n{str(e)}")


import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
import os


def crear_interfaz(parent):
    global entry_archivo, entry_filas, entry_carpeta, entry_sufijo, progress_bar
    # Limpiar parent
    for w in parent.winfo_children():
        w.destroy()

    # Estilo general
    parent.configure(bg="#f8f9fa")

    # Título
    tk.Label(
        parent,
        text="Divisor de Archivos Excel",
        font=("Arial", 16, "bold"),
        bg="#f8f9fa",
        fg="#343a40",
    ).pack(pady=10)

    # Contenedor principal para alinear a la izquierda
    main_frame = tk.Frame(parent, bg="#f8f9fa")
    main_frame.pack(anchor="w", padx=20, pady=10)

    # Archivo Excel
    tk.Label(
        main_frame,
        text="Archivo Excel:",
        font=("Arial", 12),
        bg="#f8f9fa",
        fg="#343a40",
    ).grid(row=0, column=0, sticky="w", pady=5)
    entry_archivo = tk.Entry(main_frame, width=40, font=("Arial", 10))
    entry_archivo.grid(row=0, column=1, padx=3)
    tk.Button(
        main_frame,
        text="Seleccionar",
        command=seleccionar_archivo,
        bg="#007bff",
        fg="white",
        font=("Arial", 10),
        relief="flat",
    ).grid(row=0, column=2, padx=5)

    # Carpeta de destino
    tk.Label(
        main_frame,
        text="Carpeta de destino:",
        font=("Arial", 12),
        bg="#f8f9fa",
        fg="#343a40",
    ).grid(row=2, column=0, sticky="w", pady=5)
    entry_carpeta = tk.Entry(main_frame, width=40, font=("Arial", 10))
    entry_carpeta.grid(row=2, column=1, padx=3)
    tk.Button(
        main_frame,
        text="Seleccionar",
        command=seleccionar_carpeta,
        bg="#007bff",
        fg="white",
        font=("Arial", 10),
        relief="flat",
    ).grid(row=2, column=2, padx=5)

    # Filas por archivo
    tk.Label(
        main_frame,
        text="Filas por archivo:",
        font=("Arial", 12),
        bg="#f8f9fa",
        fg="#343a40",
    ).grid(row=1, column=0, sticky="w", pady=5)
    entry_filas = tk.Entry(main_frame, width=40, font=("Arial", 10))
    entry_filas.grid(row=1, column=1, padx=3)

    # Sufijo personalizado
    tk.Label(
        main_frame,
        text="Sufijo para archivos (opcional):",
        font=("Arial", 12),
        bg="#f8f9fa",
        fg="#343a40",
    ).grid(row=3, column=0, sticky="w", pady=5)
    entry_sufijo = tk.Entry(main_frame, width=40, font=("Arial", 10))
    entry_sufijo.insert(0, "parte")
    entry_sufijo.grid(row=3, column=1, padx=3)

    # Botones
    frame_botones = tk.Frame(main_frame, bg="#f8f9fa")
    frame_botones.grid(row=4, column=0, columnspan=3, pady=10, sticky="w")
    tk.Button(
        frame_botones,
        text="Dividir",
        command=dividir_archivo,
        bg="#28a745",
        fg="white",
        font=("Arial", 10),
        width=12,
        relief="flat",
    ).pack(side=tk.LEFT, padx=8)
    tk.Button(
        frame_botones,
        text="Limpiar",
        command=limpiar_campos,
        bg="#dc3545",
        fg="white",
        font=("Arial", 10),
        width=10,
        relief="flat",
    ).pack(side=tk.LEFT, padx=8)

    # Barra de progreso
    progress_bar = ttk.Progressbar(
        parent, orient="horizontal", length=400, mode="determinate"
    )
    progress_bar.pack(pady=(10, 2))


def limpiar_campos():
    entry_archivo.delete(0, tk.END)
    entry_filas.delete(0, tk.END)
    entry_carpeta.delete(0, tk.END)
    entry_sufijo.delete(0, tk.END)
    entry_sufijo.insert(0, "parte")


# Si se ejecuta como script, mostrar la interfaz clásica
if __name__ == "__main__":
    root = tk.Tk()
    root.title("Divisor de Archivos Excel")
    root.geometry("500x400")
    root.resizable(False, False)
    crear_interfaz(root)
    root.mainloop()

# Se eliminó la ejecución duplicada de la GUI independiente para evitar conflictos con la app unificada.
