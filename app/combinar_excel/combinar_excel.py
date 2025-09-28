# --- Refactor para integración en app unificada ---
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
import os


def crear_interfaz(parent):
    global entry_carpeta_entrada, entry_carpeta_salida, entry_nombre_salida, var_verificar
    global lbl_info, progress_bar, lbl_progress_pct

    # Limpiar parent
    for w in parent.winfo_children():
        w.destroy()

    padx = 20  # Ajustar el margen para mover los elementos ligeramente a la derecha

    # Estilo general
    parent.configure(bg="#f8f9fa")

    # Título
    tk.Label(
        parent,
        text="Combinar Archivos Excel",
        font=("Arial", 16, "bold"),
        bg="#f8f9fa",
        fg="#343a40",
    ).pack(pady=10)

    # Carpeta con archivos
    tk.Label(
        parent,
        text="Carpeta con archivos .xlsx (no incluye subcarpetas):",
        font=("Arial", 12),
        bg="#f8f9fa",
        fg="#343a40",
    ).pack(anchor="w", padx=padx, pady=(12, 0))
    frame_ent = tk.Frame(parent, bg="#f8f9fa")
    frame_ent.pack(fill="x", padx=padx, pady=6)
    entry_carpeta_entrada = tk.Entry(frame_ent, width=52, font=("Arial", 10))
    entry_carpeta_entrada.pack(side="left", padx=(0, 8))
    tk.Button(
        frame_ent,
        text="Seleccionar",
        command=seleccionar_carpeta_entrada,
        bg="#007bff",
        fg="white",
        font=("Arial", 10),
        relief="flat",
    ).pack(side="left")

    lbl_info = tk.Label(
        parent,
        text="Archivos detectados: 0",
        font=("Arial", 10),
        bg="#f8f9fa",
        fg="#343a40",
    )
    lbl_info.pack(anchor="w", padx=padx)

    # Carpeta de destino
    tk.Label(
        parent,
        text="Carpeta de destino:",
        font=("Arial", 12),
        bg="#f8f9fa",
        fg="#343a40",
    ).pack(anchor="w", padx=padx, pady=(12, 0))
    frame_sal = tk.Frame(parent, bg="#f8f9fa")
    frame_sal.pack(fill="x", padx=padx, pady=6)
    entry_carpeta_salida = tk.Entry(frame_sal, width=40, font=("Arial", 10))
    entry_carpeta_salida.pack(side="left", padx=(0, 8))
    tk.Button(
        frame_sal,
        text="Seleccionar",
        command=seleccionar_carpeta_salida,
        bg="#007bff",
        fg="white",
        font=("Arial", 10),
        relief="flat",
    ).pack(side="left")

    # Nombre archivo de salida
    tk.Label(
        parent,
        text="Nombre archivo de salida (.xlsx):",
        font=("Arial", 12),
        bg="#f8f9fa",
        fg="#343a40",
    ).pack(anchor="w", padx=padx, pady=(8, 0))
    entry_nombre_salida = tk.Entry(parent, width=40, font=("Arial", 10))
    entry_nombre_salida.insert(0, "Concatenado.xlsx")
    entry_nombre_salida.pack(anchor="w", padx=padx, pady=(4, 6))

    var_verificar = tk.IntVar(value=1)
    chk = tk.Checkbutton(
        parent,
        text="Verificar que todas las columnas coincidan (mismo orden y nombres). Si hay diferencias preguntar.",
        variable=var_verificar,
        font=("Arial", 10),
        bg="#f8f9fa",
        fg="#343a40",
    )
    chk.pack(anchor="w", padx=padx, pady=(6, 0))

    frame_botones = tk.Frame(parent, bg="#f8f9fa")
    frame_botones.pack(pady=12)
    btn_concat = tk.Button(
        frame_botones,
        text="🔗 Concatenar",
        command=concatenar,
        bg="#28a745",
        fg="white",
        font=("Arial", 10),
        width=14,
        relief="flat",
    )
    btn_concat.pack(side="left", padx=8)
    btn_limpiar = tk.Button(
        frame_botones,
        text="🧹 Limpiar",
        command=limpiar_campos,
        bg="#dc3545",
        fg="white",
        font=("Arial", 10),
        width=12,
        relief="flat",
    )
    btn_limpiar.pack(side="left", padx=8)

    progress_bar = ttk.Progressbar(
        parent, orient="horizontal", length=480, mode="determinate"
    )
    progress_bar.pack(pady=(6, 2))
    lbl_progress_pct = tk.Label(
        parent, text="", anchor="e", font=("Arial", 10), bg="#f8f9fa", fg="#343a40"
    )
    lbl_progress_pct.pack(anchor="e", padx=padx)

    tk.Label(
        parent,
        font=("Arial", 10),
        bg="#f8f9fa",
        fg="#343a40",
    ).pack(anchor="w", padx=padx, pady=(10, 0))


def seleccionar_carpeta_entrada():
    carpeta = filedialog.askdirectory(
        title="Seleccionar carpeta con archivos .xlsx (no incluye subcarpetas)"
    )
    if carpeta:
        entry_carpeta_entrada.delete(0, tk.END)
        entry_carpeta_entrada.insert(0, carpeta)
        actualizar_info_archivos(carpeta)


def seleccionar_carpeta_salida():
    carpeta = filedialog.askdirectory(title="Seleccionar carpeta de destino")
    if carpeta:
        entry_carpeta_salida.delete(0, tk.END)
        entry_carpeta_salida.insert(0, carpeta)


def limpiar_campos():
    entry_carpeta_entrada.delete(0, tk.END)
    lbl_info.config(text="Archivos detectados: 0")
    entry_carpeta_salida.delete(0, tk.END)
    entry_nombre_salida.delete(0, tk.END)
    entry_nombre_salida.insert(0, "Concatenado.xlsx")
    var_verificar.set(1)
    progress_bar["value"] = 0
    lbl_progress_pct.config(text="")


def actualizar_info_archivos(carpeta):
    archivos = [
        f
        for f in os.listdir(carpeta)
        if f.lower().endswith(".xlsx") and not f.startswith("~$")
    ]
    lbl_info.config(text=f"Archivos detectados: {len(archivos)}")


def concatenar():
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
    root = tk.Tk()
    root.title("Concatenar Excel - GUI")
    root.geometry("560x360")
    root.resizable(False, False)
    crear_interfaz(root)
    root.mainloop()
