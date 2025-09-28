
# 📊 Divisor de Excel con GUI

Aplicación en Python con Tkinter que divide un archivo Excel en múltiples partes con un número de filas definido por el usuario.

## ✅ Características

- Interfaz gráfica amigable.
- Mantiene los encabezados en todos los archivos divididos.
- Soporta archivos `.xlsx`.
- Permite elegir la cantidad de filas por archivo.
- Campo opcional para personalizar el sufijo (`_{n}` por defecto).
- Barra de progreso durante el proceso.
- Mensaje final con estadísticas claras (cantidad de archivos y filas en el último archivo).
- Nombres de salida basados en el archivo original (`Archivo.xlsx` → `Archivo_1.xlsx`, `Archivo_2.xlsx`...).

## 🚀 Instalación

Clona o descarga este repositorio y entra a la carpeta del proyecto.

### 1️⃣ Crear entorno virtual (opcional pero recomendado)

```sh
python -m venv venv
```

**Activar entorno:**

- **Windows (CMD):**
	```sh
	venv\Scripts\activate
	```
- **Windows PowerShell:**
	```sh
	venv\Scripts\Activate.ps1
	```
- **Linux/Mac:**
	```sh
	source venv/bin/activate
	```

### 2️⃣ Instalar dependencias

```sh
pip install -r requirements.txt
```

Archivo `requirements.txt` mínimo:
```
pandas
openpyxl
```
> (Tkinter ya viene incluido en Python para Windows, no necesitas instalarlo.)

## 🖥️ Uso

Ejecutar la aplicación:

```sh
python divisor_excel.py
```

1. Selecciona el archivo Excel.
2. Ingresa la cantidad de filas por archivo (sin contar encabezado).
3. (Opcional) Activa el campo de sufijo y personalízalo (`_Parte{n}`, `_Div{n}`, etc.).
4. Selecciona la carpeta de destino.
5. Espera a que finalice el proceso con la barra de progreso.

## 📦 Generar ejecutable en Windows

Instalar PyInstaller:

```sh
pip install pyinstaller
```

Generar el ejecutable:

```sh
pyinstaller --onefile --windowed divisor_excel.py
```

- `--onefile` → empaqueta todo en un solo `.exe`.
- `--windowed` → evita la consola negra al abrir el programa.

El ejecutable estará en:

```
dist/divisor_excel.exe
```

Ese archivo lo puedes llevar a cualquier PC con Windows.

## 📌 Notas

Si quieres separar dependencias de ejecución y desarrollo, puedes tener dos archivos:

**requirements.txt**
```
pandas
openpyxl
```

**requirements_dev.txt**
```
pandas
openpyxl
pyinstaller
```
