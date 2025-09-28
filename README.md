# 📊 Excel Pro Apps con GUI

Aplicación en Python con Tkinter que ofrece funcionalidades para combinar, convertir y dividir archivos Excel y CSV.

## ✅ Características

- Interfaz gráfica amigable.
- Funcionalidades:
  - **Combinar Excel**: Une múltiples archivos Excel en uno solo.
  - **Convertir CSV ↔ Excel**: Convierte entre formatos CSV y Excel.
  - **Dividir Excel**: Separa un archivo Excel en múltiples partes con un número de filas definido por el usuario.
- Mantiene los encabezados en todos los archivos divididos.
- Soporta archivos `.xlsx` y `.csv`.
- Permite elegir la cantidad de filas por archivo.
- Campo opcional para personalizar el sufijo (`_{n}` por defecto).
- Barra de progreso durante los procesos.
- Mensajes finales con estadísticas claras.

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
python excel-pro-app.py
```

1. Selecciona la funcionalidad deseada:
   - **Combinar Excel**: Une múltiples archivos Excel.
   - **Convertir CSV ↔ Excel**: Convierte entre formatos CSV y Excel.
   - **Dividir Excel**: Separa un archivo Excel en múltiples partes.
2. Sigue las instrucciones específicas de cada funcionalidad.
3. Espera a que finalice el proceso con la barra de progreso.

## 📦 Generar ejecutable en Windows

Instalar PyInstaller:

```sh
pip install pyinstaller
```

Generar el ejecutable:

```sh
pyinstaller --onefile --windowed excel-pro-app.py
```

- `--onefile` → empaqueta todo en un solo `.exe`.
- `--windowed` → evita la consola negra al abrir el programa.

El ejecutable estará en:

```
dist/excel-pro-app.exe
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
