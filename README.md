# Conversor DOCX a PDF

Script en Python que convierte documentos de Word (`.docx`) a PDF y **detecta automáticamente el sistema operativo** (Windows o Linux) para usar el método de conversión adecuado en cada uno.

## Características

- Detección automática del sistema operativo con `platform.system()`
- Conversión de uno o varios archivos `.docx` a `.pdf`
- Funciona en Windows y Linux sin cambiar el código

## Cómo funciona

| Sistema operativo | Método de conversión         | Requisito externo        |
| ----------------- | ---------------------------- | ------------------------ |
| Windows           | Librería `docx2pdf`          | Microsoft Word instalado |
| Linux             | LibreOffice en modo headless | LibreOffice instalado    |

```python
import platform

sistema = platform.system()  # "Windows" o "Linux"
```

## Requisitos

- Python 3.8 o superior
- **Windows:** Microsoft Word
- **Linux:** LibreOffice

## Instalación

1. Clona el repositorio:

   ```bash
   git clone https://github.com/<usuario>/<repositorio>.git
   cd <repositorio>
   ```

2. (Opcional) Crea un entorno virtual:

   ```bash
   python -m venv venv
   source venv/bin/activate      # Linux
   venv\Scripts\activate         # Windows
   ```

3. Instala las dependencias de Python:

   ```bash
   pip install docx2pdf          # solo necesario en Windows
   ```

4. En Linux, instala LibreOffice:

   ```bash
   # Debian / Ubuntu
   sudo apt update
   sudo apt install libreoffice-writer

   # Fedora
   sudo dnf install libreoffice-writer
   ```

## Uso

Se ejecuta el script y con una ventana emergente se selecciona la ruta donde se convierten los archivos `.docx`.

```bash
python ConversorDeFormatos.py
```

El PDF se genera en una subcarpeta llamada **PDF** dentro de la carpeta del archivo original, con el mismo nombre:

```
documento.docx  ->  documento.pdf
```

## Código

```python
import os
import platform
import subprocess
from tkinter import Tk, filedialog

root = Tk()
root.withdraw()
carpetaOrigen = filedialog.askdirectory(title="Seleccione la carpeta a trabajar")
root.destroy()

if not carpetaOrigen:
    raise SystemExit("No se seleccionó ninguna carpeta")

carpetaPDF = os.path.join(carpetaOrigen, "PDF")
os.makedirs(carpetaPDF, exist_ok=True)

sistema = platform.system()


def convertirLibreoffice(ruta_docx):
    subprocess.run(
        ["soffice", "--headless", "--convert-to", "pdf",
         "--outdir", carpetaPDF, ruta_docx],
        check=True,
    )


def convertirDocx2Pdf(ruta_docx, ruta_pdf):
    from docx2pdf import convert
    convert(ruta_docx, ruta_pdf)


convertidos = 0
for archivo in os.listdir(carpetaOrigen):
    if not archivo.lower().endswith(".docx") or archivo.startswith("~$"):
        continue

    ruta_docx = os.path.join(carpetaOrigen, archivo)
    nombre = os.path.splitext(archivo)[0]
    ruta_pdf = os.path.join(carpetaPDF, nombre + ".pdf")

    try:
        if sistema == "Windows":
            convertirDocx2Pdf(ruta_docx, ruta_pdf)
        else:
            convertirLibreoffice(ruta_docx)
        convertidos += 1
    except Exception as e:
        print(f"Error al convertir '{archivo}': {e}")

print(f"Conversión terminada: {convertidos} archivo(s) convertido(s)")
```

## Solución de problemas

- **`soffice: command not found` (Linux):** LibreOffice no está instalado o no está en el `PATH`. Instálalo con los comandos de arriba.
- **Error de `docx2pdf` en Windows:** comprueba que Microsoft Word esté instalado y que el archivo no esté abierto en otro programa.
- **Uso desde WSL:** WSL se detecta como Linux, así que necesita LibreOffice instalado dentro de la distribución, aunque Word esté en Windows.
- **El PDF queda con el formato distinto al original:** LibreOffice puede renderizar algunas fuentes o estilos de forma diferente a Word. Instala las fuentes usadas en el documento.

## Limitaciones

- Solo convierte archivos `.docx` (no `.doc` ni `.odt`).
- En Windows depende de tener Word.
- En Linux depende de LibreOffice.

## Licencia

Este proyecto está bajo la licencia MIT. Consulta el archivo `LICENSE` para más detalles.
