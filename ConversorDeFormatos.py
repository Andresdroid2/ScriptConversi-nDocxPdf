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
