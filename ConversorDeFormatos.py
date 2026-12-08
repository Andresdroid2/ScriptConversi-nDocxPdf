import platform
import subprocess
import os
from tkinter import Tk,filedialog

root = Tk()
root.withdraw()

carpetaOrigen=filedialog.askdirectory(title="Seleccione la carpeta a trabajar")
carpetaPDF = os.path.join(carpetaOrigen,"PDF")

sistema = platform.system()

def convertirLibreoffice(ruta_docx):
    comando = [
     "soffice","--headless","--convert-to","pdf","--outdir",carpetaPDF,ruta_docx
    ]
    subprocess.run(comando)

def convertirDocx2Pdf(ruta_docx,ruta_pdf):
    from docx2pdf import convert
    convert(ruta_docx,ruta_pdf)
os.makedirs(carpetaOrigen,exist_ok=True)

for archivo in os.listdir(carpetaOrigen):
    if archivo.endswith(".docx" ):
        ruta_docx = os.path.join(carpetaOrigen,archivo)
        ruta_pdf = os.path.join(carpetaPDF,archivo.replace(".docx",".pdf"))
        if sistema == "Windows":
            try:
                convertirDocx2Pdf(ruta_docx,ruta_pdf)
            except Exception as e:
                print(f"Error en la conversión: {e}")        
        else:
            try:
                convertirLibreoffice(ruta_docx)
            except Exception as e:
                            print(f"Error en la conversión: {e}")  
print("Conversión terminada")

        
