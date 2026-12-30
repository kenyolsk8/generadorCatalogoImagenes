import os
import xlsxwriter
from PIL import Image, ImageFont, ImageDraw

def solicitarCarpetaImagenes(mensaje):
 """
    Solicita y valida la ruta de una carpeta de imagenes.

    Solicita repetidamente una ruta al usuario hasta que
    corresponda a un directorio existente.

    :param mensaje: Mensaje mostrado al usuario para solicitar la ruta.
    :type mensaje: str
    :return: Ruta de la carpeta de imagenes validada.
    :rtype: str
    """
 while True:
    entrada = input(mensaje).strip('"').strip("'")
    if not entrada:
      print("colocar ruta de carpeta imagenes")

      continue

    if os.path.exists(entrada) and os.path.isdir(entrada):
      return entrada
    
    print("La carpeta no existe o es invalido, ingrese nuevamente")

def solicitarCarpetaDestino(mensaje):

 """
    Solicita y valida la ruta de la carpeta destino.

    Solicita repetidamente una ruta al usuario hasta que
    corresponda a un directorio existente o crea la carpeta si no existe.

    :param mensaje: Mensaje mostrado al usuario para solicitar la ruta.
    :type mensaje: str
    :return: Ruta de la carpeta de destino validada.
    :rtype: str
    """
 while True:
    entrada = input(mensaje).strip('"').strip("'")
    if not entrada:
      print("colocar ruta de carpeta destino")
      continue

    os.makedirs(entrada, exist_ok=True)
    return entrada

def solicitarTextoMarcaAgua(mensaje):
    """
    Solicita al usuario el texto para la marca de agua.

    :param mensaje: Mensaje mostrado al usuario para solicitar el texto.
    :type mensaje: str
    :return: Texto de la marca de agua o None si no se proporciona.
    :rtype: str or None
    """
    text = input(mensaje).strip()
    if not text:
        return None
    return text

def procesarImagenes(carpetaEntrada, carpetaSalida, marcaAgua):
  """
    Procesa las imágenes en la carpeta de entrada y las guarda en la carpeta de salida.

    :param carpetaEntrada: Ruta de la carpeta que contiene las imágenes.
    :type carpetaEntrada: str
    :param carpetaSalida: Ruta de la carpeta donde se guardarán las imágenes procesadas.
    :type carpetaSalida: str
    :param marcaAgua: Texto para la marca de agua.
    :type marcaAgua: str or None
  """
  validExtensions = {".jpg", ".jpeg", ".png"}
  reportsLog = []
  fontStyle = ImageFont.load_default(size=22)  

  for fileName in os.listdir(carpetaEntrada):
    fullPath = os.path.join(carpetaEntrada, fileName)
    if not os.path.isfile(fullPath):
      continue
    _, extension = os.path.splitext(fileName)
    if extension.lower() not in validExtensions:
      continue

    with Image.open(fullPath) as imagen:

     formatoOriginal = imagen.format or extension.lstrip(".").upper() 

     anchoOriginal, altoOriginal = imagen.size

     modifiedImage = imagen.copy()
     
     modifiedImage.thumbnail((800, 800))  

     finalImage = modifiedImage.convert("L")

     if marcaAgua is not None:
       dibujo = ImageDraw.Draw(finalImage)
       cajaTexto = dibujo.textbbox((0, 0), marcaAgua, font=fontStyle)
       altoTexto = cajaTexto[3] - cajaTexto[1]
       margin = 15
       posX = margin
       posY = max(0, finalImage.height - altoTexto - margin)
       dibujo.text((posX, posY), marcaAgua, fill="white", font=fontStyle)
     outputPath = os.path.join(carpetaSalida, fileName)
     finalImage.save(outputPath, optimize=True, quality=25)
    
     reportsLog.append([
        fileName,
        formatoOriginal,
        anchoOriginal,
        altoOriginal,
        "Procesada"
        ])
    generarInformeExcel(carpetaSalida, reportsLog)

def generarInformeExcel(carpetaSalida, reportsLog):
  """

  Genera un informe en formato Excel con los resultados del procesamiento de imágenes.

  :param carpetaSalida: Ruta de la carpeta donde se guardará el informe.
  :type carpetaSalida: str
  :param reportsLog: Lista con los registros del procesamiento.
  :type reportsLog: list
  """

  reportPath = os.path.join(carpetaSalida, "reporte_imagenes.xlsx")
  workbook = xlsxwriter.Workbook(reportPath)
  worksheet = workbook.add_worksheet("Report Records")

  headers = [
    "Original File Name",
    "Image Format",
    "Original Width",
    "Original Height",
    "Status"
  ]

  for col, header in enumerate(headers):
    worksheet.write(0, col, header)

  for row, record in enumerate(reportsLog, start=1):
    for col, value in enumerate(record):
      worksheet.write(row, col, value)

  worksheet.set_column("A:A", 25)
  worksheet.set_column("B:B", 18)
  worksheet.set_column("C:C", 18)
  worksheet.set_column("D:D", 18)
  worksheet.set_column("E:E", 15)

  workbook.close()
  print("Excel report generated succsessfully")
   
print("=== Generador de Catálogo e Informes de Imágenes ===")
carpetaEntrada = solicitarCarpetaImagenes(
        "1. coloque la ruta de la carpeta con las imágenes (jpeg/png/jpg): "
    )

carpetaSalida = solicitarCarpetaDestino(
        "2. coloque la ruta de la carpeta donde se guardará el catálogo e informes: "
    )

marcaAgua = solicitarTextoMarcaAgua(
        "3. coloque el texto de la marca de agua (opcional): "
    )
procesarImagenes(carpetaEntrada, carpetaSalida, marcaAgua)
