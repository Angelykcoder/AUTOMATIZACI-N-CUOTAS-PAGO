from datetime import datetime
from docx import Document
from pathlib import Path
import re
import unicodedata
import os

# ==========================================
# CONFIGURACION
# ==========================================

PLANTILLA = r"C:\Users\LENOVO\Desktop\AUTOMATIZAR COBROS\MONTESSORI.docx"
CARPETA_SALIDA = r"C:\Users\LENOVO\Desktop\NOTAS DE COBRO"
import os

print("PLANTILLA:", PLANTILLA)
print("EXISTE:", os.path.exists(PLANTILLA))
PRECIO_MES = 235

MESES = [
    "enero",
    "febrero",
    "marzo",
    "abril",
    "mayo",
    "junio",
    "julio",
    "agosto",
    "septiembre",
    "octubre",
    "noviembre",
    "diciembre"
]

# ==========================================
# UTILIDADES
# ==========================================

def quitar_tildes(texto):
    return ''.join(
        c for c in unicodedata.normalize('NFD', texto)
        if unicodedata.category(c) != 'Mn'
    )

def nombre_archivo_seguro(nombre):
    nombre = quitar_tildes(nombre)
    nombre = re.sub(r'[\\/*?:"<>|]', "", nombre)
    return nombre

# ==========================================
# DETECTAR MESES
# ==========================================

def expandir_rango(inicio, fin):
    i1 = MESES.index(inicio)
    i2 = MESES.index(fin)
    return MESES[i1:i2+1]

def extraer_meses(texto):

    texto = quitar_tildes(texto.lower())

    if "-" in texto:
        partes = texto.split("-")

        if len(partes) == 2:
            inicio = partes[0].strip()
            fin = partes[1].strip()

            if inicio in MESES and fin in MESES:
                return expandir_rango(inicio, fin)

    encontrados = []

    for mes in MESES:
        if re.search(rf"\b{mes}\b", texto):
            encontrados.append(mes)

    return encontrados

# ==========================================
# PARSEAR TEXTO
# ==========================================

def procesar_texto(texto):

    estudiantes = []
    grado_actual = ""

    lineas = texto.splitlines()

    for linea in lineas:

        linea = linea.strip()

        if not linea:
            continue

        if not linea.startswith("*"):
            grado_actual = linea
            continue

        contenido = linea.lstrip("*").strip()

        contenido_normalizado = quitar_tildes(contenido.lower())

        posicion_mes = None

        for mes in MESES:
            pos = contenido_normalizado.find(mes)

            if pos != -1:
                if posicion_mes is None or pos < posicion_mes:
                    posicion_mes = pos

        if posicion_mes is None:
            continue

        nombre = contenido[:posicion_mes].strip()
        texto_meses = contenido[posicion_mes:].strip()

        meses = extraer_meses(texto_meses)

        cantidad = len(meses)
        total = cantidad * PRECIO_MES

        estudiantes.append({
            "grado": grado_actual,
            "nombre": nombre,
            "meses": meses,
            "cantidad": cantidad,
            "total": total
        })

    return estudiantes

# ==========================================
# REEMPLAZAR TEXTO EN WORD
# ==========================================

def reemplazar_parrafo(parrafo, reemplazos):

    texto = "".join(run.text for run in parrafo.runs)

    original = texto

    for buscar, reemplazar in reemplazos.items():
        texto = texto.replace(buscar, str(reemplazar))

    if texto != original:

        if parrafo.runs:
            parrafo.runs[0].text = texto

            for run in parrafo.runs[1:]:
                run.text = ""

def reemplazar_documento(doc, reemplazos):

    for p in doc.paragraphs:
        reemplazar_parrafo(p, reemplazos)

    for tabla in doc.tables:
        for fila in tabla.rows:
            for celda in fila.cells:
                for p in celda.paragraphs:
                    reemplazar_parrafo(p, reemplazos)

# ==========================================
# GENERAR DOCUMENTOS
# ==========================================

def generar_documento(estudiante):

    doc = Document(PLANTILLA)

    fecha = datetime.now()

    meses_es = {
        1: "enero",
        2: "febrero",
        3: "marzo",
        4: "abril",
        5: "mayo",
        6: "junio",
        7: "julio",
        8: "agosto",
        9: "septiembre",
        10: "octubre",
        11: "noviembre",
        12: "diciembre"
    }

    meses_texto = ", ".join(
        mes.capitalize()
        for mes in estudiante["meses"]
    )

    reemplazos = {

        "«DIA»":
            fecha.day,

        "«MES_ACTUAL»":
            meses_es[fecha.month],

        "«ANIO»":
            fecha.year,

        "«NOMBRE»":
            estudiante["nombre"],

        "«CANTIDAD»":
            estudiante["cantidad"],

        "«MESES»":
            meses_texto,

        "«TOTAL_MESES»":
            estudiante["total"],

        "«INSCRIPCION»":
            "",

        "«PRECIO_INSCRIPCION»":
            "",

        "«MESES_MAS_INSCRIPCIPON»":
            estudiante["total"]
    }

    reemplazar_documento(doc, reemplazos)

    Path(CARPETA_SALIDA).mkdir(exist_ok=True)

    archivo = os.path.join(
        CARPETA_SALIDA,
        f"{nombre_archivo_seguro(estudiante['nombre'])}.docx"
    )

    doc.save(archivo)

    return archivo

# ==========================================
# MAIN
# ==========================================

def main():

    print("\nPEGUE EL LISTADO COMPLETO.")
    print("Cuando termine escriba FIN en una linea sola.\n")

    lineas = []

    while True:

        linea = input()

        if linea.strip().upper() == "FIN":
            break

        lineas.append(linea)

    texto = "\n".join(lineas)

    estudiantes = procesar_texto(texto)

    print(f"\nSe detectaron {len(estudiantes)} estudiantes.\n")

    for estudiante in estudiantes:

        archivo = generar_documento(estudiante)

        print(
            f"✓ {estudiante['nombre']} | "
            f"{estudiante['cantidad']} meses | "
            f"Q{estudiante['total']} | "
            f"{archivo}"
        )

    print("\nDOCUMENTOS GENERADOS CORRECTAMENTE")

if __name__ == "__main__":
    main()