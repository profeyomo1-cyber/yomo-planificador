import os
import re
import time
from datetime import datetime

from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT

from telegram import Update
from telegram.ext import (
    ApplicationBuilder,
    CommandHandler,
    MessageHandler,
    ContextTypes,
    filters
)

from google import genai


# =====================================================
# CONFIGURACIÓN
# =====================================================

TELEGRAM_TOKEN = os.getenv("TELEGRAM_TOKEN")
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY")


MODELO = "gemini-3.5-flash-lite"

cliente = genai.Client(api_key=GEMINI_API_KEY)


# =====================================================
# LIMPIAR TEXTO
# =====================================================

def limpiar_texto(texto):

    simbolos = [
        "$",
        "$$",
        "\\(",
        "\\)",
        "\\[",
        "\\]",
        "**",
        "__",
        "`"
    ]

    for simbolo in simbolos:
        texto = texto.replace(simbolo, "")

    return texto


# =====================================================
# CREAR DOCUMENTO WORD
# =====================================================

def crear_documento(tema, contenido):

    documento = Document()

    for seccion in documento.sections:

        seccion.top_margin = Inches(0.7)
        seccion.bottom_margin = Inches(0.7)
        seccion.left_margin = Inches(0.7)
        seccion.right_margin = Inches(0.7)

    titulo = documento.add_paragraph()

    titulo.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

    run = titulo.add_run("PLANIFICACIÓN DIDÁCTICA")

    run.bold = True
    run.font.size = Pt(14)

    subtitulo = documento.add_paragraph()

    subtitulo.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

    run = subtitulo.add_run(tema.upper())

    run.bold = True
    run.font.size = Pt(12)

    documento.add_paragraph()

    fecha = datetime.now().strftime("%d/%m/%Y %H:%M")

    datos = documento.add_paragraph()

    run = datos.add_run(
        f"Docente: Licenciado Yorgen Luis Montiel Lameda\n"
    )

    run.bold = True
    run.font.size = Pt(10)

    datos.add_run(
        f"Fecha de generación: {fecha}\n"
    )

    documento.add_paragraph()

    for linea in contenido.split("\n"):

        linea = linea.strip()

        if not linea:
            continue

        linea = limpiar_texto(linea)

        parrafo = documento.add_paragraph()

        if linea.isupper():

            run = parrafo.add_run(linea)

            run.bold = True
            run.font.size = Pt(11)

        else:

            run = parrafo.add_run(linea)

            run.font.size = Pt(10)

    nombre = re.sub(r'[\\/*?:"<>|]', "", tema)

    archivo = f"Planificacion_{nombre}.docx"

    documento.save(archivo)

    return archivo


# =====================================================
# GENERAR PLANIFICACIÓN
# =====================================================

def generar_planificacion(tema, condicion=""):

    prompt = f"""

Actúa como un docente experto y diseñador instruccional.

Elabora una planificación didáctica breve y profesional.

Tema:

{tema}

Condición adicional:

{condicion}

La planificación debe ocupar aproximadamente entre 2 y 3 páginas.

Debe incluir:

DATOS GENERALES

- Asignatura.
- Año.
- Tiempo.
- Tema.

OBJETIVOS DE APRENDIZAJE.

INDICADORES DE LOGRO.

INICIO (15 minutos).

DESARROLLO (60 minutos).

CIERRE (15 minutos).

POSIBLES PREGUNTAS DE LOS ESTUDIANTES.

POSIBLES DIFICULTADES.

INSTRUMENTOS DE EVALUACIÓN.

MATERIALES Y RECURSOS.

REVISIÓN Y FIRMA DEL CUADERNO.

TAREA PARA LA CASA.

La inteligencia artificial puede modificar la estructura si el tema lo requiere.

No utilices símbolos matemáticos de LaTeX.

No utilices:

$

$$

\\(

\\)

\\[

\\]

Utiliza texto normal.

No hagas la planificación demasiado extensa.
"""

    for intento in range(3):

        try:

            respuesta = cliente.models.generate_content(

                model=MODELO,

                contents=prompt

            )

            return respuesta.text

        except Exception:

            time.sleep(5)

    raise Exception(
        "No fue posible generar la planificación."
    )


# =====================================================
# COMANDO START
# =====================================================

async def start(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE
):

    mensaje = """

¡Bienvenido!

Escribe solamente el tema:

Ejemplo:

Ecuaciones lineales

O escribe:

Tema, instrucción adicional

Ejemplos:

Fotosíntesis, incluye un experimento.

Leyes de Newton, prioriza los ejercicios prácticos.
"""

    await update.message.reply_text(mensaje)


# =====================================================
# PROCESAR MENSAJES
# =====================================================

async def procesar_mensaje(

    update: Update,

    context: ContextTypes.DEFAULT_TYPE

):

    texto = update.message.text.strip()

    if "," in texto:

        partes = texto.split(",", 1)

        tema = partes[0].strip()

        condicion = partes[1].strip()

    else:

        tema = texto

        condicion = ""

    espera = await update.message.reply_text(

        "⏳ Generando el documento..."

    )

    try:

        contenido = generar_planificacion(

            tema,

            condicion

        )

        archivo = crear_documento(

            tema,

            contenido

        )

        with open(archivo, "rb") as documento:

            await update.message.reply_document(

                document=documento,

                filename=archivo,

                caption="✅ Planificación generada correctamente."

            )

        os.remove(archivo)

        await espera.delete()

    except Exception as e:

        await update.message.reply_text(

            f"❌ Error:\n\n{e}"

        )


# =====================================================
# EJECUTAR BOT
# =====================================================

def main():

    app = ApplicationBuilder().token(

        TELEGRAM_TOKEN

    ).build()

    app.add_handler(

        CommandHandler(

            "start",

            start

        )

    )

    app.add_handler(

        MessageHandler(

            filters.TEXT
            & ~filters.COMMAND,

            procesar_mensaje

        )

    )

    print("Bot iniciado...")

    app.run_polling()


if __name__ == "__main__":

    main()