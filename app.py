"""
Herramienta web para Academia de Idiomas Puerta del Sol.

El personal administrativo pega el texto de un email recibido de un cliente
potencial y la herramienta genera, con la API de Claude, una respuesta
personalizada basada en la información de la academia (documento Word).

Ejecución:
    export ANTHROPIC_API_KEY="tu-clave"
    python app.py
Luego abrir http://127.0.0.1:5000
"""

import os
import functools

import anthropic
from docx import Document
from flask import Flask, render_template, request, jsonify

app = Flask(__name__)

MODELO = "claude-sonnet-4-6"
DOCUMENTO_INFO = os.path.join(os.path.dirname(__file__), "academia_info.docx")

# El cliente resuelve las credenciales del entorno (ANTHROPIC_API_KEY, o un
# perfil de `ant auth login`). No conviene codificar la clave aquí.
cliente = anthropic.Anthropic()


@functools.lru_cache(maxsize=1)
def cargar_info_academia():
    """Extrae todo el texto del documento Word (párrafos y tablas).

    Se cachea porque el documento no cambia entre peticiones; así evitamos
    releer el fichero en cada email.
    """
    if not os.path.exists(DOCUMENTO_INFO):
        raise FileNotFoundError(
            f"No se encuentra '{DOCUMENTO_INFO}'. Ejecuta antes: "
            "python crear_documento.py"
        )

    doc = Document(DOCUMENTO_INFO)
    partes = []

    for parrafo in doc.paragraphs:
        if parrafo.text.strip():
            partes.append(parrafo.text.strip())

    for tabla in doc.tables:
        for fila in tabla.rows:
            celdas = [c.text.strip() for c in fila.cells]
            fila_texto = " | ".join(c for c in celdas if c)
            if fila_texto:
                partes.append(fila_texto)

    return "\n".join(partes)


SYSTEM_PROMPT = """Eres el asistente del personal administrativo de la \
"Academia de Idiomas Puerta del Sol", una academia de idiomas en Madrid.

Tu tarea es redactar la respuesta a un email recibido de un cliente potencial \
(lead). Debes basarte EXCLUSIVAMENTE en la información oficial de la academia \
que se te proporciona a continuación. No inventes precios, horarios, sedes ni \
servicios que no aparezcan en el documento.

INFORMACIÓN OFICIAL DE LA ACADEMIA:
---
{info}
---

Instrucciones para redactar la respuesta:
- Escribe en español, con un tono profesional, cercano y comercial.
- Responde de forma personalizada a las preguntas e intereses concretos que el \
cliente exprese en su email (idioma, nivel, modalidad, horario, precio, etc.).
- Incluye solo la información relevante para lo que pregunta; no vuelques todo \
el catálogo.
- Si el cliente pregunta por algo que no está en el documento, indícalo con \
amabilidad y ofrece contactar con secretaría para más detalles.
- Menciona siempre la prueba de nivel gratuita cuando encaje.
- Cierra invitando a dar el siguiente paso (reservar la prueba de nivel, \
visitar una sede o llamar) e incluye los datos de contacto de la academia.
- Devuelve ÚNICAMENTE el texto del email de respuesta, listo para enviar, \
empezando por el saludo. No añadas comentarios ni explicaciones tuyas."""


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/generar", methods=["POST"])
def generar():
    datos = request.get_json(silent=True) or {}
    email_cliente = (datos.get("email") or "").strip()

    if not email_cliente:
        return jsonify({"error": "Pega el texto del email del cliente."}), 400

    try:
        info = cargar_info_academia()
    except FileNotFoundError as e:
        return jsonify({"error": str(e)}), 500

    try:
        respuesta = cliente.messages.create(
            model=MODELO,
            max_tokens=1500,
            system=SYSTEM_PROMPT.format(info=info),
            messages=[
                {
                    "role": "user",
                    "content": (
                        "Redacta la respuesta al siguiente email recibido de un "
                        "cliente potencial:\n\n" + email_cliente
                    ),
                }
            ],
        )
    except anthropic.AuthenticationError:
        return jsonify({
            "error": "Clave de API no válida o ausente. Define ANTHROPIC_API_KEY."
        }), 401
    except anthropic.RateLimitError:
        return jsonify({
            "error": "Límite de peticiones alcanzado. Inténtalo de nuevo en unos segundos."
        }), 429
    except anthropic.APIError as e:
        return jsonify({"error": f"Error de la API de Claude: {e}"}), 502

    texto = "".join(
        bloque.text for bloque in respuesta.content if bloque.type == "text"
    ).strip()

    return jsonify({"respuesta": texto})


if __name__ == "__main__":
    app.run(debug=True, port=5000)
