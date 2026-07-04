# Generador de respuestas a leads · Academia de Idiomas Puerta del Sol

Herramienta web (Flask + Python) para que el personal administrativo de una
academia de idiomas genere respuestas personalizadas a los emails de clientes
potenciales. El administrativo pega el texto del email recibido y la herramienta
usa la **API de Claude** (`claude-sonnet-4-6`) para redactar una respuesta basada
en un documento Word con la información de la academia (precios, horarios,
niveles, modalidades y ubicaciones). La respuesta aparece en pantalla lista para
copiar al portapapeles.

## Archivos

| Archivo | Descripción |
|---|---|
| `app.py` | Aplicación Flask (rutas `/` y `/generar`). |
| `crear_documento.py` | Genera `academia_info.docx` con datos ficticios realistas de una academia en Madrid. |
| `academia_info.docx` | Documento Word con la información de la academia (contexto para Claude). |
| `templates/index.html` | Interfaz web: campo de texto, resultado y botón de copiar. |
| `requirements.txt` | Dependencias (Flask, anthropic, python-docx). |

## Instalación

```bash
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

## Configuración de la clave de API

```bash
export ANTHROPIC_API_KEY="tu-clave-de-anthropic"
```

## Uso

1. (Opcional) Regenera el documento de ejemplo:
   ```bash
   python crear_documento.py
   ```
2. Arranca la aplicación:
   ```bash
   python app.py
   ```
3. Abre <http://127.0.0.1:5000> en el navegador.
4. Pega el email del cliente, pulsa **Generar respuesta** (o `Ctrl/Cmd + Enter`)
   y copia el resultado con **Copiar al portapapeles**.

## Personalización

Para adaptar la herramienta a otra academia, edita `crear_documento.py` con tus
datos reales (o sustituye directamente `academia_info.docx` por tu propio
documento) y ajusta las instrucciones del `SYSTEM_PROMPT` en `app.py`.
