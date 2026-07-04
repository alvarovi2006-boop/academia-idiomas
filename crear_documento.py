"""
Genera 'academia_info.docx', el documento Word de ejemplo con la información
de la academia (precios, horarios, niveles, modalidades, ubicaciones).

Uso:
    python crear_documento.py
"""

from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH


def añadir_titulo(doc, texto, tamaño=16, color=(0, 51, 102)):
    p = doc.add_paragraph()
    run = p.add_run(texto)
    run.bold = True
    run.font.size = Pt(tamaño)
    run.font.color.rgb = RGBColor(*color)
    return p


def crear_documento(ruta="academia_info.docx"):
    doc = Document()

    # Portada / cabecera
    titulo = doc.add_heading("Academia de Idiomas Puerta del Sol", level=0)
    titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub = doc.add_paragraph("Información general de cursos y servicios · Curso 2025-2026")
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph(
        "Academia de Idiomas Puerta del Sol es un centro acreditado en Madrid con más "
        "de 20 años de experiencia en la enseñanza de idiomas. Somos centro examinador "
        "oficial de Cambridge English y preparamos para las titulaciones DELE, DELF/DALF, "
        "Goethe-Zertifikat y CILS. Contamos con profesorado nativo y titulado."
    )

    # 1. Idiomas y niveles
    añadir_titulo(doc, "1. Idiomas y niveles")
    doc.add_paragraph(
        "Impartimos clases de inglés, francés, alemán, italiano y español para "
        "extranjeros (ELE). Todos los idiomas siguen el Marco Común Europeo de "
        "Referencia (MCER), con niveles desde A1 (principiante) hasta C2 (dominio):"
    )
    for nivel in [
        "A1 - Principiante",
        "A2 - Básico",
        "B1 - Intermedio",
        "B2 - Intermedio alto (nivel más solicitado)",
        "C1 - Avanzado",
        "C2 - Dominio / Proficiency",
    ]:
        doc.add_paragraph(nivel, style="List Bullet")
    doc.add_paragraph(
        "Realizamos una prueba de nivel gratuita y sin compromiso antes de la "
        "matriculación para asignar al alumno al grupo adecuado."
    )

    # 2. Modalidades
    añadir_titulo(doc, "2. Modalidades de clase")
    modalidades = [
        ("Grupos reducidos presenciales", "Máximo 8 alumnos por grupo. Aulas en nuestras sedes de Madrid."),
        ("Clases online en directo", "Mismos grupos y profesores que las presenciales, a través de videoconferencia."),
        ("Clases particulares (one-to-one)", "Horario totalmente flexible, presencial u online, contenido personalizado."),
        ("Cursos para empresas (in-company)", "Formación bonificable por FUNDAE impartida en las oficinas del cliente."),
        ("Cursos intensivos de verano", "Julio y agosto, de lunes a viernes, avance rápido de un nivel completo."),
    ]
    for nombre, desc in modalidades:
        p = doc.add_paragraph(style="List Bullet")
        p.add_run(f"{nombre}: ").bold = True
        p.add_run(desc)

    # 3. Horarios
    añadir_titulo(doc, "3. Horarios")
    doc.add_paragraph(
        "Los cursos regulares tienen una duración de octubre a junio, con 2 sesiones "
        "semanales de 1 hora y 30 minutos cada una. Franjas disponibles:"
    )
    tabla_h = doc.add_table(rows=1, cols=3)
    tabla_h.style = "Light Grid Accent 1"
    hdr = tabla_h.rows[0].cells
    hdr[0].text = "Franja"
    hdr[1].text = "Días"
    hdr[2].text = "Horario"
    horarios = [
        ("Mañana", "Lunes y miércoles", "09:30 - 11:00"),
        ("Mediodía", "Martes y jueves", "12:00 - 13:30"),
        ("Tarde", "Lunes y miércoles", "17:30 - 19:00"),
        ("Tarde-noche", "Martes y jueves", "19:30 - 21:00"),
        ("Sábados intensivo", "Sábado", "10:00 - 13:00"),
    ]
    for franja, dias, hora in horarios:
        celdas = tabla_h.add_row().cells
        celdas[0].text = franja
        celdas[1].text = dias
        celdas[2].text = hora
    doc.add_paragraph(
        "Las clases particulares y online se adaptan a la disponibilidad del alumno, "
        "de lunes a viernes de 08:00 a 22:00 y sábados de 10:00 a 14:00."
    )

    # 4. Precios
    añadir_titulo(doc, "4. Precios (IVA incluido)")
    doc.add_paragraph("Matrícula anual: 60 € (incluye material didáctico digital).")

    tabla_p = doc.add_table(rows=1, cols=3)
    tabla_p.style = "Light Grid Accent 1"
    hdr = tabla_p.rows[0].cells
    hdr[0].text = "Modalidad"
    hdr[1].text = "Precio"
    hdr[2].text = "Detalle"
    precios = [
        ("Grupo reducido presencial", "129 €/mes", "3 h semanales, máx. 8 alumnos"),
        ("Grupo online en directo", "115 €/mes", "3 h semanales"),
        ("Clase particular presencial", "32 €/hora", "Bono de 10 h: 290 €"),
        ("Clase particular online", "28 €/hora", "Bono de 10 h: 250 €"),
        ("Curso intensivo de verano", "320 €/mes", "20 h semanales (lun-vie)"),
        ("Preparación exámenes oficiales", "150 €/mes", "Incluye simulacros de examen"),
        ("Cursos in-company (empresas)", "Presupuesto a medida", "Bonificable por FUNDAE"),
    ]
    for mod, precio, det in precios:
        celdas = tabla_p.add_row().cells
        celdas[0].text = mod
        celdas[1].text = precio
        celdas[2].text = det

    doc.add_paragraph(
        "Descuentos: 10 % para estudiantes y desempleados, 15 % para el segundo "
        "miembro de una misma familia y 5 % adicional por pago anual único. "
        "Los descuentos no son acumulables entre sí."
    )

    # 5. Ubicaciones
    añadir_titulo(doc, "5. Ubicaciones y contacto")
    sedes = [
        ("Sede Centro (Sol)", "Calle Mayor 12, 3ª planta, 28013 Madrid", "Metro: Sol (L1, L2, L3)"),
        ("Sede Chamberí", "Calle de Fuencarral 145, 28010 Madrid", "Metro: Bilbao (L1, L4) / Quevedo (L2)"),
        ("Sede Salamanca", "Calle de Goya 47, 28001 Madrid", "Metro: Goya (L2, L4)"),
    ]
    for nombre, dir_, metro in sedes:
        p = doc.add_paragraph(style="List Bullet")
        p.add_run(f"{nombre}: ").bold = True
        p.add_run(f"{dir_}. {metro}.")

    doc.add_paragraph(
        "Teléfono: 910 123 456 · WhatsApp: 600 123 456 · "
        "Email: info@academiapuertadelsol.es · Web: www.academiapuertadelsol.es"
    )
    doc.add_paragraph(
        "Horario de secretaría: de lunes a viernes de 09:00 a 21:00 y sábados de "
        "10:00 a 14:00."
    )

    # 6. Matriculación
    añadir_titulo(doc, "6. Proceso de matriculación")
    for paso in [
        "Solicitar la prueba de nivel gratuita (presencial u online).",
        "Elegir idioma, nivel, modalidad y franja horaria.",
        "Formalizar la matrícula y el primer pago (en secretaría o por transferencia).",
        "Las plazas en grupos reducidos son limitadas y se asignan por orden de inscripción.",
    ]:
        doc.add_paragraph(paso, style="List Number")

    doc.save(ruta)
    print(f"Documento generado correctamente: {ruta}")


if __name__ == "__main__":
    crear_documento()
