from datetime import date, timedelta
from unittest.mock import MagicMock

import pytest
from docx import Document
from pypdf import PdfReader, PdfWriter
from pypdf.generic import ContentStream
from reportlab.lib.utils import simpleSplit
from reportlab.pdfbase.pdfmetrics import stringWidth

from generador import Generador
from interfaz import App
from utils import validar_fechas_no_futuras


def test_encabezado_testimonio_incluye_datos_y_desplazamiento(tmp_path):
    ruta = tmp_path / "fuente.docx"
    Document().save(ruta)
    generador = Generador(str(ruta))
    generador.establecer_titulo_encabezado("TESTIMONIO")

    documento = MagicMock()
    documento.Sections.Count = 1
    seccion = documento.Sections.return_value
    seccion.PageSetup.PageWidth = 612
    seccion.PageSetup.LeftMargin = 72
    encabezado = seccion.Headers.return_value
    encabezado.Shapes.Count = 0
    titulo, datos = MagicMock(), MagicMock()
    titulo.Width = 180
    encabezado.Shapes.AddTextbox.side_effect = [titulo, datos]

    generador._aplicar_marca_agua_en_word(documento)

    assert titulo.TextFrame.TextRange.Text == "TESTIMONIO"
    assert titulo.Top == 18 + 0.5 * generador.PUNTOS_POR_CM
    assert datos.Top == titulo.Top
    assert datos.TextFrame.TextRange.Text == (
        "NOTARÍA VILCA GUTIÉRREZ\r"
        "CALLE SANTA MARTA 203, CERCADO - AREQUIPA\r"
        "CONTACTO : 951151770\r"
        "CORREO: notariavilcagutierrez@gmail.com"
    )
    assert datos.Left == 72
    assert datos.TextFrame.TextRange.Font.Size < titulo.TextFrame.TextRange.Font.Size
    assert datos.TextFrame.TextRange.Font.Color == 0x401000
    assert titulo.TextFrame.TextRange.Font.Color == 0x401000


def test_pie_pdf_justificado_desplazado_y_solo_en_primera_y_ultima(tmp_path, monkeypatch):
    ruta_docx = tmp_path / "fuente.docx"
    Document().save(ruta_docx)
    ruta_pdf = tmp_path / "salida.pdf"
    escritor = PdfWriter()
    for _ in range(3):
        escritor.add_blank_page(width=612, height=792)
    with ruta_pdf.open("wb") as archivo:
        escritor.write(archivo)

    generador = Generador(str(ruta_docx))
    monkeypatch.setattr(generador, "_obtener_logo_suavizado", lambda: str(tmp_path / "sin-logo.png"))
    monkeypatch.setattr(generador, "_obtener_logo_marca_agua_fondo", lambda: str(tmp_path / "sin-marca.png"))
    generador._estampar_firma_en_pdf(str(ruta_pdf))

    lector = PdfReader(ruta_pdf)
    registros = []
    for pagina in lector.pages:
        x = y = tamano = espacio = None
        lineas_pdf = []
        for operandos, operador in ContentStream(pagina.get_contents(), lector).operations:
            if operador == b"Tm":
                x = float(operandos[4])
                y = float(operandos[5])
            elif operador == b"Tf":
                tamano = float(operandos[1])
            elif operador == b"Tw":
                espacio = float(operandos[0])
            elif operador == b"Tj":
                lineas_pdf.append((x, y, tamano, espacio))
        registros.append(lineas_pdf)

    assert not registros[1]
    assert registros[0] == registros[2]
    ancho = (16.0 - 4.8 - 2 * 0.15 - 0.6) * generador.PUNTOS_POR_CM
    lineas = simpleSplit(generador.TEXTO_FOOTER, "Helvetica", 7, ancho)
    assert len(registros[0]) == len(lineas) > 1
    x_original = (612 - 16.0 * generador.PUNTOS_POR_CM) / 2 + 1.05 * generador.PUNTOS_POR_CM
    for i, (x, y, tamano, espacio) in enumerate(registros[0]):
        assert abs(x - (x_original + 0.6 * generador.PUNTOS_POR_CM)) < 0.01
        assert abs(y - (1.35 * generador.PUNTOS_POR_CM + (len(lineas) - 1 - i) * 8)) < 0.01
        assert tamano == 7
        if i < len(lineas) - 1:
            ancho_linea = stringWidth(lineas[i], "Helvetica", 7) + espacio * lineas[i].count(" ")
            assert abs(ancho_linea - ancho) < 0.01
        else:
            assert espacio == 0


def test_permite_fechas_iguales_o_anteriores_a_hoy():
    hoy = date.today()

    assert validar_fechas_no_futuras(hoy, [hoy, hoy - timedelta(days=1)])


def test_rechaza_cualquier_fecha_futura():
    hoy = date.today()

    assert not validar_fechas_no_futuras(hoy + timedelta(days=1), [hoy])
    assert not validar_fechas_no_futuras(hoy, [hoy + timedelta(days=1)])


def test_generar_unilateral_usa_flujo_y_nombre_correspondiente(tmp_path, monkeypatch):
    ruta = tmp_path / "origen.docx"
    Document().save(ruta)
    app = MagicMock()
    app.ruta.get.return_value = str(ruta)
    app.fecha_notario.get_date.return_value = date.today()
    app.foja1.get.return_value = "123"
    app.foja2.get.return_value = "124"
    app._parsear_foja.side_effect = [(123, 0), (124, 0)]
    monkeypatch.setattr(Generador, "preparar_fuente_sin_primera_pagina_blanca", lambda ruta: (ruta, None, False))
    guardar = MagicMock()
    monkeypatch.setattr(Generador, "guardar", guardar)

    salida = App.generar_unilateral(app)

    assert salida == str(tmp_path / "origen UNILATERAL.docx")
    guardar.assert_called_once_with(salida)

    app.tipo_documento_var.get.return_value = "UNILATERAL"
    app.generar_unilateral.return_value = salida
    App.generar_testimonio_y_parte(app)
    app.generar_unilateral.assert_called_once_with()
    app._showinfo.assert_called_once_with(
        "Éxito", f"Unilateral generada correctamente en:\n{salida}"
    )
    app.generar.assert_not_called()
    app.generar_parte.assert_not_called()


@pytest.mark.parametrize("tipo", ["ESCRITURA", "ACTA VEHICULAR"])
@pytest.mark.parametrize(
    "seleccion, testimonio, parte",
    [("ambos", True, True), ("testimonio", True, False), ("parte", False, True)],
)
def test_genera_solo_documentos_seleccionados(tmp_path, monkeypatch, tipo, seleccion, testimonio, parte):
    temporal = tmp_path / "temporal.docx"
    temporal.write_text("temporal")
    app = MagicMock()
    app.tipo_documento_var.get.return_value = tipo
    app.documentos_a_generar_var.get.return_value = seleccion
    app.ruta.get.return_value = "origen.docx"
    app.generar.return_value = "testimonio.pdf"
    app.generar_parte.return_value = ("parte.docx", "parte.pdf")
    monkeypatch.setattr(
        Generador, "preparar_fuente_sin_primera_pagina_blanca",
        lambda ruta: (str(temporal), str(temporal), True),
    )

    App.generar_testimonio_y_parte(app)

    assert app.generar.call_count == int(testimonio)
    assert app.generar_parte.call_count == int(parte)
    if testimonio:
        app.generar.assert_called_once_with(mostrar_mensaje=False, ruta_fuente=str(temporal))
    if parte:
        app.generar_parte.assert_called_once_with(mostrar_mensaje=False, ruta_fuente=str(temporal))
    mensaje = app._showinfo.call_args.args[1]
    assert ("Testimonio PDF: testimonio.pdf" in mensaje) == testimonio
    assert ("Parte Word: parte.docx" in mensaje) == parte
    assert ("Parte PDF: parte.pdf" in mensaje) == parte
    assert "primera página en blanco" in mensaje
    assert not temporal.exists()
    app._set_generando.assert_any_call(False)


def test_error_de_generacion_no_muestra_exito_y_limpia_temporal(tmp_path, monkeypatch):
    temporal = tmp_path / "temporal.docx"
    temporal.write_text("temporal")
    app = MagicMock()
    app.tipo_documento_var.get.return_value = "ESCRITURA"
    app.documentos_a_generar_var.get.return_value = "ambos"
    app.generar.return_value = None
    monkeypatch.setattr(
        Generador, "preparar_fuente_sin_primera_pagina_blanca",
        lambda ruta: (str(temporal), str(temporal), False),
    )

    App.generar_testimonio_y_parte(app)

    app.generar_parte.assert_not_called()
    app._showinfo.assert_not_called()
    app._set_generando.assert_any_call(False)
    assert not temporal.exists()


def test_reemplazar_desde_marca_parrafo_para_relleno_con_igual(tmp_path):
    ruta_docx = tmp_path / "plantilla.docx"
    doc = Document()
    doc.add_paragraph("texto base")
    doc.save(ruta_docx)

    generador = Generador(str(ruta_docx))
    generador.reemplazar_desde(
        "texto base",
        [[("texto nuevo", True)]],
        con_lider_final=True,
    )

    assert generador._indices_pendientes_iguales
    assert generador._indices_pendientes_iguales[-1][1] == "="


def test_linea_de_relleno_no_expone_marcador_interno(tmp_path):
    ruta_docx = tmp_path / "plantilla.docx"
    Document().save(ruta_docx)

    generador = Generador(str(ruta_docx))
    generador._agregar_parrafo_con_lider(
        {"runs": [("*", False)], "fill_char": "*"}
    )

    assert generador.doc.paragraphs[-1].text == "*"
    assert "runsfill_char" not in generador.doc.paragraphs[-1].text


def test_extrae_bloque_fe_y_testado_desde_documento_original(tmp_path):
    ruta_docx = tmp_path / "plantilla.docx"
    doc = Document()
    doc.add_paragraph(
        "FE DE CONTENIDO Y LECTURA: INSTRUIDOS LOS OTORGANTES DEL CONTENIDO DEL PRESENTE "
        "INSTRUMENTO POR LA LECTURA QUE LES HIZO EL NOTARIO, SE RATIFICAN EN SU CONTENIDO, "
        "PROCEDIENDO A FIRMAR JUNTO CONMIGO, DE LO QUE DOY FE. LA PRESENTE ESCRITURA SE INICIA EN LA FOJA SERIE B 5903304 V Y TERMINA EN LA FOJA SERIE B 5903308 V. DOY FE."
    )
    doc.add_paragraph("TESTADO: VAMO A CORREGIR TA VAINA")
    doc.add_paragraph("EL PROCESO DE FIRMAS CONCLUYO")
    doc.save(ruta_docx)

    generador = Generador(str(ruta_docx))
    bloque = App._extraer_bloque_fe_y_testado(generador)

    assert "FE DE CONTENIDO Y LECTURA" in bloque
    assert "DOY FE." in bloque
    assert bloque.count("DOY FE") >= 2
    assert "TESTADO: VAMO A CORREGIR TA VAINA" in bloque


def test_extrae_bloque_fe_original_hasta_segundo_doy_fe_y_testado(tmp_path):
    ruta_docx = tmp_path / "plantilla.docx"
    doc = Document()
    doc.add_paragraph(
        "FE DE CONTENIDO Y LECTURA: INSTRUIDOS LOS OTORGANTES DEL CONTENIDO DEL PRESENTE "
        "INSTRUMENTO POR LA LECTURA QUE LES HIZO EL NOTARIO, SE RATIFICAN EN SU CONTENIDO, "
        "PROCEDIENDO A FIRMAR JUNTO CONMIGO, DE LO QUE DOY FE. LA PRESENTE ESCRITURA SE INICIA EN LA FOJA SERIE B 5903304 V Y TERMINA EN LA FOJA SERIE B 5903308 V. DOY FE."
    )
    doc.add_paragraph("TESTADO: VAMO A CORREGIR TA VAINA")
    doc.add_paragraph("EL PROCESO DE FIRMAS CONCLUYO")
    doc.save(ruta_docx)

    generador = Generador(str(ruta_docx))
    bloque = App._extraer_bloque_fe_y_testado(generador)

    assert "FE DE CONTENIDO Y LECTURA" in bloque
    assert "DOY FE." in bloque
    assert bloque.count("DOY FE") >= 2
    assert "TESTADO: VAMO A CORREGIR TA VAINA" in bloque


def test_agrega_texto_unilateral_al_final_con_fojas_y_fecha(tmp_path):
    ruta_docx = tmp_path / "plantilla.docx"
    doc = Document()
    doc.add_paragraph("contenido fuente")
    doc.save(ruta_docx)

    generador = Generador(str(ruta_docx))
    generador.agregar_texto_unilateral(
        "6150905",
        "6150906",
        "20 DE NOVIEMBRE DEL 2026",
    )
    textos = [parrafo.text for parrafo in generador.doc.paragraphs]

    assert textos[0] == "contenido fuente"
    assert textos[1] == (
        "LA PRESENTE ACTA SE EXTIENDE DE LA FOJA SERIE NUMERO 6150905 "
        "A 6150906"
    )
    assert textos[2] == ""
    assert textos[3] == (
        "FIRMA DE: BORIS ANTONIO VILCA GUTIERREZ, NOTARIO DE AREQUIPA."
    )
    assert "EXPIDO ESTE PARTE NOTARIAL QUE CORRE EN MI REGISTRO" in textos[4]
    assert "SELLO Y FIRMO CONFORME A LEY." in textos[4]
    assert textos[5] == "AREQUIPA, 20 DE NOVIEMBRE DEL 2026."
    assert generador._indices_pendientes_iguales == [
        (1, "="),
        (3, "="),
        (4, "="),
        (5, "="),
    ]
    assert all(
        run.bold is True
        for parrafo in generador.doc.paragraphs[1:]
        for run in parrafo.runs
    )
