"""
Smoke test end-to-end. Genera un PDF sintético (con reportlab) que imita la
estructura descripta en el proceso manual, y corre todo el pipeline real:
PDF -> pdftotext -layout -> extractor -> excel_writer -> .xlsx.

Esto valida que el CÓDIGO funciona (no se rompe, las columnas se leen bien,
el Excel sale bien formado, el nombre de archivo se arma bien) — pero NO
valida que los patrones de extracción funcionen contra una póliza real de
Federación Patronal, porque no tenemos un PDF real para probar. El texto
sintético usa fuente monoespaciada para imitar el espaciado de columnas
que produce `pdftotext -layout`.
"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4

from app import extractor
from app.excel_writer import generar_excel, build_filename

OUT_DIR = Path(__file__).resolve().parent / "_out"
OUT_DIR.mkdir(exist_ok=True)


def make_synthetic_pdf(path: Path):
    c = canvas.Canvas(str(path), pagesize=A4)
    c.setFont("Courier", 9)
    y = 800

    def line(text=""):
        nonlocal y
        c.drawString(40, y, text)
        y -= 14

    line("FEDERACION PATRONAL SEGUROS")
    line("CERTIFICADO DE COBERTURA")
    line("")
    line("DATOS DEL ASEGURADO")
    line("Apellido y Nombre:  TECNALCO S.A.")
    line("Domicilio:  Rep. del Libano 891")
    line("Localidad:  Godoy Cruz")
    line("Provincia:  Mendoza")
    line("Codigo Postal:  5501")
    line("CUIT:  30-71471591-3")
    line("Condicion de IVA:  Inscripto")
    line("")
    line("Productor: 2555 - Cannizzo Antonia Esther")
    line("Poliza Nro: 35305970")
    line("Vigencia desde el 01/01/2026")
    line("")
    line("Modelo               T. Vehiculo          Motor                Chasis               Ano    Patente")
    line("IVECO DAILY 55C 16   Furgon               ABC123456            XYZ987654321         2013   MFN802")
    line("")
    line("Vehiculos            Tipo De Carroceria   Marca")
    line("1                    Furgon               IVECO")
    line("Modelo               Ano                  Destino")
    line("IVECO DAILY 55C 16   2013                 Carga de mercaderias propias")
    line("")
    line("Termino (en dias)    Plan")
    line("365                  TD3 - TODO RIESGO CON FRANQUICIA FIJA")
    line("Endoso: 0")
    line("")
    line("RIESGOS CUBIERTOS / DATOS RELEVANTES")
    line("060 CGRH-ROBO Y/O HURTO TOTAL                                    38.060.000")
    line("")
    line("ACCESORIOS / SUMAS ASEGURADAS")
    line("(sin accesorios declarados)")
    c.save()


def main():
    pdf_path = OUT_DIR / "poliza_sintetica.pdf"
    make_synthetic_pdf(pdf_path)
    print(f"PDF sintético generado en {pdf_path}")

    text = extractor.pdf_to_text(str(pdf_path))
    print("\n----- TEXTO EXTRAÍDO CON pdftotext -layout -----")
    print(text)
    print("----- FIN TEXTO -----\n")

    datos = extractor.extract_datos_asegurado(text)
    vehiculo = extractor.extract_vehiculo(text)
    rc = extractor.detect_rc_suelta(text)

    print("DatosAsegurado:", datos)
    print("Vehiculo:", vehiculo)
    print("RC suelta:", rc)

    assert datos.razon_social, "FALLÓ: no se extrajo razón social"
    assert datos.identificador, "FALLÓ: no se extrajo CUIT"
    assert vehiculo.patente, "FALLÓ: no se extrajo patente"
    assert vehiculo.suma_asegurada, "FALLÓ: no se extrajo suma asegurada"
    print("\n✓ Extracción básica OK (sobre el PDF sintético)")

    # --- excel_writer, con datos ya "revisados" tal como llegarían del frontend ---
    template_path = Path(__file__).resolve().parent.parent / "template.xlsx"
    datos_dict = {
        "razonSocial": "TECNALCO S.A.",
        "domicilio": "Rep. del Líbano 891",
        "localidad": "Godoy Cruz",
        "provincia": "Mendoza",
        "codigoPostal": "5501",
        "identificador": "30-71471591-3",
        "tipoIdentificador": "CUIT",
        "condicionIva": "Inscripto",
        "codigoProductor": "2555",
        "nombreProductor": "Cannizzo Antonia Esther",
        "telefono": None,
        "mail": None,
        "actividad": None,
        "tarjetaCbu": None,
        "fechaVigencia": "01/01/2026",
        "tipoVigencia": "Anual",
    }
    vehiculos = [
        {
            "patente": "MFN802", "marca": "IVECO", "modelo": "IVECO DAILY 55C 16",
            "anio": "2013", "tipoVehiculo": "Furgón", "usoVehiculo": "Carga de mercaderías propias",
            "sumaAsegurada": "38.060.000", "motor": "ABC123456", "chasis": "XYZ987654321",
            "accesorios": None, "carroceria": "Furgón", "cobertura": "TD3 - Todo Riesgo c/Franquicia Fija",
            "rastreo": None, "numeroPoliza": "35305970",
        },
        {
            "patente": "JHT013", "marca": "KIA", "modelo": "KIA K 2500",
            "anio": "2010", "tipoVehiculo": "Pick-up", "usoVehiculo": "Carga de mercaderías propias",
            "sumaAsegurada": "20.817.500", "motor": "DEF456", "chasis": "UVW654",
            "accesorios": None, "carroceria": "Pick-up", "cobertura": "TD3 - Todo Riesgo c/Franquicia Fija",
            "rastreo": None, "numeroPoliza": "35305971",
        },
    ]

    contenido, filename = generar_excel(str(template_path), datos_dict, vehiculos)
    out_xlsx = OUT_DIR / filename
    out_xlsx.write_bytes(contenido)
    print(f"\n✓ Excel generado: {out_xlsx} ({len(contenido)} bytes)")
    assert filename == "FLOTA TECNALCO S.A.xlsx", f"Nombre de archivo inesperado: {filename}"
    print(f"✓ Nombre de archivo correcto: {filename}")

    # Verificamos releyendo el .xlsx generado
    import openpyxl
    wb = openpyxl.load_workbook(out_xlsx)
    ws1 = wb["DATOS ASEGURADO"]
    assert ws1["B4"].value == "TECNALCO S.A."
    assert ws1["B11"].value == "30-71471591-3"  # CUIT -> fila CUIL
    assert ws1["B25"].value == "2555 - Cannizzo Antonia Esther"
    ws2 = wb["DETALLE"]
    assert ws2["B2"].value == "MFN802"
    assert ws2["C3"].value == "KIA"
    print("✓ Celdas del Excel verificadas contra la plantilla real (DATOS ASEGURADO + DETALLE)")

    print("\nTODO OK — el pipeline de código funciona de punta a punta.")
    print("Pendiente: validar los patrones de extracción contra un PDF real de Federación Patronal.")


def make_synthetic_tarjeta_verde(path: Path):
    c = canvas.Canvas(str(path), pagesize=A4)
    c.setFont("Courier", 9)
    y = 800

    def line(text=""):
        nonlocal y
        c.drawString(40, y, text)
        y -= 14

    line("TARJETA VERDE - MERCOSUR")
    line("FEDERACION PATRONAL SEGUROS")
    line("")
    line("Certificado Nro: 9988776")
    line("Vigencia desde: 01/03/2026")
    line("")
    line("Apellido y Nombres:  TECNALCO S.A.")
    line("Domicilio:  Rep. del Libano 891")
    line("")
    line("Patente:  JHT013")
    line("Marca:  KIA")
    line("Modelo:  KIA K 2500")
    line("Ano:  2010")
    line("Motor Nro:  DEF456789")
    line("Chasis Nro:  UVW654321")
    c.save()


def test_tarjeta_verde():
    print("\n--- Test aparte: Tarjeta Verde (Carta Verde MERCOSUR) ---")
    pdf_path = OUT_DIR / "tarjeta_verde_sintetica.pdf"
    make_synthetic_tarjeta_verde(pdf_path)

    text = extractor.pdf_to_text(str(pdf_path))
    tipo = extractor.detect_document_type(text)
    print("Tipo de documento detectado:", tipo)
    assert tipo == "tarjeta_verde", f"FALLÓ: se esperaba 'tarjeta_verde', se detectó {tipo!r}"

    datos, vehiculo = extractor.extract_tarjeta_verde(text)
    print("DatosAsegurado (tarjeta verde):", datos)
    print("Vehiculo (tarjeta verde):", vehiculo)

    assert datos.razon_social == "TECNALCO S.A."
    assert vehiculo.patente == "JHT013"
    assert vehiculo.marca == "KIA"
    assert vehiculo.motor == "DEF456789"
    # Estos campos NO están en una tarjeta verde — tienen que seguir None, no inventados:
    assert vehiculo.suma_asegurada is None
    assert vehiculo.cobertura is None
    print("✓ Extracción de tarjeta verde OK, y los campos que no trae (Suma Asegurada, Cobertura) quedaron en None")

    # Resultado completo vía procesar_documento(), como lo vería /extraer
    resultado = extractor.procesar_documento(str(pdf_path), "tarjeta_verde_sintetica.pdf")
    assert resultado.tipo_documento == "tarjeta_verde"
    assert any("tarjeta verde" in a for a in resultado.advertencias)
    print("✓ procesar_documento() marca tipo_documento y avisa que faltan campos de la póliza completa")


def make_synthetic_tarjeta_verde_photo(path: Path):
    """Simula una FOTO (no PDF) de una tarjeta verde, para probar el
    camino de OCR. Es una imagen limpia con texto dibujado — no tiene el
    ruido/perspectiva de una foto de celular real, así que esto valida que
    el pipeline de OCR funciona, no qué tan bien lee una foto real."""
    from PIL import Image, ImageDraw, ImageFont

    img = Image.new("L", (900, 500), color=255)
    draw = ImageDraw.Draw(img)
    try:
        font = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", 22)
    except OSError:
        font = ImageFont.load_default()

    lines = [
        "TARJETA VERDE - MERCOSUR",
        "FEDERACION PATRONAL SEGUROS",
        "",
        "Certificado Nro: 5544332",
        "Vigencia desde: 15/04/2026",
        "",
        "Apellido y Nombres: TECNALCO S.A.",
        "Domicilio: Rep. del Libano 891",
        "",
        "Patente: AE993OF",
        "Marca: FIAT",
        "Modelo: FIAT TORO",
        "Ano: 2021",
        "Motor Nro: MTR998877",
        "Chasis Nro: CHS112233",
    ]
    y = 20
    for line_text in lines:
        draw.text((30, y), line_text, fill=0, font=font)
        y += 30
    img.save(path)


def test_tarjeta_verde_foto_ocr():
    print("\n--- Test aparte: Tarjeta Verde como FOTO (OCR) ---")
    img_path = OUT_DIR / "tarjeta_verde_foto.png"
    make_synthetic_tarjeta_verde_photo(img_path)

    text = extractor.image_to_text(str(img_path))
    print("\n----- TEXTO OCR -----")
    print(text)
    print("----- FIN TEXTO OCR -----\n")

    tipo = extractor.detect_document_type(text)
    print("Tipo de documento detectado (por OCR):", tipo)
    assert tipo == "tarjeta_verde", f"FALLÓ: OCR no permitió detectar el tipo de documento (dio {tipo!r})"

    resultado = extractor.procesar_documento(str(img_path), "tarjeta_verde_foto.png")
    print("Resultado:", resultado.vehiculo)
    assert resultado.tipo_documento == "tarjeta_verde"
    assert resultado.vehiculo is not None and resultado.vehiculo.patente == "AE993OF", (
        f"FALLÓ: OCR no leyó bien la patente (dio {resultado.vehiculo.patente if resultado.vehiculo else None!r})"
    )
    print("✓ OCR de una imagen (no PDF) funciona de punta a punta y detecta/extrae la tarjeta verde")


if __name__ == "__main__":
    main()
    test_tarjeta_verde()
    test_tarjeta_verde_foto_ocr()
