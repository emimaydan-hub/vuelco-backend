"""
Extracción de datos de pólizas de Federación Patronal (flotas de automotor)
— desde la póliza completa en PDF, o desde una foto de la tarjeta verde
(Carta Verde MERCOSUR) cuando eso es lo único que hay a mano.

Reimplementa en Python + regex el método manual documentado en el proyecto
("proceso-carga-polizas-a-excel.md"): 1) convertir el documento a texto
— `pdftotext -layout` para PDF (conserva las columnas), OCR con Tesseract
en español para imágenes —, 2) buscar los bloques clave con patrones de
texto.

IMPORTANTE: estos patrones se escribieron a partir de la DESCRIPCIÓN del
proceso manual y del formato estándar de la tarjeta verde MERCOSUR, no se
probaron todavía contra un documento real de Federación Patronal. Es muy
probable que haya que ajustarlos (nombres exactos de labels, espaciado,
orden de columnas) la primera vez que se corran contra un documento real.
Cada función devuelve `None` cuando no encuentra el dato en lugar de
arriesgar una lectura incorrecta — el campo queda "pendiente" y se
resuelve a mano en la pantalla de revisión, tal como se definió con el
usuario.
"""

import os
import re
import subprocess
import tempfile
from dataclasses import dataclass, field
from pathlib import Path


# ---------------------------------------------------------------------------
# PDF -> texto
# ---------------------------------------------------------------------------

def pdf_to_text(pdf_path: str) -> str:
    """Corre pdftotext -layout sobre el PDF y devuelve el texto plano."""
    result = subprocess.run(
        ["pdftotext", "-layout", pdf_path, "-"],
        capture_output=True,
        text=True,
        timeout=60,
    )
    if result.returncode != 0:
        raise RuntimeError(f"pdftotext falló: {result.stderr.strip()}")
    return result.stdout


IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff", ".heic", ".heif"}


def image_to_text(image_path: str) -> str:
    """OCR (Tesseract, español) sobre una foto de la tarjeta verde. Muchos
    productores no tienen la póliza en PDF, sólo una foto de la tarjeta que
    llevan en el auto — esto la lee igual.

    Hace un preprocesado liviano (escala de grises + autocontraste) porque
    mejora bastante la lectura de fotos sacadas con el celular. No corrige
    perspectiva ni rotación — una foto derecha y sin recortes da mejores
    resultados."""
    from PIL import Image, ImageOps

    try:
        import pillow_heif
        pillow_heif.register_heif_opener()
    except ImportError:
        pass  # si no está instalado, simplemente no se podrá abrir .heic/.heif

    img = Image.open(image_path)
    img = ImageOps.exif_transpose(img)  # respeta la orientación de la foto (celulares la guardan rotada)
    img = img.convert("L")              # escala de grises
    img = ImageOps.autocontrast(img)

    with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tmp:
        tmp_path = tmp.name
    try:
        img.save(tmp_path)
        result = subprocess.run(
            ["tesseract", tmp_path, "stdout", "-l", "spa", "--psm", "6"],
            capture_output=True,
            text=True,
            timeout=60,
        )
        if result.returncode != 0:
            raise RuntimeError(f"tesseract falló: {result.stderr.strip()}")
        return result.stdout
    finally:
        os.unlink(tmp_path)


def document_to_text(file_path: str, nombre_archivo: str) -> str:
    """Convierte a texto plano un PDF o una imagen, según la extensión."""
    ext = Path(file_path).suffix.lower()
    if ext == ".pdf":
        return pdf_to_text(file_path)
    if ext in IMAGE_EXTENSIONS:
        return image_to_text(file_path)
    raise RuntimeError(f"Formato no soportado ({ext}) para {nombre_archivo}.")


# ---------------------------------------------------------------------------
# Helpers genéricos
# ---------------------------------------------------------------------------

def _search(pattern, text, flags=re.IGNORECASE):
    m = re.search(pattern, text, flags)
    return m.group(1).strip() if m and m.group(1) else None


def _clean(value):
    if value is None:
        return None
    # Ojo: no recortamos "." al final — muchas razones sociales terminan en
    # abreviaturas como "S.A." y perderían el punto.
    value = re.sub(r"\s{2,}", " ", value).strip(" :-")
    return value or None


POLIZA_PATTERN = r"P[oó]liza\s*N(?:r?o|[°º])?\.?\s*:?\s*(\d{6,10})"


def _find_labeled(text, label_variants, stop_chars="\n"):
    """Busca la primera etiqueta que matchee (ej. 'Domicilio:') y devuelve
    lo que sigue en la misma línea."""
    for label in label_variants:
        pattern = rf"{label}\s*:?\s*([^\n]{{1,120}})"
        m = re.search(pattern, text, re.IGNORECASE)
        if m:
            val = _clean(m.group(1))
            if val:
                return val
    return None


# ---------------------------------------------------------------------------
# DATOS DEL ASEGURADO (frente de póliza)
# ---------------------------------------------------------------------------

@dataclass
class DatosAsegurado:
    razon_social: str | None = None
    domicilio: str | None = None
    localidad: str | None = None
    provincia: str | None = None
    codigo_postal: str | None = None
    identificador: str | None = None       # nro de CUIT o DNI
    tipo_identificador: str | None = None  # "CUIT" | "DNI"
    condicion_iva: str | None = None
    codigo_productor: str | None = None
    nombre_productor: str | None = None
    fecha_vigencia: str | None = None
    numero_poliza: str | None = None


def extract_datos_asegurado(text: str) -> DatosAsegurado:
    # Recortamos a la zona de "DATOS DEL ASEGURADO" cuando existe, para no
    # confundir campos con otras secciones del documento.
    block_match = re.search(
        r"DATOS\s+DEL\s+ASEGURADO(.{0,1200})", text, re.IGNORECASE | re.DOTALL
    )
    block = block_match.group(1) if block_match else text[:2000]

    d = DatosAsegurado()

    d.razon_social = _find_labeled(
        block, [r"Nombre\s+y\s+Apellido", r"Apellido\s+y\s+Nombre", r"Raz[oó]n\s+Social", r"Nombre"]
    )
    d.domicilio = _find_labeled(block, [r"Domicilio"])
    d.localidad = _find_labeled(block, [r"Localidad"])
    d.provincia = _find_labeled(block, [r"Provincia"])
    d.codigo_postal = _find_labeled(block, [r"C[oó]digo\s+Postal", r"C\.?P\.?"])
    d.condicion_iva = _find_labeled(
        block, [r"Condici[oó]n\s+(?:de\s+|ante\s+el\s+)?IVA", r"Cond\.?\s*IVA", r"Tipo\s+IVA"]
    )

    cuit = _search(r"CUIT\s*:?\s*([\d\-]{10,13})", block)
    if cuit:
        d.identificador, d.tipo_identificador = cuit, "CUIT"
    else:
        dni = _search(r"D\.?N\.?I\.?\s*N?[ºo°]?\s*:?\s*([\d\.]{7,9})", block)
        if dni:
            d.identificador, d.tipo_identificador = dni, "DNI"

    productor = re.search(
        r"Productor\s*:?\s*(\d{2,6})?\s*[-–]?\s*([A-ZÁÉÍÓÚÑ][^\n]{2,80})", text, re.IGNORECASE
    )
    if productor:
        d.codigo_productor = _clean(productor.group(1))
        d.nombre_productor = _clean(productor.group(2))

    fecha = _search(r"Vigencia[^\n]{0,40}?(\d{2}/\d{2}/\d{4})", text)
    d.fecha_vigencia = fecha

    poliza = _search(POLIZA_PATTERN, text)
    d.numero_poliza = poliza

    return d


# ---------------------------------------------------------------------------
# VEHÍCULO (certificado de cobertura, primeras páginas + bloque posterior)
# ---------------------------------------------------------------------------

@dataclass
class Vehiculo:
    patente: str | None = None
    marca: str | None = None
    modelo: str | None = None
    anio: str | None = None
    tipo_vehiculo: str | None = None
    uso_vehiculo: str | None = None
    suma_asegurada: str | None = None
    motor: str | None = None
    chasis: str | None = None
    accesorios: str | None = None
    carroceria: str | None = None
    cobertura: str | None = None
    rastreo: str | None = None
    rastreo_mencion: str | None = None     # texto crudo si se menciona rastreo/GPS, para revisión manual
    numero_poliza: str | None = None
    tipo_documento: str | None = None      # "poliza" | "tarjeta_verde" | "desconocido"


# Confusiones típicas de OCR entre letras y números que se parecen (O/0, I/1,
# S/5, B/8, G/6, Z/2) — Tesseract las comete seguido en fotos de celular.
_DIGIT_TO_LETTER = {"0": "O", "1": "I", "5": "S", "8": "B", "6": "G"}
_LETTER_TO_DIGIT = {"O": "0", "I": "1", "S": "5", "B": "8", "G": "6", "Z": "2"}


def normalize_patente(raw: str | None) -> str | None:
    """Corrige confusiones típicas de OCR en la patente, apoyándose en que
    el formato es conocido: 3 letras + 3 números (formato viejo) o 2 letras
    + 3 números + 2 letras (Mercosur). Si no matchea ninguno de los dos
    largos, se devuelve tal cual — mejor no tocar un dato que no se sabe
    interpretar, que "corregirlo" mal."""
    if not raw:
        return raw
    value = re.sub(r"[\s\-]", "", raw).upper()

    if len(value) == 6:
        pattern = "LLLDDD"   # 3 letras + 3 números
    elif len(value) == 7:
        pattern = "LLDDDLL"  # 2 letras + 3 números + 2 letras
    else:
        return raw

    fixed = []
    for ch, kind in zip(value, pattern):
        if kind == "L" and ch in _DIGIT_TO_LETTER:
            fixed.append(_DIGIT_TO_LETTER[ch])
        elif kind == "D" and ch in _LETTER_TO_DIGIT:
            fixed.append(_LETTER_TO_DIGIT[ch])
        else:
            fixed.append(ch)
    return "".join(fixed)


def _split_layout_columns(line: str) -> list[str]:
    """pdftotext -layout separa columnas con 2+ espacios."""
    return [c.strip() for c in re.split(r"\s{2,}", line.strip()) if c.strip()]


def _read_header_value_pair(text: str, header_labels: list[str]):
    """Busca una línea de encabezado que contenga todas las labels dadas
    (en cualquier orden, con espaciado tipo -layout) y devuelve la
    siguiente línea no vacía, partida por columnas."""
    lines = text.splitlines()
    for i, line in enumerate(lines):
        if all(re.search(re.escape(lbl), line, re.IGNORECASE) for lbl in header_labels):
            for j in range(i + 1, min(i + 4, len(lines))):
                candidate = lines[j].strip()
                if candidate:
                    return _split_layout_columns(candidate)
            break
    return None


def extract_vehiculo(text: str) -> Vehiculo:
    v = Vehiculo()

    # Bloque "Modelo / T. Vehículo / Motor / Chasis / Año / Patente"
    cols = _read_header_value_pair(
        text, ["Modelo", "Motor", "Chasis", "Patente"]
    )
    if cols:
        # Orden esperado según el documento: Modelo, T.Vehículo, Motor, Chasis, Año, Patente
        keys = ["modelo", "tipo_vehiculo", "motor", "chasis", "anio", "patente"]
        for k, val in zip(keys, cols):
            setattr(v, k, val)

    # Bloque "Vehiculos / Tipo De Carroceria / Marca" + "Modelo / Año / Destino"
    cols2 = _read_header_value_pair(text, ["Tipo De Carroceria", "Marca"])
    if cols2:
        keys2 = ["patente", "carroceria", "marca"]
        for k, val in zip(keys2, cols2):
            if not getattr(v, k, None):
                setattr(v, k, val)
    cols3 = _read_header_value_pair(text, ["Modelo", "Destino"])
    if cols3 and len(cols3) >= 3:
        if not v.modelo:
            v.modelo = cols3[0]
        if not v.anio:
            v.anio = cols3[1]
        v.uso_vehiculo = cols3[2]

    # Plan / Cobertura: línea "Término (en días) / Plan" antes de "Endoso"
    plan_cols = _read_header_value_pair(text, [r"T[eé]rmino", "Plan"])
    if plan_cols:
        v.cobertura = plan_cols[-1]
    else:
        # heurística de respaldo: códigos de plan conocidos
        m = re.search(r"(TD\d\s*-\s*[^\n]+|C\s*-\s*RC[^\n]+)", text)
        if m:
            v.cobertura = _clean(m.group(1))

    # Suma Asegurada: "060 CGRH-ROBO Y/O HURTO TOTAL"
    suma = _search(r"060[^\n]{0,10}CGRH[^\n]{0,10}ROBO[^\n]*?([\d\.]{4,}(?:,\d{2})?)", text)
    v.suma_asegurada = suma

    # Accesorios: sección puede estar vacía
    acc_match = re.search(r"ACCESORIOS[^\n]*\n((?:.{0,120}\n){0,6})", text, re.IGNORECASE)
    if acc_match:
        acc_block = acc_match.group(1)
        placeholder = re.compile(r"sin\s+accesorios|no\s+aplica|no\s+registra|ninguno", re.IGNORECASE)
        acc_lines = [
            l for l in acc_block.splitlines()
            if l.strip() and "SUMA" not in l.upper() and not placeholder.search(l)
        ]
        if acc_lines:
            v.accesorios = _clean(" / ".join(acc_lines[:5]))

    # Rastreo / GPS / satelital: sólo dejamos una pista para revisión manual
    rastreo_match = re.search(r"([^\n]*\b(?:rastreo|GPS|satelital)\b[^\n]*)", text, re.IGNORECASE)
    if rastreo_match:
        v.rastreo_mencion = _clean(rastreo_match.group(1))

    poliza = _search(POLIZA_PATTERN, text)
    v.numero_poliza = poliza

    v.patente = normalize_patente(v.patente)
    return v


# ---------------------------------------------------------------------------
# Póliza de RC suelta (no asociada a un vehículo puntual)
# ---------------------------------------------------------------------------

def detect_rc_suelta(text: str) -> dict | None:
    """Devuelve un dict con detalles si el documento incluye una sección de
    Responsabilidad Civil separada, sin patente asociada."""
    if re.search(r"SECCI[OÓ]N\s+RESPONSABILIDAD\s+CIVIL", text, re.IGNORECASE):
        poliza = _search(POLIZA_PATTERN, text)
        plan = _search(r"(R\.?C\.?[^\n]{0,60})", text)
        return {"numero_poliza": poliza, "descripcion": plan or "Responsabilidad Civil"}
    return None


# ---------------------------------------------------------------------------
# Tipo de documento: póliza completa vs. Tarjeta Verde (Carta Verde MERCOSUR)
# ---------------------------------------------------------------------------
#
# A veces el productor no tiene la póliza completa a mano, sólo la Tarjeta
# Verde (el certificado MERCOSUR que se lleva en el auto). Trae los datos
# básicos del vehículo y del asegurado, pero NO trae Suma Asegurada, tipo
# de cobertura contratada, ni tipo/uso del vehículo — esos campos quedan
# pendientes de completar a mano o de cargar la póliza completa después.
#
# NOTA: igual que con la póliza completa, estos patrones se escribieron a
# partir del formato estándar de la Tarjeta Verde MERCOSUR (es un documento
# bastante estandarizado entre aseguradoras), pero no se probaron todavía
# contra una tarjeta verde real de Federación Patronal.

def detect_document_type(text: str) -> str:
    """'poliza' | 'tarjeta_verde' | 'desconocido'"""
    if re.search(r"TARJETA\s+VERDE|CARTA\s+VERDE", text, re.IGNORECASE):
        return "tarjeta_verde"
    if re.search(r"CERTIFICADO\s+DE\s+COBERTURA|DATOS\s+DEL\s+ASEGURADO|RIESGOS\s+CUBIERTOS", text, re.IGNORECASE):
        return "poliza"
    return "desconocido"


def extract_tarjeta_verde(text: str) -> tuple[DatosAsegurado, Vehiculo]:
    d = DatosAsegurado()
    v = Vehiculo()

    d.razon_social = _find_labeled(
        text, [r"Apellido\s+y\s+Nombres?", r"Asegurado", r"Propietario", r"Tomador"]
    )
    d.domicilio = _find_labeled(text, [r"Domicilio"])

    v.patente = _find_labeled(text, [r"Patente", r"Dominio"])
    v.marca = _find_labeled(text, [r"Marca"])
    v.modelo = _find_labeled(text, [r"Modelo"])
    v.anio = _search(r"A[nñ]o\s*:?\s*(\d{4})", text)
    # Ojo: el sufijo "Nro/N°" tiene que matchear entero o nada — un "N?" suelto
    # deja basura como "ro: " pegada adelante del valor capturado.
    nro_suffix = r"(?:\s*N(?:ro|[°ºo]|úmero|umero)\.?)?"
    v.motor = _find_labeled(text, [r"Motor" + nro_suffix])
    v.chasis = _find_labeled(text, [r"Chasis" + nro_suffix])
    v.numero_poliza = _search(POLIZA_PATTERN, text) or _search(
        r"Certificado\s*N?[ºo°]?\.?\s*:?\s*(\d{5,10})", text
    )

    vigencia = re.search(
        r"(?:V[aá]lido|Vigencia)[^\n]{0,20}?desde\s*:?\s*(\d{2}/\d{2}/\d{4})",
        text, re.IGNORECASE,
    )
    if vigencia:
        d.fecha_vigencia = vigencia.group(1)

    # Suma Asegurada, Cobertura, Tipo/Uso de Vehículo NO están en la tarjeta
    # verde — quedan en None a propósito, no se inventan.
    v.patente = normalize_patente(v.patente)
    return d, v


# ---------------------------------------------------------------------------
# Orquestación por archivo
# ---------------------------------------------------------------------------

@dataclass
class ResultadoArchivo:
    nombre_archivo: str
    datos_asegurado: DatosAsegurado
    vehiculo: Vehiculo | None
    rc_suelta: dict | None
    tiene_patente: bool
    tipo_documento: str
    advertencias: list = field(default_factory=list)


def procesar_documento(file_path: str, nombre_archivo: str) -> ResultadoArchivo:
    advertencias = []
    try:
        text = document_to_text(file_path, nombre_archivo)
    except Exception as exc:
        advertencias.append(f"No se pudo leer el texto de {nombre_archivo}: {exc}")
        text = ""

    tipo_documento = detect_document_type(text) if text else "desconocido"

    if tipo_documento == "tarjeta_verde":
        datos, vehiculo = extract_tarjeta_verde(text)
        rc_suelta = None
        advertencias.append(
            f"{nombre_archivo}: es una tarjeta verde, no la póliza completa — Suma Asegurada, "
            "Cobertura, Tipo y Uso de Vehículo no figuran en este documento."
        )
    else:
        if tipo_documento == "desconocido" and text:
            advertencias.append(
                f"{nombre_archivo}: no se pudo identificar si es póliza completa o tarjeta verde — "
                "se intentó leer como póliza completa."
            )
        datos = extract_datos_asegurado(text) if text else DatosAsegurado()
        vehiculo = extract_vehiculo(text) if text else Vehiculo()
        rc_suelta = detect_rc_suelta(text) if text else None

    if vehiculo:
        vehiculo.tipo_documento = tipo_documento
    tiene_patente = bool(vehiculo and vehiculo.patente)

    if not tiene_patente and not rc_suelta:
        advertencias.append(
            f"{nombre_archivo}: no se encontró patente ni sección de Responsabilidad Civil — revisar manualmente."
        )

    return ResultadoArchivo(
        nombre_archivo=nombre_archivo,
        datos_asegurado=datos,
        vehiculo=vehiculo if tiene_patente else None,
        rc_suelta=rc_suelta,
        tiene_patente=tiene_patente,
        tipo_documento=tipo_documento,
        advertencias=advertencias,
    )
