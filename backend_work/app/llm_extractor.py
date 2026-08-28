"""
Extracción de datos de pólizas usando un modelo de lenguaje (Gemini, de
Google) en vez de patrones de texto fijos por aseguradora.

`extractor.py` (el módulo original) busca los datos con regex ajustados al
formato exacto de Federación Patronal — funciona sólo con esa aseguradora,
y cada compañía nueva que llegue puede necesitar sus propios patrones. Este
módulo hace lo mismo pero le pasa el documento a un modelo de lenguaje,
pidiéndole que identifique los campos por su SIGNIFICADO en vez de por su
posición/wording exacto — así funciona con pólizas de cualquier
aseguradora sin tocar código.

Para PDF se manda el texto (pdftotext -layout, es confiable con documentos
generados digitalmente). Para FOTOS (jpg/png/heic — pólizas o tarjetas
verdes/cédulas fotografiadas con el celular) se manda la IMAGEN directo a
Gemini (que tiene visión), en vez de pasarla primero por OCR (Tesseract,
como hace extractor.py). Se probó con fotos reales y el OCR clásico falla
seguido con fotos giradas (no corrige más que la rotación EXIF, una foto
"de costado" sin ese metadato queda ilegible) y confunde dígitos/letras
parecidos (8/B, O/0, etc.) — mandarle la imagen directo al modelo de
lenguaje evita ambos problemas, lee la orientación real del documento y es
bastante más robusto que un OCR clásico.

Se usa Gemini (Google) en vez de Claude por su capa gratuita: la API de
Gemini tiene un "free tier" real (sin tarjeta ni cuenta de facturación),
a diferencia de la API de Anthropic que requiere cargar crédito.

Se activa solo si existe la variable de entorno GEMINI_API_KEY (ver
README — se consigue gratis en https://aistudio.google.com/apikey). Si no
está configurada, `main.py` usa `extractor.py` (el método viejo, por
patrones + OCR clásico) como respaldo.

Reutiliza las mismas dataclasses de `extractor.py` (DatosAsegurado,
Vehiculo, ResultadoArchivo) para que el resto del backend (main.py,
excel_writer.py) no tenga que cambiar nada.
"""

import json
import os
from pathlib import Path

from .extractor import (
    IMAGE_EXTENSIONS,
    DatosAsegurado,
    ResultadoArchivo,
    Vehiculo,
    normalize_patente,
    pdf_to_text,
)

GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY")
# Configurable por variable de entorno para poder cambiar de modelo sin
# tocar código. "gemini-flash-latest" es un alias que Google mantiene
# apuntando al modelo Flash rápido/económico vigente — si en el futuro
# hiciera falta uno específico, revisar los modelos disponibles en
# https://ai.google.dev/gemini-api/docs/models y setear GEMINI_MODEL en
# Render con el que corresponda.
GEMINI_MODEL = os.environ.get("GEMINI_MODEL", "gemini-flash-latest")

LLM_AVAILABLE = bool(GEMINI_API_KEY)

# Cuánto texto del documento se manda como máximo — de sobra para una
# póliza o tarjeta verde (normalmente unos pocos miles de caracteres útiles
# aunque el PDF tenga 20-40 páginas), evita mandar de más en documentos
# larguísimos.
MAX_CHARS = 20000

_SYSTEM_PROMPT = """Sos un asistente que lee un documento de seguro automotor argentino — puede ser una póliza completa, o una tarjeta/cédula que identifica al vehículo (conocida indistintamente como "Tarjeta Verde", "Cédula Verde", "Carta Verde MERCOSUR", o su nombre oficial "Cédula de Identificación de Vehículos", emitida por la DNRPA) — de CUALQUIER compañía aseguradora u organismo, no de uno en particular.

El documento te puede llegar como texto plano (extraído de un PDF) o como una imagen (una foto sacada con el celular). Si es una imagen: LEÉ VOS MISMO el texto que aparece en la foto, en cualquier orientación (la foto puede estar girada 90/180/270 grados, con perspectiva, reflejos o poca luz) — no asumas que ya viene derecha.

Tu tarea es extraer los datos pedidos por su SIGNIFICADO, sin depender de cómo esa aseguradora en particular redacte, ordene o formatee su documento (cada compañía tiene su propio wording, secciones y orden de columnas). Por ejemplo, la patente del vehículo puede aparecer etiquetada como "Patente" o como "Dominio" — es el mismo dato.

Reglas estrictas:
- Nunca inventes ni deduzcas un valor que no esté escrito literalmente en el documento. Si un campo no aparece, o no estás razonablemente seguro de haberlo leído bien, devolvé null para ese campo — nunca un valor aproximado o supuesto.
- El texto puede tener errores de conversión (letras/números confundidos) o columnas mal alineadas — hacé tu mejor esfuerzo para interpretarlo, pero ante la duda preferí null.
- "Suma asegurada" es el valor asegurado del vehículo (puede aparecer como "Suma Asegurada", "Valor Asegurado", el monto de cobertura por robo/hurto total, u otra etiqueta equivalente) — usá el monto que corresponda al vehículo de este documento.
- "Cobertura" es el nombre/código del plan contratado (ej. "Todo Riesgo con Franquicia", "Responsabilidad Civil", "Terceros Completo", etc.), tal como lo llame la aseguradora.
- Una tarjeta/cédula de identificación del vehículo NUNCA trae Suma Asegurada, Cobertura, ni Tipo/Uso de Vehículo — dejá esos tres campos en null si el documento es de ese tipo (marcá "tipo_documento": "tarjeta_verde").
- Si el documento incluye una sección de Responsabilidad Civil separada, sin patente ni vehículo asociado, reportala en "rc_suelta" en vez de mezclarla con los datos del vehículo.
- Si se menciona rastreo/GPS/satelital en cualquier parte, copiá la frase textual en "rastreo_mencion" — no decidas vos si el vehículo tiene o no rastreo, eso lo revisa una persona.
- Usá "notas" para avisar de cualquier ambigüedad, texto ilegible, o algo que te parezca que un humano debería revisar.

Respondé ÚNICAMENTE con el JSON pedido, sin texto adicional."""


def _nullable(schema: dict) -> dict:
    return {"anyOf": [schema, {"type": "null"}]}


def _string():
    return _nullable({"type": "string"})


def _response_schema():
    return {
        "type": "object",
        "properties": {
            "tipo_documento": {
                "type": "string",
                "enum": ["poliza", "tarjeta_verde", "desconocido"],
                "description": "'poliza' si es la póliza/certificado de cobertura completo, 'tarjeta_verde' si es la Carta Verde MERCOSUR, 'desconocido' si no se puede determinar.",
            },
            "datos_asegurado": {
                "type": "object",
                "description": "Datos del asegurado/tomador — generales del cliente, no del vehículo.",
                "properties": {
                    "razon_social": _string(),
                    "domicilio": _string(),
                    "localidad": _string(),
                    "provincia": _string(),
                    "codigo_postal": _string(),
                    "identificador": _string(),
                    "tipo_identificador": _nullable({"type": "string", "enum": ["CUIT", "DNI"]}),
                    "condicion_iva": _string(),
                    "codigo_productor": _string(),
                    "nombre_productor": _string(),
                    "fecha_vigencia": _string(),
                    "numero_poliza": _string(),
                },
            },
            "vehiculo": _nullable({
                "type": "object",
                "description": "Datos del vehículo asegurado en este documento. null si el documento no tiene un vehículo asociado (por ejemplo, es sólo una póliza de RC suelta).",
                "properties": {
                    "patente": _string(),
                    "marca": _string(),
                    "modelo": _string(),
                    "anio": _string(),
                    "tipo_vehiculo": _string(),
                    "uso_vehiculo": _string(),
                    "suma_asegurada": _string(),
                    "motor": _string(),
                    "chasis": _string(),
                    "accesorios": _string(),
                    "carroceria": _string(),
                    "cobertura": _string(),
                    "rastreo_mencion": _string(),
                    "numero_poliza": _string(),
                },
            }),
            "rc_suelta": _nullable({
                "type": "object",
                "description": "Si hay una cobertura de Responsabilidad Civil separada, no atada a un vehículo puntual.",
                "properties": {
                    "numero_poliza": _string(),
                    "descripcion": _string(),
                },
            }),
            "notas": {
                "type": "array",
                "items": {"type": "string"},
                "description": "Avisos para revisión humana (ambigüedades, texto ilegible, algo que no se pudo determinar con confianza).",
            },
        },
        "required": ["tipo_documento", "datos_asegurado", "vehiculo", "rc_suelta", "notas"],
    }


def _generar(contents) -> dict:
    from google import genai

    client = genai.Client(api_key=GEMINI_API_KEY)
    response = client.models.generate_content(
        model=GEMINI_MODEL,
        contents=contents,
        config={
            "system_instruction": _SYSTEM_PROMPT,
            "response_mime_type": "application/json",
            "response_json_schema": _response_schema(),
        },
    )
    return json.loads(response.text)


def _llamar_llm_texto(texto: str, nombre_archivo: str) -> dict:
    """PDF: se manda el texto ya extraído con pdftotext (confiable, es texto
    "de verdad", no una foto)."""
    return _generar(
        f"Archivo: {nombre_archivo}\n\nTexto del documento (extraído de un PDF):\n\n{texto[:MAX_CHARS]}"
    )


def _llamar_llm_imagen(image_path: str, nombre_archivo: str) -> dict:
    """Foto (póliza o tarjeta verde/cédula fotografiada): se manda la IMAGEN
    directo al modelo, sin pasar por OCR — Gemini la lee mucho mejor que un
    OCR clásico, sea cual sea la orientación real de la foto."""
    from PIL import Image, ImageOps

    try:
        import pillow_heif
        pillow_heif.register_heif_opener()
    except ImportError:
        pass

    img = Image.open(image_path)
    img = ImageOps.exif_transpose(img)  # respeta la orientación si la foto trae ese metadato

    prompt = (
        f"Archivo: {nombre_archivo}\n\n"
        "El documento es la imagen adjunta — una foto (puede estar girada, con perspectiva, "
        "reflejos o poca luz). Leé vos mismo el texto de la imagen y extraé los datos pedidos."
    )
    return _generar([prompt, img])


def _vacio(nombre_archivo: str, advertencias: list[str]) -> ResultadoArchivo:
    return ResultadoArchivo(
        nombre_archivo=nombre_archivo,
        datos_asegurado=DatosAsegurado(),
        vehiculo=None,
        rc_suelta=None,
        tiene_patente=False,
        tipo_documento="desconocido",
        advertencias=advertencias,
    )


def procesar_documento(file_path: str, nombre_archivo: str) -> ResultadoArchivo:
    advertencias: list[str] = []
    ext = Path(file_path).suffix.lower()

    try:
        if ext == ".pdf":
            texto = pdf_to_text(file_path)
            if not texto.strip():
                advertencias.append(
                    f"{nombre_archivo}: el PDF no tiene texto extraíble (puede ser un escaneo/foto "
                    "guardada como PDF) — revisar manualmente."
                )
                return _vacio(nombre_archivo, advertencias)
            data = _llamar_llm_texto(texto, nombre_archivo)
        elif ext in IMAGE_EXTENSIONS:
            data = _llamar_llm_imagen(file_path, nombre_archivo)
        else:
            advertencias.append(f"{nombre_archivo}: formato no soportado ({ext}).")
            return _vacio(nombre_archivo, advertencias)
    except Exception as exc:
        advertencias.append(
            f"{nombre_archivo}: falló la extracción automática ({exc}) — completar manualmente."
        )
        return _vacio(nombre_archivo, advertencias)

    da = data.get("datos_asegurado") or {}
    datos = DatosAsegurado(
        razon_social=da.get("razon_social"),
        domicilio=da.get("domicilio"),
        localidad=da.get("localidad"),
        provincia=da.get("provincia"),
        codigo_postal=da.get("codigo_postal"),
        identificador=da.get("identificador"),
        tipo_identificador=da.get("tipo_identificador"),
        condicion_iva=da.get("condicion_iva"),
        codigo_productor=da.get("codigo_productor"),
        nombre_productor=da.get("nombre_productor"),
        fecha_vigencia=da.get("fecha_vigencia"),
        numero_poliza=da.get("numero_poliza"),
    )

    tipo_documento = data.get("tipo_documento") or "desconocido"

    vh = data.get("vehiculo") or {}
    vehiculo = Vehiculo(
        patente=normalize_patente(vh.get("patente")),
        marca=vh.get("marca"),
        modelo=vh.get("modelo"),
        anio=vh.get("anio"),
        tipo_vehiculo=vh.get("tipo_vehiculo"),
        uso_vehiculo=vh.get("uso_vehiculo"),
        suma_asegurada=vh.get("suma_asegurada"),
        motor=vh.get("motor"),
        chasis=vh.get("chasis"),
        accesorios=vh.get("accesorios"),
        carroceria=vh.get("carroceria"),
        cobertura=vh.get("cobertura"),
        rastreo_mencion=vh.get("rastreo_mencion"),
        numero_poliza=vh.get("numero_poliza"),
        tipo_documento=tipo_documento,
    )
    tiene_patente = bool(vehiculo.patente)

    rc = data.get("rc_suelta")
    rc_suelta = (
        {"numero_poliza": rc.get("numero_poliza"), "descripcion": rc.get("descripcion")}
        if rc
        else None
    )

    for nota in data.get("notas") or []:
        advertencias.append(f"{nombre_archivo}: {nota}")

    if tipo_documento == "tarjeta_verde":
        advertencias.append(
            f"{nombre_archivo}: es una tarjeta verde, no la póliza completa — Suma Asegurada, "
            "Cobertura, Tipo y Uso de Vehículo no figuran en este documento."
        )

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
