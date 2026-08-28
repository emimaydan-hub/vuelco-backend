"""
Backend de "Vuelco" — carga de pólizas de flota (Federación Patronal) y
volcado al Excel modelo.

Acepta tanto la póliza completa (PDF) como una foto de la tarjeta verde
MERCOSUR (jpg/png/heic) — se puede mezclar libremente en una misma carga.
El tipo de documento y el formato se detectan automáticamente por archivo.

Diseño sin persistencia: cada archivo se guarda en un directorio temporal
sólo mientras dura el request, se convierte a texto (pdftotext para PDF,
OCR con Tesseract para imágenes), y el directorio temporal se borra
automáticamente (TemporaryDirectory) apenas termina de procesarse — no
queda nada en disco ni en una base de datos. El endpoint /generar recibe
únicamente los datos ya extraídos/revisados (no los archivos originales) y
arma el Excel en memoria; el archivo temporal donde se guarda antes de
enviarlo se borra apenas se envía la respuesta.

Flujo pensado para el frontend:
  1. POST /extraer  con uno o más PDF/imágenes  -> JSON con los datos
     leídos + lista de campos pendientes / decisiones a tomar.
  2. El usuario revisa/completa en pantalla (ningún dato se guardó en el
     servidor entre este paso y el anterior — todo vive en el browser).
  3. POST /generar  con el JSON final -> devuelve el .xlsx para descargar,
     nombrado "FLOTA <asegurado o nº de póliza>.xlsx".
"""

import os
import tempfile
from collections import Counter
from pathlib import Path

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import Response
from starlette.background import BackgroundTask

from . import extractor, llm_extractor
from .excel_writer import generar_excel
from .models import (
    DatosAseguradoOut,
    ExtraccionResponse,
    FechaEncontrada,
    GenerarRequest,
    PolizaSueltaOut,
    VehiculoOut,
)

APP_DIR = Path(__file__).resolve().parent.parent
TEMPLATE_PATH = os.environ.get("TEMPLATE_PATH", str(APP_DIR / "template.xlsx"))
MAX_FILES = 40
MAX_FILE_SIZE_MB = 25

app = FastAPI(title="Vuelco API", version="0.1.0")

allowed_origins = os.environ.get("ALLOWED_ORIGINS", "*")
app.add_middleware(
    CORSMiddleware,
    allow_origins=[o.strip() for o in allowed_origins.split(",")] if allowed_origins != "*" else ["*"],
    allow_methods=["*"],
    allow_headers=["*"],
    expose_headers=["Content-Disposition"],
)


@app.get("/health")
def health():
    return {
        "status": "ok",
        "template_found": Path(TEMPLATE_PATH).exists(),
        "extraccion_ia": llm_extractor.LLM_AVAILABLE,
    }


def _elegir_valor_comun(valores: list[str | None]) -> str | None:
    """Para los datos del asegurado, que se repiten en todas las pólizas de
    la misma flota: toma el valor más frecuente entre los no-nulos."""
    vistos = [v for v in valores if v]
    if not vistos:
        return None
    return Counter(vistos).most_common(1)[0][0]


@app.post("/extraer", response_model=ExtraccionResponse)
async def extraer(files: list[UploadFile] = File(...)):
    if not files:
        raise HTTPException(400, "No se recibió ningún archivo.")
    if len(files) > MAX_FILES:
        raise HTTPException(400, f"Máximo {MAX_FILES} archivos por carga.")

    resultados: list[extractor.ResultadoArchivo] = []
    advertencias: list[str] = []

    extensiones_ok = {".pdf"} | extractor.IMAGE_EXTENSIONS
    with tempfile.TemporaryDirectory(prefix="vuelco_") as tmpdir:
        for f in files:
            ext = Path(f.filename).suffix.lower()
            if ext not in extensiones_ok:
                advertencias.append(
                    f"{f.filename}: se ignoró — subí la póliza en PDF o una foto de la tarjeta verde (jpg/png/heic)."
                )
                continue
            contenido = await f.read()
            if len(contenido) > MAX_FILE_SIZE_MB * 1024 * 1024:
                advertencias.append(f"{f.filename}: supera {MAX_FILE_SIZE_MB}MB, se ignoró.")
                continue
            tmp_path = Path(tmpdir) / f.filename
            tmp_path.write_bytes(contenido)
            if llm_extractor.LLM_AVAILABLE:
                resultado = llm_extractor.procesar_documento(str(tmp_path), f.filename)
            else:
                # Sin GEMINI_API_KEY configurada: respaldo por patrones de
                # texto fijos, afinados para el formato de Federación
                # Patronal — puede fallar con pólizas de otras aseguradoras.
                resultado = extractor.procesar_documento(str(tmp_path), f.filename)
                resultado.advertencias.append(
                    f"{f.filename}: se usó el extractor por patrones fijos (no hay GEMINI_API_KEY "
                    "configurada en el servidor) — afinado para Federación Patronal, puede no funcionar "
                    "bien con otras aseguradoras."
                )
            resultados.append(resultado)
        # tmpdir (y todos los archivos dentro) se borra acá, al salir del `with`.

    if not resultados:
        raise HTTPException(400, "Ningún archivo pudo procesarse.")

    # --- Datos del asegurado: se toma el valor más común entre todas las pólizas ---
    campos = [
        "razon_social", "domicilio", "localidad", "provincia", "codigo_postal",
        "identificador", "tipo_identificador", "condicion_iva",
        "codigo_productor", "nombre_productor",
    ]
    consolidado = {}
    for campo in campos:
        consolidado[campo] = _elegir_valor_comun([getattr(r.datos_asegurado, campo) for r in resultados])

    datos_out = DatosAseguradoOut(
        razonSocial=consolidado["razon_social"],
        domicilio=consolidado["domicilio"],
        localidad=consolidado["localidad"],
        provincia=consolidado["provincia"],
        codigoPostal=consolidado["codigo_postal"],
        identificador=consolidado["identificador"],
        tipoIdentificador=consolidado["tipo_identificador"],
        condicionIva=consolidado["condicion_iva"],
        codigoProductor=consolidado["codigo_productor"],
        nombreProductor=consolidado["nombre_productor"],
    )

    fechas = [
        FechaEncontrada(archivo=r.nombre_archivo, fecha=r.datos_asegurado.fecha_vigencia)
        for r in resultados
        if r.datos_asegurado.fecha_vigencia
    ]

    vehiculos_out = []
    for r in resultados:
        if r.vehiculo:
            v = r.vehiculo
            vehiculos_out.append(
                VehiculoOut(
                    archivo=r.nombre_archivo,
                    patente=v.patente,
                    marca=v.marca,
                    modelo=v.modelo,
                    anio=v.anio,
                    tipoVehiculo=v.tipo_vehiculo,
                    usoVehiculo=v.uso_vehiculo,
                    sumaAsegurada=v.suma_asegurada,
                    motor=v.motor,
                    chasis=v.chasis,
                    accesorios=v.accesorios,
                    carroceria=v.carroceria,
                    cobertura=v.cobertura,
                    rastreo=v.rastreo,
                    rastreoMencion=v.rastreo_mencion,
                    numeroPoliza=v.numero_poliza,
                    tipoDocumento=v.tipo_documento,
                )
            )

    polizas_sueltas_out = [
        PolizaSueltaOut(
            archivo=r.nombre_archivo,
            numeroPoliza=r.rc_suelta["numero_poliza"],
            descripcion=r.rc_suelta["descripcion"],
        )
        for r in resultados
        if r.rc_suelta
    ]

    for r in resultados:
        advertencias.extend(r.advertencias)

    return ExtraccionResponse(
        datosAsegurado=datos_out,
        fechasEncontradas=fechas,
        vehiculos=vehiculos_out,
        polizasSueltas=polizas_sueltas_out,
        advertencias=advertencias,
    )


@app.post("/generar")
def generar(payload: GenerarRequest):
    if not Path(TEMPLATE_PATH).exists():
        raise HTTPException(500, "No se encontró la plantilla de Excel en el servidor.")
    if not payload.vehiculos:
        raise HTTPException(400, "No hay vehículos para volcar al Excel.")

    contenido, filename = generar_excel(
        TEMPLATE_PATH,
        payload.datosAsegurado.model_dump(),
        [v.model_dump() for v in payload.vehiculos],
    )

    headers = {"Content-Disposition": f'attachment; filename="{filename}"'}
    return Response(
        content=contenido,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers=headers,
    )
