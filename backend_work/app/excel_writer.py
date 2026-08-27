"""
Volcado a `COTIZADOR FLOTA GRAL 2026 HY.xlsx` (o el nombre que tenga la
plantilla) preservando el formato original — igual que en el proceso manual
(abrir con openpyxl y escribir celda por celda, sin reconstruir el archivo).

Mapeo de celdas verificado contra la plantilla real del proyecto:

DATOS ASEGURADO (labels en columna A, valores en columna B):
  fila 4  Apellido y Nombre
  fila 5  Domicilio
  fila 6  Localidad
  fila 7  Provincia
  fila 8  Cod. Postal
  fila 9  D.N.I. Nº           (si el identificador es un DNI de persona física)
  fila 10 TIPO IVA
  fila 11 CUIL                (se usa también para CUIT de empresas)
  fila 12 Teléfono
  fila 13 Mail
  fila 14 Actividad
  fila 17 Tarjeta de Crédito
  fila 18 nro. Tarjeta
  fila 20 Cuenta Banco
  fila 21 CBU
  fila 25 Codigo del Productor
  fila 28 FECHA
  fila 29 TIPO DE VIGENCIA

DETALLE (fila 1 = encabezado, datos desde la fila 2, columnas A→N):
  Int, Patente, Marca, Modelo, Año, Tipo Vehículo, Uso Vehículo,
  Suma Asegurada, Motor, Chasis, Accesorios, Carrocería, Cobertura, Rastreo
"""

import copy
import io
import re

import openpyxl

ROW_APELLIDO_NOMBRE = 4
ROW_DOMICILIO = 5
ROW_LOCALIDAD = 6
ROW_PROVINCIA = 7
ROW_COD_POSTAL = 8
ROW_DNI = 9
ROW_TIPO_IVA = 10
ROW_CUIL = 11
ROW_TELEFONO = 12
ROW_MAIL = 13
ROW_ACTIVIDAD = 14
ROW_TARJETA_CREDITO = 17
ROW_NRO_TARJETA = 18
ROW_CUENTA_BANCO = 20
ROW_CBU = 21
ROW_CODIGO_PRODUCTOR = 25
ROW_FECHA = 28
ROW_TIPO_VIGENCIA = 29

DETALLE_FIRST_DATA_ROW = 2
DETALLE_TEMPLATE_ROWS = 12  # filas ya numeradas 1..12 en la plantilla


def _set(ws, row, col, value):
    if value is not None and value != "":
        ws.cell(row=row, column=col, value=value)


def _es_cuit_empresa(identificador: str | None) -> bool:
    """CUIT de persona jurídica en Argentina arranca con 30, 33 o 34."""
    if not identificador:
        return False
    digits = re.sub(r"\D", "", identificador)
    return digits[:2] in {"30", "33", "34"}


def _ensure_detalle_rows(ws, cantidad: int):
    """Si hay más vehículos que filas en la plantilla, agrega filas nuevas
    copiando el estilo de la última fila existente."""
    faltan = cantidad - DETALLE_TEMPLATE_ROWS
    if faltan <= 0:
        return
    last_row = DETALLE_FIRST_DATA_ROW + DETALLE_TEMPLATE_ROWS - 1
    for i in range(faltan):
        new_row = last_row + 1 + i
        ws.cell(row=new_row, column=1, value=new_row - DETALLE_FIRST_DATA_ROW + 1)
        for col in range(1, 15):
            src = ws.cell(row=last_row, column=col)
            dst = ws.cell(row=new_row, column=col)
            if src.has_style:
                dst._style = copy.copy(src._style)


def sanitize_filename_part(value: str) -> str:
    value = value.strip()
    value = re.sub(r'[\\/:*?"<>|]', "", value)
    value = value.rstrip(" .")
    value = re.sub(r"\s{2,}", " ", value)
    return value


def build_filename(razon_social: str | None, numero_poliza: str | None) -> str:
    base = razon_social or numero_poliza or "SIN DATOS"
    return f"FLOTA {sanitize_filename_part(base)}.xlsx"


def generar_excel(template_path: str, datos_asegurado: dict, vehiculos: list[dict]) -> tuple[bytes, str]:
    wb = openpyxl.load_workbook(template_path)

    ws1 = wb["DATOS ASEGURADO"]
    d = datos_asegurado
    _set(ws1, ROW_APELLIDO_NOMBRE, 2, d.get("razonSocial"))
    _set(ws1, ROW_DOMICILIO, 2, d.get("domicilio"))
    _set(ws1, ROW_LOCALIDAD, 2, d.get("localidad"))
    _set(ws1, ROW_PROVINCIA, 2, d.get("provincia"))
    _set(ws1, ROW_COD_POSTAL, 2, d.get("codigoPostal"))
    _set(ws1, ROW_TIPO_IVA, 2, d.get("condicionIva"))

    identificador = d.get("identificador")
    if identificador:
        if d.get("tipoIdentificador") == "DNI" and not _es_cuit_empresa(identificador):
            _set(ws1, ROW_DNI, 2, identificador)
        else:
            _set(ws1, ROW_CUIL, 2, identificador)

    _set(ws1, ROW_TELEFONO, 2, d.get("telefono"))
    _set(ws1, ROW_MAIL, 2, d.get("mail"))
    _set(ws1, ROW_ACTIVIDAD, 2, d.get("actividad"))

    tarjeta_cbu = d.get("tarjetaCbu")
    if tarjeta_cbu:
        if re.match(r"^\d{22}$", re.sub(r"\D", "", tarjeta_cbu)):
            _set(ws1, ROW_CBU, 2, tarjeta_cbu)
        else:
            _set(ws1, ROW_NRO_TARJETA, 2, tarjeta_cbu)

    codigo_productor = d.get("codigoProductor")
    nombre_productor = d.get("nombreProductor")
    if codigo_productor or nombre_productor:
        partes = [p for p in [codigo_productor, nombre_productor] if p]
        _set(ws1, ROW_CODIGO_PRODUCTOR, 2, " - ".join(partes))

    _set(ws1, ROW_FECHA, 2, d.get("fechaVigencia"))
    _set(ws1, ROW_TIPO_VIGENCIA, 2, d.get("tipoVigencia"))

    ws2 = wb["DETALLE"]
    _ensure_detalle_rows(ws2, len(vehiculos))
    for idx, v in enumerate(vehiculos):
        row = DETALLE_FIRST_DATA_ROW + idx
        _set(ws2, row, 1, idx + 1)
        _set(ws2, row, 2, v.get("patente"))
        _set(ws2, row, 3, v.get("marca"))
        _set(ws2, row, 4, v.get("modelo"))
        _set(ws2, row, 5, v.get("anio"))
        _set(ws2, row, 6, v.get("tipoVehiculo"))
        _set(ws2, row, 7, v.get("usoVehiculo"))
        _set(ws2, row, 8, v.get("sumaAsegurada"))
        _set(ws2, row, 9, v.get("motor"))
        _set(ws2, row, 10, v.get("chasis"))
        _set(ws2, row, 11, v.get("accesorios"))
        _set(ws2, row, 12, v.get("carroceria"))
        _set(ws2, row, 13, v.get("cobertura"))
        _set(ws2, row, 14, v.get("rastreo"))

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    numero_poliza = None
    for v in vehiculos:
        if v.get("numeroPoliza"):
            numero_poliza = v["numeroPoliza"]
            break
    filename = build_filename(d.get("razonSocial"), numero_poliza)

    return buffer.getvalue(), filename
