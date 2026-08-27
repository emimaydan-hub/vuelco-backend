from pydantic import BaseModel


class DatosAseguradoOut(BaseModel):
    razonSocial: str | None = None
    domicilio: str | None = None
    localidad: str | None = None
    provincia: str | None = None
    codigoPostal: str | None = None
    identificador: str | None = None
    tipoIdentificador: str | None = None
    condicionIva: str | None = None
    codigoProductor: str | None = None
    nombreProductor: str | None = None
    telefono: str | None = None
    mail: str | None = None
    actividad: str | None = None
    tarjetaCbu: str | None = None
    fechaVigencia: str | None = None
    tipoVigencia: str | None = None


class FechaEncontrada(BaseModel):
    archivo: str
    fecha: str


class VehiculoOut(BaseModel):
    archivo: str
    patente: str | None = None
    marca: str | None = None
    modelo: str | None = None
    anio: str | None = None
    tipoVehiculo: str | None = None
    usoVehiculo: str | None = None
    sumaAsegurada: str | None = None
    motor: str | None = None
    chasis: str | None = None
    accesorios: str | None = None
    carroceria: str | None = None
    cobertura: str | None = None
    rastreo: str | None = None
    rastreoMencion: str | None = None
    numeroPoliza: str | None = None
    tipoDocumento: str | None = None


class PolizaSueltaOut(BaseModel):
    archivo: str
    numeroPoliza: str | None = None
    descripcion: str | None = None


class ExtraccionResponse(BaseModel):
    datosAsegurado: DatosAseguradoOut
    fechasEncontradas: list[FechaEncontrada]
    vehiculos: list[VehiculoOut]
    polizasSueltas: list[PolizaSueltaOut]
    advertencias: list[str]


class GenerarRequest(BaseModel):
    datosAsegurado: DatosAseguradoOut
    vehiculos: list[VehiculoOut]
