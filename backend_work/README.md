# Vuelco — backend

Backend de la herramienta "Vuelco": recibe una o más pólizas de flota —
en PDF, o una foto/imagen de la **tarjeta verde** (Carta Verde MERCOSUR)
cuando eso es lo único que hay a mano — y devuelve el Excel modelo
(`COTIZADOR FLOTA GRAL 2026 HY.xlsx`) completado, con el nombre
`FLOTA <asegurado o nº de póliza>.xlsx`.

Detecta automáticamente qué tipo de documento es cada archivo cargado
(póliza completa vs. tarjeta verde) y qué formato es (PDF vs. imagen), y
usa el método que corresponda: `pdftotext -layout` + patrones de texto
para PDF, OCR (Tesseract, en español) + los mismos patrones para fotos.
La tarjeta verde no trae Suma Asegurada, Cobertura, ni Tipo/Uso de
Vehículo — eso se marca como "falta póliza" en vez de inventarse.

**Sin persistencia.** Cada archivo vive únicamente en un directorio
temporal mientras dura el request y se borra automáticamente al terminar
(no se guarda en disco ni en ninguna base de datos). El endpoint que arma
el Excel no recibe los archivos originales — recibe sólo los datos ya
extraídos/revisados en el frontend — y descarta el archivo temporal en
cuanto lo envía.

## Estado actual — importante

El código está armado y probado de punta a punta (backend solo, y también
con un navegador real vía Playwright: subir archivos → ver los datos →
descargar el .xlsx), incluyendo el camino de OCR sobre una imagen. Pero
esas pruebas usan documentos **sintéticos** armados por los propios tests
(un PDF de ejemplo, una tarjeta verde de ejemplo, una imagen de ejemplo)
— no una póliza ni una tarjeta verde reales de Federación Patronal,
porque no tenemos ninguna a mano todavía. Es muy probable que los
patrones de `app/extractor.py` haya que ajustarlos la primera vez que se
prueben contra un documento real (nombres exactos de los labels,
espaciado, orden de columnas — y en el caso de fotos, además depende de
la calidad/nitidez de la imagen). Cuando falla una lectura, el campo no
se inventa: queda `null` y aparece como "pendiente" en la pantalla de
revisión, así que en el peor de los casos el productor completa a mano lo
que no se detectó — nunca se carga un dato incorrecto sin que se note.

La patente es la excepción con un poco más de magia: como el formato es
conocido (3 letras + 3 números, o 2 letras + 3 números + 2 letras en
Mercosur), `normalize_patente()` corrige confusiones típicas de OCR entre
letras y números que se parecen (O/0, I/1, S/5, B/8, G/6) — sin esto, una
foto de celular tiende a leer alguna de esas mal.

**Antes de darlo por terminado**: subir 2-3 documentos reales (póliza y/o
tarjeta verde, PDF y/o foto), mirar qué extrajo bien y qué no, y ajustar
`extractor.py` en consecuencia. El backend expone `/docs` (Swagger) para
probar `/extraer` a mano sin necesidad del frontend.

## Cómo correr localmente

```bash
cd backend_work
python3 -m venv .venv && source .venv/bin/activate
pip install -r requirements.txt
# Dependencias de sistema:
#   Debian/Ubuntu: apt install poppler-utils tesseract-ocr tesseract-ocr-spa
#   macOS: brew install poppler tesseract tesseract-lang
uvicorn app.main:app --reload --port 8000
```

Abrir `http://localhost:8000/docs` para probar `/extraer` subiendo un PDF
directamente desde el navegador.

## Cómo desplegarlo (Netlify NO sirve para esto)

Netlify aloja sitios estáticos — sirve para el frontend (`index.html`),
pero no puede correr un backend en Python. Para el backend hace falta un
servicio que corra contenedores o apps Python, por ejemplo:

- **Render** (más simple): "New Web Service" → conectar el repo o subir
  este código → detecta el `Dockerfile` solo → deploy. Queda con una URL
  tipo `https://vuelco-api.onrender.com`.
- **Railway**, **Fly.io**: mismo flujo, subís el proyecto con el
  `Dockerfile` incluido.
- Un servidor propio con Docker: `docker build -t vuelco-api . && docker run -p 8000:8000 vuelco-api`.

El `Dockerfile` ya incluye `poppler-utils` (para `pdftotext`) y
`tesseract-ocr` + `tesseract-ocr-spa` (para leer fotos de la tarjeta
verde), así que no hace falta instalar nada aparte en el servicio elegido.

### Conectar el frontend

Una vez que el backend tenga una URL pública, abrir `index.html` (el
archivo del frontend) y cambiar esta línea, cerca del principio del body:

```html
<script>
  window.VUELCO_API_BASE = "";
</script>
```

por:

```html
<script>
  window.VUELCO_API_BASE = "https://vuelco-api.onrender.com";
</script>
```

Guardar y volver a subir ese `index.html` a Netlify (arrastrar y soltar de
nuevo). Sin editar el archivo, también se puede probar cualquier backend
agregando `?api=https://tu-backend.onrender.com` al final de la URL de la
página — útil para probar antes de dejarlo fijo.

Mientras `VUELCO_API_BASE` esté vacío, la página funciona en modo demo con
datos de ejemplo (flota Tecnalco) — no intenta conectarse a ningún backend.

## Variables de entorno (opcionales)

- `ALLOWED_ORIGINS`: dominios permitidos por CORS, separados por coma (por
  defecto `*`, cualquiera). Conviene restringirlo al dominio de Netlify una
  vez que esté definido, ej: `ALLOWED_ORIGINS=https://vuelco.netlify.app`.
- `TEMPLATE_PATH`: ruta al `.xlsx` modelo (por defecto usa el que viene
  incluido en este proyecto).

## Endpoints

- `GET /health` — chequeo básico, confirma que la plantilla está presente.
- `POST /extraer` — multipart, campo `files` (uno o más PDF y/o imágenes —
  jpg, png, heic — de pólizas y/o tarjetas verdes, mezclados libremente).
  Devuelve JSON con los datos del asegurado, los vehículos, las pólizas de
  RC sueltas detectadas y advertencias. No genera ningún archivo todavía.
- `POST /generar` — JSON con `datosAsegurado` y `vehiculos` (el resultado
  ya revisado/completado en el frontend). Devuelve el `.xlsx` como archivo
  para descargar.

## Estructura

```
app/
  main.py          endpoints FastAPI (/extraer, /generar)
  extractor.py      pdftotext + patrones de extracción (documentados con
                     comentarios sobre qué sección de la póliza lee cada uno)
  excel_writer.py    mapeo de celdas verificado contra la plantilla real +
                     armado del nombre de archivo
  models.py          esquemas de request/response
template.xlsx        copia de "COTIZADOR FLOTA GRAL 2026 HY.xlsx"
tests/
  test_smoke.py           corre todo el pipeline con un PDF sintético
  test_e2e_browser.py     lo mismo pero con un navegador real (Playwright),
                           subiendo el PDF por la UI y descargando el Excel
```

## Próximo paso

Conseguir 2-3 pólizas reales de Federación Patronal, correr `/extraer`
contra ellas (por `/docs` o por el frontend apuntando a un backend local),
y ajustar los patrones de `extractor.py` según lo que falte o venga mal.
