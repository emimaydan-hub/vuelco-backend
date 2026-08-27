"""
Prueba end-to-end real: navegador (Playwright/Chromium) -> frontend estático
-> backend FastAPI local -> descarga del .xlsx.

Requiere que ya estén corriendo:
  - backend:  uvicorn app.main:app --host 127.0.0.1 --port 8000   (desde backend_work/)
  - frontend: python3 -m http.server 8080 --bind 127.0.0.1        (desde /home/claude)
"""

from pathlib import Path
from playwright.sync_api import sync_playwright

PDF_PATH = Path(__file__).resolve().parent / "_out" / "poliza_sintetica.pdf"
FRONTEND_URL = "http://127.0.0.1:8080/vuelco-demo.html?api=http://127.0.0.1:8000"


def main():
    assert PDF_PATH.exists(), f"No existe el PDF sintético: {PDF_PATH}"

    with sync_playwright() as p:
        browser = p.chromium.launch()
        page = browser.new_page()
        console_errors = []
        page.on("console", lambda msg: console_errors.append(msg.text) if msg.type == "error" else None)
        page.on("pageerror", lambda exc: console_errors.append(str(exc)))

        page.goto(FRONTEND_URL)
        print("✓ Página cargada")

        banner = page.locator("#bannerText").inner_text()
        print("Banner:", banner)
        assert "Conectado" in banner, "El banner no muestra el modo conectado (API_BASE no se aplicó)"

        # Subir el PDF sintético a través del input real (dispara runReal -> fetch /extraer)
        page.set_input_files("#fileInput", str(PDF_PATH))
        print("✓ PDF cargado en el input")

        page.wait_for_selector("#results.show", timeout=15000)
        print("✓ Resultados visibles (respuesta real del backend)")

        razon_social = page.locator("#fieldGrid .field").first.locator(".field-value").inner_text()
        print("Razón social mostrada:", razon_social)
        assert "TECNALCO" in razon_social

        patente = page.locator("#vehicleBody .plate").first.inner_text()
        print("Patente mostrada:", patente)
        assert patente == "MFN802"

        filename_chip = page.locator("#filenameChip").inner_text()
        print("Nombre de archivo propuesto:", filename_chip)
        assert filename_chip == "FLOTA TECNALCO S.A..xlsx" or filename_chip.startswith("FLOTA TECNALCO")

        # Scroll a la sección de descarga y descargar de verdad
        page.locator("#downloadBtn").scroll_into_view_if_needed()
        with page.expect_download(timeout=15000) as download_info:
            page.click("#downloadBtn")
        download = download_info.value
        out_path = Path(__file__).resolve().parent / "_out" / "descarga_e2e.xlsx"
        download.save_as(str(out_path))
        print("✓ Descarga real recibida:", download.suggested_filename, "->", out_path)

        assert out_path.exists() and out_path.stat().st_size > 1000

        import openpyxl
        wb = openpyxl.load_workbook(out_path)
        assert wb["DATOS ASEGURADO"]["B4"].value and "TECNALCO" in wb["DATOS ASEGURADO"]["B4"].value
        assert wb["DETALLE"]["B2"].value == "MFN802"
        print("✓ El .xlsx descargado por el navegador tiene los datos correctos")

        if console_errors:
            print("\n⚠ Errores de consola detectados:")
            for e in console_errors:
                print(" -", e)
        else:
            print("✓ Sin errores de consola/JS")

        browser.close()

    print("\nTODO OK — integración real navegador → backend → descarga funciona de punta a punta.")


if __name__ == "__main__":
    main()
