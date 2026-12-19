"""Verifica precios por SKU, respalda los originales y regenera el catálogo."""
import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from decimal import Decimal, InvalidOperation
import csv
import hashlib
import json
import os
from pathlib import Path
import shutil
import sys
from urllib.parse import urljoin, urlsplit

import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from pypdf import PdfReader
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

BASE = Path(__file__).resolve().parent
ROOT = "https://www.elpalaciodelalimpieza.com.ar"
# Estas fichas tienen un slug distinto; siempre se comprueba el SKU de la página.
FICHAS = {"5400": "/p-allen-sh-930-rosa-mosqueta", "3807": "/p-allen-sh-960-guarana"}


def sku_text(value):
    return str(int(value)) if isinstance(value, float) and value.is_integer() else str(value).strip()


def official_url(value):
    url = urljoin(ROOT + "/", str(value or "").strip())
    parsed = urlsplit(url)
    if parsed.scheme not in ("http", "https") or parsed.hostname not in (
        "www.elpalaciodelalimpieza.com.ar", "elpalaciodelalimpieza.com.ar"
    ):
        raise ValueError("El enlace no pertenece a la tienda oficial")
    return url


def product_price(html, expected_sku):
    main = BeautifulSoup(html, "html.parser").select_one(".product-info-main")
    sku = main.select_one('[itemprop="sku"]') if main else None
    if sku is None or sku.get_text(strip=True) != expected_sku:
        raise ValueError("La ficha no coincide con el SKU exacto")
    price = main.select_one('[data-price-type="finalPrice"][data-price-amount]')
    if price is None:
        raise ValueError("La ficha no publica un precio final")
    try:
        amount = Decimal(price["data-price-amount"])
    except InvalidOperation as exc:
        raise ValueError("Precio inválido") from exc
    if not amount.is_finite() or amount <= 0:
        raise ValueError("Precio inválido o cero")
    title = main.select_one("h1")
    return float(amount), title.get_text(" ", strip=True) if title else "", str(main)


def consultar(item, out, stamp):
    result = dict(item, consultado=datetime.now().astimezone().isoformat(timespec="seconds"))
    errors = []
    with requests.Session() as session:
        retry = Retry(total=2, backoff_factor=0.5, status_forcelist=(429, 500, 502, 503, 504))
        session.mount("https://", HTTPAdapter(max_retries=retry))
        session.headers.update({"User-Agent": "Mozilla/5.0"})

        def get(url, **params):
            response = session.get(official_url(url), params={"revision_precios": stamp, **params}, timeout=(10, 30))
            response.raise_for_status()
            official_url(response.url)
            return response

        def ficha(url):
            response = get(url)
            price, name, evidence = product_price(response.content, item["sku"])
            # El nombre del archivo usa la fila: admite SKU con caracteres de ruta.
            (out / f"fila_{item['fila']}.html").write_text(evidence, encoding="utf-8")
            result.update(precio_web=price, nombre_web=name, sku_web=item["sku"], fuente=response.url)
            return result

        direct = FICHAS.get(item["sku"], item["url"])
        if direct and official_url_safe(direct):
            try:
                if official_url(direct).rstrip("/") != ROOT:
                    return ficha(direct)
            except (requests.RequestException, ValueError) as exc:
                errors.append(str(exc))
        try:
            search = get(ROOT + "/catalogsearch/result/", q=item["sku"])
            soup = BeautifulSoup(search.content, "html.parser")
            links = dict.fromkeys(a.get("href") for a in soup.select("a.product-item-link[href]"))
            for link in links:
                try:
                    return ficha(link)
                except (requests.RequestException, ValueError) as exc:
                    errors.append(str(exc))
        except (requests.RequestException, ValueError) as exc:
            errors.append(str(exc))
    result["error"] = "No se pudo verificar un precio por SKU exacto. " + "; ".join(dict.fromkeys(errors))
    return result


def official_url_safe(value):
    try:
        official_url(value)
        return True
    except ValueError:
        return False


def read_items(path):
    wb = load_workbook(path)
    try:
        ws = wb["Productos"]
        headers = {cell.value: cell.column for cell in ws[1]}
        for name in ("SKU", "Producto", "Precio", "URL"):
            if name not in headers:
                raise ValueError(f"Falta la columna {name}")
        items = []
        for row in range(2, ws.max_row + 1):
            def value(name):
                return ws.cell(row, headers[name]).value if name in headers else None
            if value("SKU") is None or str(value("SKU")).strip() == "":
                continue
            if str(value("Tipo") or "").strip().lower() == "personalizado":
                continue
            items.append(dict(fila=row, sku=sku_text(value("SKU")), producto=value("Producto"),
                              precio_anterior=value("Precio"), url=value("URL")))
        if not items:
            raise ValueError("El Excel no contiene productos con SKU")
        return items, headers["Precio"]
    finally:
        wb.close()


def write_reports(out, results, status):
    (out / "consulta.json").write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding="utf-8")
    fields = ["fila", "sku", "producto", "precio_anterior", "precio_web", "consultado", "fuente", "error"]
    with (out / "precios_verificados.csv").open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fields, extrasaction="ignore", delimiter=";")
        writer.writeheader()
        writer.writerows(results)
    verified = [r for r in results if "precio_web" in r]
    changes = [r for r in verified if r["precio_web"] != r["precio_anterior"]]
    pending = [r for r in results if "error" in r]
    lines = ["# Revisión de precios", "", f"Estado: {status}", "",
             f"Consultados: {len(results)}. Verificados: {len(verified)}. "
             f"Diferencias: {len(changes)}. Pendientes: {len(pending)}.", "",
             "Precios finales de la tienda online, verificados por SKU exacto.", "",
             "| SKU | Producto | Precio previo | Precio web |", "| --- | --- | ---: | ---: |"]
    for r in changes:
        name = str(r["producto"]).replace("|", "/").replace("\n", " ")
        lines.append(f"| {r['sku']} | {name} | {r['precio_anterior']} | {r['precio_web']} |")
    if pending:
        lines += ["", "## Pendientes (conservan su precio)", ""]
        lines += [f"- SKU {r['sku']}: {r['producto']}. {r['error']}" for r in pending]
    (out / "resumen.md").write_text("\n".join(lines) + "\n", encoding="utf-8")


def stage_workbook(source, target, results, price_column):
    wb = load_workbook(source)
    ws = wb["Productos"]
    changes = {r["fila"]: r["precio_web"] for r in results
               if "precio_web" in r and r["precio_anterior"] != r["precio_web"]}
    for row, price in changes.items():
        ws.cell(row, price_column).value = price
    wb.save(target)
    wb.close()
    before, after = load_workbook(source), load_workbook(target)
    try:
        if before.sheetnames != after.sheetnames:
            raise ValueError("Cambió la estructura del Excel")
        for sa, sb in zip(before, after):
            if (sa.max_row, sa.max_column) != (sb.max_row, sb.max_column):
                raise ValueError("Cambió el tamaño del Excel")
            for ra, rb in zip(sa, sb):
                for ca, cb in zip(ra, rb):
                    expected = changes.get(ca.row, ca.value) if sa.title == "Productos" and ca.column == price_column else ca.value
                    if cb.value != expected or ca._style != cb._style or ca.hyperlink != cb.hyperlink:
                        raise ValueError(f"Cambio inesperado en {sa.title}!{ca.coordinate}")
    finally:
        before.close()
        after.close()


def stage_pdf(excel, pdf, print_version=False, flor=False):
    import generar_catalogo as catalogo
    original = catalogo.EXCEL
    try:
        catalogo.EXCEL = excel
        catalogo.generate(output=pdf, print_version=print_version, flor=flor)
        products = catalogo.load_products()
        batches = catalogo.product_batches(products, 6 if catalogo.COLUMNAS == 2 else 3)
        reader = PdfReader(pdf)
        offset = int(catalogo.INCLUIR_PORTADA)
        if len(reader.pages) != len(batches) + offset:
            raise ValueError("Cantidad inesperada de páginas en el PDF")
        for index, batch in enumerate(batches):
            text = reader.pages[index + offset].extract_text()
            contact = catalogo.CONTACTO_FLOR if flor else catalogo.CONTACTO_PALACIO
            other = catalogo.CONTACTO_PALACIO if flor else catalogo.CONTACTO_FLOR
            if contact[1] not in text or other[1] in text:
                raise ValueError("Contacto incorrecto en el PDF")
            links = [a.get_object().get("/A", {}).get("/URI", "")
                     for a in reader.pages[index + offset].get("/Annots", [])]
            whatsapp_links = [url for url in links if url.startswith("https://wa.me/")]
            if not whatsapp_links or any(not url.startswith(f"https://wa.me/{contact[0]}?") for url in whatsapp_links):
                raise ValueError("Destino de WhatsApp incorrecto en el PDF")
            if print_version:
                if len(links) != 2 or len(whatsapp_links) != 2:
                    raise ValueError("La versión para imprimir debe contener solo los dos enlaces de WhatsApp")
                expected_qrs = sum(not product["custom"] and bool(catalogo.product_qr_url(product))
                                   for product in batch)
                if text.count("Ver producto en la web") != expected_qrs:
                    raise ValueError("Cantidad inesperada de QR en la página")
            for product in batch:
                expected = product["name"] if product["custom"] or print_version else catalogo.money(product["price"])
                if " ".join(expected.split()) not in " ".join(text.split()):
                    raise ValueError(f"Falta en el PDF: {expected}")
    finally:
        catalogo.EXCEL = original


def run(base=BASE, solo_consultar=False):
    excel = base / "catalogo_productos.xlsx"
    digest = hashlib.sha256(excel.read_bytes()).digest()
    items, price_column = read_items(excel)
    stamp = datetime.now().strftime("%Y-%m-%d_%H%M%S_%f")
    out = base / "salida" / ("precios_web_" + stamp)
    out.mkdir(parents=True)
    results = []
    with ThreadPoolExecutor(max_workers=4) as pool:
        futures = [pool.submit(consultar, item, out, stamp) for item in items]
        for future in as_completed(futures):
            results.append(future.result())
            print(f"\rConsultados {len(results)}/{len(items)}", end="", flush=True)
    print()
    results.sort(key=lambda r: r["fila"])
    write_reports(out, results, "Consulta terminada; todavía sin aplicar cambios")
    verified = sum("precio_web" in r for r in results)
    if solo_consultar or verified == 0:
        status = "Solo consulta; Excel y PDF sin modificar" if solo_consultar else "Sin precios verificables; Excel y PDF sin modificar"
        write_reports(out, results, status)
        print(f"{status}. Informe: {out / 'resumen.md'}")
        return 0 if verified == len(items) else 2
    backup = out / "catalogo_productos_antes_actualizacion.xlsx"
    from generar_catalogo import VARIANTES
    staged_excel = out / "catalogo_productos_actualizado.xlsx"
    pdfs = [(base / "salida" / name, out / name, print_version, flor)
            for name, print_version, flor in VARIANTES]
    try:
        if hashlib.sha256(excel.read_bytes()).digest() != digest:
            raise ValueError("El Excel fue editado durante la consulta; volver a ejecutar")
        shutil.copy2(excel, backup)
        for pdf, staged_pdf, print_version, flor in pdfs:
            if pdf.exists():
                shutil.copy2(pdf, out / (pdf.stem + "_antes_actualizacion.pdf"))
        stage_workbook(backup, staged_excel, results, price_column)
        for pdf, staged_pdf, print_version, flor in pdfs:
            stage_pdf(staged_excel, staged_pdf, print_version=print_version, flor=flor)
        if hashlib.sha256(excel.read_bytes()).digest() != digest:
            raise ValueError("El Excel fue editado durante la generación; volver a ejecutar")
        # Publicar después de validar el Excel y los cuatro PDF.
        published = []
        os.replace(staged_excel, excel)
        try:
            for pdf, staged_pdf, print_version, flor in pdfs:
                os.replace(staged_pdf, pdf)
                published.append(pdf)
        except OSError:
            shutil.copy2(backup, excel)
            for pdf in published:
                previous = out / (pdf.stem + "_antes_actualizacion.pdf")
                if previous.exists():
                    shutil.copy2(previous, pdf)
                else:
                    pdf.unlink()
            raise
        (base / "salida/ultima_actualizacion_precios.txt").write_text(out.name + "\n", encoding="utf-8")
    except Exception as exc:
        write_reports(out, results, f"ERROR: {exc}. Revisar los respaldos de esta carpeta")
        raise
    changes = sum("precio_web" in r and r["precio_web"] != r["precio_anterior"] for r in results)
    status = f"Excel y los cuatro PDF actualizados. {changes} precios cambiados; {len(items)-verified} pendientes"
    write_reports(out, results, status)
    print(f"{status}.\nInforme: {out / 'resumen.md'}")
    return 0 if verified == len(items) else 2


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--solo-consultar", action="store_true", help="Guardar informe sin cambiar el Excel ni generar el PDF")
    args = parser.parse_args()
    lock = BASE / "salida/.actualizacion_precios.lock"
    lock.parent.mkdir(exist_ok=True)
    try:
        with lock.open("x", encoding="utf-8") as f:
            f.write(f"PID {os.getpid()} - {datetime.now().isoformat()}\n")
    except FileExistsError:
        print("Ya hay una actualización en curso. Ver ACTUALIZAR_PRECIOS.md si una ejecución anterior se interrumpió.")
        return 1
    try:
        return run(solo_consultar=args.solo_consultar)
    except Exception as exc:
        print(f"ERROR: {exc}")
        return 1
    finally:
        lock.unlink()


if __name__ == "__main__":
    sys.exit(main())
