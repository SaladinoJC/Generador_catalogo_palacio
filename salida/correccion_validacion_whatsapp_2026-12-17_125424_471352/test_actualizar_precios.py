"""Pruebas aisladas de identidad, pendientes y recuperación."""
import contextlib
import io
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch

from openpyxl import Workbook, load_workbook
import actualizar_precios as precios


def ficha(sku, amount):
    return (f'<div class="product-info-main"><h1>Producto</h1>'
            f'<span itemprop="sku">{sku}</span>'
            f'<span data-price-type="finalPrice" data-price-amount="{amount}"></span></div>')


class ActualizacionTests(unittest.TestCase):
    def workbook(self, base):
        wb = Workbook()
        ws = wb.active
        ws.title = "Productos"
        ws.append(["Producto", "SKU", "URL", "Tipo", "Precio", "Oferta"])
        ws.append(["Producto", 12, "/producto", None, 100, "SI"])
        ws.cell(2, 1).hyperlink = precios.ROOT
        ws.append(["Personalizado", None, None, "Personalizado", "A cotizar", None])
        wb.save(base / "catalogo_productos.xlsx")
        wb.close()
        (base / "salida").mkdir()
        (base / "salida/catalogo.pdf").write_bytes(b"pdf anterior")

    def result(self, item, out, stamp):
        return dict(item, precio_web=200, sku_web=item["sku"], fuente=precios.ROOT)

    def test_rechaza_otro_sku_y_precios_no_validos(self):
        with self.assertRaises(ValueError):
            precios.product_price(ficha("123", "100"), "12")
        for amount in ("0", "-1", "NaN", "Infinity", "no disponible"):
            with self.subTest(amount=amount), self.assertRaises(ValueError):
                precios.product_price(ficha("12", amount), "12")
        self.assertEqual(precios.product_price(ficha("12", "1250.50"), "12")[0], 1250.5)

    def test_enlace_erroneo_busca_y_acepta_solo_sku_exacto(self):
        with tempfile.TemporaryDirectory() as tmp, patch.object(precios.requests, "Session") as session:
            client = session.return_value.__enter__.return_value
            client.get.side_effect = [
                Mock(content=ficha("999", "1").encode(), url=precios.ROOT + "/viejo"),
                Mock(content=b'<a class="product-item-link" href="/correcto">Producto</a>', url=precios.ROOT + "/catalogsearch/result/"),
                Mock(content=ficha("12", "200").encode(), url=precios.ROOT + "/correcto"),
            ]
            item = dict(fila=2, sku="12", producto="Producto", precio_anterior=100, url="/viejo")
            result = precios.consultar(item, Path(tmp), "test")
            self.assertEqual(result["sku_web"], "12")
            self.assertEqual(result["precio_web"], 200)
            self.assertEqual(client.get.call_count, 3)
            self.assertTrue((Path(tmp) / "fila_2.html").exists())

    def test_precio_por_encabezado_preserva_personalizado_y_enlaces(self):
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            self.workbook(base)
            items, column = precios.read_items(base / "catalogo_productos.xlsx")
            self.assertEqual(len(items), 1)
            self.assertEqual(column, 5)
            target = base / "nuevo.xlsx"
            precios.stage_workbook(base / "catalogo_productos.xlsx", target,
                                   [self.result(items[0], None, None)], column)
            wb = load_workbook(target)
            self.assertEqual(wb.active.cell(2, 5).value, 200)
            self.assertEqual(wb.active.cell(2, 6).value, "SI")
            self.assertEqual(wb.active.cell(3, 5).value, "A cotizar")
            self.assertEqual(wb.active.cell(2, 1).hyperlink.target, precios.ROOT)
            wb.close()

    def test_consulta_y_fallo_total_conservan_archivos(self):
        for mode in ("consulta", "pendiente"):
            with self.subTest(mode=mode), tempfile.TemporaryDirectory() as tmp:
                base = Path(tmp)
                self.workbook(base)
                original = (base / "catalogo_productos.xlsx").read_bytes()
                def pending(item, out, stamp):
                    return dict(item, error="SKU sin ficha")
                with patch.object(precios, "consultar", side_effect=self.result if mode == "consulta" else pending), contextlib.redirect_stdout(io.StringIO()):
                    result = precios.run(base, solo_consultar=mode == "consulta")
                self.assertEqual(result, 0 if mode == "consulta" else 2)
                self.assertEqual((base / "catalogo_productos.xlsx").read_bytes(), original)
                self.assertEqual((base / "salida/catalogo.pdf").read_bytes(), b"pdf anterior")
                self.assertFalse((base / "salida/ultima_actualizacion_precios.txt").exists())

    def test_actualizacion_parcial_conserva_precio_pendiente(self):
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            self.workbook(base)
            wb = load_workbook(base / "catalogo_productos.xlsx")
            wb.active.append(["Sin ficha", 13, "/sin-ficha", None, 300, None])
            wb.save(base / "catalogo_productos.xlsx")
            wb.close()
            def mixed(item, out, stamp):
                return self.result(item, out, stamp) if item["sku"] == "12" else dict(item, error="Sin ficha")
            def staged(excel, pdf, **kwargs):
                pdf.write_bytes(b"nuevo pdf")
            with patch.object(precios, "consultar", side_effect=mixed), patch.object(precios, "stage_pdf", side_effect=staged), contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(precios.run(base), 2)
            wb = load_workbook(base / "catalogo_productos.xlsx")
            self.assertEqual(wb.active.cell(2, 5).value, 200)
            self.assertEqual(wb.active.cell(4, 5).value, 300)
            wb.close()
            self.assertTrue((base / "salida/ultima_actualizacion_precios.txt").exists())
            for name in ("catalogo.pdf", "catalogo_impresion.pdf", "catalogo_flor.pdf", "catalogo_impresion_flor.pdf"):
                self.assertEqual((base / "salida" / name).read_bytes(), b"nuevo pdf")

    def test_pdf_bloqueado_restaura_excel(self):
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            self.workbook(base)
            original = (base / "catalogo_productos.xlsx").read_bytes()
            replace = precios.os.replace
            def publish(source, destination):
                if Path(destination).name == "catalogo_impresion_flor.pdf":
                    raise PermissionError("PDF abierto")
                replace(source, destination)
            def staged(excel, pdf, **kwargs):
                pdf.write_bytes(b"nuevo pdf")
            with patch.object(precios, "consultar", side_effect=self.result), patch.object(precios, "stage_pdf", side_effect=staged), patch.object(precios.os, "replace", side_effect=publish), contextlib.redirect_stdout(io.StringIO()):
                with self.assertRaises(PermissionError):
                    precios.run(base)
            self.assertEqual((base / "catalogo_productos.xlsx").read_bytes(), original)
            self.assertEqual((base / "salida/catalogo.pdf").read_bytes(), b"pdf anterior")
            self.assertFalse((base / "salida/catalogo_flor.pdf").exists())
            self.assertFalse((base / "salida/catalogo_impresion.pdf").exists())
            self.assertFalse((base / "salida/ultima_actualizacion_precios.txt").exists())


if __name__ == "__main__":
    unittest.main()
