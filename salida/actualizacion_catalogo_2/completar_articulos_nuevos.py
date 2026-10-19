"""Completa los textos de los nueve artículos incorporados en el segundo listado."""
from pathlib import Path
import json

from openpyxl import load_workbook


BASE = Path(__file__).resolve().parents[2]
CARPETA = Path(__file__).resolve().parent
TEXTOS = {
    "3914": ("Zelnova Desodorante Potenciado Cherry 5L", "Limpiador líquido desinfectante potenciado, fragancia cherry.", "5 litros", "Cherry"),
    "2911": ("Zelnova Cera Autobrillante Negra 5L", "Cera autobrillante negra para el cuidado de pisos.", "5 litros", None),
    "1159": ("NewClean Shampoo para Manos 5L", "Shampoo para la limpieza de manos, en bidón de 5 litros.", "5 litros", None),
    "3039": ("Zelnova Curador Incoloro 5L", "Curador incoloro para pisos, en bidón de 5 litros.", "5 litros", None),
    "3123": ("Zelnova Curador Negro 5L", "Curador negro para pisos, en bidón de 5 litros.", "5 litros", None),
    "5207": ("NewClean Limpiador Cremoso 5L", "Limpiador de consistencia cremosa, en bidón de 5 litros.", "5 litros", None),
    "1261": ("Royco Lampazo Barredor de Algodón 100 cm", "Lampazo barredor profesional de algodón completo, marca Royco.", "100 x 15 cm", None),
    "2587": ("Busgran Cono Vial Naranja", "Cono de señalización vial naranja con franjas blancas y base negra.", "Unidad", None),
    "3158": ("Make Carro Mini 20L con Prensa", "Carro de limpieza compacto con balde de 20 litros y prensa escurridora.", "20 litros + prensa", None),
}


def completar():
    wb = load_workbook(BASE / "catalogo_productos.xlsx")
    ws = wb["Productos"]
    headers = {c.value: c.column for c in ws[1]}
    for row in range(2, ws.max_row + 1):
        sku = str(ws.cell(row, headers["SKU"]).value)
        if sku in TEXTOS:
            for field, value in zip(("Producto", "Descripción", "Presentación", "Fragancias"), TEXTOS[sku]):
                ws.cell(row, headers[field]).value = value
    wb.save(BASE / "catalogo_productos.xlsx")
    wb.close()

    path = CARPETA / "fuentes_web.json"
    data = json.loads(path.read_text(encoding="utf-8"))
    data["reemplazo_personalizado"] = "4177 representado por la página personalizada, según indicación del cliente"
    data["precios_existentes"] = "Conservados, incluido WindoMatic (122) a $52.000 y secavidrios (10999) a $9.500."
    for source in data["fuentes"]:
        source["descripcion"] = "Redactada a partir del nombre y la foto oficiales; la ficha no publica descripción textual."
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")

    path = CARPETA / "productos_actualizados.json"
    data = json.loads(path.read_text(encoding="utf-8"))
    for product in data:
        if product["sku"] in TEXTOS:
            product["producto"] = TEXTOS[product["sku"]][0]
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


if __name__ == "__main__":
    completar()
