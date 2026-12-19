"""Consulta precios oficiales por SKU y guarda evidencia sin modificar el Excel."""
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from pathlib import Path
import json
import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook

BASE = Path(__file__).resolve().parents[2]
OUT = BASE / 'salida' / 'precios_web_2026-11-16_121635'
ROOT = 'https://www.elpalaciodelalimpieza.com.ar'


def get(url):
    response = requests.get(url, params={'revision_precios': '20261116121635'},
                            headers={'User-Agent': 'Mozilla/5.0'}, timeout=45)
    response.raise_for_status()
    return BeautifulSoup(response.content, 'html.parser'), response.url


def consultar(item):
    result = dict(item, consultado=datetime.now().isoformat(timespec='seconds'))
    try:
        excepciones = {'5400': '/p-allen-sh-930-rosa-mosqueta',
                       '3807': '/p-allen-sh-960-guarana'}
        url = ROOT + excepciones[item['sku']] if item['sku'] in excepciones else item['url']
        if url.rstrip('/') == ROOT:
            soup, _ = get(ROOT + '/catalogsearch/result/?q=' + item['sku'])
            links = list(dict.fromkeys(a['href'] for a in soup.select('a.product-item-link')))
        else:
            links = [url]
        for link in links:
            soup, final_url = get(link)
            main = soup.select_one('.product-info-main')
            sku = main.select_one('[itemprop="sku"]') if main else None
            if not sku or sku.get_text(strip=True) != item['sku']:
                continue
            price = main.select_one('[data-price-type="finalPrice"][data-price-amount]')
            old = main.select_one('[data-price-type="oldPrice"][data-price-amount]')
            if price is None:
                raise ValueError('Ficha sin precio final')
            result.update(precio_web=float(price['data-price-amount']),
                          precio_regular=float(old['data-price-amount']) if old else None,
                          nombre_web=main.select_one('h1').get_text(' ', strip=True),
                          sku_web=sku.get_text(strip=True), fuente=final_url)
            (OUT / (item['sku'] + '.html')).write_text(str(main), encoding='utf-8')
            return result
        result['error'] = 'No se encontro ficha con SKU exacto'
    except Exception as exc:
        result['error'] = str(exc)
    return result


if __name__ == '__main__':
    OUT.mkdir(parents=True, exist_ok=True)
    wb = load_workbook(BASE / 'catalogo_productos.xlsx')
    ws = wb['Productos']
    items = [dict(fila=i, sku=str(row[0]), producto=row[1], precio_anterior=row[3], url=row[8])
             for i, row in enumerate(ws.values, 1) if i > 1 and row[0] is not None]
    with ThreadPoolExecutor(max_workers=5) as pool:
        results = list(pool.map(consultar, items))
    (OUT / 'consulta.json').write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding='utf-8')
    print(json.dumps({'consultados': len(results), 'verificados': sum('precio_web' in r for r in results),
                      'cambios': [r for r in results if 'precio_web' in r and r['precio_web'] != r['precio_anterior']],
                      'pendientes': [r for r in results if 'error' in r]}, ensure_ascii=True, indent=2))
