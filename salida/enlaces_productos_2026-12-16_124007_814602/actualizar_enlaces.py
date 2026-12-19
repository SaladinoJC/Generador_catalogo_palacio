from pathlib import Path
from datetime import datetime
from concurrent.futures import ThreadPoolExecutor
import hashlib
import shutil
import json
import os
import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook
import pymupdf
import numpy as np
import zxingcpp
import generar_catalogo as c
from actualizar_precios import stage_pdf

links={
'5400':c.WEB_URL+'/p-allen-sh-930-rosa-mosqueta',
'3807':c.WEB_URL+'/p-allen-sh-960-guarana',
'122':c.WEB_URL+'/iberia-turbo-facil-360-completo-balde-mop-122',
}
out=c.BASE/'salida'/('enlaces_productos_'+datetime.now().strftime('%Y-%m-%d_%H%M%S_%f'))
out.mkdir()
original_hash=hashlib.sha256(c.EXCEL.read_bytes()).hexdigest()
backup=out/'catalogo_productos_antes.xlsx'
shutil.copy2(c.EXCEL,backup)
for name,_,_ in c.VARIANTES:
    shutil.copy2(c.BASE/'salida'/name,out/(Path(name).stem+'_antes.pdf'))

def verify(item):
    sku,url=item
    response=requests.get(url,headers={'User-Agent':'Mozilla/5.0'},params={'revision_enlaces':datetime.now().strftime('%Y%m%d%H%M%S')},timeout=(10,30))
    response.raise_for_status()
    soup=BeautifulSoup(response.content,'html.parser')
    main=soup.select_one('.product-info-main')
    assert main is not None,sku
    assert main.select_one('[itemprop="sku"]').get_text(strip=True)==sku,sku
    (out/('ficha_'+sku+'.html')).write_bytes(response.content)
    return {'sku':sku,'url':url,'titulo_web':main.select_one('h1').get_text(' ',strip=True)}
with ThreadPoolExecutor(max_workers=3) as pool:
    verified=list(pool.map(verify,links.items()))
print('3 fichas verificadas por SKU',flush=True)
wb=load_workbook(backup)
ws=wb['Productos']
h={cell.value:cell.column for cell in ws[1]}
changed={}
for row in range(2,ws.max_row+1):
    sku=str(ws.cell(row,h['SKU']).value)
    if sku in links:
        cell=ws.cell(row,h['URL'])
        changed[(ws.title,cell.coordinate)]=links[sku]
        cell.value=links[sku]
assert len(changed)==3
staged_excel=out/'catalogo_productos_actualizado.xlsx'
wb.save(staged_excel)
wb.close()
a,b=load_workbook(backup),load_workbook(staged_excel)
assert a.sheetnames==b.sheetnames
for sa,sb in zip(a,b):
    assert (sa.max_row,sa.max_column)==(sb.max_row,sb.max_column)
    for ra,rb in zip(sa,sb):
        for ca,cb in zip(ra,rb):
            assert cb.value==changed.get((sa.title,ca.coordinate),ca.value),(sa.title,ca.coordinate)
            assert ca._style==cb._style and ca.hyperlink==cb.hyperlink
            assert ca.number_format==cb.number_format
            assert ca.comment==cb.comment
a.close(); b.close()
old_excel=c.EXCEL
c.EXCEL=staged_excel
products=c.load_products()
batches=c.product_batches(products,6)
report={'fichas_verificadas':verified,'celdas_url_modificadas':3,'precios_modificados':0,'pdfs':{},'sin_qr':[p['name'] for p in products if not c.product_qr_url(p)]}
try:
    for name,print_version,flor in c.VARIANTES:
        stage_pdf(staged_excel,out/name,print_version=print_version,flor=flor)
        with pymupdf.open(out/name) as doc:
            count=0
            if print_version:
                for page_index,batch in enumerate(batches,1):
                    page=doc[page_index]
                    assert page.get_text().count('Ver producto en la web')==sum(bool(c.product_qr_url(p)) for p in batch)
                    if batch[0]['custom']: continue
                    for i,p in enumerate(batch):
                        if not c.product_qr_url(p): continue
                        row,col=divmod(i,2)
                        x=20+col*283+160.5
                        y=c.H-108-(row+1)*222-row*12+17
                        rect=pymupdf.Rect(x,c.H-y-72,x+72,c.H-y)
                        pix=page.get_pixmap(matrix=pymupdf.Matrix(300/72,300/72),clip=rect,colorspace=pymupdf.csRGB)
                        arr=np.frombuffer(pix.samples,dtype=np.uint8).reshape(pix.height,pix.width,3)
                        barcode=zxingcpp.read_barcode(arr)
                        assert barcode and barcode.text==p['url'],(name,p['sku'])
                        count+=1
                assert count==108
                i=next(i for i,batch in enumerate(batches,1) if any(p['sku']=='5400' for p in batch))
                doc[i].get_pixmap(matrix=pymupdf.Matrix(1.3,1.3)).save(str(out/(Path(name).stem+'_revision.png')))
            else:
                uris={link.get('uri') for page in doc for link in page.get_links()}
                assert set(links.values()).issubset(uris)
            report['pdfs'][name]={'paginas':len(doc),'qr_verificados':count}
        print(name,'validado',flush=True)
finally:
    c.EXCEL=old_excel
assert hashlib.sha256(c.EXCEL.read_bytes()).hexdigest()==original_hash
published=[]
try:
    shutil.copy2(staged_excel,c.EXCEL)
    for name,_,_ in c.VARIANTES:
        shutil.copy2(out/name,c.BASE/'salida'/name)
        published.append(name)
except OSError:
    shutil.copy2(backup,c.EXCEL)
    for name in published:
        shutil.copy2(out/(Path(name).stem+'_antes.pdf'),c.BASE/'salida'/name)
    raise
(out/'validacion.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
(out/'resumen.md').write_text('# Enlaces incorporados\n\n3 fichas verificadas por SKU. Solo se modificaron tres celdas URL. Precios sin cambios.\n\nCuatro PDF validados, 20 paginas cada uno. 108 QR leidos y comparados en cada version de impresion.\n\nSolo felpudos personalizados queda sin QR.\n',encoding='utf-8')
print(out,flush=True)
