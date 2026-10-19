# Actualización del catálogo — 16/10/2026

Se aplicó `PRODUCTOS CATALOGO NUEVO 2.xlsx`: 108 artículos en el orden indicado
y la página de felpudos personalizados en la posición 109. Por indicación del
cliente, el SKU 4177 del listado representa esa página y no se publica aparte.

Se incorporaron nueve artículos con precios, fotos y enlaces de sus fichas oficiales:

| SKU | Producto | Precio |
| --- | --- | ---: |
| 3914 | Zelnova Desodorante Potenciado Cherry 5L | $12.500 |
| 2911 | Zelnova Cera Autobrillante Negra 5L | $24.000 |
| 1159 | NewClean Shampoo para Manos 5L | $12.000 |
| 3039 | Zelnova Curador Incoloro 5L | $29.000 |
| 3123 | Zelnova Curador Negro 5L | $35.000 |
| 5207 | NewClean Limpiador Cremoso 5L | $15.000 |
| 1261 | Royco Lampazo Barredor de Algodón 100 cm | $36.000 |
| 2587 | Busgran Cono Vial Naranja | $18.000 |
| 3158 | Make Carro Mini 20L con Prensa | $100.000 |

Se retiraron el secador Fiorentina 100204 y el felpudo Welcome 100191. Se
conservaron los datos y precios de los demás productos, incluido WindoMatic
122 a $52.000 y el secavidrios 10999 a $9.500. También se conservaron las
condiciones y la foto de los felpudos personalizados.

Las fichas nuevas no publican una descripción textual; los textos del catálogo
se redactaron a partir de sus nombres y fotos. El cono 2587 figura con el sufijo
«disc.» en el listado y la ficha oficial; al consultarlo la web mostraba «En stock».

Fuentes: [mapa oficial de productos](https://www.elpalaciodelalimpieza.com.ar/sitemap.xml)
y las nueve fichas detalladas en `fuentes_web.json`, con sus SKU, precios y fotos.
`productos_actualizados.json` registra el orden completo de los artículos.

Se regeneraron `salida/catalogo.pdf` y `salida/catalogo_impresion.pdf`, ambos de
20 páginas. Se comprobaron el orden, las fotos, los enlaces de producto y la
ausencia de enlaces y precios en la versión para imprimir. Las pruebas
existentes se actualizaron al listado nuevo y pasan con `python -m unittest -v`.

Las copias anteriores del Excel y de ambos PDF se conservan en esta carpeta.
