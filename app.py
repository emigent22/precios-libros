import json
import os
import re
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta, timezone
from urllib.parse import urljoin, urlparse

import openpyxl
import requests
from bs4 import BeautifulSoup
from flask import Flask, jsonify, render_template

app = Flask(__name__)

HEADERS = {"User-Agent": "Mozilla/5.0 (Linux; Android 13) Chrome/120 Mobile Safari/537.36",
           "Accept-Language": "es-AR,es;q=0.9"}

# DIRECCIONES DE BUSQUEDA de cada sitio.
# {isbn} se reemplaza por los 13 numeros.
BUSQUEDAS = {
    "Casassa y Lorenzo": "https://www.casassaylorenzo.com/resultados.aspx?c={isbn}&por=pal",
    "Cúspide": "https://cuspide.com/?s={isbn}&post_type=product",
    "Yenny / El Ateneo": "https://www.yenny-elateneo.com/search/?q={isbn}",
    "Buscalibre": "https://www.buscalibre.com.ar/libros/search/?q={isbn}",
}


# Editorial Artemisa no encuentra por ISBN: se busca por su codigo interno.
# codigos.json relaciona cada ISBN con uno o mas codigos.
with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "codigos.json"), encoding="utf-8") as f:
    CODIGOS = json.load(f)
ARTEMISA_API = "https://pdv.editorialartemisasa.com.ar/api/store/StoreProducts/products"
ARTEMISA_TIENDA = "https://editorialartemisasa.com.ar/store"


def numero(valor):
    """Convierte 41999.00, '41999.00' o '$ 41.999,00' en 41999.0"""
    t = re.sub(r"[^\d,.]", "", str(valor))
    if "," in t:
        t = t.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"\d{1,3}(\.\d{3})+", t):
        t = t.replace(".", "")
    try:
        n = float(t)
    except ValueError:
        return None
    return n if n > 0 else None


def bajar(url):
    r = requests.get(url, headers=HEADERS, timeout=12)
    if r.status_code != 404:
        r.raise_for_status()
    return r.text


def ofertas_de(nodo):
    """Recorre los datos estructurados buscando 'offers'."""
    if isinstance(nodo, list):
        for x in nodo:
            yield from ofertas_de(x)
    elif isinstance(nodo, dict):
        o = nodo.get("offers")
        if o:
            yield from (o if isinstance(o, list) else [o])
        for x in nodo.get("@graph", []):
            yield from ofertas_de(x)


def leer_producto(html):
    """Devuelve (precio, hay_stock) de la pagina de UN libro."""
    soup = BeautifulSoup(html, "html.parser")
    agotado = "no está disponible actualmente" in html.lower()
    for tag in soup.find_all("script", type="application/ld+json"):
        try:
            data = json.loads(tag.string or "")
        except ValueError:
            continue
        for o in ofertas_de(data):
            spec = o.get("priceSpecification") or {}
            if isinstance(spec, list):
                spec = spec[0] if spec else {}
            precio = numero(o.get("price") or o.get("lowPrice") or spec.get("price"))
            if precio:
                return precio, not agotado and "OutOfStock" not in str(o.get("availability"))
    meta = soup.find("meta", property="product:price:amount")
    if meta:
        return numero(meta.get("content")), not agotado
    casassa = re.search(r"\$AR(?:\s|&nbsp;|<[^>]+>)*([\d.]+,\d{2})", html)
    if casassa:
        return numero(casassa.group(1)), not agotado
    return None, not agotado


def buscar_generico(plantilla, isbn):
    """Busca el ISBN. Solo acepta paginas donde figure ese mismo ISBN."""
    url = plantilla.format(isbn=isbn)
    html = bajar(url)
    soup = BeautifulSoup(html, "html.parser")
    dominio = urlparse(url).netloc
    links = []
    for a in soup.find_all("a", href=True):
        destino = urljoin(url, a["href"])
        ruta = urlparse(destino).path.lower()
        es_libro = any(p in ruta for p in ("/producto", "/productos/", "/libro", "/papel/")) or isbn in ruta
        if urlparse(destino).netloc == dominio and es_libro and destino not in links:
            links.append(destino)
    # Primero la propia pagina (si la busqueda va directo al libro), despues los resultados
    precio, stock = leer_producto(html)
    if isbn in html and precio and len(links) == 0:
        return precio, stock, url
    links.sort(key=lambda x: isbn not in x)
    for link in links[:4]:
        pagina = bajar(link)
        if isbn in pagina:
            precio, stock = leer_producto(pagina)
            return precio, stock, link
    if isbn in html and precio:
        return precio, stock, url
    return None, False, url


# Se pide la version de computadora de Buscalibre, que es la que se uso para probar la lectura
HEADERS_BUSCALIBRE = {**HEADERS, "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                      "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120 Safari/537.36"}


def precio_nuevo_buscalibre(html):
    """Devuelve (precio, hay_stock) SOLO de las ofertas de libro nuevo."""
    soup = BeautifulSoup(html, "html.parser")
    precios, agotado = [], False
    # Primero el precio visible: <strong class="precio"> del bloque "Libro Nuevo"
    for titulo in soup.find_all("strong", class_="tituloProducto"):
        if "Libro Nuevo" in titulo.get_text():
            etiqueta = titulo.parent.find("strong", class_="precio")
            precio = numero(etiqueta.get_text()) if etiqueta else None
            if precio:
                return precio, True
    # Si no esta, los datos estructurados de la pagina
    for tag in soup.find_all("script", type="application/ld+json"):
        try:
            data = json.loads(tag.string or "", strict=False)
        except ValueError:
            continue
        for o in ofertas_de(data):
            if not str(o.get("itemCondition", "")).endswith("NewCondition"):
                continue
            precio = numero(o.get("price"))
            if precio and "OutOfStock" in str(o.get("availability")):
                agotado = True
            elif precio:
                precios.append(precio)
    if precios:
        return min(precios), True
    return None, not agotado


def buscar_buscalibre(isbn):
    """Solo acepta la ficha cuya direccion tiene el ISBN: .../libro-nombre/ISBN/p/numero"""
    url = BUSQUEDAS["Buscalibre"].format(isbn=isbn)
    r = requests.get(url, headers=HEADERS_BUSCALIBRE, timeout=12)
    r.raise_for_status()
    ficha, html = r.url, r.text
    if f"/{isbn}/p/" not in ficha:
        soup = BeautifulSoup(html, "html.parser")
        links = [urljoin(r.url, a["href"]) for a in soup.find_all("a", href=True)]
        ficha = next((x for x in links if f"/{isbn}/p/" in x
                      and urlparse(x).netloc == "www.buscalibre.com.ar"), None)
        if not ficha:
            m = re.search(rf"/libro-[a-z0-9-]+/{isbn}/p/\d+", html.replace("\\/", "/"))
            ficha = urljoin("https://www.buscalibre.com.ar", m[0]) if m else None
        if not ficha:
            return None, False, url
        r = requests.get(ficha, headers=HEADERS_BUSCALIBRE, timeout=12)
        r.raise_for_status()
        html = r.text
    precio, stock = precio_nuevo_buscalibre(html)
    return precio, stock, ficha


def buscar_sbs(isbn):
    """SBS usa la plataforma VTEX, que suele tener un buscador que devuelve datos."""
    base = "https://www.sbs.com.ar/api/catalog_system/pub/products/search"
    for termino in (isbn, isbn[3:]):
        r = requests.get(base, params={"ft": termino}, headers=HEADERS, timeout=12)
        r.raise_for_status()
        for prod in r.json():
            texto = json.dumps(prod)
            if isbn in texto or isbn[3:] in texto:
                oferta = prod["items"][0]["sellers"][0]["commertialOffer"]
                stock = oferta.get("AvailableQuantity", 0) > 0
                return numero(oferta.get("Price")), stock, prod.get("link")
    return None, False, None


def consultar(nombre, isbn):
    directo = BUSQUEDAS.get(nombre, "").format(isbn=isbn) or None
    res = {"sitio": nombre, "precio": None, "url": directo}
    try:
        if nombre == "SBS":
            precio, stock, url = buscar_sbs(isbn)
        elif nombre == "Buscalibre":
            precio, stock, url = buscar_buscalibre(isbn)
        else:
            precio, stock, url = buscar_generico(BUSQUEDAS[nombre], isbn)
    except Exception as e:
        print(nombre, repr(e))
        return {**res, "estado": "no se pudo consultar"}
    res.update(url=url)
    if precio and stock:
        return {**res, "precio": precio, "estado": "ok"}
    if url and not stock and (precio or nombre == "SBS"):
        return {**res, "estado": "sin stock"}
    return {**res, "estado": "no encontrado"}


def consultar_artemisa(isbn):
    """Devuelve una lista: un resultado por cada producto de cada codigo."""
    base = {"sitio": "Editorial Artemisa", "precio": None, "url": ARTEMISA_TIENDA}
    if isbn not in CODIGOS:
        return [{**base, "estado": "ISBN sin codigo en el catalogo"}]
    resultados = []
    for codigo in CODIGOS[isbn]:
        etiqueta = f"Editorial Artemisa (código {codigo})"
        try:
            r = requests.get(ARTEMISA_API, headers=HEADERS, timeout=12, params={
                "searchTerm": codigo, "ctegoryCodeFilter": "", "tags": "",
                "pageSize": 16, "pageNumber": 0, "sortParam": ""})
            r.raise_for_status()
            productos = r.json()["productItems"]
            if not productos:
                resultados.append({**base, "sitio": etiqueta, "estado": "no encontrado"})
            for prod in productos:
                precio = prod.get("price")
                # Si la web manda un numero se usa tal cual; si manda texto, se convierte
                if not isinstance(precio, (int, float)):
                    precio = numero(precio)
                sitio = f"{etiqueta}: {prod.get('name') or 'sin nombre'}"
                estado = "ok" if precio and precio > 0 else "sin precio"
                resultados.append({**base, "sitio": sitio, "estado": estado,
                                   "precio": precio if estado == "ok" else None})
        except Exception as e:
            print(etiqueta, repr(e))
            resultados.append({**base, "sitio": etiqueta, "estado": "no se pudo consultar"})
    return resultados


# Ediciones Libertador: se lee la lista ORIGINAL (sin aumento) y se aumenta aca.
# Para actualizar precios, reemplazar libertador.xlsx y reiniciar la app.
MULTIPLICAR_POR = 4.4  # $5500 pasa a $24200


def aumentar(precio):
    return round(precio * MULTIPLICAR_POR, 2)


def a_isbn13(valor):
    """Quita guiones y convierte los ISBN de 10 a 13 cifras. None si no es un ISBN."""
    t = re.sub(r"[^0-9X]", "", str(valor).upper())
    if re.fullmatch(r"97[89]\d{10}", t):
        return t
    if re.fullmatch(r"\d{9}[\dX]", t):
        base = "978" + t[:9]
        suma = sum(int(c) * (3 if i % 2 else 1) for i, c in enumerate(base))
        return base + str(-suma % 10)
    return None


def leer_libertador():
    ruta = os.path.join(os.path.dirname(os.path.abspath(__file__)), "libertador.xlsx")
    libros, promo = {}, None
    for fila in openpyxl.load_workbook(ruta, data_only=True)["Hoja1"].iter_rows(values_only=True):
        codigo, titulo, precio = fila[0], fila[1], fila[3]
        # Frases "Llevando de todas... $1000": valen para los libros sin precio que siguen
        if isinstance(titulo, str) and "$" in titulo:
            promo = re.sub(r"\$\s*(\d+)", lambda m: f"${aumentar(int(m[1])):.0f}", titulo)
            continue
        isbn = a_isbn13(codigo)
        if not isbn:
            promo = None  # un titulo de seccion termina la promo
            continue
        libro = {"titulo": str(titulo).strip(), "precio": None, "promo": None}
        if isinstance(precio, (int, float)) and precio > 0:
            libro["precio"] = aumentar(precio)
            promo = None
        else:
            libro["promo"] = promo
        libros.setdefault(isbn, []).append(libro)
    return libros


LIBERTADOR = leer_libertador()


def consultar_libertador(isbn):
    resultados = []
    for libro in LIBERTADOR.get(isbn, []):
        res = {"sitio": f"Ediciones Libertador: {libro['titulo']}",
               "precio": libro["precio"], "url": None, "estado": "ok"}
        if not libro["precio"]:
            res["estado"] = libro["promo"] or "sin precio en la lista"
        resultados.append(res)
    return resultados or [{"sitio": "Ediciones Libertador", "precio": None,
                           "url": None, "estado": "no está en la lista"}]


@app.route("/diagnostico/<isbn>")
def diagnostico(isbn):
    """Muestra que recibe la app de Buscalibre. Sirve para encontrar fallas."""
    if not re.fullmatch(r"97[89]\d{10}", isbn):
        return jsonify({"error": "ISBN invalido"}), 400
    try:
        r = requests.get(BUSQUEDAS["Buscalibre"].format(isbn=isbn),
                         headers=HEADERS_BUSCALIBRE, timeout=12)
    except Exception as e:
        return jsonify({"version": 5, "error": repr(e)})
    titulo = BeautifulSoup(r.text, "html.parser").title
    precio, stock = precio_nuevo_buscalibre(r.text)
    return jsonify({"version": 5, "codigo_http": r.status_code, "direccion_final": r.url,
                    "titulo": titulo.get_text().strip() if titulo else None,
                    "caracteres": len(r.text), "tiene_libro_nuevo": "Libro Nuevo" in r.text,
                    "precio_leido": precio, "hay_stock": stock})


@app.route("/sw.js")
def service_worker():
    return app.send_static_file("sw.js")


@app.route("/")
def inicio():
    return render_template("index.html")


@app.route("/precios/<isbn>")
def precios(isbn):
    if not re.fullmatch(r"97[89]\d{10}", isbn):
        return jsonify({"error": "El ISBN debe tener 13 números y empezar con 978 o 979"}), 400
    nombres = ["SBS", *BUSQUEDAS]
    with ThreadPoolExecutor(max_workers=len(nombres) + 1) as ex:
        artemisa = ex.submit(consultar_artemisa, isbn)
        todos = list(ex.map(lambda n: consultar(n, isbn), nombres)) + artemisa.result() + consultar_libertador(isbn)
    con_precio = sorted((r for r in todos if r["estado"] == "ok"), key=lambda r: r["precio"])
    for r in con_precio:
        r["diferencia"] = round(r["precio"] - con_precio[0]["precio"], 2)
    hora = datetime.now(timezone(timedelta(hours=-3))).strftime("%d/%m/%Y %H:%M")
    return jsonify({"isbn": isbn, "consultado": hora, "precios": con_precio,
                    "otros": [r for r in todos if r["estado"] != "ok"]})


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000)
