"""Bot de precios de Casa China.

IMPORTANTE (2026-08-10): la tienda migro de WooCommerce (casachinaoficial.com)
a Tiendanube (casachinaoficial.com.ar). El dominio viejo tiene el HTTPS roto y
toda la estructura de scraping cambio, por eso el bot dejo de funcionar.

Esta version scrapea el sitio nuevo. Ya NO usa Playwright: Tiendanube entrega el
HTML renderizado desde el servidor, asi que alcanza con urllib (biblioteca
estandar). La corrida pasa de ~1 hora a un par de minutos.

TAMPOCO usa el buscador del sitio. El buscador es difuso: para un termino amplio
devuelve cientos de resultados poco relacionados y, peor, deja afuera productos
que si existen (asi se perdian los "Baharat 7 Especias", que estaban en la lista
historica). En su lugar se lee el sitemap.xml, que lista el catalogo COMPLETO, se
decide contra el que productos corresponden, y recien ahi se consulta la ficha de
cada uno. Resultado: la busqueda es exhaustiva y no depende de como rankee la web.
"""

import gzip
import html as html_mod
import io
import os
import re
import smtplib
import sys
import time
import unicodedata
import urllib.error
import urllib.request
from datetime import datetime
from email.message import EmailMessage

import pandas as pd

# Sitio nuevo (Tiendanube).
BASE_URL = "https://www.casachinaoficial.com.ar"
SITEMAP_URL = f"{BASE_URL}/sitemap.xml"

# Si el sitemap trae menos productos que esto, algo esta mal (web a medias,
# bloqueo, cambio de formato). Se aborta y se avisa en vez de mandar una lista
# incompleta. El catalogo real ronda los 1400 productos.
MINIMO_CATALOGO = 500

# Si la proporcion de articulos sin precio supera el umbral, se considera que la
# corrida fallo (web caida o cambio de estructura) y NO se envia la lista: se
# manda un aviso. Con una lista de articulos exactos el listado deberia salir
# casi entero, asi que el umbral puede ser mas exigente que antes.
UMBRAL_NO_ENCONTRADO = 0.4

PAUSA_ENTRE_PEDIDOS = 0.25
REINTENTOS = 3

# False -> se exporta el PRECIO DE LISTA (el numero grande de la ficha). Es el
#          criterio con el que se armo la lista del usuario: al cruzar su archivo
#          "EXPOR - CASA CHINA 1708.xlsx" contra el catalogo leido de ahi, dieron
#          65 de 65 iguales en nombre y precio.
# True  -> se exporta el precio "con Transferencia o deposito" (5% menos).
# Ver la explicacion completa en leer_ficha().
PRECIO_CON_TRANSFERENCIA = False

# El precio con transferencia vive en un bloque aparte, debajo del precio grande.
RE_PRECIO_TRANSFERENCIA = re.compile(
    r'js-payment-discount-price-product.*?(\$\s?[\d.]+,\d{2})', re.S)

# Evita UnicodeEncodeError al imprimir nombres con caracteres especiales
sys.stdout.reconfigure(encoding="utf-8")

# Lista de articulos a exportar. Viene del archivo del usuario
# "EXPOR - CASA CHINA 1708.xlsx" (65 articulos, 2026-08-17).
#
# OJO: son articulos EXACTOS, con marca y presentacion, tal como figuran en la
# web. No son terminos de busqueda: antes la lista tenia nombres genericos
# ("Salsa Soja Kikkoman") y el bot traia todas las presentaciones que existieran.
# Ahora se exporta exactamente esto, ni mas ni menos, y en este orden.
#
# Para agregar o sacar articulos: copiar el nombre tal cual aparece en la web.
ARTICULOS = [
    "5 Especias (El Castillo) x50gr",
    "Aceite de Sesamo (Kadoya) x327ml",
    "Aceite de Sesamo Puro (Kadoya) x654ml",
    "Aceite de Sesamo Gourmet (Nutra Sem) x250ml",
    "Aceite a la Trufa Blanca (San Giorgio) x70ml",
    "Aceite de trufa blanca (San Giorgio) x250 ml",
    "Ají Merken Molido (Valle Imperial) x100gr",
    "Aji Panka (Casa China) x100gr",
    "Ajinomoto Glutamato (DMD Bridge) x1kg",
    "Alga Kombu (Jin Hai Lin) x150gr",
    "Alga Nori Premium (Yaki Sushi) x100u",
    "Arroz Fortuna (Casa China) x1kg",
    "Arroz Fortuna (Kometo) x5kg",
    "Arroz Fortuna (Kometo) x10kg",
    "Golden curry hot (S&B) x220gr",
    "Fideos de Arroz (Mama) 5mm x400gr",
    "Fideos finos (ChaoSheng) x454gr",
    "Fideos de Arroz Tradicionales (Soyarroz) x300gr",
    "Fideos de Arroz Vermicelli (Mama) x225gr",
    "Fideos Harusame (LongKou) x300gr",
    "Fideos Somen (Takao Koshi Jiman) x360gr",
    "Harina de Arroz (Dicomere) x1kg",
    "Harina de Garbanzo (Dicomere) x450gr",
    "Harina de Soja Completa Tostada (Yin Yang) x500gr",
    "Hondashi (Ajino-moto) x500gr",
    "Maiz Cancha Blanco (Casa China) x500gr",
    "Maiz Cancha Roja (Casa China) x500gr",
    "Maiz chuspillo (Casa China) x1kg",
    "Maiz Pisado Blanco (Casa China) x1kg",
    "Matcha Premium N5 (GuiTea) x20gr",
    "Mirin Japonés (Takara) x1lt",
    "Mirin (Takara) x500ml",
    "Brochette de Bambu 15cm (Pazmund) x100u",
    "Palitos Brochette 15cm (Pazmund) x100un",
    "Panko Blanco (Gochiso) x1kg",
    "Papel de Arroz (Star Lion) x300gr",
    "Gochujang (Bumil) x500gr",
    "Pasta picante Gochujang (Sunchang) x1kg",
    "Tahina Pasta de Sesamo (El Rashidi El Mizan) x700gr",
    "Pimienta Cayena Molida (Valle Imperial) x100gr",
    "Pimienta Sichuan en Polvo (Wang Shou Yi) x20gr",
    "Pincho Bambu En Nudos (Pazmund) x12cm",
    "Sake Junmai (Hakutsuru) x1800ml",
    "Sake Junmai (Yaegaki) x1500ml",
    "salsa de soja tradicional (Sakura) X500ml",
    "Salsa de Soja Light (Sakura) x1lt",
    "Salsa Hoisin (Lee Kum Kee) x397gr",
    "Salsa Hoisin (Lee Kum Kee) x2.27kg",
    "Salsa inglesa (Darama) x220ml",
    "Salsa Inglesa (Cepera) x1lt",
    "Salsa de ostra (Lee Kum Kee) x255gr",
    "Salsa de ostras (Lee Kum Kee) x907gr",
    "Salsa de pescado (Feng Qiu Mai) x750ml",
    "Salsa de Soja Tradicional (Bitarwan) x1 L",
    "Salsa de Soja Light (Bitarwan) x1lt",
    "Salsa de soja clara (Lee Kum Kee) x1.9lt",
    "Salsa de Soja (Vanoli) x1lt",
    "Sriracha Hot Chili Sauce (Huy Fong) x793gr",
    "Salsa Sriracha (Tabasco) x566gr",
    "Semillas de Quinoa Roja (Yin Yang) x250gr",
    "Semillas de Sésamo Integral (Casa China) x250gr",
    "Furikake Shiso (Marumiya) x30gr",
    "Vinagre de Arroz (Casalta) x1lt",
    "Vinagre de arroz (Castelo) x750ml",
    "Wasabi en Polvo (Villares) x1kg",
]
TEXTO_NO_DISPONIBLE = "No disponible en la web"
TEXTO_NO_ENCONTRADO = "No encontrado"


def clave(texto):
    """Deja solo letras y numeros, sin acentos.

    Sirve para emparejar el nombre del articulo con el slug de la web ignorando
    espacios, guiones y parentesis:
        'Hondashi (Ajino-moto) x500gr'  ->  hondashiajinomotox500gr
        'hondashi-ajinomoto-x500gr'     ->  hondashiajinomotox500gr
    Asi no importa como Tiendanube haya separado la marca."""
    texto = unicodedata.normalize("NFD", (texto or "").lower())
    texto = "".join(c for c in texto if unicodedata.category(c) != "Mn")
    return re.sub(r"[^a-z0-9]", "", texto)


def descargar(url):
    """GET con reintentos y gzip. Devuelve el HTML o lanza la ultima excepcion.

    El gzip importa: cada ficha de producto pesa ~710 kB sin comprimir y ~112 kB
    comprimida, y se consultan mas de 140 por corrida."""
    ultimo_error = None
    for intento in range(1, REINTENTOS + 1):
        try:
            req = urllib.request.Request(url, headers={
                "User-Agent": "Mozilla/5.0",
                "Accept-Encoding": "gzip",
            })
            with urllib.request.urlopen(req, timeout=45) as resp:
                crudo = resp.read()
                if resp.headers.get("Content-Encoding") == "gzip":
                    crudo = gzip.GzipFile(fileobj=io.BytesIO(crudo)).read()
                return crudo.decode("utf-8", "replace")
        except Exception as e:
            ultimo_error = e
            if intento < REINTENTOS:
                time.sleep(2 * intento)
    raise ultimo_error


def obtener_catalogo():
    """Devuelve {clave: slug} con TODOS los productos de la tienda.

    El sitemap es la unica fuente completa: el listado /productos/ deja afuera
    productos (se verifico que le faltaban) y el buscador es difuso. El slug
    ('salsa-de-ostras-haday-x705gr') se genera del nombre del producto, asi que
    comparando por clave() se ubica cada articulo sin depender del buscador."""
    xml = descargar(SITEMAP_URL)
    slugs = dict.fromkeys(
        re.findall(r"<loc>https?://[^<]*?/productos/([^/<]+)/?</loc>", xml))
    indice = {}
    for s in slugs:
        indice.setdefault(clave(s), s)
    return indice


def leer_ficha(slug):
    """Devuelve (nombre, precio) leyendo la ficha del producto.

    El <title> trae el nombre tal como se muestra (que puede diferir del slug:
    el slug dice 'nutrasem' y el nombre 'Nutra Sem').

    Sobre el precio: desde el 2026-08-17 la web muestra DOS. Casa China subio el
    precio de lista 5,26% y agrego un 5% de descuento por transferencia, con lo
    cual el de transferencia quedo igual al que regia antes. Ejemplo:
        precio de lista            $23.157,89   (meta twitter:data1)
        con transferencia/deposito $22.000,00   (bloque js-payment-discount-...)

    Se exporta el DE LISTA, que es el criterio con el que el usuario armo su
    lista: su archivo EXPOR coincidia 65/65 con el catalogo leido de este mismo
    meta. Los dos arroces Kometo lo confirman: no los remarcaron, y ahi el
    archivo del usuario coincide con el de lista y NO con el de transferencia.
    Manteniendo este criterio, cuando el local cambie precios la lista los sigue
    sola, sin decisiones nuevas."""
    html_ficha = descargar(f"{BASE_URL}/productos/{slug}/")

    m = re.search(r"<title>(.*?)</title>", html_ficha, re.S)
    nombre = re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", m.group(1))).strip() if m else ""
    nombre = re.sub(r"\s*-\s*(Comprar en\s*)?CASA CHINA\s*$", "", nombre, flags=re.I).strip()
    if not nombre:
        nombre = slug.replace("-", " ")

    m = re.search(r'name="twitter:data1"\s+content="([^"]*)"', html_ficha)
    precio = (m.group(1) if m else "").replace(" ARS", "").strip()

    if PRECIO_CON_TRANSFERENCIA:
        m = RE_PRECIO_TRANSFERENCIA.search(html_ficha)
        if m:
            precio = html_mod.unescape(m.group(1)).replace(" ", "").strip()

    if not precio or precio.lower() == "consultar":
        # Sin precio publicado: distinguir "sin stock" de "a consultar".
        precio = "Consultar" if "&quot;available&quot;:true" in html_ficha else "Sin stock"
    return nombre, precio


def scrape_casachina():
    print("Leyendo el catalogo completo desde el sitemap...")
    catalogo = obtener_catalogo()
    print(f"Catalogo: {len(catalogo)} productos en la tienda")
    if len(catalogo) < MINIMO_CATALOGO:
        raise RuntimeError(
            f"El sitemap solo trajo {len(catalogo)} productos (se esperaban mas de "
            f"{MINIMO_CATALOGO}). No se sigue para no armar una lista incompleta.")

    resultados = []
    for i, articulo in enumerate(ARTICULOS, start=1):
        slug = catalogo.get(clave(articulo))
        if not slug:
            # El articulo salio del catalogo (lo dieron de baja o le cambiaron
            # el nombre). Se deja la fila igual, para que la exportacion mantenga
            # siempre las mismas filas y se note el faltante.
            print(f"{i:3}/{len(ARTICULOS)}  SIN FICHA: {articulo}")
            resultados.append({"Productos": articulo, "Precio": TEXTO_NO_DISPONIBLE})
            continue

        try:
            nombre_web, precio = leer_ficha(slug)
        except Exception as e:
            print(f"{i:3}/{len(ARTICULOS)}  ERROR ({e}): {articulo}")
            resultados.append({"Productos": articulo, "Precio": TEXTO_NO_ENCONTRADO})
            time.sleep(PAUSA_ENTRE_PEDIDOS)
            continue

        # Se exporta el nombre de la lista, no el de la web: si el local le
        # retoca la redaccion, la exportacion no cambia sola.
        print(f"{i:3}/{len(ARTICULOS)}  {articulo} | {precio}")
        if clave(nombre_web) != clave(articulo):
            print(f"        (en la web figura como: {nombre_web})")
        resultados.append({"Productos": articulo, "Precio": precio})
        time.sleep(PAUSA_ENTRE_PEDIDOS)

    return pd.DataFrame(resultados)


def sitio_disponible(url=BASE_URL, timeout=25):
    """Chequeo rapido: True si la web responde (aunque sea 404/403), False si el
    dominio no resuelve, no conecta o hace timeout. Evita scrapear al vacio."""
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    try:
        urllib.request.urlopen(req, timeout=timeout).close()
        return True
    except urllib.error.HTTPError:
        # Responde con codigo de error (403/404/etc): el sitio esta vivo.
        return True
    except Exception as e:
        print(f"Web no disponible: {e}")
        return False


def _credenciales():
    return (os.environ["MAIL_REMITENTE"],
            os.environ["MAIL_PASSWORD"],
            os.environ["MAIL_DESTINATARIO"])


def enviar_mail(nombre_archivo, resumen):
    remitente, password, destinatario = _credenciales()

    msg = EmailMessage()
    msg["Subject"] = f"Precios Casa China - {datetime.now().strftime('%Y-%m-%d')}"
    msg["From"] = remitente
    msg["To"] = destinatario
    msg.set_content(
        f"Adjunto el listado de precios de Casa China.\n\n"
        f"Fecha: {datetime.now().strftime('%Y-%m-%d %H:%M')}\n"
        f"Filas: {resumen['filas']}\n"
        f"Con precio: {resumen['con_precio']}\n"
        f"Sin stock o a consultar: {resumen['sin_stock']}\n"
        f"Sin resultado: {resumen['sin_precio']}\n"
        f"Dados de baja en la web: {resumen['no_disponibles']}\n"
    )

    with open(nombre_archivo, "rb") as f:
        contenido = f.read()
    msg.add_attachment(
        contenido,
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=nombre_archivo,
    )

    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
        smtp.login(remitente, password)
        smtp.send_message(msg)

    print(f"Mail enviado a {destinatario}")


def enviar_alerta(mensaje):
    """Aviso corto (sin adjunto) cuando NO se pudieron obtener precios.
    Evita mandar una lista llena de 'No encontrado'."""
    remitente, password, destinatario = _credenciales()

    msg = EmailMessage()
    msg["Subject"] = (f"[ATENCION] Precios Casa China NO actualizados - "
                      f"{datetime.now().strftime('%Y-%m-%d')}")
    msg["From"] = remitente
    msg["To"] = destinatario
    msg.set_content(
        f"{mensaje}\n\n"
        f"Fecha: {datetime.now().strftime('%Y-%m-%d %H:%M')}\n\n"
        f"(No se adjunta lista porque los datos no son validos. "
        f"Se reintentara en la proxima corrida programada.)\n"
    )

    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
        smtp.login(remitente, password)
        smtp.send_message(msg)

    print(f"Alerta enviada a {destinatario}")


def generar_excel(df, nombre_archivo, fecha):
    """A1: proveedor | A2: fecha | A3: vacia | A4: encabezados | A5+: datos."""
    with pd.ExcelWriter(nombre_archivo, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, startrow=3)
        ws = writer.sheets["Sheet1"]
        ws["A1"] = "Proveedor: Casa China"
        ws["A2"] = f"Fecha: {fecha}"
        ws.column_dimensions["A"].width = 60
        ws.column_dimensions["B"].width = 18


if __name__ == "__main__":
    # 1) Chequeo previo: si la web no responde, avisar y salir.
    if not sitio_disponible():
        print("La web de Casa China no responde. No se scrapea ni se envia lista.")
        enviar_alerta(
            f"La web de Casa China ({BASE_URL}) no esta respondiendo, "
            f"por lo que hoy NO se pudieron actualizar los precios."
        )
        sys.exit(0)

    try:
        df_resultados = scrape_casachina()
    except Exception as e:
        # Ej: el sitemap vino corto o cambio de formato. Avisar en vez de morir
        # en silencio o mandar una lista incompleta.
        print(f"La corrida se cayo: {e}")
        enviar_alerta(
            f"El bot de Casa China no pudo leer el catalogo de la web y hoy NO "
            f"actualizo los precios.\n\nDetalle tecnico: {e}"
        )
        sys.exit(0)

    total = len(df_resultados)
    no_disp = int((df_resultados["Precio"] == TEXTO_NO_DISPONIBLE).sum()) if total else 0
    sin_precio = int((df_resultados["Precio"] == TEXTO_NO_ENCONTRADO).sum()) if total else 0
    con_precio = int(df_resultados["Precio"].str.startswith("$").sum()) if total else 0
    sin_stock = total - no_disp - sin_precio - con_precio

    # 2) Guardia final: la lista es de articulos exactos, asi que casi todos
    #    deberian traer precio. Si faltan demasiados, algo se rompio (web caida
    #    a mitad, cambio de estructura, o el local renombro medio catalogo) y
    #    conviene avisar en vez de mandar una exportacion a medias.
    faltantes = total - con_precio
    if total == 0 or faltantes / total >= UMBRAL_NO_ENCONTRADO:
        print(f"Corrida fallida: {faltantes}/{total} sin precio. No se envia la lista.")
        enviar_alerta(
            f"El bot de Casa China no pudo obtener precios validos: "
            f"{faltantes} de {total} articulos quedaron sin precio "
            f"({no_disp} sin ficha en la web, {sin_precio} con error de lectura). "
            f"Puede que la web este caida o haya cambiado su estructura. Revisar el bot."
        )
        sys.exit(0)

    # Aviso suave: la exportacion sale igual, pero conviene revisar la lista.
    if no_disp:
        print(f"AVISO: {no_disp} articulo(s) ya no figuran en la web. "
              f"Revisar si los dieron de baja o les cambiaron el nombre.")

    fecha = datetime.now().strftime("%Y-%m-%d")
    nombre_archivo = "precios_casachina.xlsx"
    generar_excel(df_resultados, nombre_archivo, fecha)

    print(f"\nArchivo generado: {nombre_archivo} ({total} filas)")
    print(f"Con precio: {con_precio} | Sin stock/consultar: {sin_stock} | "
          f"Error de lectura: {sin_precio} | Sin ficha en la web: {no_disp}")

    enviar_mail(nombre_archivo, {
        "filas": total,
        "con_precio": con_precio,
        "sin_stock": sin_stock,
        "sin_precio": sin_precio,
        "no_disponibles": no_disp,
    })
