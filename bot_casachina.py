"""Bot de precios de Casa China.

La tienda esta en Tiendanube (casachinaoficial.com.ar). Tiendanube entrega el
HTML ya renderizado, asi que no hace falta navegador: alcanza con urllib.

No se usa el buscador del sitio porque es difuso y deja afuera productos que
existen. Se lee el sitemap.xml, que tiene el catalogo completo, se ubica cada
articulo de articulos.txt y recien ahi se consulta su ficha.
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
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

BASE_URL = "https://www.casachinaoficial.com.ar"
SITEMAP_URL = f"{BASE_URL}/sitemap.xml"
ARCHIVO_ARTICULOS = Path(__file__).with_name("articulos.txt")
CARPETA_SALIDA = Path(os.environ.get("CARPETA_SALIDA", "salidas"))
ZONA = ZoneInfo("America/Argentina/Buenos_Aires")

# El catalogo real ronda los 1400 productos. Si el sitemap trae menos que esto
# algo anda mal (web a medias, bloqueo, cambio de formato) y no se sigue.
MINIMO_CATALOGO = 500

# Si mas de este porcentaje de articulos queda sin precio, la corrida se
# considera fallida y se manda un aviso en vez de la lista.
UMBRAL_NO_ENCONTRADO = 0.4

PAUSA_ENTRE_PEDIDOS = 0.25
REINTENTOS = 3

# False: precio de lista (el numero grande de la ficha). Es el que se usa.
# True: precio con transferencia o deposito (5% menos). Ver leer_ficha().
PRECIO_CON_TRANSFERENCIA = False

RE_PRECIO_TRANSFERENCIA = re.compile(
    r'js-payment-discount-price-product.*?(\$\s?[\d.]+,\d{2})', re.S)

TEXTO_NO_DISPONIBLE = "No disponible en la web"
TEXTO_NO_ENCONTRADO = "No encontrado"


def cargar_articulos(archivo=ARCHIVO_ARTICULOS):
    articulos = []
    for linea in Path(archivo).read_text(encoding="utf-8").splitlines():
        linea = linea.strip()
        if linea and not linea.startswith("#"):
            articulos.append(linea)
    return articulos


def clave(texto):
    """Deja solo letras y numeros, sin acentos.

    Sirve para comparar el nombre del articulo con el slug de la web sin
    importar espacios, guiones ni parentesis:
        'Hondashi (Ajino-moto) x500gr'  ->  hondashiajinomotox500gr
        'hondashi-ajinomoto-x500gr'     ->  hondashiajinomotox500gr
    """
    texto = unicodedata.normalize("NFD", (texto or "").lower())
    texto = "".join(c for c in texto if unicodedata.category(c) != "Mn")
    return re.sub(r"[^a-z0-9]", "", texto)


def parsear_precio(texto):
    """'$23.157,89' -> 23157.89. None si no es un precio."""
    if not texto or "$" not in texto:
        return None
    limpio = re.sub(r"[^\d.,]", "", texto).replace(".", "").replace(",", ".")
    try:
        return round(float(limpio), 2)
    except ValueError:
        return None


def descargar(url):
    """GET con reintentos y gzip.

    El gzip importa: cada ficha pesa ~710 kB sin comprimir y ~112 kB
    comprimida, y se consultan mas de 60 por corrida."""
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


def indexar_sitemap(xml):
    """{clave: slug} de todos los productos que aparecen en el sitemap."""
    slugs = dict.fromkeys(
        re.findall(r"<loc>https?://[^<]*?/productos/([^/<]+)/?</loc>", xml))
    indice = {}
    for s in slugs:
        indice.setdefault(clave(s), s)
    return indice


def parsear_ficha(html_ficha, slug=""):
    """Devuelve (nombre, precio_texto) a partir del HTML de una ficha.

    El nombre sale del <title>, que puede diferir del slug (el slug dice
    'nutrasem' y el nombre 'Nutra Sem').

    Precio: desde agosto la web muestra dos. El de lista (meta twitter:data1)
    y uno 5% mas barato con transferencia. Se exporta el de lista, que es el
    que coincide con la planilla de compras (65 de 65 cuando se comparo).
    """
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
        # Sin precio publicado: distinguir "sin stock" de "a consultar"
        precio = "Consultar" if "&quot;available&quot;:true" in html_ficha else "Sin stock"
    return nombre, precio


def scrape_casachina(articulos):
    print("Leyendo el catalogo completo desde el sitemap...")
    catalogo = indexar_sitemap(descargar(SITEMAP_URL))
    print(f"Catalogo: {len(catalogo)} productos en la tienda")
    if len(catalogo) < MINIMO_CATALOGO:
        raise RuntimeError(
            f"El sitemap solo trajo {len(catalogo)} productos (se esperaban mas de "
            f"{MINIMO_CATALOGO}). No se sigue para no armar una lista incompleta.")

    resultados = []
    total = len(articulos)
    for i, articulo in enumerate(articulos, start=1):
        slug = catalogo.get(clave(articulo))
        if not slug:
            # Lo dieron de baja o le cambiaron el nombre. La fila queda igual
            # para que la lista tenga siempre las mismas filas y se note.
            print(f"{i:3}/{total}  SIN FICHA: {articulo}")
            resultados.append({"producto": articulo, "precio": TEXTO_NO_DISPONIBLE})
            continue

        try:
            nombre_web, precio = parsear_ficha(descargar(f"{BASE_URL}/productos/{slug}/"), slug)
        except Exception as e:
            print(f"{i:3}/{total}  ERROR ({e}): {articulo}")
            resultados.append({"producto": articulo, "precio": TEXTO_NO_ENCONTRADO})
            time.sleep(PAUSA_ENTRE_PEDIDOS)
            continue

        # Va el nombre de la lista, no el de la web, asi la planilla no cambia
        # sola si el local retoca la redaccion.
        print(f"{i:3}/{total}  {articulo} | {precio}")
        if clave(nombre_web) != clave(articulo):
            print(f"        (en la web figura como: {nombre_web})")
        resultados.append({"producto": articulo, "precio": precio})
        time.sleep(PAUSA_ENTRE_PEDIDOS)

    return resultados


def resumir(resultados):
    total = len(resultados)
    no_disp = sum(1 for r in resultados if r["precio"] == TEXTO_NO_DISPONIBLE)
    error = sum(1 for r in resultados if r["precio"] == TEXTO_NO_ENCONTRADO)
    con_precio = sum(1 for r in resultados if parsear_precio(r["precio"]) is not None)
    return {
        "filas": total,
        "con_precio": con_precio,
        "sin_stock": total - no_disp - error - con_precio,
        "sin_precio": error,
        "no_disponibles": no_disp,
    }


def generar_excel(resultados, archivo, fecha):
    """A1: proveedor | A2: fecha | A4: encabezados | A5 en adelante: datos."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Precios"
    ws["A1"] = "Proveedor: Casa China"
    ws["A2"] = f"Fecha: {fecha}"
    ws["A1"].font = Font(bold=True)

    for col, titulo in enumerate(["Productos", "Precio"], start=1):
        celda = ws.cell(row=4, column=col, value=titulo)
        celda.font = Font(bold=True, color="FFFFFF")
        celda.fill = PatternFill("solid", fgColor="C00000")

    for fila, r in enumerate(resultados, start=5):
        ws.cell(row=fila, column=1, value=r["producto"])
        numero = parsear_precio(r["precio"])
        if numero is None:
            ws.cell(row=fila, column=2, value=r["precio"])
        else:
            ws.cell(row=fila, column=2, value=numero).number_format = '"$" #,##0.00'

    ws.column_dimensions["A"].width = 60
    ws.column_dimensions["B"].width = 18
    ws.freeze_panes = "A5"
    Path(archivo).parent.mkdir(parents=True, exist_ok=True)
    wb.save(archivo)


def sitio_disponible(url=BASE_URL, timeout=25):
    """True si la web responde (aunque sea con 403/404), False si no conecta."""
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    try:
        urllib.request.urlopen(req, timeout=timeout).close()
        return True
    except urllib.error.HTTPError:
        return True
    except Exception as e:
        print(f"Web no disponible: {e}")
        return False


def _enviar(asunto, cuerpo, adjunto=None):
    remitente = os.environ["MAIL_REMITENTE"]
    password = os.environ["MAIL_PASSWORD"]
    destinatario = os.environ["MAIL_DESTINATARIO"]

    msg = EmailMessage()
    msg["Subject"] = asunto
    msg["From"] = remitente
    msg["To"] = destinatario
    msg.set_content(cuerpo)
    if adjunto:
        msg.add_attachment(
            Path(adjunto).read_bytes(),
            maintype="application",
            subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=Path(adjunto).name,
        )

    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
        smtp.login(remitente, password)
        smtp.send_message(msg)
    print(f"Mail enviado a {destinatario}")


def main(argv=None):
    argv = sys.argv[1:] if argv is None else argv
    sin_mail = "--sin-mail" in argv
    ahora = datetime.now(ZONA)
    hoy = ahora.strftime("%Y-%m-%d")

    def alerta(mensaje):
        print(mensaje)
        if not sin_mail:
            _enviar(
                f"[ATENCION] Precios Casa China NO actualizados - {hoy}",
                f"{mensaje}\n\nFecha: {ahora:%Y-%m-%d %H:%M}\n\n"
                "No se adjunta lista porque los datos no son validos. "
                "Se reintenta en la proxima corrida.\n",
            )
        return 1

    if not sitio_disponible():
        return alerta(f"La web de Casa China ({BASE_URL}) no esta respondiendo, "
                      "asi que hoy NO se actualizaron los precios.")

    try:
        resultados = scrape_casachina(cargar_articulos())
    except Exception as e:
        return alerta("El bot de Casa China no pudo leer el catalogo de la web y hoy "
                      f"NO actualizo los precios.\n\nDetalle: {e}")

    resumen = resumir(resultados)
    total = resumen["filas"]
    faltantes = total - resumen["con_precio"]
    if total == 0 or faltantes / total >= UMBRAL_NO_ENCONTRADO:
        return alerta(
            f"El bot de Casa China no pudo obtener precios validos: {faltantes} de "
            f"{total} articulos quedaron sin precio ({resumen['no_disponibles']} sin "
            f"ficha en la web, {resumen['sin_precio']} con error de lectura). "
            "Puede que la web este caida o haya cambiado. Revisar el bot.")

    if resumen["no_disponibles"]:
        print(f"AVISO: {resumen['no_disponibles']} articulo(s) ya no figuran en la web. "
              "Revisar si los dieron de baja o les cambiaron el nombre.")

    archivo = CARPETA_SALIDA / f"Casa China {hoy}.xlsx"
    generar_excel(resultados, archivo, hoy)
    print(f"\nArchivo generado: {archivo} ({total} filas)")
    print(f"Con precio: {resumen['con_precio']} | Sin stock/consultar: {resumen['sin_stock']} | "
          f"Error de lectura: {resumen['sin_precio']} | Sin ficha: {resumen['no_disponibles']}")

    if not sin_mail:
        _enviar(
            f"Precios Casa China - {hoy}",
            "Adjunto el listado de precios de Casa China.\n\n"
            f"Fecha: {ahora:%Y-%m-%d %H:%M}\n"
            f"Filas: {total}\n"
            f"Con precio: {resumen['con_precio']}\n"
            f"Sin stock o a consultar: {resumen['sin_stock']}\n"
            f"Sin resultado: {resumen['sin_precio']}\n"
            f"Dados de baja en la web: {resumen['no_disponibles']}\n",
            archivo,
        )
    return 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
