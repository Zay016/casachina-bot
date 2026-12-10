from openpyxl import load_workbook

import bot_casachina as bot

SITEMAP = """<?xml version="1.0" encoding="UTF-8"?>
<urlset>
  <url><loc>https://www.casachinaoficial.com.ar/productos/hondashi-ajinomoto-x500gr/</loc></url>
  <url><loc>https://www.casachinaoficial.com.ar/productos/mirin-takara-x500ml/</loc></url>
  <url><loc>https://www.casachinaoficial.com.ar/productos/mirin-takara-x500ml/</loc></url>
  <url><loc>https://www.casachinaoficial.com.ar/nosotros/</loc></url>
</urlset>"""

FICHA_CON_PRECIO = """<html><head>
<title>Hondashi (Ajino-moto) x500gr - Comprar en CASA CHINA</title>
<meta name="twitter:data1" content="$23.157,89 ARS">
</head><body>
<div class="js-payment-discount-price-product">$22.000,00</div>
</body></html>"""

FICHA_SIN_PRECIO = """<html><head><title>Mirin (Takara) x500ml - CASA CHINA</title>
<meta name="twitter:data1" content=""></head>
<body>{&quot;available&quot;:false}</body></html>"""


def test_clave_ignora_tildes_y_signos():
    assert bot.clave("Hondashi (Ajino-moto) x500gr") == "hondashiajinomotox500gr"
    assert bot.clave("hondashi-ajinomoto-x500gr") == "hondashiajinomotox500gr"
    assert bot.clave("Ají Merken") == bot.clave("aji-merken")


def test_parsear_precio():
    assert bot.parsear_precio("$23.157,89") == 23157.89
    assert bot.parsear_precio("$8.900,00") == 8900.0
    assert bot.parsear_precio("Sin stock") is None
    assert bot.parsear_precio(bot.TEXTO_NO_ENCONTRADO) is None


def test_sitemap_solo_productos_y_sin_repetidos():
    indice = bot.indexar_sitemap(SITEMAP)
    assert indice == {
        "hondashiajinomotox500gr": "hondashi-ajinomoto-x500gr",
        "mirintakarax500ml": "mirin-takara-x500ml",
    }


def test_ficha_toma_precio_de_lista():
    nombre, precio = bot.parsear_ficha(FICHA_CON_PRECIO)
    assert nombre == "Hondashi (Ajino-moto) x500gr"
    assert precio == "$23.157,89"


def test_ficha_sin_precio_queda_sin_stock():
    nombre, precio = bot.parsear_ficha(FICHA_SIN_PRECIO)
    assert nombre == "Mirin (Takara) x500ml"
    assert precio == "Sin stock"


def test_articulos_txt_ignora_comentarios(tmp_path):
    archivo = tmp_path / "articulos.txt"
    archivo.write_text("# comentario\n\nMirin (Takara) x500ml\n  Panko Blanco (Gochiso) x1kg  \n",
                       encoding="utf-8")
    assert bot.cargar_articulos(archivo) == ["Mirin (Takara) x500ml", "Panko Blanco (Gochiso) x1kg"]


def test_lista_real_tiene_65_articulos_sin_repetir():
    articulos = bot.cargar_articulos()
    assert len(articulos) == 65
    assert len({bot.clave(a) for a in articulos}) == 65


def test_resumen_y_excel(tmp_path):
    resultados = [
        {"producto": "Hondashi (Ajino-moto) x500gr", "precio": "$23.157,89"},
        {"producto": "Mirin (Takara) x500ml", "precio": "Sin stock"},
        {"producto": "Panko Blanco (Gochiso) x1kg", "precio": bot.TEXTO_NO_DISPONIBLE},
    ]
    assert bot.resumir(resultados) == {
        "filas": 3, "con_precio": 1, "sin_stock": 1, "sin_precio": 0, "no_disponibles": 1,
    }

    archivo = tmp_path / "salida.xlsx"
    bot.generar_excel(resultados, archivo, "2026-12-07")
    ws = load_workbook(archivo).active
    assert ws["A2"].value == "Fecha: 2026-12-07"
    assert ws["A4"].value == "Productos"
    assert ws["B5"].value == 23157.89
    assert ws["B6"].value == "Sin stock"


def test_main_sin_mail_si_la_web_no_responde(monkeypatch):
    monkeypatch.setattr(bot, "sitio_disponible", lambda: False)
    monkeypatch.setattr(bot, "_enviar", lambda *a, **k: (_ for _ in ()).throw(AssertionError("no deberia mandar mail")))
    assert bot.main(["--sin-mail"]) == 1


def test_main_completo_sin_internet(monkeypatch, tmp_path):
    paginas = {bot.SITEMAP_URL: SITEMAP,
               f"{bot.BASE_URL}/productos/hondashi-ajinomoto-x500gr/": FICHA_CON_PRECIO}
    monkeypatch.setattr(bot, "sitio_disponible", lambda: True)
    monkeypatch.setattr(bot, "descargar", lambda url: paginas[url])
    monkeypatch.setattr(bot, "cargar_articulos", lambda: ["Hondashi (Ajino-moto) x500gr"])
    monkeypatch.setattr(bot, "MINIMO_CATALOGO", 1)
    monkeypatch.setattr(bot, "PAUSA_ENTRE_PEDIDOS", 0)
    monkeypatch.setattr(bot, "CARPETA_SALIDA", tmp_path)
    assert bot.main(["--sin-mail"]) == 0
    assert len(list(tmp_path.glob("Casa China *.xlsx"))) == 1
