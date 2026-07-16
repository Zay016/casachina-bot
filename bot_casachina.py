import os
import smtplib
import pandas as pd
from email.message import EmailMessage
from datetime import datetime
from playwright.sync_api import sync_playwright

BASE_URL = "https://casachinaoficial.com"

# Se busca cada termino en el buscador de la web y se traen todas las
# presentaciones que aparezcan
BUSQUEDAS = [
    "Aceite de Sesamo",
    "Alga Nori",
    "Arroz Fortuna",
    "Fideos de Arroz",
    "Hondashi",
    "Mirin",
    "Panko",
    "Salsa de Soja",
    "Salsa Hoisin",
    "Salsa de ostras",
    "Sriracha",
    "Vinagre de arroz",
    "Wasabi",
]


def extraer_precio(item):
    # en ofertas el precio bueno esta en <ins>, el tachado en <del>
    ins = item.locator("ins .woocommerce-Price-amount bdi")
    if ins.count() > 0:
        return ins.first.text_content(timeout=2000).strip()
    try:
        return item.locator(".woocommerce-Price-amount bdi").first.text_content(timeout=2000).strip()
    except Exception:
        return "No encontrado"


def scrape_casachina():
    resultados = []
    vistos = set()
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        page = browser.new_page()

        for termino in BUSQUEDAS:
            print(f"\n=== Buscando: {termino}")
            url = f"{BASE_URL}/?s={termino.replace(' ', '+')}&post_type=product"
            try:
                page.goto(url, timeout=60000)
                page.wait_for_timeout(2500)
            except Exception as e:
                print(f"   Error: {e}")
                continue

            items = page.locator("li.product")
            for i in range(items.count()):
                item = items.nth(i)
                try:
                    nombre = item.locator(".woocommerce-loop-product__title").text_content(timeout=3000).strip()
                except Exception:
                    continue
                if nombre in vistos:
                    continue
                vistos.add(nombre)
                precio = extraer_precio(item)
                resultados.append({"Productos": nombre, "Precio": precio})
                print(f"   {nombre} | {precio}")

        browser.close()
    return pd.DataFrame(resultados)


def generar_excel(df, nombre_archivo, fecha):
    with pd.ExcelWriter(nombre_archivo, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, startrow=3)
        ws = writer.sheets["Sheet1"]
        ws["A1"] = "Proveedor: Casa China"
        ws["A2"] = f"Fecha: {fecha}"
        ws.column_dimensions["A"].width = 60
        ws.column_dimensions["B"].width = 18


def enviar_mail(nombre_archivo, cantidad):
    remitente = os.environ["MAIL_REMITENTE"]
    password = os.environ["MAIL_PASSWORD"]
    destinatario = os.environ["MAIL_DESTINATARIO"]

    msg = EmailMessage()
    msg["Subject"] = f"Precios Casa China - {datetime.now().strftime('%Y-%m-%d')}"
    msg["From"] = remitente
    msg["To"] = destinatario
    msg.set_content(
        f"Adjunto el listado de precios de Casa China.\n\n"
        f"Fecha: {datetime.now().strftime('%Y-%m-%d %H:%M')}\n"
        f"Productos: {cantidad}\n"
    )
    with open(nombre_archivo, "rb") as f:
        msg.add_attachment(
            f.read(),
            maintype="application",
            subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=nombre_archivo,
        )

    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
        smtp.login(remitente, password)
        smtp.send_message(msg)
    print(f"Mail enviado a {destinatario}")


if __name__ == "__main__":
    df_resultados = scrape_casachina()
    fecha = datetime.now().strftime("%Y-%m-%d")
    nombre_archivo = "precios_casachina.xlsx"
    generar_excel(df_resultados, nombre_archivo, fecha)
    print(f"\nArchivo generado: {nombre_archivo} ({len(df_resultados)} productos)")

    enviar_mail(nombre_archivo, len(df_resultados))
