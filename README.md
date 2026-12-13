# Bot de precios — Casa China

Bot en Python que arma la lista de precios de un proveedor mayorista y la manda por correo
en un Excel. Corre solo en una VM de Google Cloud.

Es el proyecto hermano de [piaf-bot](https://github.com/Zay016/piaf-bot), pero terminó
siendo bastante más interesante, porque hubo que **reescribirlo entero** cuando el
proveedor migró de plataforma.

## La reescritura

En agosto de 2026 la tienda pasó de **WooCommerce** a **Tiendanube**, cambió de dominio y
el sitio viejo quedó con el HTTPS roto. El bot dejó de funcionar de un día para el otro.
Al rehacerlo aproveché para cambiar dos decisiones de fondo:

**1. Playwright → `urllib`.** Tiendanube devuelve el HTML ya renderizado desde el servidor,
así que no hace falta un navegador headless. Alcanza con la biblioteca estándar.

> La corrida pasó de **~1 hora a un par de minutos**, y el bot dejó de depender de
> Chromium en el servidor.

**2. El buscador del sitio → el `sitemap.xml`.** Esta fue la decisión que más cambió el
resultado. El buscador de la tienda es difuso: para un término amplio devuelve cientos de
resultados poco relacionados y, lo grave, **deja afuera productos que sí existen**. Así se
venían perdiendo artículos de la lista sin que nadie lo notara.

La solución fue dar vuelta el enfoque: en vez de preguntarle a la web qué encuentra, se lee
el `sitemap.xml`, que lista el catálogo **completo**, se decide localmente qué productos
corresponden y recién ahí se consulta la ficha de cada uno.

> La búsqueda pasó a ser exhaustiva y dejó de depender de cómo rankee el sitio.

## Cómo funciona

```
        systemd timer (07:30 ART)
                  │
                  ▼
       ¿La web responde?  ── no ──►  mail de aviso
                  │
                  ▼
          Leer sitemap.xml            ◄── catálogo completo
                  │
                  ▼
   Ubicar cada artículo de articulos.txt
     (normalización de texto, sin tildes,
      comparación por clave)
                  │
                  ▼
     Consultar la ficha de cada artículo
                  │
                  ▼
   ¿Faltan demasiados precios? ── sí ──►  mail de aviso
                  │
                  ▼
          openpyxl → Excel
                  │
                  ▼
       SMTP → correo con adjunto
```

## Detalles que importan

- **La lista vive en [`articulos.txt`](articulos.txt).** Un artículo por línea, con el
  nombre exacto como figura en la web (marca y presentación). Agregar o sacar un producto
  no requiere tocar código.
- **Comparación por clave normalizada.** Los nombres se pasan a minúsculas, se les quitan
  tildes y signos, y recién ahí se comparan con el slug de la web. Así
  `Hondashi (Ajino-moto) x500gr` encuentra `hondashi-ajinomoto-x500gr`.
- **Guardas para no mandar basura.** Si la web no responde, si el sitemap trae menos
  productos de los esperados o si más del 40% de los artículos queda sin precio, no se
  manda la lista: llega un mail de aviso. Una lista de precios a medias es peor que
  ninguna, porque alguien compra con datos viejos.
- **Filas fijas.** Si un artículo desaparece de la web, la fila queda igual con
  "No disponible en la web", así el faltante se nota en vez de pasar desapercibido.
- **Precio de lista vs. transferencia.** Desde agosto la ficha muestra dos precios. Se
  exporta el de lista, que es el que coincide con la planilla de compras. Se puede cambiar
  con `PRECIO_CON_TRANSFERENCIA`.
- **Precios como número** en el Excel, para poder ordenar y hacer cuentas.
- **Credenciales fuera del código:** variables de entorno, con un `.env` de permisos
  restringidos en el servidor.

## Ejecución

```bash
pip install -r requirements.txt
python bot_casachina.py             # scrapea y manda el mail
python bot_casachina.py --sin-mail  # solo arma el Excel en salidas/
```

| Variable | Para qué |
|---|---|
| `MAIL_REMITENTE` | Casilla desde la que se envía |
| `MAIL_PASSWORD` | Contraseña de aplicación |
| `MAIL_DESTINATARIO` | Quién recibe el Excel |
| `CARPETA_SALIDA` | Opcional. Dónde se guarda el Excel (por defecto `salidas/`) |

Si algo falla, el bot manda el aviso y termina con código 1, así queda marcado en rojo en
Actions o en `systemctl status`.

## Tests

```bash
pip install -r requirements-dev.txt
pytest
```

Usan HTML y sitemaps de ejemplo, así que corren sin internet. También corren solos en
GitHub Actions con cada cambio.

## Despliegue

[`desplegar.example.ps1`](desplegar.example.ps1) automatiza la subida a la VM de Google
Cloud: hace backup de la versión anterior, copia por `scp`, **prueba la corrida en el
servidor sin mandar el mail** y muestra el estado del `systemd timer`. Si la prueba falla,
restaura la versión anterior.

Se copia como `desplegar.ps1` (que está en el `.gitignore`) y se completan los datos de la
VM.

## Stack

`Python` · `urllib` · `openpyxl` · `smtplib` · `pytest` · `GitHub Actions` ·
`Google Cloud Compute Engine` · `systemd` · `PowerShell`

---

Hecho por [Zaylene Gascón](https://github.com/Zay016).
