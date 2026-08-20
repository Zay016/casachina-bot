# Bot de precios — Casa China

Bot en Python que arma todos los días la lista de precios de un proveedor mayorista y la
manda por correo en un Excel. Corre solo en una VM de Google Cloud.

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
resultados poco relacionados y —lo grave— **deja afuera productos que sí existen**. Así se
venían perdiendo artículos de la lista histórica sin que nadie lo notara.

La solución fue dar vuelta el enfoque: en vez de preguntarle a la web qué encuentra, se lee
el `sitemap.xml`, que lista el catálogo **completo**, se decide localmente qué productos
corresponden y recién ahí se consulta la ficha de cada uno.

> La búsqueda pasó a ser exhaustiva y dejó de depender de cómo rankee el sitio.

## Cómo funciona

```
        systemd timer (07:30 ART)
                  │
                  ▼
          Leer sitemap.xml            ◄── catálogo completo
                  │
                  ▼
     Matchear contra la lista de productos
       (normalización de texto, sin tildes,
        comparación por clave)
                  │
                  ▼
       Consultar la ficha de cada producto
        (todas las presentaciones y precios)
                  │
                  ▼
            pandas → Excel
                  │
                  ▼
          SMTP → correo con adjunto
```

## Detalles que importan

- **Guarda de mínimos.** Si el sitemap trae menos productos de los esperados, el bot
  **aborta y avisa** en vez de mandar una lista incompleta. Una lista de precios a medias
  es peor que ninguna: alguien compra con datos viejos.
- **Comparación por clave normalizada.** Los nombres se pasan a minúsculas, se les quitan
  tildes y signos, y recién ahí se comparan. Así "Fideos Harusame" matchea aunque en la web
  esté escrito distinto.
- **Todas las presentaciones.** Se carga el nombre del producto sin gramaje y el bot trae
  todas las variantes con su precio actual. Agregar un producto nuevo es agregar una línea
  a una lista.
- **Credenciales fuera del código:** `os.environ`, con un `.env` de permisos restringidos
  en el servidor.

## Ejecución

```bash
pip install -r requirements.txt
python bot_casachina.py
```

| Variable | Para qué |
|---|---|
| `MAIL_REMITENTE` | Casilla desde la que se envía |
| `MAIL_PASSWORD` | Contraseña de aplicación |
| `MAIL_DESTINATARIO` | Quién recibe el Excel |

## Despliegue

`desplegar.ps1` automatiza la subida a la VM de Google Cloud: hace backup de la versión
anterior, copia por `scp`, **prueba la corrida en el servidor sin mandar el mail** y
muestra el estado del `systemd timer`. Si la prueba falla, la versión vieja sigue intacta.

## Stack

`Python` · `urllib` · `pandas` · `openpyxl` · `smtplib` · `Google Cloud Compute Engine` ·
`systemd` · `PowerShell`

---

Hecho por [Zaylene Gascón](https://github.com/Zay016).
