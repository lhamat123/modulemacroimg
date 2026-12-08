# Checklist de visibilidad (SEO)

La página ya incluye: título y descripción, canonical, Open Graph / Twitter, JSON-LD (WebSite, WebPage, SoftwareSourceCode, FAQPage, HowTo), hreflang, sitemap con imagen y favicon. Falta lo que solo puedes hacer tú:

## 1. En GitHub (5 minutos, lo que más ayuda)
- **About** del repo (rueda dentada junto a «About»):
  - Description: `Macro VBA para Word: pone el ajuste de texto Cuadrado a todas las imágenes de una vez`
  - Website: `https://lhamat123.github.io/convimgcuadradaword/`
  - Topics: `word`, `vba`, `macro`, `microsoft-word`, `vba-macros`, `images`, `text-wrapping`, `productivity`, `spanish`
- Sube `og-image.png` en *Settings › General › Social preview* para que el enlace se vea bien al compartirlo.

## 2. Google Search Console
1. Entra en https://search.google.com/search-console y añade la propiedad **Prefijo de URL**: `https://lhamat123.github.io/convimgcuadradaword/`.
2. Verifica con la etiqueta HTML: copia el `<meta name="google-site-verification" ...>` dentro del `<head>` de `index.html`, sube y pulsa Verificar.
3. *Sitemaps* › añade `sitemap.xml`.
4. *Inspección de URL* › pega la URL › **Solicitar indexación**.
5. Haz lo mismo en Bing Webmaster Tools (puedes importar desde Google).

> `robots.txt` en un sitio de proyecto de GitHub Pages no está en la raíz del dominio, así que los buscadores no lo leen. Por eso el paso 3 (enviar el sitemap a mano) es necesario.

## 3. Enlaces entrantes (lo que de verdad posiciona)
- Enlaza esta página desde tus otros proyectos: el carrusel «Otros proyectos» de `ads-stock` (`ads.json`) y el README de `rotar-imagenes-word`. Añade una entrada nueva con esta web.
- Pon el enlace en tu perfil de GitHub (README del perfil).
- Comparte en foros y comunidades donde se pregunta esto: Microsoft Q&A, r/Word, r/vba, StackOverflow en español, Foros del Web. Responde preguntas reales («cómo poner ajuste cuadrado a todas las imágenes») y enlaza la solución.

## 4. Mantenimiento
- Al cambiar algo importante, actualiza `lastmod` en `sitemap.xml`.
- Un título corto con la frase que la gente busca («ajuste cuadrado a todas las imágenes Word») ya está puesto; no lo cambies sin motivo.
