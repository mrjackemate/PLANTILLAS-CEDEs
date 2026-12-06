# Generador de Hojas de Eventos — CEDE Peto

Aplicación web desarrollada en **Google Apps Script** (`HtmlService` y `SlidesApp`) para automatizar la creación de hojas de difusión visual y su exportación en formato **PNG** a partir de carpetas fotográficas de **Google Drive** en el **Centro de Desarrollo Educativo (CEDE Peto)**.

## Propósito y beneficio operativo

* **Estandarización visual:** Aplica la plantilla institucional de CEDE Peto y ajusta automáticamente las fotografías respetando proporciones, márgenes y subtítulo centrado en recuadro.
* **Selección flexible por hoja:** Permite elegir entre **1 y 4 fotografías por hoja** según el tipo de evento y el ritmo visual deseado, validando el rango permitido antes de generar.
* **Entrega lista para difusión:** Crea automáticamente una subcarpeta (`Publicacion_FB_...`) dentro de la carpeta del evento con la presentación de Google Slides y las imágenes `Hoja_01.png`, `Hoja_02.png`, etc., listas para publicar.
* **Ahorro de tiempo operativo:** Reduce el armado manual diapositiva por diapositiva, la descarga o captura individual de imágenes y el renombrado repetitivo.

## Flujo de uso

1. Ingresar el **enlace de la carpeta de Google Drive** con las fotografías seleccionadas del evento.
2. Escribir el **subtítulo** que aparecerá en el recuadro inferior (opcional; si se deja vacío, se omite el recuadro).
3. Indicar **cuántas fotos por hoja** se desean (mínimo `1`, máximo `4`).
4. Hacer clic en **Generar hojas** y abrir los enlaces generados hacia la subcarpeta y la presentación.

## Créditos y alcance

CEDE Peto · Diseño y desarrollo: Ing. José Luis Sánchez Conrado · Uso interno para difusión educativa © 2026
