# Guía de implementación por CEDE

Instrucciones para habilitar la herramienta en una sede a partir de su plantilla y el código en `src/`.

## 1. Preparar la plantilla del CEDE
1. Abre o duplica la plantilla vertical base de Google Slides correspondiente a la sede.
2. Ajusta el encabezado, nombre del CEDE o elementos institucionales de la diapositiva base según corresponda.
3. Copia el **ID de la presentación** desde la barra de direcciones de Google Slides (la cadena entre `/d/` y `/edit`).

## 2. Configurar Google Apps Script
1. En la presentación plantilla, abre **Extensiones > Apps Script** (o abre el proyecto vinculado).
2. Copia el contenido de `src/Codigo.gs` en el archivo de script y reemplaza `ID_PLANTILLA_SLIDES` por el ID de la plantilla de la sede.
3. Crea un archivo HTML llamado `Index` (`Index.html`) y pega el contenido de `src/Index.html`.
4. En el menú lateral izquierdo de Apps Script, junto a **Servicios**, agrega **Google Slides API** (`Slides`).
5. Guarda el proyecto (`Ctrl + S` / `Cmd + S`).

## 3. Publicar la Web App
1. Haz clic en **Implementar > Nueva implementación**.
2. Selecciona el tipo **Aplicación web**.
3. Define quién ejecuta y quién tiene acceso según los lineamientos de la sede o cuenta institucional, y pulsa **Implementar**.
4. Autoriza los permisos solicitados por Google y copia la URL de la aplicación web para compartirla con el personal designado.
