const CONFIG = {
  // Reemplaza por el ID de la presentación plantilla de cada CEDE
  ID_PLANTILLA_SLIDES: "REEMPLAZAR_CON_ID_PLANTILLA_SLIDES",
  MAX_FOTOS_POR_HOJA: 3,

  // Márgenes y separación sobre el lienzo vertical
  MARGEN_X: 55,
  MARGEN_SUPERIOR: 175,
  MARGEN_INFERIOR: 135,
  SEPARACION: 18,

  // Subtítulo único por hoja (debajo de las fotos)
  ALTO_SUBTITULO: 78,
  SEPARACION_FOTOS_SUBTITULO: 12,
  TAMANO_FUENTE_SUBTITULO: 24,
  COLOR_TEXTO_SUBTITULO: "#1A1A1A",
  FUENTE_SUBTITULO: "Georgia",
  SUBTITULO_CURSIVA: true
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("Generador de Hojas — CEDE")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function procesarSolicitudWeb(datos) {
  try {
    const enlaceCarpeta = (datos && datos.enlaceCarpeta) ? String(datos.enlaceCarpeta).trim() : "";
    const subtituloTexto = (datos && datos.subtitulo) ? String(datos.subtitulo).trim() : "";

    const idCarpeta = extraerIdCarpeta_(enlaceCarpeta);
    if (!idCarpeta) {
      return {
        ok: false,
        mensaje: "No se pudo extraer un ID de carpeta válido. Revisa que hayas pegado el enlace completo de Google Drive."
      };
    }

    let carpetaPrincipal;
    try {
      carpetaPrincipal = DriveApp.getFolderById(idCarpeta);
    } catch (e) {
      return {
        ok: false,
        mensaje: "No se pudo abrir la carpeta indicada. Verifica que el enlace sea de una carpeta y que la cuenta tenga acceso."
      };
    }

    const fotos = obtenerImagenesOrdenadas_(carpetaPrincipal);
    if (fotos.length === 0) {
      return {
        ok: false,
        mensaje: "No se encontraron imágenes válidas (JPG, PNG o WEBP) en esa carpeta."
      };
    }

    const fechaTexto = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd_HHmm");
    const etiquetaUsuario = obtenerEtiquetaUsuario_();
    const nombreArchivo = "CEDE_Evento_" + fechaTexto + "_" + etiquetaUsuario;

    // Crear subcarpeta de salida dentro de la carpeta principal del evento
    const nombreSubcarpeta = "Publicacion_FB_" + fechaTexto;
    const subcarpetaSalida = carpetaPrincipal.createFolder(nombreSubcarpeta);

    const copiaFile = DriveApp.getFileById(CONFIG.ID_PLANTILLA_SLIDES).makeCopy(nombreArchivo, subcarpetaSalida);
    const idGenerada = copiaFile.getId();
    const presGenerada = SlidesApp.openById(idGenerada);

    const anchoTotal = presGenerada.getPageWidth();
    const altoTotal = presGenerada.getPageHeight();
    const slideBase = presGenerada.getSlides()[0];

    const lotes = [];
    for (let i = 0; i < fotos.length; i += CONFIG.MAX_FOTOS_POR_HOJA) {
      lotes.push(fotos.slice(i, i + CONFIG.MAX_FOTOS_POR_HOJA));
    }

    let omitidas = 0;
    let hojasGeneradas = 0;

    for (let indiceLote = 0; indiceLote < lotes.length; indiceLote++) {
      const grupoFotos = lotes[indiceLote];
      const slideActual = (indiceLote === 0) ? slideBase : slideBase.duplicate();
      const layout = calcularLayoutHoja_(anchoTotal, altoTotal, grupoFotos.length, Boolean(subtituloTexto));

      for (let idx = 0; idx < grupoFotos.length; idx++) {
        const archivoFoto = grupoFotos[idx];
        const cajaFoto = layout.cajasFotos[idx];
        try {
          const imagenInsertada = slideActual.insertImage(archivoFoto.getBlob());
          ajustarImagenEnCaja_(imagenInsertada, cajaFoto);
        } catch (e) {
          omitidas++;
          Logger.log("ERROR en archivo: " + archivoFoto.getName() + " -> " + e.message);
        }
      }

      if (subtituloTexto && layout.cajaSubtitulo) {
        insertarSubtituloHoja_(slideActual, subtituloTexto, layout.cajaSubtitulo);
      }

      hojasGeneradas++;
    }

    presGenerada.saveAndClose();

    // Exportar cada diapositiva como imagen dentro de la subcarpeta (requiere activar Google Slides API en Servicios)
    const presExport = SlidesApp.openById(idGenerada);
    const hojas = presExport.getSlides();
    let imagenesExportadas = 0;

    for (let i = 0; i < hojas.length; i++) {
      const pageId = hojas[i].getObjectId();
      const miniatura = Slides.Presentations.Pages.getThumbnail(idGenerada, pageId, {
        "thumbnailProperties.thumbnailSize": "LARGE",
        "thumbnailProperties.mimeType": "PNG"
      });

      if (miniatura && miniatura.contentUrl) {
        const respImg = UrlFetchApp.fetch(miniatura.contentUrl);
        const numTexto = String(i + 1).padStart(2, "0");
        const blobImg = respImg.getBlob().setName("Hoja_" + numTexto + ".png");
        subcarpetaSalida.createFile(blobImg);
        imagenesExportadas++;
      }
    }

    return {
      ok: true,
      nombreArchivo: nombreArchivo,
      nombreSubcarpeta: nombreSubcarpeta,
      urlSubcarpeta: subcarpetaSalida.getUrl(),
      urlPresentacion: copiaFile.getUrl(),
      totalFotos: fotos.length,
      hojasGeneradas: hojasGeneradas,
      imagenesExportadas: imagenesExportadas,
      subtitulo: subtituloTexto || "(ninguno)",
      omitidas: omitidas
    };
  } catch (err) {
    return {
      ok: false,
      mensaje: "Error inesperado al generar las hojas: " + err.message
    };
  }
}

function extraerIdCarpeta_(texto) {
  if (!texto) {
    return "";
  }
  const limpio = texto.trim();

  const matchFolder = limpio.match(/\/folders\/([a-zA-Z0-9_-]+)/);
  if (matchFolder && matchFolder[1]) {
    return matchFolder[1];
  }

  const matchParamId = limpio.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (matchParamId && matchParamId[1]) {
    return matchParamId[1];
  }

  const matchDirecto = limpio.match(/^([a-zA-Z0-9_-]{10,})$/);
  return matchDirecto ? matchDirecto[1] : "";
}

function obtenerEtiquetaUsuario_() {
  try {
    const email = Session.getActiveUser().getEmail();
    if (!email) {
      return "usuario";
    }
    const parteLocal = email.split("@")[0].replace(/[^a-zA-Z0-9._-]/g, "_");
    return parteLocal || "usuario";
  } catch (e) {
    return "usuario";
  }
}

function obtenerImagenesOrdenadas_(carpeta) {
  const tiposPermitidos = ["image/jpeg", "image/jpg", "image/png", "image/webp"];
  const archivos = [];
  const iter = carpeta.getFiles();

  while (iter.hasNext()) {
    const file = iter.next();
    if (tiposPermitidos.indexOf(file.getMimeType().toLowerCase()) !== -1) {
      archivos.push(file);
    }
  }

  archivos.sort((a, b) => a.getName().localeCompare(b.getName(), undefined, { sensitivity: "base" }));
  return archivos;
}

function calcularLayoutHoja_(anchoTotal, altoTotal, cantidadFotos, tieneSubtitulo) {
  const x1 = CONFIG.MARGEN_X;
  const anchoDisp = Math.max(100, anchoTotal - (CONFIG.MARGEN_X * 2));
  const y1Base = CONFIG.MARGEN_SUPERIOR;
  const y2Base = altoTotal - CONFIG.MARGEN_INFERIOR;

  const reservaSubtitulo = tieneSubtitulo
    ? (CONFIG.SEPARACION_FOTOS_SUBTITULO + CONFIG.ALTO_SUBTITULO)
    : 0;

  const altoFotosTotal = Math.max(100, (y2Base - y1Base) - reservaSubtitulo);
  const cajasFotos = [];

  if (cantidadFotos === 1) {
    const altoCaja = altoFotosTotal * 0.92;
    const yCentrado = y1Base + ((altoFotosTotal - altoCaja) / 2);
    cajasFotos.push({ left: x1, top: yCentrado, width: anchoDisp, height: altoCaja });
  } else {
    const altoHueco = (altoFotosTotal - (CONFIG.SEPARACION * (cantidadFotos - 1))) / cantidadFotos;
    for (let i = 0; i < cantidadFotos; i++) {
      const top = y1Base + (i * (altoHueco + CONFIG.SEPARACION));
      cajasFotos.push({
        left: x1,
        top: top,
        width: anchoDisp,
        height: altoHueco
      });
    }
  }

  const cajaSubtitulo = tieneSubtitulo
    ? {
        left: x1,
        top: y1Base + altoFotosTotal + CONFIG.SEPARACION_FOTOS_SUBTITULO,
        width: anchoDisp,
        height: CONFIG.ALTO_SUBTITULO
      }
    : null;

  return { cajasFotos: cajasFotos, cajaSubtitulo: cajaSubtitulo };
}

function ajustarImagenEnCaja_(imagen, caja) {
  const natWidth = imagen.getWidth();
  const natHeight = imagen.getHeight();
  const ratioFoto = natWidth / natHeight;
  const ratioCaja = caja.width / caja.height;

  let finalWidth;
  let finalHeight;

  if (ratioFoto > ratioCaja) {
    finalWidth = caja.width;
    finalHeight = caja.width / ratioFoto;
  } else {
    finalHeight = caja.height;
    finalWidth = caja.height * ratioFoto;
  }

  const offsetX = caja.left + ((caja.width - finalWidth) / 2);
  const offsetY = caja.top + ((caja.height - finalHeight) / 2);

  imagen.setWidth(finalWidth)
        .setHeight(finalHeight)
        .setLeft(offsetX)
        .setTop(offsetY);
}

function insertarSubtituloHoja_(slide, texto, cajaSub) {
  const cuadro = slide.insertTextBox(texto, cajaSub.left, cajaSub.top, cajaSub.width, cajaSub.height);
  cuadro.setContentAlignment(SlidesApp.ContentAlignment.MIDDLE);

  const parrafos = cuadro.getText().getParagraphs();
  for (let i = 0; i < parrafos.length; i++) {
    parrafos[i].getRange().getParagraphStyle().setParagraphAlignment(SlidesApp.ParagraphAlignment.CENTER);
  }

  const estiloTexto = cuadro.getText().getTextStyle();
  estiloTexto.setFontFamily(CONFIG.FUENTE_SUBTITULO)
             .setFontSize(CONFIG.TAMANO_FUENTE_SUBTITULO)
             .setBold(true)
             .setItalic(CONFIG.SUBTITULO_CURSIVA);
  estiloTexto.getForegroundColor().setSolidColor(CONFIG.COLOR_TEXTO_SUBTITULO);
}
