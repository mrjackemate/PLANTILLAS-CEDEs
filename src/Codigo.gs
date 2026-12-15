const CONFIG = {
  // Opcional: si tienes varias hojas con el mismo nombre, pon aquí el ID de "Base_CEDEs".
  // Si queda vacío (""), busca automáticamente el archivo "Base_CEDEs" en Drive.
  ID_HOJA_BASE_CEDES: "",
  NOMBRE_HOJA_BASE_CEDES: "Base_CEDEs",
  NOMBRE_PESTANA_USUARIOS: "Usuarios",

  // Valores por defecto (respaldo si se usa sin sesión multi-CEDE)
  ID_PLANTILLA_SLIDES_DEFAULT: "REEMPLAZAR_CON_ID_PLANTILLA_SLIDES",
  URL_LOGO_DEFAULT: "https://github.com/mrjackemate/PLANTILLAS-CEDEs/blob/main/logo-cede-peto.png?raw=true",
  PREFIJO_DEFAULT: "CEDE_Evento",

  // Rango permitido de fotos por hoja (1 a 4)
  MIN_FOTOS_POR_HOJA: 1,
  MAX_FOTOS_POR_HOJA: 4,
  FOTOS_POR_HOJA_DEFAULT: 3,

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
  SUBTITULO_CURSIVA: true,

  // Recuadro opcional detrás del subtítulo
  RECUADRO_SUBTITULO: true,
  RELLENO_RECUADRO_SUBTITULO: "#F7F5F0",
  BORDE_RECUADRO_SUBTITULO: "#C59B27",
  GROSOR_BORDE_SUBTITULO: 1.5,

  TTL_SESION_SEGUNDOS: 28800 // 8 horas
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("Generador de Hojas — CEDE")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    const rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const payload = JSON.parse(rawBody);
    const accion = String((payload && payload.accion) || "generar").trim();

    let respuesta;
    if (accion === "login") {
      respuesta = manejarLogin_(payload);
    } else if (accion === "setPassword") {
      respuesta = manejarSetPasswordInicial_(payload);
    } else if (accion === "changePassword") {
      respuesta = manejarCambioPasswordAutenticado_(payload);
    } else if (accion === "generar") {
      respuesta = procesarSolicitudWeb(payload);
    } else {
      respuesta = { ok: false, mensaje: "Acción no reconocida por el servidor." };
    }

    return ContentService
      .createTextOutput(JSON.stringify(respuesta))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({
        ok: false,
        mensaje: "Error de comunicación con el servidor: " + err.message
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function obtenerHojaUsuarios_() {
  let ss;
  if (CONFIG.ID_HOJA_BASE_CEDES && CONFIG.ID_HOJA_BASE_CEDES.trim() !== "") {
    ss = SpreadsheetApp.openById(CONFIG.ID_HOJA_BASE_CEDES.trim());
  } else {
    const archivos = DriveApp.getFilesByName(CONFIG.NOMBRE_HOJA_BASE_CEDES);
    if (!archivos.hasNext()) {
      throw new Error("No se encontró la hoja de cálculo '" + CONFIG.NOMBRE_HOJA_BASE_CEDES + "' en Google Drive.");
    }
    ss = SpreadsheetApp.open(archivos.next());
  }

  const hoja = ss.getSheetByName(CONFIG.NOMBRE_PESTANA_USUARIOS);
  if (!hoja) {
    throw new Error("No se encontró la pestaña '" + CONFIG.NOMBRE_PESTANA_USUARIOS + "' dentro de " + CONFIG.NOMBRE_HOJA_BASE_CEDES + ".");
  }
  return hoja;
}

function buscarUsuarioCEDE_(usuarioBuscado) {
  const limpio = String(usuarioBuscado || "").trim().toLowerCase();
  if (!limpio) {
    return null;
  }

  const hoja = obtenerHojaUsuarios_();
  const lastRow = hoja.getLastRow();
  if (lastRow < 2) {
    return null;
  }

  const valores = hoja.getRange(2, 1, lastRow - 1, 9).getValues();
  for (let i = 0; i < valores.length; i++) {
    const fila = valores[i];
    const usuarioFila = String(fila[1] || "").trim().toLowerCase();
    if (usuarioFila === limpio) {
      return {
        filaIndex: i + 2,
        cede: String(fila[0] || "").trim(),
        usuario: String(fila[1] || "").trim(),
        passwordHash: String(fila[2] || "").trim(),
        estadoClave: String(fila[3] || "").trim().toUpperCase(),
        idPlantilla: String(fila[4] || "").trim() || CONFIG.ID_PLANTILLA_SLIDES_DEFAULT,
        urlLogo: String(fila[5] || "").trim() || CONFIG.URL_LOGO_DEFAULT,
        prefijoArchivo: String(fila[6] || "").trim() || CONFIG.PREFIJO_DEFAULT,
        activo: String(fila[7] || "SI").trim().toUpperCase()
      };
    }
  }
  return null;
}

function hashSHA256_(texto) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(texto),
    Utilities.Charset.UTF_8
  );
  return bytes.map(function (b) {
    const v = (b < 0) ? b + 256 : b;
    return ("0" + v.toString(16)).slice(-2);
  }).join("");
}

function crearSesionToken_(registro) {
  const token = Utilities.getUuid();
  const cache = CacheService.getScriptCache();
  const datosSesion = JSON.stringify({
    usuario: registro.usuario,
    cede: registro.cede,
    idPlantilla: registro.idPlantilla,
    urlLogo: registro.urlLogo,
    prefijoArchivo: registro.prefijoArchivo
  });
  cache.put("SESION_CEDE_" + token, datosSesion, CONFIG.TTL_SESION_SEGUNDOS);
  return token;
}

function validarSesionToken_(token) {
  if (!token) {
    return null;
  }
  const cache = CacheService.getScriptCache();
  const raw = cache.get("SESION_CEDE_" + String(token).trim());
  if (!raw) {
    return null;
  }
  const sesion = JSON.parse(raw);
  const registroActual = buscarUsuarioCEDE_(sesion.usuario);
  if (!registroActual || registroActual.activo !== "SI") {
    return null;
  }
  return registroActual;
}

function registrarUltimoAcceso_(filaIndex) {
  try {
    const hoja = obtenerHojaUsuarios_();
    const ahora = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
    hoja.getRange(filaIndex, 9).setValue(ahora);
  } catch (e) {
    Logger.log("Aviso al registrar último acceso: " + e.message);
  }
}

function manejarLogin_(datos) {
  const usuario = (datos && datos.usuario) ? String(datos.usuario).trim() : "";
  const password = (datos && datos.password) ? String(datos.password) : "";

  const registro = buscarUsuarioCEDE_(usuario);
  if (!registro) {
    return { ok: false, mensaje: "Usuario no encontrado." };
  }

  if (registro.activo !== "SI") {
    return { ok: false, mensaje: "Este usuario de CEDE se encuentra inactivo. Contacta al administrador." };
  }

  const requiereCrearClave = !registro.passwordHash || registro.estadoClave === "PENDIENTE" || registro.estadoClave === "RESTABLECER";
  if (requiereCrearClave) {
    return {
      ok: true,
      requiereCrearClave: true,
      usuario: registro.usuario,
      cede: registro.cede,
      urlLogo: registro.urlLogo,
      mensaje: "Este usuario requiere crear o restablecer su contraseña antes de ingresar."
    };
  }

  if (!password) {
    return { ok: false, mensaje: "Ingresa tu contraseña." };
  }

  if (hashSHA256_(password) !== registro.passwordHash) {
    return { ok: false, mensaje: "Contraseña incorrecta." };
  }

  registrarUltimoAcceso_(registro.filaIndex);
  const token = crearSesionToken_(registro);

  return {
    ok: true,
    requiereCrearClave: false,
    token: token,
    cede: registro.cede,
    usuario: registro.usuario,
    urlLogo: registro.urlLogo
  };
}

function manejarSetPasswordInicial_(datos) {
  const usuario = (datos && datos.usuario) ? String(datos.usuario).trim() : "";
  const nuevaPassword = (datos && datos.nuevaPassword) ? String(datos.nuevaPassword) : "";

  if (nuevaPassword.length < 6) {
    return { ok: false, mensaje: "La nueva contraseña debe tener al menos 6 caracteres." };
  }

  const registro = buscarUsuarioCEDE_(usuario);
  if (!registro) {
    return { ok: false, mensaje: "Usuario no encontrado." };
  }

  if (registro.activo !== "SI") {
    return { ok: false, mensaje: "Este usuario de CEDE se encuentra inactivo." };
  }

  const requiereCrearClave = !registro.passwordHash || registro.estadoClave === "PENDIENTE" || registro.estadoClave === "RESTABLECER";
  if (!requiereCrearClave) {
    return { ok: false, mensaje: "Esta cuenta ya tiene una contraseña activa. Inicia sesión y usa 'Cambiar contraseña'." };
  }

  const hoja = obtenerHojaUsuarios_();
  const nuevoHash = hashSHA256_(nuevaPassword);
  const ahora = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");

  hoja.getRange(registro.filaIndex, 3).setValue(nuevoHash);
  hoja.getRange(registro.filaIndex, 4).setValue("ACTIVA");
  hoja.getRange(registro.filaIndex, 9).setValue(ahora);

  registro.passwordHash = nuevoHash;
  registro.estadoClave = "ACTIVA";
  const token = crearSesionToken_(registro);

  return {
    ok: true,
    token: token,
    cede: registro.cede,
    usuario: registro.usuario,
    urlLogo: registro.urlLogo,
    mensaje: "Contraseña configurada correctamente."
  };
}

function manejarCambioPasswordAutenticado_(datos) {
  const token = (datos && datos.token) ? String(datos.token).trim() : "";
  const passwordActual = (datos && datos.passwordActual) ? String(datos.passwordActual) : "";
  const nuevaPassword = (datos && datos.nuevaPassword) ? String(datos.nuevaPassword) : "";

  const registro = validarSesionToken_(token);
  if (!registro) {
    return { ok: false, sesionExpirada: true, mensaje: "Tu sesión expiró o no es válida. Inicia sesión de nuevo." };
  }

  if (!passwordActual) {
    return { ok: false, mensaje: "Escribe tu contraseña actual." };
  }

  if (nuevaPassword.length < 6) {
    return { ok: false, mensaje: "La nueva contraseña debe tener al menos 6 caracteres." };
  }

  if (hashSHA256_(passwordActual) !== registro.passwordHash) {
    return { ok: false, mensaje: "La contraseña actual no coincide." };
  }

  const hoja = obtenerHojaUsuarios_();
  const nuevoHash = hashSHA256_(nuevaPassword);
  const ahora = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");

  hoja.getRange(registro.filaIndex, 3).setValue(nuevoHash);
  hoja.getRange(registro.filaIndex, 4).setValue("ACTIVA");
  hoja.getRange(registro.filaIndex, 9).setValue(ahora);

  registro.passwordHash = nuevoHash;
  const nuevoToken = crearSesionToken_(registro);

  return {
    ok: true,
    token: nuevoToken,
    mensaje: "Contraseña actualizada correctamente."
  };
}

function normalizarFotosPorHoja_(valor) {
  if (valor === undefined || valor === null || String(valor).trim() === "") {
    return { ok: true, valor: CONFIG.FOTOS_POR_HOJA_DEFAULT };
  }

  const texto = String(valor).trim();
  if (!/^-?\d+$/.test(texto)) {
    return {
      ok: false,
      mensaje: "Cantidad de fotos por hoja inválida: escribe un número entero entre 1 y 4."
    };
  }

  const num = Number(texto);
  if (num < CONFIG.MIN_FOTOS_POR_HOJA) {
    return {
      ok: false,
      mensaje: "No se puede pedir menos de 1 foto por página. Corrige el número (mínimo 1, máximo 4)."
    };
  }

  if (num > CONFIG.MAX_FOTOS_POR_HOJA) {
    return {
      ok: false,
      mensaje: "No se puede poner más de 4 fotos por hoja. Corrige el número (mínimo 1, máximo 4)."
    };
  }

  return { ok: true, valor: num };
}

function procesarSolicitudWeb(datos) {
  try {
    let idPlantilla = CONFIG.ID_PLANTILLA_SLIDES_DEFAULT;
    let prefijoArchivo = CONFIG.PREFIJO_DEFAULT;
    let etiquetaUsuario = obtenerEtiquetaUsuario_();

    if (datos && datos.token) {
      const sesion = validarSesionToken_(datos.token);
      if (!sesion) {
        return {
          ok: false,
          sesionExpirada: true,
          mensaje: "Tu sesión ha expirado. Inicia sesión nuevamente para generar hojas."
        };
      }
      idPlantilla = sesion.idPlantilla;
      prefijoArchivo = sesion.prefijoArchivo;
      etiquetaUsuario = sesion.usuario.replace(/[^a-zA-Z0-9._-]/g, "_");
    }

    if (!idPlantilla || idPlantilla === "REEMPLAZAR_CON_ID_PLANTILLA_SLIDES") {
      return {
        ok: false,
        mensaje: "Falta configurar el ID de la plantilla de Google Slides para este CEDE."
      };
    }

    const enlaceCarpeta = (datos && datos.enlaceCarpeta) ? String(datos.enlaceCarpeta).trim() : "";
    const subtituloTexto = (datos && datos.subtitulo) ? String(datos.subtitulo).trim() : "";
    const validacionFotos = normalizarFotosPorHoja_(datos ? datos.fotosPorHoja : undefined);

    if (!validacionFotos.ok) {
      return {
        ok: false,
        mensaje: validacionFotos.mensaje
      };
    }

    const fotosPorHoja = validacionFotos.valor;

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
    const nombreArchivo = prefijoArchivo + "_" + fechaTexto + "_" + etiquetaUsuario;

    // Crear subcarpeta de salida dentro de la carpeta principal del evento
    const nombreSubcarpeta = "Publicacion_FB_" + fechaTexto;
    let subcarpetaSalida;
    try {
      subcarpetaSalida = carpetaPrincipal.createFolder(nombreSubcarpeta);
    } catch (e) {
      return {
        ok: false,
        mensaje: "No se pudo crear la subcarpeta en la carpeta indicada. Verifica que tenga permiso de Editor."
      };
    }

    const copiaFile = DriveApp.getFileById(idPlantilla).makeCopy(nombreArchivo, subcarpetaSalida);
    const idGenerada = copiaFile.getId();
    const presGenerada = SlidesApp.openById(idGenerada);

    const anchoTotal = presGenerada.getPageWidth();
    const altoTotal = presGenerada.getPageHeight();
    const slideBase = presGenerada.getSlides()[0];

    const lotes = [];
    for (let i = 0; i < fotos.length; i += fotosPorHoja) {
      lotes.push(fotos.slice(i, i + fotosPorHoja));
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
      fotosPorHoja: fotosPorHoja,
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
  if (CONFIG.RECUADRO_SUBTITULO) {
    const recuadro = slide.insertShape(
      SlidesApp.ShapeType.RECTANGLE,
      cajaSub.left,
      cajaSub.top,
      cajaSub.width,
      cajaSub.height
    );
    if (CONFIG.RELLENO_RECUADRO_SUBTITULO) {
      recuadro.getFill().setSolidFill(CONFIG.RELLENO_RECUADRO_SUBTITULO);
    } else {
      recuadro.getFill().setTransparent();
    }
    if (CONFIG.BORDE_RECUADRO_SUBTITULO) {
      recuadro.getBorder().getLineFill().setSolidFill(CONFIG.BORDE_RECUADRO_SUBTITULO);
      recuadro.getBorder().setWeight(CONFIG.GROSOR_BORDE_SUBTITULO);
    } else {
      recuadro.getBorder().setTransparent();
    }
  }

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
