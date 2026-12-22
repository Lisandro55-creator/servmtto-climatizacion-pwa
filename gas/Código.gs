const SHEET_ID = ""; // Opcional: deja vacío si está vinculado a la hoja
const CARPETA_FOTOS_ID = "15pX0y5EiE1-3hQFoYS0cnFGbJDi1IYED"; // Carpeta de Drive para fotos de mantenimiento

function obtenerSpreadsheet_() {
  return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    if (params.payload) {
      const result = procesarAccionPost(JSON.parse(params.payload));
      return ContentService.createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const ss = obtenerSpreadsheet_();
    const equipos = leerHojaComoObjetos_(ss, "Equipos");
    const servicios = leerHojaComoObjetos_(ss, "Servicios");
    const usuarios = leerHojaComoObjetos_(ss, "Usuarios");
    const partesCatalogo = leerHojaComoObjetos_(ss, "Partes_Catalogo");
    const equipoPartes = leerHojaComoObjetos_(ss, "Equipo_Partes");

    const serviciosNorm = servicios.map(function(s) {
      const fotosRaw = s.fotos_urls || s.fotosUrls || s.fotos || "";
      const fotosUrls = String(fotosRaw)
        .split(/[\n,|]+/)
        .map(function(u) { return u.trim(); })
        .filter(Boolean);

      return Object.assign({}, s, {
        idServicio: s.idServicio || s.id_servicio || s.id || "",
        codigo: s.codigo || "",
        equipo: s.equipo || "",
        motivoOSrvicio: s.motivoOSrvicio || s.motivo_o_servicio || s.motivo || "",
        fechaServicio: s.fechaServicio || s.fecha_servicio || "",
        proximaActividad: s.proximaActividad || s.proxima_actividad || "",
        fechaProximaActividad: s.fechaProximaActividad || s.fecha_proxima_actividad || "",
        observaciones: s.observaciones || "",
        usuario: s.usuario || "",
        prioridad: s.prioridad || "",
        descripcion: s.descripcion || "",
        fotosUrls: fotosUrls
      });
    });

    return ContentService.createTextOutput(JSON.stringify({
      ok: true,
      equipos: equipos,
      servicios: serviciosNorm,
      usuarios: usuarios,
      partesCatalogo: partesCatalogo,
      equipoPartes: equipoPartes
    })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      ok: false,
      error: err.message || String(err)
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const payload = JSON.parse(raw);
    const result = procesarAccionPost(payload);
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      ok: false,
      error: err.message || String(err)
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function procesarAccionPost(data) {
  const action = (data && data.action) || "";
  if (action === "guardarServicio") return manejarGuardarServicio(data);
  if (action === "editarServicio") return manejarEditarServicio(data);
  if (action === "eliminarServicio") return manejarEliminarServicio(data);
  if (action === "guardarEquipo" || action === "editarEquipo") return manejarGuardarEquipo(data, action === "editarEquipo");
  if (action === "guardarUsuario") return manejarGuardarUsuario(data);
  if (action === "guardarParteCatalogo") return manejarGuardarParteCatalogo(data);
  if (action === "eliminarParteCatalogo") return manejarEliminarParteCatalogo(data);
  if (action === "asignarRepuestoEquipo") return manejarAsignarRepuestoEquipo(data);
  if (action === "editarRepuestoEquipo") return manejarEditarRepuestoEquipo(data);
  if (action === "eliminarRepuestoEquipo") return manejarEliminarRepuestoEquipo(data);
  if (action === "enviarResumenHistorialCorreo") return manejarEnviarResumenHistorialCorreo(data);
  return { ok: false, error: "Acción no reconocida: " + action };
}

function manejarGuardarServicio(data) {
  const ss = obtenerSpreadsheet_();
  const eq = data.equipo || {};
  const srv = data.servicio || {};
  const fotos = Array.isArray(data.fotos) ? data.fotos : [];

  const urlsSubidas = subirFotosADrive_(fotos, eq.codigo || "EQ", srv.fechaServicio || "");
  const fotosTexto = urlsSubidas.join(" | ");

  const hojaSrv = obtenerOCrearHoja_(ss, "Servicios", [
    "idServicio", "codigo", "equipo", "motivoOSrvicio", "fechaServicio",
    "proximaActividad", "fechaProximaActividad", "observaciones", "usuario",
    "prioridad", "descripcion", "fotos_urls"
  ]);

  const headers = hojaSrv.getRange(1, 1, 1, hojaSrv.getLastColumn()).getValues()[0];
  let colFotos = headers.indexOf("fotos_urls") + 1;
  if (colFotos === 0) {
    colFotos = headers.length + 1;
    hojaSrv.getRange(1, colFotos).setValue("fotos_urls");
  }

  const fila = headers.map(function(h) {
    if (h === "idServicio" || h === "id_servicio") return srv.idServicio || ("SRV-" + Date.now());
    if (h === "codigo") return srv.codigo || eq.codigo || "";
    if (h === "equipo") return srv.equipo || eq.equipo || "";
    if (h === "motivoOSrvicio" || h === "motivo_o_servicio") return srv.motivoOSrvicio || "";
    if (h === "fechaServicio" || h === "fecha_servicio") return srv.fechaServicio || "";
    if (h === "proximaActividad" || h === "proxima_actividad") return srv.proximaActividad || "";
    if (h === "fechaProximaActividad" || h === "fecha_proxima_actividad") return srv.fechaProximaActividad || "";
    if (h === "observaciones") return srv.observaciones || "";
    if (h === "usuario") return srv.usuario || "";
    if (h === "prioridad") return srv.prioridad || "";
    if (h === "descripcion") return srv.descripcion || "";
    if (h === "fotos_urls" || h === "fotosUrls" || h === "fotos") return fotosTexto;
    return srv[h] || "";
  });

  hojaSrv.appendRow(fila);
  actualizarEquipoEnHoja_(ss, eq);

  return {
    ok: true,
    message: urlsSubidas.length
      ? ("Servicio guardado con " + urlsSubidas.length + " foto(s)")
      : "Servicio guardado correctamente",
    fotosUrls: urlsSubidas
  };
}

function subirFotosADrive_(fotos, codigoEquipo, fechaStr) {
  if (!fotos || !fotos.length) return [];
  if (!CARPETA_FOTOS_ID || CARPETA_FOTOS_ID.indexOf("REEMPLAZA_") === 0) {
    throw new Error("Configura CARPETA_FOTOS_ID en Código.gs para guardar las fotos en Google Drive.");
  }

  const carpetaBase = DriveApp.getFolderById(CARPETA_FOTOS_ID);
  const subNombre = String(codigoEquipo || "EQUIPO").replace(/[^\w\-]/g, "_");
  const carpetas = carpetaBase.getFoldersByName(subNombre);
  const carpetaEq = carpetas.hasNext() ? carpetas.next() : carpetaBase.createFolder(subNombre);

  const urls = [];
  for (let i = 0; i < fotos.length; i++) {
    const f = fotos[i];
    if (!f || !f.base64) continue;
    const bytes = Utilities.base64Decode(f.base64);
    const limpiaFecha = String(fechaStr || "").replace(/[^\w\-]/g, "_");
    const nombreArchivo = subNombre + "_" + (limpiaFecha ? limpiaFecha + "_" : "") + (i + 1) + ".jpg";
    const blob = Utilities.newBlob(bytes, "image/jpeg", nombreArchivo);
    const archivo = carpetaEq.createFile(blob);

    try {
      archivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (_) {}

    urls.push("https://lh3.googleusercontent.com/d/" + archivo.getId());
  }
  return urls;
}

function actualizarEquipoEnHoja_(ss, eq) {
  if (!eq || !eq.codigo) return;
  const hoja = ss.getSheetByName("Equipos");
  if (!hoja) return;
  const data = hoja.getDataRange().getValues();
  if (data.length < 2) return;
  const headers = data[0];
  const idxCodigo = headers.indexOf("codigo");
  if (idxCodigo === -1) return;

  for (let r = 1; r < data.length; r++) {
    if (String(data[r][idxCodigo]).trim().toLowerCase() === String(eq.codigo).trim().toLowerCase()) {
      for (let c = 0; c < headers.length; c++) {
        const h = headers[c];
        if (h !== "codigo" && Object.prototype.hasOwnProperty.call(eq, h)) {
          hoja.getRange(r + 1, c + 1).setValue(eq[h]);
        }
      }
      break;
    }
  }
}

function manejarEditarServicio(data) {
  const ss = obtenerSpreadsheet_();
  const srv = data.servicio || {};
  const hoja = ss.getSheetByName("Servicios");
  if (!hoja) return { ok: false, error: "No existe la hoja Servicios" };
  const values = hoja.getDataRange().getValues();
  const headers = values[0];
  const idxId = headers.indexOf("idServicio");
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][idxId]) === String(srv.idServicio)) {
      for (let c = 0; c < headers.length; c++) {
        const h = headers[c];
        if (h !== "idServicio" && Object.prototype.hasOwnProperty.call(srv, h)) {
          hoja.getRange(r + 1, c + 1).setValue(srv[h]);
        }
      }
      return { ok: true, message: "Registro actualizado" };
    }
  }
  return { ok: false, error: "Registro no encontrado" };
}

function manejarEliminarServicio(data) {
  const ss = obtenerSpreadsheet_();
  const hoja = ss.getSheetByName("Servicios");
  if (!hoja) return { ok: false, error: "No existe la hoja Servicios" };
  const values = hoja.getDataRange().getValues();
  const headers = values[0];
  const idxId = headers.indexOf("idServicio");
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][idxId]) === String(data.idServicio)) {
      hoja.deleteRow(r + 1);
      return { ok: true, message: "Registro eliminado" };
    }
  }
  return { ok: false, error: "Registro no encontrado" };
}

function manejarGuardarEquipo(data, esEdicion) {
  const ss = obtenerSpreadsheet_();
  const eq = data.equipo || {};
  const hoja = ss.getSheetByName("Equipos");
  if (!hoja) return { ok: false, error: "No existe la hoja Equipos" };
  const values = hoja.getDataRange().getValues();
  const headers = values[0];
  const idxCodigo = headers.indexOf("codigo");

  if (esEdicion) {
    actualizarEquipoEnHoja_(ss, eq);
    return { ok: true, message: "Equipo actualizado" };
  }
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][idxCodigo]).trim().toLowerCase() === String(eq.codigo).trim().toLowerCase()) {
      return { ok: false, error: "Ya existe un equipo con ese código" };
    }
  }
  hoja.appendRow(headers.map(function(h) { return eq[h] || ""; }));
  return { ok: true, message: "Equipo creado" };
}

function manejarGuardarUsuario(data) {
  const ss = obtenerSpreadsheet_();
  const u = data.usuarioObj || {};
  const hoja = ss.getSheetByName("Usuarios");
  if (!hoja) return { ok: false, error: "No existe la hoja Usuarios" };
  const values = hoja.getDataRange().getValues();
  const headers = values[0];
  const idxUsr = headers.indexOf("usuario");
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][idxUsr]).trim().toLowerCase() === String(u.usuario).trim().toLowerCase()) {
      for (let c = 0; c < headers.length; c++) {
        const h = headers[c];
        if (Object.prototype.hasOwnProperty.call(u, h)) hoja.getRange(r + 1, c + 1).setValue(u[h]);
      }
      return { ok: true, message: "Usuario actualizado" };
    }
  }
  hoja.appendRow(headers.map(function(h) { return u[h] || ""; }));
  return { ok: true, message: "Usuario creado" };
}

function manejarGuardarParteCatalogo(data) {
  const ss = obtenerSpreadsheet_();
  const p = data.parte || {};
  const hoja = ss.getSheetByName("Partes_Catalogo");
  if (!hoja) return { ok: false, error: "No existe la hoja Partes_Catalogo" };
  const values = hoja.getDataRange().getValues();
  const headers = values[0];
  const idxId = headers.indexOf("idParte");
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][idxId]).trim().toLowerCase() === String(p.idParte).trim().toLowerCase()) {
      for (let c = 0; c < headers.length; c++) {
        const h = headers[c];
        if (Object.prototype.hasOwnProperty.call(p, h)) hoja.getRange(r + 1, c + 1).setValue(p[h]);
      }
      return { ok: true, message: "Repuesto actualizado en catálogo" };
    }
  }
  hoja.appendRow(headers.map(function(h) { return p[h] || ""; }));
  return { ok: true, message: "Repuesto agregado al catálogo" };
}

function manejarEliminarParteCatalogo(data) {
  const ss = obtenerSpreadsheet_();
  const hoja = ss.getSheetByName("Partes_Catalogo");
  if (!hoja) return { ok: false, error: "No existe la hoja Partes_Catalogo" };
  const values = hoja.getDataRange().getValues();
  const headers = values[0];
  const idxId = headers.indexOf("idParte");
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][idxId]).trim().toLowerCase() === String(data.idParte).trim().toLowerCase()) {
      hoja.deleteRow(r + 1);
      return { ok: true, message: "Repuesto eliminado del catálogo" };
    }
  }
  return { ok: false, error: "Repuesto no encontrado" };
}

function manejarAsignarRepuestoEquipo(data) {
  const ss = obtenerSpreadsheet_();
  const hoja = ss.getSheetByName("Equipo_Partes");
  if (!hoja) return { ok: false, error: "No existe la hoja Equipo_Partes" };
  const headers = hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0];
  const obj = {
    idVinculo: "VINC-" + Date.now(),
    codigo: data.codigo || "",
    idParte: data.idParte || "",
    cantidad: data.cantidad || 1,
    nota: data.nota || "",
    usuario: data.usuario || ""
  };
  hoja.appendRow(headers.map(function(h) { return obj[h] || ""; }));
  return { ok: true, message: "Repuesto asignado al equipo" };
}

function manejarEditarRepuestoEquipo(data) {
  const ss = obtenerSpreadsheet_();
  const hoja = ss.getSheetByName("Equipo_Partes");
  if (!hoja) return { ok: false, error: "No existe la hoja Equipo_Partes" };
  const values = hoja.getDataRange().getValues();
  const headers = values[0];
  const idxId = headers.indexOf("idVinculo");
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][idxId]) === String(data.idVinculo)) {
      const idxCant = headers.indexOf("cantidad");
      const idxNota = headers.indexOf("nota");
      if (idxCant !== -1) hoja.getRange(r + 1, idxCant + 1).setValue(data.cantidad);
      if (idxNota !== -1) hoja.getRange(r + 1, idxNota + 1).setValue(data.nota);
      return { ok: true, message: "Repuesto actualizado" };
    }
  }
  return { ok: false, error: "Vínculo no encontrado" };
}

function manejarEliminarRepuestoEquipo(data) {
  const ss = obtenerSpreadsheet_();
  const hoja = ss.getSheetByName("Equipo_Partes");
  if (!hoja) return { ok: false, error: "No existe la hoja Equipo_Partes" };
  const values = hoja.getDataRange().getValues();
  const headers = values[0];
  const idxId = headers.indexOf("idVinculo");
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][idxId]) === String(data.idVinculo)) {
      hoja.deleteRow(r + 1);
      return { ok: true, message: "Repuesto quitado del equipo" };
    }
  }
  return { ok: false, error: "Vínculo no encontrado" };
}

function manejarEnviarResumenHistorialCorreo(data) {
  const ss = obtenerSpreadsheet_();
  const usuarios = leerHojaComoObjetos_(ss, "Usuarios");
  const solicitante = String(data.solicitadoPorUsuario || "").trim().toLowerCase();
  const usr = usuarios.find(function(u) {
    return String(u.usuario || "").trim().toLowerCase() === solicitante;
  });
  const destino = (usr && usr.correo) ? String(usr.correo).trim() : "";
  if (!destino) return { ok: false, error: "El usuario no tiene correo registrado en la hoja Usuarios" };

  const registros = Array.isArray(data.registros) ? data.registros : [];
  const cuerpoLineas = registros.map(function(r, i) {
    return (i + 1) + ". " + (r.fechaServicio || "") + " - " + (r.motivoOSrvicio || "Servicio") +
      "\n   Desc: " + (r.descripcion || r.observaciones || "Sin descripción") +
      "\n   Reportado por: " + (r.usuario || "");
  });

  MailApp.sendEmail({
    to: destino,
    subject: "Historial ServMtto • " + (data.codigo || "") + " - " + (data.equipo || ""),
    body: "Resumen de historial de " + (data.codigo || "") + " (" + (data.ubicacion || "") + ")\n\n" +
      (cuerpoLineas.join("\n\n") || "Sin registros")
  });

  return { ok: true, message: "Resumen enviado a " + destino };
}

function leerHojaComoObjetos_(ss, nombreHoja) {
  const hoja = ss.getSheetByName(nombreHoja);
  if (!hoja) return [];
  const values = hoja.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0];
  return values.slice(1).filter(function(row) {
    return row.some(function(cell) { return String(cell || "").trim() !== ""; });
  }).map(function(row) {
    const obj = {};
    for (let c = 0; c < headers.length; c++) {
      const h = String(headers[c] || "").trim();
      if (h) obj[h] = row[c];
    }
    return obj;
  });
}

function obtenerOCrearHoja_(ss, nombre, headers) {
  let hoja = ss.getSheetByName(nombre);
  if (!hoja) {
    hoja = ss.insertSheet(nombre);
    hoja.appendRow(headers);
  }
  return hoja;
}
