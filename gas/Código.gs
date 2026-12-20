const SHEET_EQUIPOS = "Equipos";
const SHEET_SERVICIOS = "Servicios";
const SHEET_USUARIOS = "Usuarios";
const SHEET_PARTES_CATALOGO = "Partes_Catalogo";
const SHEET_EQUIPO_PARTES = "Equipo_Partes";

const ENCABEZADOS_EQUIPOS = [
  "codigo",
  "id",
  "equipo",
  "caracteristicas",
  "ubicacion",
  "status",
  "fechaAdquisicion",
  "fechaUltimoMtto",
  "motivoUltimoServicio",
  "proximaActividad",
  "fechaProximaActividad",
  "observaciones",
  "prioridad",
  "reportadoPor"
];

const ENCABEZADOS_SERVICIOS = [
  "idServicio",
  "codigo",
  "equipo",
  "motivoOSrvicio",
  "fechaServicio",
  "proximaActividad",
  "fechaProximaActividad",
  "observaciones",
  "usuario",
  "prioridad",
  "descripcion"
];

const ENCABEZADOS_USUARIOS = [
  "usuario",
  "nombre",
  "pin",
  "rol",
  "activo",
  "correo"
];

const ENCABEZADOS_PARTES_CATALOGO = [
  "id_parte",
  "nombre_parte",
  "categoria",
  "marca_referencia",
  "unidad",
  "stock_actual",
  "stock_minimo",
  "precio_ref",
  "activo",
  "notas"
];

const ENCABEZADOS_EQUIPO_PARTES = [
  "id_vinculo",
  "codigo_equipo",
  "id_parte",
  "cantidad",
  "estado_parte",
  "detalle_ubicacion"
];

function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};

    if (params.payload) {
      const body = JSON.parse(params.payload);
      return procesarAccionPost(body);
    }

    if (params.ui === "1") {
      return HtmlService.createHtmlOutputFromFile("index")
        .setTitle("ServMtto • Control de Equipos")
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
        .addMetaTag("viewport", "width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no");
    }

    const hojaEquipos = obtenerHoja(SHEET_EQUIPOS, ENCABEZADOS_EQUIPOS);
    const hojaServicios = obtenerHoja(SHEET_SERVICIOS, ENCABEZADOS_SERVICIOS);
    const hojaUsuarios = obtenerHoja(SHEET_USUARIOS, ENCABEZADOS_USUARIOS);
    const hojaCatalogo = obtenerHoja(SHEET_PARTES_CATALOGO, ENCABEZADOS_PARTES_CATALOGO);
    const hojaEquipoPartes = obtenerHoja(SHEET_EQUIPO_PARTES, ENCABEZADOS_EQUIPO_PARTES);

    const partesCatalogo = leerFilasComoObjetos(hojaCatalogo).map(normalizarParteCatalogo_);
    const equipoPartes = leerFilasComoObjetos(hojaEquipoPartes).map(normalizarEquipoParte_);

    return respuestaJson({
      ok: true,
      equipos: leerFilasComoObjetos(hojaEquipos),
      servicios: leerFilasComoObjetos(hojaServicios),
      usuarios: leerFilasComoObjetos(hojaUsuarios),
      partesCatalogo: partesCatalogo,
      equipoPartes: equipoPartes
    });
  } catch (err) {
    return respuestaJson({
      ok: false,
      error: err && err.message ? err.message : String(err)
    });
  }
}

function doPost(e) {
  try {
    const rawData = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const body = JSON.parse(rawData);
    return procesarAccionPost(body);
  } catch (err) {
    return respuestaJson({
      ok: false,
      error: err && err.message ? err.message : String(err)
    });
  }
}

function procesarAccionPost(body) {
  try {
    const data = body || {};
    const action = String(data.action || data.accion || "").trim();

    if (action === "guardarEquipo") return manejarGuardarEquipo(data.equipo || data);
    if (action === "editarEquipo") return manejarEditarEquipo(data.equipo || data);
    if (action === "eliminarEquipo") return manejarEliminarEquipo(String(data.codigo || "").trim());
    if (action === "guardarServicio") return manejarGuardarServicio(data.equipo || null, data.servicio || data);
    if (action === "editarServicio") return manejarEditarServicio(data.servicio || data);
    if (action === "eliminarServicio") return manejarEliminarServicio(data.idServicio, data.codigo);
    if (action === "guardarUsuario") return manejarGuardarUsuario(data.usuarioObj || data.usuario || data);
    if (action === "guardarParteCatalogo") return manejarGuardarParteCatalogo(data.parte || data);
    if (action === "asignarRepuestoEquipo") return manejarAsignarRepuestoEquipo(data);
    if (action === "enviarResumenHistorialCorreo") return manejarEnviarResumenHistorialCorreo(data);

    return respuestaJson({ ok: false, error: "Acción no reconocida: " + action });
  } catch (err) {
    return respuestaJson({
      ok: false,
      error: err && err.message ? err.message : String(err)
    });
  }
}

function respuestaJson(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function obtenerHoja(nombreHoja, encabezados) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("El script no está vinculado a una hoja de cálculo activa.");

  let hoja = ss.getSheetByName(nombreHoja);
  if (!hoja) hoja = ss.insertSheet(nombreHoja);

  if (encabezados && encabezados.length > 0) {
    if (hoja.getLastRow() === 0) {
      hoja.appendRow(encabezados);
    } else {
      const primeraFila = hoja.getRange(1, 1, 1, encabezados.length).getValues()[0];
      const estaVacia = primeraFila.every(celda => String(celda || "").trim() === "");
      if (estaVacia) {
        hoja.getRange(1, 1, 1, encabezados.length).setValues([encabezados]);
      }
    }
  }
  return hoja;
}

function leerFilasComoObjetos(hoja) {
  const values = hoja.getDataRange().getValues();
  if (!values || values.length < 2) return [];

  const headers = values[0].map(h => String(h || "").trim());
  const resultado = [];

  for (let r = 1; r < values.length; r++) {
    const fila = values[r];
    if (!fila.some(celda => String(celda || "").trim() !== "")) continue;

    const obj = {};
    for (let c = 0; c < headers.length; c++) {
      const clave = headers[c];
      if (!clave) continue;
      const valor = fila[c];
      if (valor instanceof Date && !isNaN(valor.getTime())) {
        obj[clave] = formatearFechaDdMmYyyy(valor);
      } else {
        obj[clave] = valor !== null && valor !== undefined ? String(valor) : "";
      }
    }
    resultado.push(obj);
  }
  return resultado;
}

function normalizarParteCatalogo_(raw) {
  const idParte = String(raw.id_parte ?? raw.idParte ?? raw.codigo ?? "").trim();
  const nombre = String(raw.nombre_parte ?? raw.nombre ?? raw.descripcion ?? "").trim();
  const categoria = String(raw.categoria ?? "General").trim();
  const marcaReferencia = String(raw.marca_referencia ?? raw.marcaReferencia ?? "").trim();
  const unidad = String(raw.unidad ?? "pz").trim();
  const stockActual = Number(raw.stock_actual ?? raw.stockActual ?? raw.stock ?? 0);
  const stockMinimo = Number(raw.stock_minimo ?? raw.stockMinimo ?? 2);
  const precioRef = Number(raw.precio_ref ?? raw.precioRef ?? 0);
  const activo = String(raw.activo ?? "SI").trim().toUpperCase() || "SI";
  const notas = String(raw.notas ?? "").trim();

  return {
    idParte, id_parte: idParte,
    nombre, nombre_parte: nombre,
    categoria,
    marca_referencia: marcaReferencia,
    unidad,
    stockActual, stock_actual: stockActual,
    stockMinimo, stock_minimo: stockMinimo,
    precioRef, precio_ref: precioRef,
    activo,
    notas
  };
}

function normalizarEquipoParte_(raw) {
  const idVinculo = String(raw.id_vinculo ?? raw.idVinculo ?? "").trim();
  const codigo = String(raw.codigo_equipo ?? raw.codigoEquipo ?? raw.codigo ?? "").trim();
  const idParte = String(raw.id_parte ?? raw.idParte ?? "").trim();
  const cantidad = Number(raw.cantidad ?? 1);
  const estadoParte = String(raw.estado_parte ?? raw.estadoParte ?? "Operativa").trim();
  const detalleUbicacion = String(raw.detalle_ubicacion ?? raw.detalleUbicacion ?? raw.nota ?? "").trim();

  return {
    idVinculo, id_vinculo: idVinculo,
    codigo, codigo_equipo: codigo,
    idParte, id_parte: idParte,
    cantidad,
    estadoParte, estado_parte: estadoParte,
    detalleUbicacion, detalle_ubicacion: detalleUbicacion,
    nota: detalleUbicacion
  };
}

function upsertPorEncabezados_(hoja, keyColIndex, keyValue, dataMap) {
  const lastCol = Math.max(hoja.getLastColumn(), 1);
  const headers = hoja.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || "").trim());
  const values = hoja.getLastRow() > 1 ? hoja.getRange(2, 1, hoja.getLastRow() - 1, lastCol).getValues() : [];

  const target = String(keyValue || "").trim().toLowerCase();
  let rowIndex = -1;
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][keyColIndex] || "").trim().toLowerCase() === target) {
      rowIndex = i + 2;
      break;
    }
  }

  const fila = headers.map(h => (h && Object.prototype.hasOwnProperty.call(dataMap, h)) ? dataMap[h] : "");

  if (rowIndex > 0) {
    hoja.getRange(rowIndex, 1, 1, headers.length).setValues([fila]);
    return "actualizado";
  }
  hoja.appendRow(fila);
  return "agregado";
}

function manejarGuardarParteCatalogo(p) {
  const obj = p || {};
  const idParte = String(obj.idParte || obj.id_parte || "").trim();
  const nombre = String(obj.nombre || obj.nombre_parte || "").trim();
  if (!idParte || !nombre) {
    return respuestaJson({ ok: false, error: "idParte y nombre son obligatorios" });
  }

  const hoja = obtenerHoja(SHEET_PARTES_CATALOGO, ENCABEZADOS_PARTES_CATALOGO);
  const dataMap = {
    id_parte: idParte,
    nombre_parte: nombre,
    categoria: String(obj.categoria || "General").trim(),
    marca_referencia: String(obj.marcaReferencia || obj.marca_referencia || "").trim(),
    unidad: String(obj.unidad || "pz").trim(),
    stock_actual: Number(obj.stockActual ?? obj.stock_actual ?? 0),
    stock_minimo: Number(obj.stockMinimo ?? obj.stock_minimo ?? 2),
    precio_ref: Number(obj.precioRef ?? obj.precio_ref ?? 0),
    activo: String(obj.activo || "SI").trim().toUpperCase() || "SI",
    notas: String(obj.notas || "").trim()
  };

  const modo = upsertPorEncabezados_(hoja, 0, idParte, dataMap);
  return respuestaJson({
    ok: true,
    message: modo === "actualizado" ? `Repuesto ${idParte} actualizado` : `Repuesto ${idParte} agregado al catálogo`
  });
}

function manejarAsignarRepuestoEquipo(data) {
  const codigo = String(data.codigo || data.codigo_equipo || "").trim();
  const idParte = String(data.idParte || data.id_parte || "").trim();
  const cantidad = Number(data.cantidad || 1);
  const nota = String(data.nota || data.detalle_ubicacion || "").trim();
  if (!codigo || !idParte) {
    return respuestaJson({ ok: false, error: "Código de equipo y repuesto son obligatorios." });
  }

  const hojaVinculos = obtenerHoja(SHEET_EQUIPO_PARTES, ENCABEZADOS_EQUIPO_PARTES);
  const idVinculo = "EQP-" + Date.now();
  hojaVinculos.appendRow([idVinculo, codigo, idParte, cantidad, "Operativa", nota]);

  return respuestaJson({ ok: true, message: "Repuesto asignado al equipo.", idVinculo: idVinculo });
}

function manejarEditarServicio(srv) {
  const obj = srv || {};
  const idServicio = String(obj.idServicio || "").trim();
  if (!idServicio) return respuestaJson({ ok: false, error: "idServicio no especificado." });

  const hoja = obtenerHoja(SHEET_SERVICIOS, ENCABEZADOS_SERVICIOS);
  const values = hoja.getDataRange().getValues();
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][0] || "").trim() === idServicio) {
      const fila = [
        idServicio,
        String(obj.codigo || values[r][1] || "").trim(),
        String(obj.equipo || values[r][2] || "").trim(),
        String(obj.motivoOSrvicio || values[r][3] || "").trim(),
        String(obj.fechaServicio || values[r][4] || "").trim(),
        String(obj.proximaActividad || "").trim(),
        String(obj.fechaProximaActividad || "").trim(),
        String(obj.observaciones || "").trim(),
        String(obj.usuario || values[r][8] || "").trim(),
        String(obj.prioridad || "").trim(),
        String(obj.descripcion || "").trim()
      ];
      hoja.getRange(r + 1, 1, 1, ENCABEZADOS_SERVICIOS.length).setValues([fila]);
      return respuestaJson({ ok: true, message: "Registro actualizado." });
    }
  }
  return respuestaJson({ ok: false, error: "No se encontró el servicio " + idServicio });
}

function manejarEliminarServicio(idServicio, codigo) {
  const id = String(idServicio || "").trim();
  if (!id) return respuestaJson({ ok: false, error: "idServicio no especificado." });

  const hoja = obtenerHoja(SHEET_SERVICIOS, ENCABEZADOS_SERVICIOS);
  const values = hoja.getDataRange().getValues();
  for (let r = 1; r < values.length; r++) {
    const matchId = String(values[r][0] || "").trim() === id;
    const matchCod = !codigo || String(values[r][1] || "").trim().toLowerCase() === String(codigo).trim().toLowerCase();
    if (matchId && matchCod) {
      hoja.deleteRow(r + 1);
      return respuestaJson({ ok: true, message: "Registro eliminado." });
    }
  }
  return respuestaJson({ ok: false, error: "Registro no encontrado." });
}

function manejarEnviarResumenHistorialCorreo(data) {
  const hojaUsuarios = obtenerHoja(SHEET_USUARIOS, ENCABEZADOS_USUARIOS);
  const usuarios = leerFilasComoObjetos(hojaUsuarios);
  const solicitante = usuarios.find(u =>
    String(u.usuario || "").trim().toLowerCase() === String(data.solicitadoPorUsuario || "").trim().toLowerCase()
  );
  const correoDestino = (solicitante && String(solicitante.correo || "").trim()) || "";
  if (!correoDestino || correoDestino.indexOf("@") === -1) {
    return respuestaJson({ ok: false, error: "El usuario actual no tiene un correo válido configurado." });
  }

  const regs = Array.isArray(data.registros) ? data.registros : [];
  const cuerpo = [
    `Historial de equipo: ${data.codigo || ""} - ${data.equipo || ""}`,
    `Ubicación: ${data.ubicacion || "No especificada"}`,
    `Solicitado por: ${data.solicitadoPorNombre || data.solicitadoPorUsuario || ""}`,
    "",
    ...regs.map(r => `- [${r.fechaServicio || ""}] ${r.motivoOSrvicio || "Servicio"}: ${r.descripcion || r.observaciones || ""}`)
  ].join("\n");

  MailApp.sendEmail({
    to: correoDestino,
    subject: `Historial ServMtto • ${data.codigo || ""} ${data.equipo || ""}`.trim(),
    body: cuerpo
  });

  return respuestaJson({ ok: true, message: `Resumen enviado a ${correoDestino}` });
}

function formatearFechaDdMmYyyy(fecha) {
  const dd = String(fecha.getDate()).padStart(2, "0");
  const mm = String(fecha.getMonth() + 1).padStart(2, "0");
  const yyyy = fecha.getFullYear();
  return `${dd}-${mm}-${yyyy}`;
}

function buscarFilaPorCodigo(hoja, codigoBuscado) {
  const target = String(codigoBuscado || "").trim().toLowerCase();
  if (!target) return -1;
  const values = hoja.getDataRange().getValues();
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][0] || "").trim().toLowerCase() === target) return r + 1;
  }
  return -1;
}

function construirFilaEquipo(eq) {
  const obj = eq || {};
  return [
    String(obj.codigo || "").trim(),
    String(obj.id || "").trim(),
    String(obj.equipo || "").trim(),
    String(obj.caracteristicas || "").trim(),
    String(obj.ubicacion || "").trim(),
    String(obj.status || "OPERATIVO").trim() || "OPERATIVO",
    String(obj.fechaAdquisicion || "").trim(),
    String(obj.fechaUltimoMtto || "").trim(),
    String(obj.motivoUltimoServicio || "").trim(),
    String(obj.proximaActividad || "").trim(),
    String(obj.fechaProximaActividad || "").trim(),
    String(obj.observaciones || "").trim(),
    String(obj.prioridad || "").trim(),
    String(obj.reportadoPor || "").trim()
  ];
}

function manejarGuardarEquipo(eq) {
  const hoja = obtenerHoja(SHEET_EQUIPOS, ENCABEZADOS_EQUIPOS);
  const codigo = String((eq && eq.codigo) || "").trim();
  const nombre = String((eq && eq.equipo) || "").trim();
  if (!codigo && !nombre) return respuestaJson({ ok: false, error: "Debe indicar al menos el código o el nombre del equipo." });
  if (codigo && buscarFilaPorCodigo(hoja, codigo) !== -1) return respuestaJson({ ok: false, error: "Ya existe un equipo con el código " + codigo });
  hoja.appendRow(construirFilaEquipo(eq));
  return respuestaJson({ ok: true, message: "Equipo guardado correctamente." });
}

function manejarEditarEquipo(eq) {
  const hoja = obtenerHoja(SHEET_EQUIPOS, ENCABEZADOS_EQUIPOS);
  const codigo = String((eq && eq.codigo) || "").trim();
  if (!codigo) return respuestaJson({ ok: false, error: "Código de equipo no especificado." });
  const filaIdx = buscarFilaPorCodigo(hoja, codigo);
  if (filaIdx === -1) return respuestaJson({ ok: false, error: "No se encontró el equipo con código " + codigo });
  hoja.getRange(filaIdx, 1, 1, ENCABEZADOS_EQUIPOS.length).setValues([construirFilaEquipo(eq)]);
  return respuestaJson({ ok: true, message: "Equipo actualizado correctamente." });
}

function manejarEliminarEquipo(codigo) {
  const hoja = obtenerHoja(SHEET_EQUIPOS, ENCABEZADOS_EQUIPOS);
  const codLimpio = String(codigo || "").trim();
  if (!codLimpio) return respuestaJson({ ok: false, error: "Debe indicar el código a eliminar." });
  const filaIdx = buscarFilaPorCodigo(hoja, codLimpio);
  if (filaIdx === -1) return respuestaJson({ ok: false, error: "Equipo no encontrado: " + codLimpio });
  hoja.deleteRow(filaIdx);
  return respuestaJson({ ok: true, message: "Equipo eliminado correctamente." });
}

function manejarGuardarServicio(equipoObj, srvObj) {
  const hojaServicios = obtenerHoja(SHEET_SERVICIOS, ENCABEZADOS_SERVICIOS);
  const hojaEquipos = obtenerHoja(SHEET_EQUIPOS, ENCABEZADOS_EQUIPOS);
  const srv = srvObj || {};

  const codigo = String(srv.codigo || (equipoObj && equipoObj.codigo) || "").trim();
  const equipoNombre = String(srv.equipo || (equipoObj && equipoObj.equipo) || "").trim();
  const motivo = String(srv.motivoOSrvicio || srv.motivoOServicio || "").trim();
  const fechaServicio = String(srv.fechaServicio || formatearFechaDdMmYyyy(new Date())).trim();
  const proximaActividad = String(srv.proximaActividad || "").trim();
  const fechaProximaActividad = String(srv.fechaProximaActividad || "").trim();
  const observaciones = String(srv.observaciones || "").trim();
  const descripcion = String(srv.descripcion || observaciones).trim();
  const usuario = String(srv.usuario || "").trim();
  const prioridad = String(srv.prioridad || "").trim();
  const idServicio = String(srv.idServicio || ("SRV-" + Date.now())).trim();

  if (!codigo && !equipoNombre) return respuestaJson({ ok: false, error: "Debe indicar el equipo para registrar el servicio." });

  hojaServicios.appendRow([
    idServicio, codigo, equipoNombre, motivo, fechaServicio,
    proximaActividad, fechaProximaActividad, observaciones || descripcion,
    usuario, prioridad, descripcion || observaciones
  ]);

  let equipoActualizado = null;
  if (codigo) {
    const filaEqIdx = buscarFilaPorCodigo(hojaEquipos, codigo);
    if (filaEqIdx !== -1) {
      const actualVals = hojaEquipos.getRange(filaEqIdx, 1, 1, ENCABEZADOS_EQUIPOS.length).getValues()[0];
      const motivoLower = motivo.toLowerCase();
      let nuevoStatus = String(actualVals[5] || "OPERATIVO").trim() || "OPERATIVO";
      if (motivoLower.includes("falla")) nuevoStatus = "PRESENTA_FALLA";
      else if (motivoLower.includes("desincorpor")) nuevoStatus = "DESINCORPORADO";
      else if (motivoLower.includes("mantenimiento") || motivoLower.includes("instalaci") || motivoLower.includes("preventivo") || motivoLower.includes("correctivo")) {
        nuevoStatus = "OPERATIVO";
      }
      const nuevaUbicacion = (equipoObj && String(equipoObj.ubicacion || "").trim())
        ? String(equipoObj.ubicacion).trim()
        : String(actualVals[4] || "").trim();

      const actualizada = [
        String(actualVals[0] || codigo).trim(),
        String(actualVals[1] || "").trim(),
        String(actualVals[2] || equipoNombre).trim(),
        String(actualVals[3] || "").trim(),
        nuevaUbicacion,
        nuevoStatus,
        String(actualVals[6] || "").trim(),
        fechaServicio,
        motivo,
        proximaActividad,
        fechaProximaActividad,
        descripcion || observaciones || String(actualVals[11] || "").trim(),
        prioridad,
        usuario
      ];
      hojaEquipos.getRange(filaEqIdx, 1, 1, ENCABEZADOS_EQUIPOS.length).setValues([actualizada]);
      equipoActualizado = actualizada;
    }
  }

  notificarPorCorreo({
    codigo, equipo: equipoNombre, motivo, fecha: fechaServicio, usuario, prioridad,
    descripcion: descripcion || observaciones,
    ubicacion: equipoActualizado ? equipoActualizado[4] : ((equipoObj && equipoObj.ubicacion) || "")
  });

  return respuestaJson({ ok: true, message: "Registro guardado y sincronizado.", idServicio: idServicio });
}

function manejarGuardarUsuario(usr) {
  const hoja = obtenerHoja(SHEET_USUARIOS, ENCABEZADOS_USUARIOS);
  const obj = usr || {};
  const usuario = String(obj.usuario || "").trim();
  const nombre = String(obj.nombre || usuario).trim();
  const pin = String(obj.pin || "").trim();
  const rol = String(obj.rol || "USER").trim().toUpperCase() === "ADMIN" ? "ADMIN" : "USER";
  let activoTexto = "SI";
  if (typeof obj.activo === "boolean") activoTexto = obj.activo ? "SI" : "NO";
  else if (String(obj.activo || "SI").trim().toUpperCase() === "NO" || String(obj.activo || "").trim().toUpperCase() === "FALSE") activoTexto = "NO";
  const correo = String(obj.correo || "").trim();
  if (!usuario) return respuestaJson({ ok: false, error: "El nombre de usuario es obligatorio." });

  const values = hoja.getDataRange().getValues();
  let filaExistente = -1;
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][0] || "").trim().toLowerCase() === usuario.toLowerCase()) {
      filaExistente = r + 1;
      break;
    }
  }
  const fila = [usuario, nombre, pin, rol, activoTexto, correo];
  if (filaExistente !== -1) hoja.getRange(filaExistente, 1, 1, ENCABEZADOS_USUARIOS.length).setValues([fila]);
  else hoja.appendRow(fila);
  return respuestaJson({ ok: true, message: "Usuario guardado correctamente." });
}

function notificarPorCorreo(info) {
  try {
    const hojaUsuarios = obtenerHoja(SHEET_USUARIOS, ENCABEZADOS_USUARIOS);
    const usuarios = leerFilasComoObjetos(hojaUsuarios);
    const destinatarios = usuarios
      .filter(u => {
        const activo = String(u.activo || "SI").trim().toUpperCase();
        const correo = String(u.correo || "").trim();
        return activo !== "NO" && activo !== "FALSE" && correo.indexOf("@") !== -1;
      })
      .map(u => String(u.correo).trim());
    const unicos = Array.from(new Set(destinatarios));
    if (unicos.length === 0) return;

    const esFalla = String(info.motivo || "").toLowerCase().indexOf("falla") !== -1;
    const asunto = esFalla
      ? `Reporte de Falla • ${info.codigo || ""} ${info.equipo || ""}`.trim()
      : `ServMtto (${info.motivo || "Servicio"}) • ${info.codigo || ""} ${info.equipo || ""}`.trim();

    const cuerpo = [
      `Actividad: ${info.motivo || "Servicio"}`,
      `Equipo: ${info.codigo || ""} - ${info.equipo || ""}`,
      `Ubicación: ${info.ubicacion || "No especificada"}`,
      `Fecha: ${info.fecha || ""}`,
      info.prioridad ? `Prioridad: ${info.prioridad}` : "",
      `Reportado por: ${info.usuario || "Sistema"}`,
      `Detalle: ${info.descripcion || "Sin detalle adicional"}`
    ].filter(Boolean).join("\n");

    MailApp.sendEmail({ to: unicos.join(","), subject: asunto, body: cuerpo });
  } catch (e) {}
}
