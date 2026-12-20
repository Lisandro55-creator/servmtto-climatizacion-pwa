const SHEET_EQUIPOS = "Equipos";
const SHEET_SERVICIOS = "Servicios";
const SHEET_USUARIOS = "Usuarios";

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

    return respuestaJson({
      ok: true,
      equipos: leerFilasComoObjetos(hojaEquipos),
      servicios: leerFilasComoObjetos(hojaServicios),
      usuarios: leerFilasComoObjetos(hojaUsuarios)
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

    if (action === "guardarEquipo") {
      return manejarGuardarEquipo(data.equipo || data);
    }
    if (action === "editarEquipo") {
      return manejarEditarEquipo(data.equipo || data);
    }
    if (action === "eliminarEquipo") {
      return manejarEliminarEquipo(String(data.codigo || "").trim());
    }
    if (action === "guardarServicio") {
      return manejarGuardarServicio(data.equipo || null, data.servicio || data);
    }
    if (action === "guardarUsuario") {
      return manejarGuardarUsuario(data.usuarioObj || data.usuario || data);
    }
if (action === "guardarParteCatalogo") {
        const p = data.parte || data || {};
        if (!p.idParte || !p.nombre) {
          return respuestaJson({ ok: false, error: "idParte y nombre son obligatorios" });
        }
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const sheet = ss.getSheetByName("Partes_Catalogo") || ss.insertSheet("Partes_Catalogo");
        if (sheet.getLastRow() === 0) {
          sheet.appendRow(["idParte", "nombre", "categoria", "unidad", "stockActual", "stockMinimo", "precioRef", "activo"]);
        }
        const values = sheet.getDataRange().getValues();
        const idBuscado = String(p.idParte).trim().toLowerCase();
        let rowIndex = -1;
        for (let i = 1; i < values.length; i++) {
          if (String(values[i][0] || "").trim().toLowerCase() === idBuscado) {
            rowIndex = i + 1;
            break;
          }
        }
        const fila = [
          String(p.idParte).trim(),
          String(p.nombre).trim(),
          p.categoria || "General",
          p.unidad || "pz",
          Number(p.stockActual || 0),
          Number(p.stockMinimo || 0),
          Number(p.precioRef || 0),
          p.activo || "SI"
        ];
        if (rowIndex > 0) {
          sheet.getRange(rowIndex, 1, 1, fila.length).setValues([fila]);
          return respuestaJson({ ok: true, message: `Repuesto ${p.idParte} actualizado` });
        } else {
          sheet.appendRow(fila);
          return respuestaJson({ ok: true, message: `Repuesto ${p.idParte} agregado al catálogo` });
        }
      }
    return respuestaJson({
      ok: false,
      error: "Acción no reconocida: " + action
    });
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
  if (!ss) {
    throw new Error("El script no está vinculado a una hoja de cálculo activa.");
  }

  let hoja = ss.getSheetByName(nombreHoja);
  if (!hoja) {
    hoja = ss.insertSheet(nombreHoja);
  }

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
    const tieneDato = fila.some(celda => String(celda || "").trim() !== "");
    if (!tieneDato) continue;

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
    const cod = String(values[r][0] || "").trim().toLowerCase();
    if (cod === target) {
      return r + 1;
    }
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

  if (!codigo && !nombre) {
    return respuestaJson({ ok: false, error: "Debe indicar al menos el código o el nombre del equipo." });
  }

  if (codigo && buscarFilaPorCodigo(hoja, codigo) !== -1) {
    return respuestaJson({ ok: false, error: "Ya existe un equipo con el código " + codigo });
  }

  hoja.appendRow(construirFilaEquipo(eq));
  return respuestaJson({ ok: true, message: "Equipo guardado correctamente." });
}

function manejarEditarEquipo(eq) {
  const hoja = obtenerHoja(SHEET_EQUIPOS, ENCABEZADOS_EQUIPOS);
  const codigo = String((eq && eq.codigo) || "").trim();
  if (!codigo) {
    return respuestaJson({ ok: false, error: "Código de equipo no especificado." });
  }

  const filaIdx = buscarFilaPorCodigo(hoja, codigo);
  if (filaIdx === -1) {
    return respuestaJson({ ok: false, error: "No se encontró el equipo con código " + codigo });
  }

  hoja.getRange(filaIdx, 1, 1, ENCABEZADOS_EQUIPOS.length).setValues([construirFilaEquipo(eq)]);
  return respuestaJson({ ok: true, message: "Equipo actualizado correctamente." });
}

function manejarEliminarEquipo(codigo) {
  const hoja = obtenerHoja(SHEET_EQUIPOS, ENCABEZADOS_EQUIPOS);
  const codLimpio = String(codigo || "").trim();
  if (!codLimpio) {
    return respuestaJson({ ok: false, error: "Debe indicar el código a eliminar." });
  }

  const filaIdx = buscarFilaPorCodigo(hoja, codLimpio);
  if (filaIdx === -1) {
    return respuestaJson({ ok: false, error: "Equipo no encontrado: " + codLimpio });
  }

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

  if (!codigo && !equipoNombre) {
    return respuestaJson({ ok: false, error: "Debe indicar el equipo para registrar el servicio." });
  }

  const filaServicio = [
    idServicio,
    codigo,
    equipoNombre,
    motivo,
    fechaServicio,
    proximaActividad,
    fechaProximaActividad,
    observaciones || descripcion,
    usuario,
    prioridad,
    descripcion || observaciones
  ];
  hojaServicios.appendRow(filaServicio);

  let equipoActualizado = null;
  if (codigo) {
    const filaEqIdx = buscarFilaPorCodigo(hojaEquipos, codigo);
    if (filaEqIdx !== -1) {
      const actualVals = hojaEquipos.getRange(filaEqIdx, 1, 1, ENCABEZADOS_EQUIPOS.length).getValues()[0];
      const motivoLower = motivo.toLowerCase();

      let nuevoStatus = String(actualVals[5] || "OPERATIVO").trim() || "OPERATIVO";
      if (motivoLower.includes("falla")) {
        nuevoStatus = "PRESENTA_FALLA";
      } else if (motivoLower.includes("desincorpor")) {
        nuevoStatus = "DESINCORPORADO";
      } else if (
        motivoLower.includes("mantenimiento") ||
        motivoLower.includes("instalaci") ||
        motivoLower.includes("preventivo") ||
        motivoLower.includes("correctivo")
      ) {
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
    codigo: codigo,
    equipo: equipoNombre,
    motivo: motivo,
    fecha: fechaServicio,
    usuario: usuario,
    prioridad: prioridad,
    descripcion: descripcion || observaciones,
    ubicacion: equipoActualizado ? equipoActualizado[4] : ((equipoObj && equipoObj.ubicacion) || "")
  });

  return respuestaJson({
    ok: true,
    message: "Registro guardado y sincronizado.",
    idServicio: idServicio
  });
}

function manejarGuardarUsuario(usr) {
  const hoja = obtenerHoja(SHEET_USUARIOS, ENCABEZADOS_USUARIOS);
  const obj = usr || {};

  const usuario = String(obj.usuario || "").trim();
  const nombre = String(obj.nombre || usuario).trim();
  const pin = String(obj.pin || "").trim();
  const rol = String(obj.rol || "USER").trim().toUpperCase() === "ADMIN" ? "ADMIN" : "USER";

  let activoTexto = "SI";
  if (typeof obj.activo === "boolean") {
    activoTexto = obj.activo ? "SI" : "NO";
  } else if (String(obj.activo || "SI").trim().toUpperCase() === "NO" || String(obj.activo || "").trim().toUpperCase() === "FALSE") {
    activoTexto = "NO";
  }

  const correo = String(obj.correo || "").trim();

  if (!usuario) {
    return respuestaJson({ ok: false, error: "El nombre de usuario es obligatorio." });
  }

  const values = hoja.getDataRange().getValues();
  let filaExistente = -1;
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][0] || "").trim().toLowerCase() === usuario.toLowerCase()) {
      filaExistente = r + 1;
      break;
    }
  }

  const fila = [usuario, nombre, pin, rol, activoTexto, correo];
  if (filaExistente !== -1) {
    hoja.getRange(filaExistente, 1, 1, ENCABEZADOS_USUARIOS.length).setValues([fila]);
  } else {
    hoja.appendRow(fila);
  }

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

    MailApp.sendEmail({
      to: unicos.join(","),
      subject: asunto,
      body: cuerpo
    });
  } catch (e) {
    // Evita bloquear el guardado si falla el envío de correo
  }
}
