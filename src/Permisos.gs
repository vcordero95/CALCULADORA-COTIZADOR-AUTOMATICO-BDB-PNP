/**
 * Roles de acceso al dashboard de Comercial. Se asignan a mano en la
 * hoja "Usuarios y Permisos" (Correo + Rol) — igual que Tarifas
 * Vigentes, esa hoja la llena Vanessa directo en el Sheet, nunca se
 * borra/reescribe desde codigo salvo que no exista todavia.
 *
 * - ROL_COMPLETO: todo el dashboard (Tarifa nueva, Tarifa existente,
 *   guardar solicitudes, historial).
 * - ROL_SOLO_TARIFA_EXISTENTE: solo puede buscar en el tarifario
 *   (modo "Tarifa existente"); no ve "Tarifa nueva" ni puede guardar
 *   la busqueda como solicitud.
 * - ROL_TARIFA_RED: reservado para el proyecto de Tarifa Red (margen
 *   con proveedores de red externa), todavia no implementado — por
 *   ahora solo ve un aviso de "proximamente".
 * - ROL_SIN_ACCESO: no puede ni calcular Tarifa nueva ni buscar Tarifa
 *   existente — no ve nada del Cotizador. Es el rol que recibe
 *   cualquiera que NO este capturado en "Usuarios y Permisos" (o cuyo
 *   correo no se pudo identificar): el acceso es por excepcion, nunca
 *   por default.
 * - ROL_PENDIENTE: alguien pidio acceso desde el boton "Solicitar
 *   acceso" (ver solicitarAccesoWeb) y ya quedo como renglon en
 *   "Usuarios y Permisos", pero Vanessa todavia no le asigna un Rol de
 *   verdad. Bloquea igual que ROL_SIN_ACCESO (ningun chequeo de rol lo
 *   trata distinto), solo cambia el mensaje que ve en el dashboard.
 */
var HOJA_USUARIOS_PERMISOS = 'Usuarios y Permisos';
var ROL_COMPLETO = 'Completo';
var ROL_SOLO_TARIFA_EXISTENTE = 'Solo Tarifa Existente';
var ROL_TARIFA_RED = 'Tarifa Red';
var ROL_SIN_ACCESO = 'Sin Acceso';
var ROL_PENDIENTE = 'Pendiente';
var ROL_DEFAULT = ROL_SIN_ACCESO;

/**
 * Crea la hoja "Usuarios y Permisos" SOLO si todavia no existe (headers
 * + tu propio correo como Completo, para no quedarte sin acceso). Si ya
 * existe no la toca — las filas que agregues/edites ahi a mano nunca se
 * pierden al correr "Cargar/actualizar Tarifas Vigentes y MELI". Siempre
 * (exista o no) le vuelve a poner el desplegable de Rol en la columna B
 * (ver aplicarValidacionRolUsuariosPermisos_), por si se creo antes de
 * que ese desplegable existiera.
 */
function asegurarHojaUsuariosPermisos_() {
  var ss = SpreadsheetApp.getActive();
  var sheet = ss.getSheetByName(HOJA_USUARIOS_PERMISOS);

  if (!sheet) {
    sheet = ss.insertSheet(HOJA_USUARIOS_PERMISOS);
    sheet.getRange(1, 1, 1, 2).setValues([['Correo', 'Rol']]).setFontWeight('bold');

    var correoPropio = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail();
    if (correoPropio) {
      sheet.getRange(2, 1, 1, 2).setValues([[correoPropio, ROL_COMPLETO]]);
    }
    sheet.autoResizeColumns(1, 2);
  }

  aplicarValidacionRolUsuariosPermisos_(sheet);
}

/**
 * Pone un desplegable (lista de los 4 Roles validos) en la columna Rol
 * de "Usuarios y Permisos", para evitar errores de dedo (un Rol mal
 * escrito no hace match con ninguno y esa persona termina en
 * ROL_SIN_ACCESO). Se puede llamar las veces que haga falta: solo define
 * la regla de validacion, nunca borra ni cambia los valores que ya
 * tengas capturados.
 */
function aplicarValidacionRolUsuariosPermisos_(sheet) {
  var regla = SpreadsheetApp.newDataValidation()
    .requireValueInList([ROL_COMPLETO, ROL_SOLO_TARIFA_EXISTENTE, ROL_TARIFA_RED, ROL_SIN_ACCESO, ROL_PENDIENTE], true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, 2, 500, 1).setDataValidation(regla);
}

/**
 * Rol del usuario que esta usando el dashboard ahora mismo, leido de
 * "Usuarios y Permisos" por su correo (comparacion exacta, sin
 * distinguir mayusculas). Si no se puede identificar el correo, o el
 * correo no esta en la lista, o la hoja no existe todavia, regresa
 * ROL_DEFAULT (el mas restrictivo) en vez de asumir acceso completo.
 */
function obtenerRolUsuarioActual_() {
  var correo = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  if (!correo) return ROL_DEFAULT;

  var hoja = SpreadsheetApp.getActive().getSheetByName(HOJA_USUARIOS_PERMISOS);
  if (!hoja) return ROL_DEFAULT;

  var filas = filasConDatos_(hoja);
  if (filas === 0) return ROL_DEFAULT;

  var datos = hoja.getRange(2, 1, filas, 2).getValues();
  for (var i = 0; i < datos.length; i++) {
    if (String(datos[i][0]).trim().toLowerCase() === correo) {
      var rol = String(datos[i][1]).trim();
      return rol || ROL_DEFAULT;
    }
  }
  return ROL_DEFAULT;
}

/**
 * Correo de quien esta usando el dashboard ahora mismo (el mismo que
 * usa obtenerRolUsuarioActual_ para buscar su Rol), para prellenar el
 * formulario de "Solicitar acceso" sin que lo tenga que escribir.
 */
function obtenerCorreoUsuarioActual_() {
  return String(Session.getActiveUser().getEmail() || '').trim();
}

/**
 * Alguien sin permiso (ROL_SIN_ACCESO) pidio acceso desde el boton
 * "Solicitar acceso" del dashboard: le avisa a Vanessa por correo Y, si
 * ese correo todavia no esta en "Usuarios y Permisos", le agrega un
 * renglon nuevo ahi con Rol = ROL_PENDIENTE (para que Vanessa solo
 * tenga que cambiarle el Rol del desplegable, no capturar el correo a
 * mano). Si el correo ya estaba en la hoja (con cualquier Rol,
 * incluido Pendiente de una solicitud anterior) no duplica el renglon,
 * solo reenvia el correo de aviso.
 */
function solicitarAccesoWeb(correo, nota) {
  try {
    var correoLimpio = String(correo || '').trim();
    if (!correoLimpio) {
      throw new Error('Captura tu correo para poder solicitar acceso.');
    }

    var hoja = SpreadsheetApp.getActive().getSheetByName(HOJA_USUARIOS_PERMISOS);
    if (hoja) {
      var filas = filasConDatos_(hoja);
      var yaExiste = false;
      if (filas > 0) {
        var correos = hoja.getRange(2, 1, filas, 1).getValues();
        var correoBuscado = correoLimpio.toLowerCase();
        for (var i = 0; i < correos.length; i++) {
          if (String(correos[i][0]).trim().toLowerCase() === correoBuscado) {
            yaExiste = true;
            break;
          }
        }
      }
      if (!yaExiste) {
        hoja.getRange(filas + 2, 1, 1, 2).setValues([[correoLimpio, ROL_PENDIENTE]]);
      }
    }

    var asunto = 'Solicitud de acceso al Cotizador BDB';
    var cuerpo = 'El correo ' + correoLimpio + ' intento entrar al Cotizador BDB y no tiene permiso.\n\n' +
      'Ya quedo en la hoja "Usuarios y Permisos" como Pendiente — solo falta que le cambies el Rol ' +
      'del desplegable (Completo / Solo Tarifa Existente / Tarifa Red).' +
      (nota ? ('\n\nNota de quien lo solicito:\n' + String(nota).trim()) : '');

    MailApp.sendEmail(CORREO_VANESSA, asunto, cuerpo);
    return { ok: true };
  } catch (e) {
    return { error: e.message || String(e) };
  }
}

/**
 * Disparador instalable (se activa desde el menu con
 * activarNotificacionesPermisos_ en Code.gs): se dispara con cualquier
 * edicion de cualquier hoja, pero solo actua si fue la columna Rol de
 * "Usuarios y Permisos" — ahi le avisa por correo a esa persona que su
 * acceso cambio. No avisa si el Rol nuevo quedo vacio o en
 * ROL_PENDIENTE (eso es el estado inicial automatico de una solicitud,
 * no una decision de Vanessa todavia). Nunca interrumpe la edicion si
 * el correo falla.
 */
function onEditRolUsuario_(e) {
  try {
    var range = e.range;
    var hoja = range.getSheet();
    if (hoja.getName() !== HOJA_USUARIOS_PERMISOS) return;
    if (range.getColumn() !== 2) return;
    var fila = range.getRow();
    if (fila < 2) return;

    var rolNuevo = String(range.getValue() || '').trim();
    if (!rolNuevo || rolNuevo === ROL_PENDIENTE) return;

    var correo = String(hoja.getRange(fila, 1).getValue() || '').trim();
    if (!correo) return;

    enviarCorreoCambioRol_(correo, rolNuevo);
  } catch (err) {
    // No interrumpir la edicion si falla el envio del correo.
  }
}

/** Correo a la persona cuyo Rol se acaba de asignar/cambiar en "Usuarios y Permisos". */
function enviarCorreoCambioRol_(correo, rolNuevo) {
  var mensajesPorRol = {};
  mensajesPorRol[ROL_COMPLETO] = 'Ya tienes acceso COMPLETO al Cotizador BDB: Tarifa nueva, Tarifa existente, guardar solicitudes e historial.';
  mensajesPorRol[ROL_SOLO_TARIFA_EXISTENTE] = 'Ya tienes acceso al Cotizador BDB para BUSCAR TARIFAS EXISTENTES en el tarifario.';
  mensajesPorRol[ROL_TARIFA_RED] = 'Tu acceso quedo marcado como "Tarifa Red". Esa seccion todavia esta en desarrollo; te avisamos cuando este lista.';
  mensajesPorRol[ROL_SIN_ACCESO] = 'Tu acceso al Cotizador BDB fue removido.';

  var cuerpo = 'Hola,\n\n' +
    (mensajesPorRol[rolNuevo] || ('Tu acceso al Cotizador BDB cambio a: ' + rolNuevo + '.')) +
    '\n\nEntra aqui: ' + ScriptApp.getService().getUrl() +
    '\n\nEste correo se genero automaticamente desde el Cotizador BDB.';

  try {
    MailApp.sendEmail(correo, 'Tu acceso al Cotizador BDB cambio', cuerpo);
  } catch (e) {
    // No interrumpir si el correo no se puede enviar (direccion invalida, cuota, etc.).
  }
}
