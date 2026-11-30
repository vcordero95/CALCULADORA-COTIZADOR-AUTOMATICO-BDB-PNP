/**
 * Agrega el menu "Cotizador BDB" al abrir el spreadsheet.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Cotizador BDB')
    .addItem('Inicializar hojas (borra y reconstruye todo)', 'initializeProject')
    .addItem('Cargar/actualizar Tarifas Vigentes y MELI', 'cargarTarifasVigentes')
    .addItem('Agregar columna INEGI (sin borrar datos)', 'migrarCodigoVehiculoInegi_')
    .addItem('Activar actualizacion semanal de precios de combustible (INEGI)', 'activarActualizacionCombustibleInegi_')
    .addItem('Quitar Volumen y agregar Periodo de Cantidad en Solicitudes', 'migrarPeriodoCantidad_')
    .addItem('Agregar Correo/Estatus en Solicitudes (sin borrar datos)', 'migrarCorreoEstatusSolicitudes_')
    .addItem('Activar notificaciones de aprobacion por correo', 'activarNotificacionesAprobacion_')
    .addItem('Activar notificaciones de cambio de Rol (Usuarios y Permisos)', 'activarNotificacionesPermisos_')
    .addItem('Buscar "Sayul" en Casetas (diagnostico)', 'buscarSayulEnCasetas_')
    .addItem('Fijar precios de combustible (una sola vez, 3-nov-2026)', 'fijarPreciosCombustibleUnaVez_')
    .addSeparator()
    .addItem('Abrir dashboard Comercial', 'abrirDashboardComercial')
    .addItem('Abrir dashboard interno (costos)', 'abrirDashboardInterno')
    .addToUi();
}

/**
 * Crea (o reinicia) solo "MELI Estaciones", "MELI Tarifas", "MELI
 * Dedicada Adicional", "Amazon Tarifas", "MELI First Mile", "MELI Spot
 * Estaciones", "MELI Spot Tarifas", "MELI Spot Helper" y "Walmart
 * Dedicado Peak", sin tocar Costos Unidad, Nomina, Zonas, Ruta-Zona-
 * Puesto, Cotizador, Solicitudes NI "Tarifas Vigentes". Tambien crea
 * "Usuarios y Permisos" si todavia no existe (nunca la reescribe si ya
 * existe, igual que Tarifas Vigentes — ver asegurarHojaUsuariosPermisos_).
 * Util para cargar/actualizar esas hojas sin arriesgar los costos reales
 * que ya se hayan capturado con "Inicializar hojas". Ya no hace falta
 * usar esto para agregar tarifas nuevas del dia a dia: las busquedas
 * leen directo de la hoja, asi que esas se pueden agregar ahi a mano sin
 * pasar por el codigo.
 *
 * IMPORTANTE: "Tarifas Vigentes" se excluye a proposito de este boton.
 * Esa hoja la llena Vanessa a mano (tarifas de Walmart, Onest Cytie,
 * etc.) y antes se perdian cada vez que corria este boton, porque
 * setupTarifasVigentes_() borra y reescribe la hoja completa desde el
 * catalogo semilla del codigo — y ese catalogo no tiene las capturas
 * manuales que ella agrega directo en la Sheet. setupTarifasVigentes_()
 * solo se debe llamar desde "Inicializar hojas" (reset total, explicito
 * y ya documentado como destructivo), nunca desde aqui.
 */
function cargarTarifasVigentes() {
  setupMeliEstaciones_();
  setupMeliTarifas_();
  setupMeliDedicadaAdicional_();
  setupAmazonTarifas_();
  setupMeliFirstMile_();
  setupMeliSpotEstaciones_();
  setupMeliSpotTarifas_();
  setupMeliSpotHelper_();
  setupWalmartDedicadoPeak_();
  asegurarHojaUsuariosPermisos_();
  SpreadsheetApp.getUi().alert(
    'Listo. Se cargaron/actualizaron "MELI Estaciones", "MELI Tarifas", ' +
    '"MELI Dedicada Adicional", "Amazon Tarifas", "MELI First Mile", "MELI Spot Estaciones", ' +
    '"MELI Spot Tarifas", "MELI Spot Helper" y "Walmart Dedicado Peak". Tambien se creo ' +
    '"Usuarios y Permisos" si todavia no existia. "Tarifas Vigentes" no se ' +
    'toca con este boton (se llena a mano en la Sheet) para no borrar capturas manuales.'
  );
}

/**
 * Activa (una sola vez) el disparador que detecta cuando Vanessa cambia
 * el Estatus de una solicitud (columna "Estatus" de Solicitudes) a
 * "Aprobada" o "Rechazada", y le avisa por correo a quien la pidio (via
 * su "Correo Solicitante"). Si ya esta activo, no lo duplica. Requiere
 * haber agregado antes esas columnas con "Agregar Correo/Estatus en
 * Solicitudes".
 */
function activarNotificacionesAprobacion_() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'onEditAprobacionSolicitud_') {
      SpreadsheetApp.getUi().alert('Las notificaciones de aprobacion por correo ya estan activas.');
      return;
    }
  }

  ScriptApp.newTrigger('onEditAprobacionSolicitud_')
    .forSpreadsheet(SpreadsheetApp.getActive())
    .onEdit()
    .create();

  SpreadsheetApp.getUi().alert(
    'Listo. Cuando cambies el Estatus de una solicitud a "Aprobada" o "Rechazada" en la hoja Solicitudes, ' +
    'se le avisa por correo a quien la pidio (si capturo su correo).'
  );
}

/**
 * Activa (una sola vez) el disparador que detecta cuando cambias el Rol
 * de alguien en la hoja "Usuarios y Permisos" (columna Rol), y le avisa
 * por correo a esa persona que su acceso cambio. No avisa si el Rol
 * nuevo queda vacio o en "Pendiente" (ese es el estado automatico al
 * solicitar acceso, no una decision tuya todavia). Si ya esta activo,
 * no lo duplica.
 */
function activarNotificacionesPermisos_() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'onEditRolUsuario_') {
      SpreadsheetApp.getUi().alert('Las notificaciones de cambio de Rol ya estan activas.');
      return;
    }
  }

  ScriptApp.newTrigger('onEditRolUsuario_')
    .forSpreadsheet(SpreadsheetApp.getActive())
    .onEdit()
    .create();

  SpreadsheetApp.getUi().alert(
    'Listo. Cuando le cambies el Rol a alguien en "Usuarios y Permisos" (Completo, Solo Tarifa Existente, ' +
    'Tarifa Red o Sin Acceso), se le avisa por correo.'
  );
}

/**
 * Diagnostico de solo lectura: muestra en un alert cualquier renglon de
 * la hoja Casetas donde Punto A o Punto B contenga "sayul" (sin importar
 * mayusculas/acentos) — para revisar si "Sayulita" quedo guardada con un
 * costo o Km incorrecto (ej. confundida con "Sayula") desde una
 * cotizacion anterior. No modifica nada.
 */
function buscarSayulEnCasetas_() {
  var ui = SpreadsheetApp.getUi();
  var hoja = SpreadsheetApp.getActive().getSheetByName(HOJA_CASETAS);
  if (!hoja) {
    ui.alert('No existe la hoja "Casetas".');
    return;
  }

  var datos = hoja.getRange(2, 1, FILAS_CASETAS, 4).getValues();
  var encontrados = [];
  for (var i = 0; i < datos.length; i++) {
    var puntoA = String(datos[i][0] || '');
    var puntoB = String(datos[i][1] || '');
    if (/sayul/i.test(puntoA) || /sayul/i.test(puntoB)) {
      encontrados.push(
        'Fila ' + (i + 2) + ': ' + puntoA + ' <-> ' + puntoB +
        ' — Costo: ' + datos[i][2] + ' — Nota: ' + (datos[i][3] || '(sin nota)')
      );
    }
  }

  if (encontrados.length === 0) {
    ui.alert('No se encontro ningun renglon con "Sayul" en la hoja Casetas.');
    return;
  }

  ui.alert('Renglones encontrados en Casetas:\n\n' + encontrados.join('\n\n'));
}

/**
 * Fija en Config el precio real de combustible que paga Vanessa (no el
 * promedio nacional/regional de INEGI o buscadores, que le ha salido por
 * debajo de lo real): Gasolina $25, Diesel $27. No se actualiza
 * solo — Vanessa decidio llevarlo a mano en vez de automatico, para que
 * siempre refleje lo que de verdad paga. Boton temporal, de un solo uso
 * — se quita del menu despues de correrlo.
 */
function fijarPreciosCombustibleUnaVez_() {
  var hoja = SpreadsheetApp.getActive().getSheetByName(HOJA_CONFIG);
  if (!hoja) {
    SpreadsheetApp.getUi().alert('No existe la hoja "Config".');
    return;
  }
  hoja.getRange(1, 2).setValue(27); // Diesel
  hoja.getRange(2, 2).setValue(25); // Gasolina
  SpreadsheetApp.getUi().alert('Listo. Config quedo con Diesel $27 y Gasolina $25.');
}

/**
 * Al elegir el Tipo de Unidad o el Puesto / Categoria de Sueldo en la hoja
 * Cotizador, coloca automaticamente la formula COTIZAR() en esa fila para
 * que el costo y la tarifa piso aparezcan solos, sin que Sihanka tenga que
 * copiar formulas a mano. Como son dos catalogos independientes, la
 * formula solo se coloca cuando ambos ya estan elegidos.
 */
function onEdit(e) {
  try {
    var range = e.range;
    var sheet = range.getSheet();
    if (sheet.getName() !== COTIZADOR) return;
    var row = range.getRow();
    if (row < 2 || (range.getColumn() !== 3 && range.getColumn() !== 4)) return;

    var tipoUnidad = sheet.getRange(row, 3).getValue();
    var puesto = sheet.getRange(row, 4).getValue();
    var formulaCell = sheet.getRange(row, 10); // columna J

    if (tipoUnidad === '' || puesto === '') {
      formulaCell.clearContent();
    } else {
      formulaCell.setFormula(
        '=COTIZAR(C' + row + ',D' + row + ',E' + row + ',G' + row + ',H' + row + ',I' + row + ')'
      );
    }
  } catch (err) {
    // No interrumpir la edicion del usuario si algo falla en el trigger.
  }
}
