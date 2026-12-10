var SPREADSHEET_ID = SpreadsheetApp.getActiveSpreadsheet().getId();
var DOMINIO_PERMITIDO = 'neumannsa.cl';

function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Portal de Sistemas | Neumann')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Detecta la cuenta @neumannsa.cl activa y devuelve los nombres asociados en 10_USUARIOS
 */
function getPortalContext() {
  var email = '';
  try {
    email = (Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  } catch (e) {
    email = '';
  }

  var users = email ? getActiveUsersByEmail(email) : [];
  return {
    detectedEmail: email,
    users: users
  };
}

/**
 * Obtiene todos los usuarios activos que comparten un mismo correo @neumannsa.cl
 */
function getActiveUsersByEmail(emailInput) {
  var email = String(emailInput || '').trim().toLowerCase();
  if (!email || email.split('@')[1] !== DOMINIO_PERMITIDO) {
    return [];
  }

  var activeGoogleEmail = '';
  try {
    activeGoogleEmail = (Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  } catch (e) {}

  if (activeGoogleEmail && activeGoogleEmail !== email) {
    return [];
  }

  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var shUsers = ss.getSheetByName('10_USUARIOS');
  if (!shUsers) return [];

  var data = shUsers.getDataRange().getValues();
  var list = [];

  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var rowEmail = String(row[3] || '').trim().toLowerCase();
    var rowActive = row[6] === true || String(row[6]).toUpperCase() === 'TRUE';

    if (rowEmail === email && rowActive) {
      list.push({
        idUsuario: String(row[0] || '').trim(),
        nombre: String(row[1] || '').trim(),
        cargoArea: String(row[2] || '').trim()
      });
    }
  }

  return list;
}

/**
 * Valida ID_USUARIO + EMAIL + CLAVE_PIN contra 10_USUARIOS y carga apps permitidas
 */
function loginAndGetApps(idUsuarioInput, emailInput, passwordInput) {
  var idUsuario = String(idUsuarioInput || '').trim();
  var email = String(emailInput || '').trim().toLowerCase();
  var pass = String(passwordInput || '').trim();

  if (!email || !idUsuario || !pass) {
    return { ok: false, message: 'Selecciona tu nombre e ingresa tu contraseña o PIN.' };
  }

  if (email.split('@')[1] !== DOMINIO_PERMITIDO) {
    return { ok: false, message: 'Solo se permiten cuentas corporativas @' + DOMINIO_PERMITIDO + '.' };
  }

  var activeGoogleEmail = '';
  try {
    activeGoogleEmail = (Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  } catch (e) {}

  if (activeGoogleEmail && activeGoogleEmail !== email) {
    return {
      ok: false,
      message: 'El correo ingresado no coincide con la sesión de Google activa (' + activeGoogleEmail + ').'
    };
  }

  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var shUsers = ss.getSheetByName('10_USUARIOS');
  var shApps = ss.getSheetByName('20_APPS');
  var shPerms = ss.getSheetByName('30_PERMISOS');

  if (!shUsers || !shApps || !shPerms) {
    return { ok: false, message: 'Faltan pestañas de configuración en APP_PORTAL_NEUMANN.' };
  }

  // 1. Buscar la fila exacta por ID_USUARIO y EMAIL
  var usersData = shUsers.getDataRange().getValues();
  var foundUser = null;
  var foundRowIdx = -1;

  for (var i = 1; i < usersData.length; i++) {
    var row = usersData[i];
    var rowId = String(row[0] || '').trim();
    var rowNombre = String(row[1] || '').trim();
    var rowEmail = String(row[3] || '').trim().toLowerCase();
    var rowPass = String(row[4] || '').trim();
    var rowActive = row[6] === true || String(row[6]).toUpperCase() === 'TRUE';

    if (rowId === idUsuario && rowEmail === email) {
      if (!rowActive) {
        registrarAuditoria(ss, email, rowNombre, 'LOGIN_BLOQUEADO', 'Usuario desactivado (' + rowId + ')');
        return { ok: false, message: 'El usuario ' + rowNombre + ' se encuentra desactivado.' };
      }
      if (rowPass !== pass) {
        registrarAuditoria(ss, email, rowNombre, 'LOGIN_ERROR', 'Clave o PIN incorrecto');
        return { ok: false, message: 'Contraseña o PIN incorrecto para ' + rowNombre + '.' };
      }
      foundUser = {
        idUsuario: rowId,
        nombre: rowNombre,
        cargoArea: String(row[2] || '').trim(),
        email: rowEmail,
        rol: String(row[5] || 'USUARIO').trim().toUpperCase()
      };
      foundRowIdx = i + 1;
      break;
    }
  }

  if (!foundUser) {
    registrarAuditoria(ss, email, 'No identificado', 'LOGIN_ERROR', 'Combinación usuario/correo no válida');
    return { ok: false, message: 'El usuario seleccionado no corresponde al correo ingresado.' };
  }

  // Actualizar fecha/hora de último acceso en la fila de esa persona
  var nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  shUsers.getRange(foundRowIdx, 8).setValue(nowStr);

  // 2. Obtener catálogo de WebApps activas
  var appsData = shApps.getDataRange().getValues();
  var allActiveApps = [];
  for (var a = 1; a < appsData.length; a++) {
    var aRow = appsData[a];
    var appActive = aRow[8] === true || String(aRow[8]).toUpperCase() === 'TRUE';
    if (!appActive) continue;

    allActiveApps.push({
      idApp: String(aRow[0] || '').trim(),
      codigo: String(aRow[1] || '').trim(),
      nombre: String(aRow[2] || '').trim(),
      descripcion: String(aRow[3] || '').trim(),
      area: String(aRow[4] || 'General').trim(),
      url: String(aRow[5] || '').trim(),
      version: String(aRow[6] || 'v1.0').trim(),
      orden: Number(aRow[7]) || 99
    });
  }

  allActiveApps.sort(function (x, y) { return x.orden - y.orden; });

  // 3. Filtrar permisos individuales según ID_USUARIO en 30_PERMISOS
  var authorizedApps = [];
  if (foundUser.rol === 'ADMIN') {
    authorizedApps = allActiveApps.map(function (app) {
      app.nivelAcceso = 'ADMIN';
      return app;
    });
  } else {
    var permsData = shPerms.getDataRange().getValues();
    var permMap = {};
    for (var p = 1; p < permsData.length; p++) {
      var pRow = permsData[p];
      var pUser = String(pRow[0] || '').trim();
      var pApp = String(pRow[1] || '').trim();
      var pAllowed = pRow[3] === true || String(pRow[3]).toUpperCase() === 'TRUE';
      if (pUser === foundUser.idUsuario && pAllowed) {
        permMap[pApp] = String(pRow[2] || 'EDITOR').trim().toUpperCase();
      }
    }

    authorizedApps = allActiveApps.filter(function (app) {
      return !!permMap[app.idApp];
    }).map(function (app) {
      app.nivelAcceso = permMap[app.idApp];
      return app;
    });
  }

  registrarAuditoria(ss, foundUser.email, foundUser.nombre, 'LOGIN_OK', foundUser.idUsuario + ' — Apps habilitadas: ' + authorizedApps.length);

  return {
    ok: true,
    user: foundUser,
    apps: authorizedApps
  };
}

/**
 * Audita cada apertura de WebApp indicando el nombre exacto de la persona
 */
function logAppLaunch(email, nombre, appCodigo, appNombre) {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    registrarAuditoria(ss, email, nombre, 'ABRIR_APP', appCodigo + ' — ' + appNombre);
  } catch (e) {}
}

function registrarAuditoria(ss, email, nombre, evento, detalle) {
  var shAudit = ss.getSheetByName('40_AUDITORIA');
  if (!shAudit) return;
  var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  shAudit.appendRow([stamp, email, nombre, evento, detalle]);
}
