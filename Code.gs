/**
 * IMPACTO · Banco de Ideas · Bellota
 * Backend Google Apps Script: Google Sheets (base de datos) + Google Drive (fotografías y Excel).
 *
 * INICIO:
 * 1) Ejecuta setupImpacto() una sola vez desde el editor.
 * 2) Autoriza los permisos solicitados.
 * 3) Implementa como Aplicación web.
 */

const APP = {
  TITLE: 'IMPACTO - Banco de Ideas',
  DB_SHEET_NAME: 'Ideas',
  CONFIG_SHEET_NAME: 'Configuracion',
  EVIDENCE_FOLDER: 'IMPACTO - Evidencias Banco de Ideas',
  EXPORT_FOLDER: 'IMPACTO - Exportaciones Excel',
  HEADERS: [
    'ID','Fecha de registro','Correo registrador','Código de la mejora','Nombre de la mejora',
    'Áreas impactadas','Otro área','Responsable','Fecha propuesta','Tiempo estimado',
    'Tipo de proyecto','Problemática actual','Objetivo','Alcance','Descripción de la mejora',
    'Indicadores','Foto antes - nombre','Foto antes - URL','Foto después - nombre','Foto después - URL',
    'Estado'
  ]
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(APP.TITLE)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Ejecutar manualmente una sola vez para crear la hoja central y carpetas.
 */
function setupImpacto() {
  const props = PropertiesService.getScriptProperties();
  let spreadsheetId = props.getProperty('IMPACTO_SPREADSHEET_ID');
  let ss;

  if (spreadsheetId) {
    ss = SpreadsheetApp.openById(spreadsheetId);
  } else {
    ss = SpreadsheetApp.create('IMPACTO - Base central de Mejoramiento Continuo');
    spreadsheetId = ss.getId();
    props.setProperty('IMPACTO_SPREADSHEET_ID', spreadsheetId);
  }

  let sheet = ss.getSheetByName(APP.DB_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(APP.DB_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1,1,1,APP.HEADERS.length).setValues([APP.HEADERS]);
    sheet.setFrozenRows(1);
    sheet.getRange(1,1,1,APP.HEADERS.length)
      .setBackground('#202124').setFontColor('#ffffff').setFontWeight('bold');
    sheet.autoResizeColumns(1, APP.HEADERS.length);
  }

  let config = ss.getSheetByName(APP.CONFIG_SHEET_NAME);
  if (!config) {
    config = ss.insertSheet(APP.CONFIG_SHEET_NAME);
    config.getRange('A1:B4').setValues([
      ['Configuración','Valor'],
      ['Dominio autorizado (opcional)',''],
      ['Correo administrador',''],
      ['Nota','Si se configura un dominio, solo se aceptan usuarios de ese dominio.']
    ]);
    config.getRange('A1:B1').setBackground('#ed1c24').setFontColor('#ffffff').setFontWeight('bold');
    config.setColumnWidth(1, 260);
    config.setColumnWidth(2, 420);
  }

  ensureFolder_(APP.EVIDENCE_FOLDER, 'IMPACTO_EVIDENCE_FOLDER_ID');
  ensureFolder_(APP.EXPORT_FOLDER, 'IMPACTO_EXPORT_FOLDER_ID');

  SpreadsheetApp.flush();
  const result = {
    spreadsheetUrl: ss.getUrl(),
    evidenceFolderUrl: DriveApp.getFolderById(props.getProperty('IMPACTO_EVIDENCE_FOLDER_ID')).getUrl(),
    exportFolderUrl: DriveApp.getFolderById(props.getProperty('IMPACTO_EXPORT_FOLDER_ID')).getUrl()
  };
  Logger.log(JSON.stringify(result, null, 2));
  return result;
}

function ensureFolder_(name, propertyKey) {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty(propertyKey);
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) {}
  }
  const folders = DriveApp.getFoldersByName(name);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(name);
  props.setProperty(propertyKey, folder.getId());
  return folder;
}

function getCurrentUser() {
  const email = Session.getActiveUser().getEmail() || '';
  return { email: email, authenticated: !!email };
}

function assertAuthorized_() {
  const email = Session.getActiveUser().getEmail();
  if (!email) {
    throw new Error('No fue posible identificar tu cuenta de Google. Implementa la aplicación para usuarios de tu organización de Google Workspace o revisa la configuración de acceso.');
  }

  const props = PropertiesService.getScriptProperties();
  const ssId = props.getProperty('IMPACTO_SPREADSHEET_ID');
  if (!ssId) throw new Error('Primero debes ejecutar setupImpacto() desde el editor de Apps Script.');

  const ss = SpreadsheetApp.openById(ssId);
  const config = ss.getSheetByName(APP.CONFIG_SHEET_NAME);
  const domain = config ? String(config.getRange('B2').getValue() || '').trim().toLowerCase() : '';
  if (domain && !email.toLowerCase().endsWith('@' + domain)) {
    throw new Error('Tu correo no pertenece al dominio autorizado para IMPACTO.');
  }
  return email;
}

function saveIdea(payload) {
  const email = assertAuthorized_();
  validatePayload_(payload);

  const props = PropertiesService.getScriptProperties();
  const ss = SpreadsheetApp.openById(props.getProperty('IMPACTO_SPREADSHEET_ID'));
  const sheet = ss.getSheetByName(APP.DB_SHEET_NAME);
  const id = Utilities.getUuid();
  const evidenceFolder = DriveApp.getFolderById(props.getProperty('IMPACTO_EVIDENCE_FOLDER_ID'));

  const before = savePhoto_(payload.photoBefore, evidenceFolder, id + '_ANTES');
  const after = savePhoto_(payload.photoAfter, evidenceFolder, id + '_DESPUES');

  const areas = (payload.areas || []).filter(Boolean).join(', ');
  const indicators = (payload.indicators || []).filter(Boolean).join(' | ');
  const now = new Date();

  const row = [
    id, now, email, clean_(payload.code), clean_(payload.name), areas,
    clean_(payload.otherArea), clean_(payload.owner), clean_(payload.proposedDate),
    clean_(payload.duration) + ' ' + clean_(payload.durationUnit),
    clean_(payload.projectType), clean_(payload.problem), clean_(payload.objective),
    clean_(payload.scope), clean_(payload.description), indicators,
    before ? before.name : '', before ? before.url : '',
    after ? after.name : '', after ? after.url : '', 'Registrada'
  ];

  sheet.appendRow(row);
  const rowNumber = sheet.getLastRow();
  sheet.getRange(rowNumber, 2).setNumberFormat('dd/mm/yyyy hh:mm');
  return {
    success: true,
    id: id,
    message: 'Idea guardada correctamente en la base central de IMPACTO.',
    excelUrl: createExcelForIdea_(row, before, after)
  };
}

function validatePayload_(p) {
  if (!p) throw new Error('No se recibieron datos del formulario.');
  const required = ['code','name','owner','proposedDate','duration','projectType','problem','objective','scope','description'];
  required.forEach(k => { if (!String(p[k] || '').trim()) throw new Error('Falta completar un campo obligatorio: ' + k); });
  if (!p.areas || !p.areas.length) throw new Error('Selecciona al menos un área.');
  if (p.projectType && !['Micro','Medio','Macro'].includes(p.projectType)) throw new Error('Tipo de proyecto no válido.');
}

function clean_(value) {
  return String(value == null ? '' : value).trim();
}

function savePhoto_(photo, folder, prefix) {
  if (!photo || !photo.data) return null;
  const mime = String(photo.mimeType || '');
  if (!['image/png','image/jpeg'].includes(mime)) {
    throw new Error('Las fotografías deben estar en formato PNG, JPG o JPEG.');
  }
  const bytes = Utilities.base64Decode(photo.data);
  if (bytes.length > 5 * 1024 * 1024) throw new Error('Cada fotografía debe pesar máximo 5 MB.');
  const ext = mime === 'image/png' ? 'png' : 'jpg';
  const name = prefix + '_' + Date.now() + '.' + ext;
  const blob = Utilities.newBlob(bytes, mime, name);
  const file = folder.createFile(blob);
  return { id: file.getId(), name: name, url: file.getUrl(), blob: blob };
}

function listIdeas() {
  assertAuthorized_();
  const props = PropertiesService.getScriptProperties();
  const ss = SpreadsheetApp.openById(props.getProperty('IMPACTO_SPREADSHEET_ID'));
  const sheet = ss.getSheetByName(APP.DB_SHEET_NAME);
  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return [];
  return values.slice(1).reverse().map(r => ({
    id: String(r[0]),
    registeredAt: r[1] instanceof Date ? Utilities.formatDate(r[1], Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm') : String(r[1]),
    email: String(r[2] || ''),
    code: String(r[3] || ''),
    name: String(r[4] || ''),
    areas: String(r[5] || ''),
    owner: String(r[7] || ''),
    proposedDate: String(r[8] || ''),
    projectType: String(r[10] || ''),
    status: String(r[20] || 'Registrada'),
    beforeUrl: String(r[17] || ''),
    afterUrl: String(r[19] || '')
  }));
}

function createExcelForIdea_(row, before, after) {
  const temp = SpreadsheetApp.create('IMPACTO - ' + row[3] + ' - ' + row[4]);
  const sheet = temp.getSheets()[0];
  sheet.setName('Registro de mejora');
  const labels = [
    'ID','Fecha de registro','Correo registrador','Código de la mejora','Nombre de la mejora',
    'Áreas impactadas','Otro área','Responsable','Fecha propuesta','Tiempo estimado',
    'Tipo de proyecto','Problemática actual','Objetivo','Alcance','Descripción de la mejora',
    'Indicadores','Fotografía ANTES','Fotografía DESPUÉS','Estado'
  ];
  const vals = [
    row[0],row[1],row[2],row[3],row[4],row[5],row[6],row[7],row[8],row[9],
    row[10],row[11],row[12],row[13],row[14],row[15],
    before ? before.name : 'No adjunta', after ? after.name : 'No adjunta', row[20]
  ];
  sheet.getRange(1,1,1,2).merge().setValue('IMPACTO · REGISTRO DE IDEA DE MEJORA');
  sheet.getRange(1,1).setBackground('#ed1c24').setFontColor('#ffffff').setFontWeight('bold').setFontSize(16);
  sheet.setRowHeight(1,32);
  sheet.getRange(3,1,labels.length,1).setValues(labels.map(x => [x]));
  sheet.getRange(3,2,vals.length,1).setValues(vals.map(x => [x]));
  sheet.getRange(3,1,labels.length,1).setBackground('#f0f2f3').setFontWeight('bold');
  sheet.getRange(3,1,labels.length,2).setWrap(true).setVerticalAlignment('top');
  sheet.setColumnWidth(1,220);
  sheet.setColumnWidth(2,520);
  sheet.setRowHeights(3, labels.length, 34);
  sheet.setFrozenRows(2);

  // Inserta las fotografías en la hoja para que también queden visibles en el archivo exportado.
  let photoRow = labels.length + 5;
  sheet.getRange(photoRow,1,1,2).merge().setValue('EVIDENCIA FOTOGRÁFICA');
  sheet.getRange(photoRow,1).setBackground('#ed1c24').setFontColor('#ffffff').setFontWeight('bold');
  sheet.getRange(photoRow+1,1).setValue('FOTO ANTES');
  sheet.getRange(photoRow+1,2).setValue('FOTO DESPUÉS');
  if (before && before.blob) sheet.insertImage(before.blob, 1, photoRow + 2).setWidth(260).setHeight(190);
  if (after && after.blob) sheet.insertImage(after.blob, 6, photoRow + 2).setWidth(260).setHeight(190);

  SpreadsheetApp.flush();
  const exportUrl = 'https://docs.google.com/spreadsheets/d/' + temp.getId() + '/export?format=xlsx';
  const response = UrlFetchApp.fetch(exportUrl, {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });
  if (response.getResponseCode() !== 200) {
    DriveApp.getFileById(temp.getId()).setTrashed(true);
    throw new Error('La idea quedó guardada, pero no fue posible generar el Excel. Puedes consultar el registro en la base central.');
  }
  const blob = response.getBlob().setName('IMPACTO_' + safeFileName_(row[3]) + '.xlsx');
  const folder = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('IMPACTO_EXPORT_FOLDER_ID'));
  const file = folder.createFile(blob);
  DriveApp.getFileById(temp.getId()).setTrashed(true);
  return file.getUrl();
}

function safeFileName_(s) {
  return String(s || 'mejora').replace(/[^\w\-]+/g, '_').substring(0,50);
}
