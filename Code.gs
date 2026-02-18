const CONFIG = {
  rootFolderName: 'INSTITUCION_GESTION_DOCUMENTAL',
  spreadsheetName: 'SGD_Base_Datos',
  sheets: {
    usuarios: 'USUARIOS',
    periodos: 'PERIODOS',
    carreras: 'CARRERAS',
    materiasDocentes: 'MATERIAS_DOCENTES',
    requisitos: 'REQUISITOS',
    registroArchivos: 'REGISTRO_ARCHIVOS',
    dashboard: 'DASHBOARD_CUMPLIMIENTO',
    auditoria: 'AUDITORIA_EVENTOS',
    tareasDocentes: 'TAREAS_DOCENTES',
    catalogoRequisitos: 'CATALOGO_REQUISITOS',
    catalogoCertificados: 'CATALOGO_CERTIFICADOS',
    certificadosDocente: 'CERTIFICADOS_DOCENTE',
    entregasCertificados: 'ENTREGAS_CERTIFICADOS',
  },
  roles: {
    superadmin: 'SUPERADMIN',
    admin: 'ADMIN_CARRERA',
    docente: 'DOCENTE',
  },
};

function onOpen() {
  if (!canUseSpreadsheetUi()) {
    return;
  }
  SpreadsheetApp.getUi()
    .createMenu('SGD')
    .addItem('Inicializar Base', 'initializeBase')
    .addItem('Crear Periodo', 'promptCreatePeriodo')
    .addItem('Crear Carrera', 'promptCreateCarrera')
    .addItem('Cargar Docentes (CSV)', 'promptImportDocentes')
    .addItem('Cargar Materias (CSV)', 'promptImportMaterias')
    .addItem('Cargar Asignaciones (CSV)', 'promptImportAsignaciones')
    .addToUi();
}

function canUseSpreadsheetUi() {
  try {
    SpreadsheetApp.getUi();
    return true;
  } catch (error) {
    return false;
  }
}

function initializeBase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  createSheetIfMissing(ss, CONFIG.sheets.usuarios, [
    ['ID', 'NOMBRE', 'CORREO', 'ROL', 'CARRERA', 'PASSWORD', 'ESTADO'],
  ]);
  createSheetIfMissing(ss, CONFIG.sheets.periodos, [['PERIODO', 'ESTADO']]);
  createSheetIfMissing(ss, CONFIG.sheets.carreras, [['ID', 'CARRERA', 'COORDINADOR']]);
  createSheetIfMissing(ss, CONFIG.sheets.materiasDocentes, [
    ['CORREO', 'CARRERA', 'NIVEL', 'MATERIA', 'PERIODO'],
  ]);
  createSheetIfMissing(ss, CONFIG.sheets.requisitos, [
    ['CARRERA', 'MATERIA', 'DOCUMENTO', 'FECHA_LIMITE', 'PERIODO', 'ESTADO'],
  ]);
  createSheetIfMissing(ss, CONFIG.sheets.registroArchivos, [
    ['DOCENTE', 'CORREO', 'CARRERA', 'MATERIA', 'DOCUMENTO', 'LINK_DRIVE', 'FECHA', 'ESTADO', 'PERIODO', 'OBSERVACION'],
  ]);
  createSheetIfMissing(ss, CONFIG.sheets.dashboard, [
    ['CARRERA', 'DOCENTE', 'TOTAL', 'SUBIDOS', 'PENDIENTES', '% CUMPLIMIENTO', 'PERIODO'],
  ]);
  createSheetIfMissing(ss, CONFIG.sheets.auditoria, [
    ['FECHA', 'USUARIO', 'ACCION', 'DETALLE'],
  ]);
  createSheetIfMissing(ss, CONFIG.sheets.tareasDocentes, [
    ['TASK_ID', 'CORREO_DOCENTE', 'CARRERA', 'PERIODO', 'MATERIA', 'DOCUMENTO', 'FECHA_LIMITE', 'ESTADO', 'CREATED_AT', 'ASIGNADO_POR'],
  ]);
  createSheetIfMissing(ss, CONFIG.sheets.catalogoRequisitos, [
    ['CARRERA', 'PERIODO', 'MATERIA', 'DOCUMENTO', 'FECHA_LIMITE', 'ACTIVO'],
  ]);
  createSheetIfMissing(ss, CONFIG.sheets.catalogoCertificados, [
    ['CERT_TIPO_ID', 'CARRERA/TODAS', 'NOMBRE_CERTIFICADO', 'OBLIGATORIO', 'ACTIVO'],
  ]);
  createSheetIfMissing(ss, CONFIG.sheets.certificadosDocente, [
    ['REG_ID', 'PERIODO', 'CORREO_DOCENTE', 'DOCENTE', 'CARRERA', 'CERT_TIPO_ID', 'NOMBRE_CERTIFICADO', 'LINK_DRIVE', 'FECHA_SUBIDA', 'ESTADO', 'VERSION', 'OBSERVACION', 'REVISOR', 'REVISADO_AT'],
  ]);
  createSheetIfMissing(ss, CONFIG.sheets.entregasCertificados, [
    ['DOC_CERT_ID', 'LINK_DRIVE', 'FECHA_SUBIDA', 'VERSION', 'ESTADO_REVISION', 'OBSERVACION', 'REVISOR', 'REVISADO_AT'],
  ]);
  logEvent('SYSTEM', 'INIT_BASE', 'Base de datos inicializada');
}

function createSheetIfMissing(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  if (headers && sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, headers.length, headers[0].length).setValues(headers);
  }
}

function promptCreatePeriodo() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt('Crear Periodo', 'Ingrese el periodo (ej: 2025-1P):', ui.ButtonSet.OK_CANCEL);
  if (response.getSelectedButton() === ui.Button.OK) {
    createPeriodo(response.getResponseText().trim());
  }
}

function createPeriodo(periodo, copyFrom) {
  if (!periodo) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.sheets.periodos);
  if (!sheet) throw new Error('Hoja PERIODOS no existe.');
  const data = sheet.getDataRange().getValues();
  if (data.some((row, index) => index > 0 && row[0] === periodo)) {
    throw new Error('Periodo ya existe.');
  }
  sheet.appendRow([periodo, 'ACTIVO']);
  createDriveStructureForPeriodo(periodo, copyFrom);
  logEvent(Session.getActiveUser().getEmail(), 'CREATE_PERIODO', `Periodo ${periodo} creado`);
}

function promptCreateCarrera() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt('Crear Carrera', 'Ingrese nombre de carrera:', ui.ButtonSet.OK_CANCEL);
  if (response.getSelectedButton() === ui.Button.OK) {
    createCarrera(response.getResponseText().trim());
  }
}

function createCarrera(nombre, coordinador) {
  if (!nombre) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.sheets.carreras);
  if (!sheet) throw new Error('Hoja CARRERAS no existe.');
  const nextId = sheet.getLastRow();
  sheet.appendRow([nextId, nombre, coordinador || '']);
  logEvent(Session.getActiveUser().getEmail(), 'CREATE_CARRERA', `Carrera ${nombre} creada`);
}

function createDriveStructureForPeriodo(periodo, copyFrom) {
  const root = getOrCreateFolder(CONFIG.rootFolderName, DriveApp.getRootFolder());
  const periodoFolder = getOrCreateFolder(periodo.replace('-', '_'), root);
  if (copyFrom) {
    const sourceFolder = root.getFoldersByName(copyFrom.replace('-', '_'));
    if (sourceFolder.hasNext()) {
      const source = sourceFolder.next();
      copyFolderStructure(source, periodoFolder);
    }
  }
}

function copyFolderStructure(source, destination) {
  const subFolders = source.getFolders();
  while (subFolders.hasNext()) {
    const folder = subFolders.next();
    const newFolder = destination.createFolder(folder.getName());
    copyFolderStructure(folder, newFolder);
  }
}

function getOrCreateFolder(name, parent) {
  const existing = parent.getFoldersByName(name);
  if (existing.hasNext()) {
    return existing.next();
  }
  return parent.createFolder(name);
}

function promptImportDocentes() {
  promptImportCSV('DOCENTES', 'Cargar Docentes', importDocentesFromCsv);
}

function promptImportMaterias() {
  promptImportCSV('MATERIAS', 'Cargar Materias', importMateriasFromCsv);
}

function promptImportAsignaciones() {
  promptImportCSV('ASIGNACIONES', 'Cargar Asignaciones', importAsignacionesFromCsv);
}

function promptImportCSV(title, message, handler) {
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt(title, `${message}: pegue CSV con encabezados.`, ui.ButtonSet.OK_CANCEL);
  if (response.getSelectedButton() === ui.Button.OK) {
    handler(response.getResponseText());
  }
}

function importDocentesFromCsv(csv) {
  const rows = parseCsvInput(csv);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.sheets.usuarios);
  if (!sheet) throw new Error('Hoja USUARIOS no existe.');
  const [, ...data] = rows;
  let imported = 0;
  data.forEach((row) => {
    const [nombre, correo, carrera, rol] = row;
    if (!correo) return;
    sheet.appendRow([`USR-${Utilities.getUuid()}`, nombre, correo, rol || CONFIG.roles.docente, carrera, '', 'ACTIVO']);
    createDocenteFolder(carrera, nombre, correo);
    imported += 1;
  });
  logEvent(Session.getActiveUser().getEmail(), 'IMPORT_DOCENTES', `Docentes importados: ${imported}`);
}

function importMateriasFromCsv(csv) {
  const rows = parseCsvInput(csv);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.sheets.materiasDocentes);
  if (!sheet) throw new Error('Hoja MATERIAS_DOCENTES no existe.');
  const [, ...data] = rows;
  let imported = 0;
  data.forEach((row) => {
    const [carrera, nivel, materia, correo] = row.length >= 4 ? row : [...row, ''];
    if (!materia) return;
    sheet.appendRow([correo, carrera, nivel, materia, getActivePeriodo()]);
    imported += 1;
  });
  logEvent(Session.getActiveUser().getEmail(), 'IMPORT_MATERIAS', `Materias importadas: ${imported}`);
}

function importAsignacionesFromCsv(csv) {
  const rows = parseCsvInput(csv);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.sheets.materiasDocentes);
  if (!sheet) throw new Error('Hoja MATERIAS_DOCENTES no existe.');
  const [, ...data] = rows;
  let imported = 0;
  data.forEach((row) => {
    const [correo, carrera, nivel, materia] = row;
    if (!correo || !materia) return;
    sheet.appendRow([correo, carrera, nivel, materia, getActivePeriodo()]);
    imported += 1;
  });
  logEvent(Session.getActiveUser().getEmail(), 'IMPORT_ASIGNACIONES', `Asignaciones importadas: ${imported}`);
}

function parseCsvInput(csv) {
  if (!csv) return [];
  const normalized = csv
    .trim()
    .replace(/\\n/g, '\n')
    .replace(/\\r/g, '\n')
    .replace(/\r\n/g, '\n')
    .replace(/\r/g, '\n');
  if (!normalized) return [];
  const sample = normalized.split('\n').slice(0, 5).join('\\n');
  const delimiter = detectDelimiter(sample);
  const parsed = Utilities.parseCsv(normalized, delimiter);
  return parsed
    .map((row) => row.map((cell) => (cell !== null && cell !== undefined ? String(cell).trim() : '')))
    .filter((row) => row.some((cell) => cell !== ''));
}

function detectDelimiter(sample) {
  const delimiters = [',', ';', '\t', '|'];
  let best = { delimiter: ',', count: 0 };
  delimiters.forEach((delimiter) => {
    const count = sample.split(delimiter).length - 1;
    if (count > best.count) {
      best = { delimiter, count };
    }
  });
  return best.delimiter;
}

function getActivePeriodo() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.periodos);
  if (!sheet) return '';
  const rows = sheet.getDataRange().getValues();
  const active = rows.find((row, index) => index > 0 && row[1] === 'ACTIVO');
  return active ? active[0] : '';
}

function createDocenteFolder(carrera, nombre, correo) {
  const periodo = getActivePeriodo();
  if (!periodo) return;
  const root = getOrCreateFolder(CONFIG.rootFolderName, DriveApp.getRootFolder());
  const periodoFolder = getOrCreateFolder(periodo.replace('-', '_'), root);
  const carreraFolder = getOrCreateFolder(formatFolderName(carrera), periodoFolder);
  const profesoresFolder = getOrCreateFolder('Profesores', carreraFolder);
  getOrCreateFolder(formatFolderName(nombre || correo), profesoresFolder);
}

function formatFolderName(name) {
  if (!name) return 'Sin_Nombre';
  return name.trim().replace(/\s+/g, '_');
}

function doGet() {
  try {
    return HtmlService.createTemplateFromFile('App').evaluate().setTitle('SGD Institucional');
  } catch (error) {
    const message = 'No se encontró el archivo HTML App.html. Verifique que el archivo exista en el proyecto.';
    logEvent('SYSTEM', 'MISSING_HTML', message);
    return HtmlService.createHtmlOutput(message);
  }
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function loginUser(email, password) {
  const normalizedEmail = (email || '').trim().toLowerCase();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.usuarios);
  if (!sheet) throw new Error('Hoja USUARIOS no existe.');
  const rows = sheet.getDataRange().getValues();
  const match = rows.find((row, index) =>
    index > 0 &&
    String(row[2] || '').trim().toLowerCase() === normalizedEmail &&
    row[5] === password &&
    row[6] === 'ACTIVO',
  );
  if (!match) return { success: false, message: 'Credenciales inválidas.' };
  return {
    success: true,
    user: {
      id: match[0],
      nombre: match[1],
      correo: match[2],
      rol: match[3],
      carrera: match[4],
    },
  };
}

function requestPasswordReset(email) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.usuarios);
  if (!sheet) throw new Error('Hoja USUARIOS no existe.');
  const rows = sheet.getDataRange().getValues();
  const rowIndex = rows.findIndex((row, index) => index > 0 && row[2] === email);
  if (rowIndex === -1) return { success: false, message: 'Correo no encontrado.' };
  const code = Math.floor(100000 + Math.random() * 900000).toString();
  const cache = CacheService.getScriptCache();
  cache.put(`reset_${email}`, code, 600);
  MailApp.sendEmail(email, 'Código de recuperación SGD', `Su código de verificación es: ${code}`);
  logEvent(email, 'REQUEST_PASSWORD_RESET', 'Solicitud de recuperación');
  return { success: true };
}

function confirmPasswordReset(email, code, newPassword) {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(`reset_${email}`);
  if (!cached || cached !== code) {
    return { success: false, message: 'Código inválido o expirado.' };
  }
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.usuarios);
  const rows = sheet.getDataRange().getValues();
  const rowIndex = rows.findIndex((row, index) => index > 0 && row[2] === email);
  if (rowIndex === -1) return { success: false, message: 'Correo no encontrado.' };
  sheet.getRange(rowIndex + 1, 6).setValue(newPassword);
  cache.remove(`reset_${email}`);
  logEvent(email, 'RESET_PASSWORD', 'Cambio de contraseña');
  return { success: true };
}
function uploadEvidence(payload) {
  const { docente, correo, carrera, materia, documento, periodo, fileName, mimeType, fileContent, observacion } = payload;
  if (!validateDocenteMateria(correo, materia, periodo)) {
    return { success: false, message: 'Materia no asignada para el docente.' };
  }
  const evidenceFolder = ensureEvidenceFolder(carrera, docente, periodo);
  const blob = Utilities.newBlob(Utilities.base64Decode(fileContent), mimeType, fileName);
  const file = evidenceFolder.createFile(blob);
 
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.registroArchivos);
  sheet.appendRow([docente, correo, carrera, materia, documento, file.getUrl(), new Date(), 'EN REVISION', periodo, observacion || '']);
  syncTareasEstadoByEvidencia(correo, materia, documento, periodo, 'EN REVISION');
  logEvent(correo, 'UPLOAD_EVIDENCIA', `${documento} - ${materia}`);
  return { success: true, link: file.getUrl() };
}

function syncTareasEstadoByEvidencia(correo, materia, documento, periodo, estadoObjetivo) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tareasSheet = ss.getSheetByName(CONFIG.sheets.tareasDocentes);
  if (!tareasSheet) return 0;

  const normalizedEmail = normalizeKey(correo);
  const normalizedMateria = normalizePlain(materia);
  const normalizedDocumento = normalizePlain(documento);
  const normalizedPeriodo = normalizePlain(periodo);
  const estado = normalizePlain(estadoObjetivo).toUpperCase();

  const rows = tareasSheet.getDataRange().getValues();
  let updated = 0;
  rows.forEach((row, index) => {
    if (index === 0) return;
    if (!emailMatches(row[1], normalizedEmail)) return;
    if (normalizePlain(row[5]) !== normalizedDocumento) return;
    if (!periodoMatches(row[3], normalizedPeriodo, false)) return;
    if (normalizedMateria && normalizedMateria !== 'GENERAL' && normalizePlain(row[4]) !== normalizedMateria) return;
    if ((row[7] || 'PENDIENTE') === 'INACTIVO') return;
    if (normalizePlain(row[7]).toUpperCase() === estado) return;
    tareasSheet.getRange(index + 1, 8).setValue(estado);
    updated += 1;
  });
  return updated;
}


function uploadCapacitacionDocente(payload) {
  const {
    docente,
    correo,
    carrera,
    periodo,
    fileName,
    mimeType,
    fileContent,
    nombreCertificado,
    fechaCertificado,
    lugar,
    horas,
    entidad,
  } = payload;
  if (!correo || !fileContent || !fileName) {
    return { success: false, message: 'Complete los datos y adjunte el certificado.' };
  }
  const meta = [
    `Certificado: ${normalizePlain(nombreCertificado) || '-'}`,
    `Fecha: ${normalizePlain(fechaCertificado) || '-'}`,
    `Lugar: ${normalizePlain(lugar) || '-'}`,
    `Horas: ${normalizePlain(horas) || '-'}`,
    `Entidad: ${normalizePlain(entidad) || '-'}`,
  ].join(' | ');
  return uploadEvidence({
    docente,
    correo,
    carrera,
    materia: 'GENERAL',
    documento: 'Certificado de Capacitación Docente',
    periodo,
    fileName,
    mimeType,
    fileContent,
    observacion: meta,
  });
}

function reviewEvidence(correo, materia, documento, periodo, estado, observacion) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.registroArchivos);
  if (!sheet) return { success: false, message: 'Hoja REGISTRO_ARCHIVOS no existe.' };
  const rows = sheet.getDataRange().getValues();
  let matchIndex = -1;
  rows.forEach((row, index) => {
    if (
      index > 0 &&
      normalizeKey(row[1]) === normalizeKey(correo) &&
      normalizePlain(row[3]) === normalizePlain(materia) &&
      normalizePlain(row[4]) === normalizePlain(documento) &&
      normalizePlain(row[8]) === normalizePlain(periodo)
    ) {
      matchIndex = index;
    }
  });
  if (matchIndex === -1) return { success: false, message: 'No se encontró evidencia para actualizar.' };
  sheet.getRange(matchIndex + 1, 8).setValue(estado || 'EN REVISION');
  if (observacion !== undefined) {
    sheet.getRange(matchIndex + 1, 10).setValue(observacion || '');
  }
  logEvent(Session.getActiveUser().getEmail(), 'REVIEW_EVIDENCIA', `${correo} - ${documento} - ${estado}`);
  return { success: true };
}

function ensureEvidenceFolder(carrera, docente, periodo) {
  const root = getOrCreateFolder(CONFIG.rootFolderName, DriveApp.getRootFolder());
  const periodoFolder = getOrCreateFolder((periodo || getActivePeriodo()).replace('-', '_'), root);
  const carreraFolder = getOrCreateFolder(formatFolderName(carrera), periodoFolder);
  const profesoresFolder = getOrCreateFolder('Profesores', carreraFolder);
  return getOrCreateFolder(formatFolderName(docente), profesoresFolder);
}

function logEvent(usuario, accion, detalle) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.auditoria);
  if (!sheet) return;
  sheet.appendRow([new Date(), usuario, accion, detalle]);
}

function getDashboardData(role, carrera) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.dashboard);
  if (!sheet) return [];
  const rows = sheet.getDataRange().getValues();
  return rows.filter((row, index) => {
    if (index === 0) return false;
    if (role === CONFIG.roles.superadmin) return true;
    return row[0] === carrera;
  });
}

function getDocentePanelData(correo, periodoSeleccionado) {
  const normalizedEmail = normalizeKey(correo);
  const usuarios = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.usuarios).getDataRange().getValues();
  const user = usuarios.find((row, index) => index > 0 && normalizeKey(row[2]) === normalizedEmail);
  if (!user) return { success: false, message: 'Docente no encontrado.' };

  const normalizedPeriodo = normalizePlain(periodoSeleccionado);
  const periodo = normalizedPeriodo || '';
  const fallbackCarrera = normalizePlain(user[4]);

  // Regla de negocio: en panel docente mostrar SOLO asignaturas reales del docente en MATERIAS_DOCENTES.
  // Esto evita mezclar tareas de otras asignaturas/carreras con nombres similares.
  const materias = getMateriasByDocente(normalizedEmail, periodo);

  const carreras = new Set(
    materias.map((materia) => normalizeKey(materia.carrera)).filter((value) => value),
  );
  if (fallbackCarrera) carreras.add(normalizeKey(fallbackCarrera));

  const requisitos = getRequisitosPendientes(carreras, materias, periodo, normalizedEmail);
  const capacitaciones = getCapacitacionesByDocente(normalizedEmail, periodo);

  Logger.log(`[DOCENTE_PANEL] correo=${normalizedEmail} periodo=${periodo || 'TODOS'} carrera=${fallbackCarrera} materias=${materias.length} requisitos=${requisitos.length} capacitaciones=${capacitaciones.length}`);

  return {
    success: true,
    header: {
      nombre: user[1],
      carrera: fallbackCarrera,
      periodo,
      rol: user[3],
      correo: user[2],
    },
    materias,
    requisitos,
    capacitaciones,
  };
}

function getMateriasByDocente(correo, periodo) {
  const normalizedEmail = normalizeKey(correo);
  const normalizedPeriodo = normalizePlain(periodo);
  const normalizedPeriodoStrict = normalizePeriodoKey(periodo);

  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName(CONFIG.sheets.materiasDocentes);

  if (!sheet) return [];

  const rows = sheet.getDataRange().getValues();

  return rows
    .filter((row, index) => {
      if (index === 0) return false;

      const rowCorreo = normalizeKey(row[0]);
      if (!rowCorreo) return false;
      if (rowCorreo !== normalizedEmail && !emailMatches(row[0], normalizedEmail)) return false;

      if (!normalizedPeriodo) return true;
      if (!row[4]) return false;

      const rowPeriodo = normalizePlain(row[4]);
      const rowPeriodoStrict = normalizePeriodoKey(row[4]);

      // Cruce DOCENTE + PERIODO: primero exacto normalizado, luego fallback tolerante
      // para casos de formato en hoja (espacios/símbolos unicode de guion).
      if (rowPeriodoStrict && normalizedPeriodoStrict && rowPeriodoStrict === normalizedPeriodoStrict) {
        return true;
      }

      return periodoMatches(rowPeriodo, normalizedPeriodo, false);
    })
    .map((row) => ({
      carrera: row[1],
      nivel: row[2],
      materia: row[3],
      periodo: row[4],
    }));
}

function getMateriasDesdeTareasDocente(correo, periodo, carreraFallback) {
  const normalizedEmail = normalizeKey(correo);
  const normalizedPeriodo = normalizePlain(periodo);
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.tareasDocentes);
  if (!sheet) return [];
  const rows = sheet.getDataRange().getValues();
  const unique = new Map();
  rows.forEach((row, index) => {
    if (index === 0) return;
    if (!emailMatches(row[1], normalizedEmail)) return;
    if (normalizedPeriodo) {
      const rowPeriodo = normalizePlain(row[3]);
      if (!periodoMatches(rowPeriodo, normalizedPeriodo, false)) return;
    }
    const materia = normalizePlain(row[4]);
    if (!materia || materia === 'GENERAL') return;
    const key = `${normalizeKey(materia)}::${normalizePlain(row[3])}`;
    if (unique.has(key)) return;
    unique.set(key, {
      carrera: normalizePlain(row[2]) || carreraFallback || '',
      nivel: '-',
      materia,
      periodo: normalizePlain(row[3]) || normalizedPeriodo || '',
    });
  });
  return Array.from(unique.values());
}

function getRequisitosPendientes(carreras, materias, periodo, correo) {
  const requisitosSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.catalogoRequisitos)
    || SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.requisitos);
  const registrosSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.registroArchivos);
  if (!requisitosSheet || !registrosSheet) return [];
  const normalizedPeriodo = normalizePlain(periodo);
  const requisitosRows = requisitosSheet.getDataRange().getValues();
  const registros = registrosSheet.getDataRange().getValues();
  const tareasSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.tareasDocentes);
  const tareasRowsRaw = tareasSheet ? tareasSheet.getDataRange().getValues() : [];
  const tareasRows = tareasRowsRaw;
  const materiasSet = new Set(
    materias.map((materia) => normalizeKey(materia.materia)),
  );
  const normalizedEmail = normalizeKey(correo);
  const materiasDesdeTareasSet = new Set(
    tareasRows
      .filter((row, index) =>
        index > 0 &&
        emailMatches(row[1], normalizedEmail) &&
        (!normalizedPeriodo || (() => {
          const rowPeriodo = normalizePlain(row[3]);
          return periodoMatches(rowPeriodo, normalizedPeriodo, false);
        })()) &&
        (row[7] || 'PENDIENTE') !== 'INACTIVO',
      )
      .map((row) => normalizeKey(row[4]))
      .filter((value) => value && value !== 'general'),
  );
  const carrerasSet = new Set(
    Array.isArray(carreras)
      ? carreras.map((carrera) => normalizeKey(carrera)).filter((value) => value)
      : Array.from(carreras || []).map((carrera) => normalizeKey(carrera)).filter((value) => value),
  );
  const requisitosBase = requisitosRows
    .filter((row, index) =>
      index > 0 &&
      (!normalizePlain(row[0]) || carrerasSet.has(normalizeKey(row[0]))) &&
      periodoMatches(row[1], normalizedPeriodo, false) &&
      String(row[5] || 'SI').trim().toUpperCase() !== 'NO',
    )
    .filter((row) => {
      const normalizedMateria = normalizePlain(row[2]);
      const normalizedMateriaKey = normalizeKey(normalizedMateria);
      return (
        !normalizedMateria ||
        normalizedMateriaKey === 'general' ||
        materiasSet.has(normalizedMateriaKey) ||
        materiasDesdeTareasSet.has(normalizedMateriaKey)
      );
    })
    .map((row) => ({
      carrera: normalizePlain(row[0]),
      materia: normalizePlain(row[2]) || 'GENERAL',
      documento: normalizePlain(row[3]),
      fechaLimite: normalizeFechaLimite(row[4]),
      periodo: row[1],
      estado: resolveDocumentoEstado(
        registros,
        correo,
        row[2] || 'GENERAL',
        row[3],
        String(row[1] || '').trim(),
      ),
    }));

  const tareasDirectas = tareasRows
    .filter((row, index) =>
      index > 0 &&
      emailMatches(row[1], normalizedEmail) &&
      (!normalizedPeriodo || (() => {
        const rowPeriodo = normalizePlain(row[3]);
        return periodoMatches(rowPeriodo, normalizedPeriodo, false);
      })()) &&
      (row[7] || 'PENDIENTE') !== 'INACTIVO',
    )
    .map((row) => ({
      carrera: normalizePlain(row[2]),
      materia: normalizePlain(row[4]) || 'GENERAL',
      documento: normalizePlain(row[5]),
      fechaLimite: normalizeFechaLimite(row[6]),
      periodo: row[3],
      estado: resolveDocumentoEstado(
        registros,
        correo,
        normalizePlain(row[4]) || 'GENERAL',
        normalizePlain(row[5]),
        normalizePlain(row[3]),
      ),
    }))
    .filter((item) => {
      const materiaKey = normalizeKey(item.materia);
      return materiaKey === 'general' || materiasSet.has(materiaKey);
    });

  const unique = new Map();
  [...requisitosBase, ...tareasDirectas].forEach((item) => {
    const key = `${normalizeKey(item.materia)}::${normalizeKey(item.documento)}::${normalizePlain(item.periodo)}`;
    if (!unique.has(key)) {
      unique.set(key, item);
      return;
    }
    const existing = unique.get(key);
    if (!existing.fechaLimite && item.fechaLimite) {
      existing.fechaLimite = item.fechaLimite;
    }
    if (normalizeKey(existing.estado) === 'pendiente' && normalizeKey(item.estado) !== 'pendiente') {
      existing.estado = item.estado;
    }
  });
  return Array.from(unique.values());
}

function resolveDocumentoEstado(registros, correo, materia, documento, periodo) {
  const normalizedEmail = normalizeKey(correo);
  const normalizedMateria = normalizePlain(materia);
  const normalizedDocumento = normalizePlain(documento);
  const normalizedPeriodo = normalizePlain(periodo);
  const matches = registros.filter(
    (row, index) =>
      index > 0 &&
      emailMatches(row[1], normalizedEmail) &&
      normalizePlain(row[3]) === normalizedMateria &&
      normalizePlain(row[4]) === normalizedDocumento &&
      periodoMatches(row[8], normalizedPeriodo, false),
  );
  if (!matches.length) return 'PENDIENTE';
  const last = matches[matches.length - 1];
  return last[7] || 'EN REVISION';
}

function validateDocenteMateria(correo, materia, periodo) {
  if (!materia || materia === 'GENERAL') return true;
  const normalizedEmail = normalizeKey(correo);
  const normalizedMateria = normalizePlain(materia);
  const normalizedPeriodo = normalizePlain(periodo);
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.materiasDocentes);
  if (sheet) {
    const rows = sheet.getDataRange().getValues();
    const foundMateria = rows.some((row, index) =>
      index > 0 &&
      emailMatches(row[0], normalizedEmail) &&
      normalizePlain(row[3]) === normalizedMateria &&
      periodoMatches(row[4], normalizedPeriodo, false),
    );
    if (foundMateria) return true;
  }
  return hasDocenteTaskAsignada(correo, materia, periodo);
}

function hasDocenteTaskAsignada(correo, materia, periodo) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.tareasDocentes);
  if (!sheet) return false;
  const normalizedEmail = normalizeKey(correo);
  const normalizedMateria = normalizePlain(materia);
  const normalizedPeriodo = normalizePlain(periodo);
  const rows = sheet.getDataRange().getValues();
  return rows.some((row, index) =>
    index > 0 &&
    emailMatches(row[1], normalizedEmail) &&
    normalizePlain(row[4]) === normalizedMateria &&
    (!normalizedPeriodo || (() => {
      const rowPeriodo = normalizePlain(row[3]);
      return periodoMatches(rowPeriodo, normalizedPeriodo, false);
    })()) &&
    (row[7] || 'PENDIENTE') !== 'INACTIVO',
  );
}

function normalizeKey(value) {
  return normalizePlain(value)
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase();
}

function normalizePlain(value) {
  return String(value || '')
    .replace(/[\u200B-\u200D\uFEFF]/g, '')
    .replace(/[\u2010\u2011\u2012\u2013\u2014\u2212]/g, '-')
    .replace(/\s+/g, ' ')
    .trim();
}
function normalizeFechaLimite(value) {
  if (!value) return '';
  if (Object.prototype.toString.call(value) === '[object Date]') {
    if (Number.isNaN(value.getTime())) return '';
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  const text = normalizePlain(value);
  if (!text) return '';
  const parsed = new Date(text);
  if (!Number.isNaN(parsed.getTime())) {
    return Utilities.formatDate(parsed, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return text;
}

function normalizePeriodoKey(value) {
  return normalizePlain(value)
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '');
}

function periodoMatches(sourcePeriodo, selectedPeriodo, allowEmptySource) {
  const normalizePeriodo = typeof normalizePeriodoKey === 'function'
    ? normalizePeriodoKey
    : (value) =>
      String(value || '')
        .replace(/[\u200B-\u200D\uFEFF]/g, '')
        .replace(/[\u2010\u2011\u2012\u2013\u2014\u2212]/g, '-')
        .replace(/\s+/g, ' ')
        .trim()
        .toLowerCase()
        .replace(/[^a-z0-9]/g, '');

  const selected = normalizePeriodo(selectedPeriodo);
  if (!selected) return true;
  const source = normalizePeriodo(sourcePeriodo);
  if (!source) return Boolean(allowEmptySource);
  return source === selected || source.includes(selected) || selected.includes(source);
}

function normalizeEmailIdentity(value) {
  const normalized = normalizePlain(value).toLowerCase();
  if (!normalized) return '';
  const [local, domain] = normalized.split('@');
  const localKey = String(local || normalized).replace(/[^a-z0-9]/g, '');
  const domainKey = String(domain || '').replace(/[^a-z0-9]/g, '');
  return domainKey ? `${localKey}@${domainKey}` : localKey;
}

function emailMatches(left, right) {
  const a = normalizeEmailIdentity(left);
  const b = normalizeEmailIdentity(right);
  if (!a || !b) return false;
  if (a === b) return true;

  const [aLocal] = a.split('@');
  const [bLocal] = b.split('@');
  if (!aLocal || !bLocal) return false;

  if (aLocal === bLocal) return true;
  const minLen = 6;
  return (
    (aLocal.length >= minLen && bLocal.startsWith(aLocal)) ||
    (bLocal.length >= minLen && aLocal.startsWith(bLocal))
  );
}

function hydrateMissingEmailInRows(rows, emailColumnIndex) {
  let lastEmail = '';
  return rows.map((row, index) => {
    if (index === 0) return row;
    const currentEmail = normalizePlain(row[emailColumnIndex]);
    if (currentEmail) {
      lastEmail = currentEmail;
      return row;
    }
    if (!lastEmail) return row;
    const hydrated = row.slice();
    hydrated[emailColumnIndex] = lastEmail;
    return hydrated;
  });
}

function getSuperadminDashboardData(periodo) {
  return buildDashboardData(periodo);
}



function sendRecordatorioCorreo(destinatario, asunto, mensaje) {
  const to = normalizePlain(destinatario);
  const subject = normalizePlain(asunto) || 'Recordatorio SGD';
  const body = normalizePlain(mensaje) || 'Tiene tareas pendientes por revisar/cargar en el sistema.';
  if (!to) throw new Error('Debe ingresar el correo destino.');
  MailApp.sendEmail(to, subject, body);
  logEvent(Session.getActiveUser().getEmail(), 'SEND_RECORDATORIO', `Para: ${to} | Asunto: ${subject}`);
  return { success: true };
}

function getAdminReportCsv(reportType, carrera, periodo) {
  const type = normalizeKey(reportType);
  const normalizedCarrera = normalizePlain(carrera);
  const normalizedPeriodo = normalizePlain(periodo);
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const toCsv = (rows) => rows
    .map((r) => r.map((c) => `"${String(c).replace(/"/g, '""')}"`).join(','))
    .join('\\n');

  if (type === 'docentes') {
    const rows = getDocentesPorCarrera(normalizedCarrera, normalizedPeriodo);
    const csvRows = [['NOMBRE', 'CORREO', 'MATERIAS', 'CAPACITACIONES']]
      .concat(rows.map((r) => [r.nombre, r.correo, r.materias, r.capacitaciones || 0]));
    return toCsv(csvRows);
  }

  if (type === 'materias') {
    const sheet = ss.getSheetByName(CONFIG.sheets.materiasDocentes);
    if (!sheet) return '"SIN_DATOS"';
    const rows = sheet.getDataRange().getValues();
    const filtered = rows.filter((row, i) => i === 0 || (
      normalizeKey(row[1]) === normalizeKey(normalizedCarrera) &&
      (!normalizedPeriodo || periodoMatches(row[4], normalizedPeriodo, false))
    ));
    return toCsv(filtered);
  }

  if (type === 'requisitos') {
    const rows = getRequisitosByCarreraPeriodo(normalizedCarrera, normalizedPeriodo);
    const csvRows = [['PERIODO', 'CARRERA', 'MATERIA', 'DOCUMENTO', 'FECHA_LIMITE', 'ESTADO']]
      .concat(rows.map((r) => [r.periodo, r.carrera, r.materia, r.documento, r.fechaLimite || '', r.estado]));
    return toCsv(csvRows);
  }

  if (type === 'cumplimiento') {
    const data = getAdminDashboardData(normalizedCarrera, normalizedPeriodo);
    const csvRows = [['DOCENTE', 'TOTAL', 'SUBIDOS', 'PENDIENTES', 'CUMPLIMIENTO']]
      .concat((data.rows || []).map((r) => [r.docente, r.total, r.subidos, r.pendientes, `${r.cumplimiento}%`]));
    return toCsv(csvRows);
  }

  throw new Error('Tipo de reporte no soportado.');
}

function exportSheetCsv(sheetName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet) throw new Error(`Hoja ${sheetName} no existe.`);
  const values = sheet.getDataRange().getValues();
  const csv = values.map((row) => row.map((cell) => `"${String(cell).replace(/"/g, '""')}"`).join(',')).join('\\n');
  return csv;
}

// ========================================================================
// FUNCIONES PARA EL PANEL DE COORDINADOR (ADMIN)
// ========================================================================

function saveRequisito(carrera, materia, documento, fechaLimite, periodo, estado) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.sheets.catalogoRequisitos) || ss.getSheetByName(CONFIG.sheets.requisitos);
  if (!sheet) throw new Error('Hoja CATALOGO_REQUISITOS/REQUISITOS no existe.');
  
  const rows = sheet.getDataRange().getValues();
  const activo = (estado || 'ACTIVO') === 'INACTIVO' ? 'NO' : 'SI';
  const fechaNormalizada = normalizeFechaLimite(fechaLimite);
  const existingIndex = rows.findIndex((row, index) =>
    index > 0 &&
    normalizeKey(row[0]) === normalizeKey(carrera) &&
    normalizePlain(row[1]) === normalizePlain(periodo) &&
    normalizePlain(row[2]) === normalizePlain(materia) &&
    normalizePlain(row[3]) === normalizePlain(documento),
  );

  if (existingIndex > 0) {
    sheet.getRange(existingIndex + 1, 5).setValue(fechaNormalizada);
    sheet.getRange(existingIndex + 1, 6).setValue(activo);
  } else {
    sheet.appendRow([carrera, periodo, materia || 'GENERAL', documento, fechaNormalizada, activo]);
  }

  logEvent(Session.getActiveUser().getEmail(), 'SAVE_CATALOGO_REQUISITO', `${documento} - ${materia} - ${periodo}`);
  return { success: true };
}

function assignTasksToDocentes(carrera, periodo, materia, documentos, fechaLimite, asignadoPor, docenteObjetivo) {
  const normalizedCarrera = normalizeKey(carrera);
  const normalizedPeriodo = normalizePlain(periodo);
  const fechaNormalizada = normalizeFechaLimite(fechaLimite);

  if (!normalizedCarrera || !normalizedPeriodo) {
    throw new Error('Faltan datos para asignar tareas a docentes.');
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const materiasSheet = ss.getSheetByName(CONFIG.sheets.materiasDocentes);
  if (!materiasSheet) throw new Error('Hoja MATERIAS_DOCENTES no existe.');
  createSheetIfMissing(ss, CONFIG.sheets.tareasDocentes, [
    ['TASK_ID', 'CORREO_DOCENTE', 'CARRERA', 'PERIODO', 'MATERIA', 'DOCUMENTO', 'FECHA_LIMITE', 'ESTADO', 'CREATED_AT', 'ASIGNADO_POR'],
  ]);
  createSheetIfMissing(ss, CONFIG.sheets.catalogoRequisitos, [
    ['CARRERA', 'PERIODO', 'MATERIA', 'DOCUMENTO', 'FECHA_LIMITE', 'ACTIVO'],
  ]);
  createSheetIfMissing(ss, CONFIG.sheets.catalogoCertificados, [
    ['CERT_TIPO_ID', 'CARRERA/TODAS', 'NOMBRE_CERTIFICADO', 'OBLIGATORIO', 'ACTIVO'],
  ]);
  createSheetIfMissing(ss, CONFIG.sheets.certificadosDocente, [
    ['REG_ID', 'PERIODO', 'CORREO_DOCENTE', 'DOCENTE', 'CARRERA', 'CERT_TIPO_ID', 'NOMBRE_CERTIFICADO', 'LINK_DRIVE', 'FECHA_SUBIDA', 'ESTADO', 'VERSION', 'OBSERVACION', 'REVISOR', 'REVISADO_AT'],
  ]);
  createSheetIfMissing(ss, CONFIG.sheets.entregasCertificados, [
    ['DOC_CERT_ID', 'LINK_DRIVE', 'FECHA_SUBIDA', 'VERSION', 'ESTADO_REVISION', 'OBSERVACION', 'REVISOR', 'REVISADO_AT'],
  ]);

  const tareasSheet = ss.getSheetByName(CONFIG.sheets.tareasDocentes);
  const catalogoSheet = ss.getSheetByName(CONFIG.sheets.catalogoRequisitos) || ss.getSheetByName(CONFIG.sheets.requisitos);
  const materiasRows = materiasSheet.getDataRange().getValues();
  const tareasRows = tareasSheet.getDataRange().getValues();
  const catalogoRows = catalogoSheet ? catalogoSheet.getDataRange().getValues() : [];

  const materiaSeleccionada = normalizePlain(materia) || 'GENERAL';
  const normalizedFechaLimite = normalizePlain(fechaLimite);

  // Si coordinación selecciona tarea(s) explícitas en lista, respetar esa selección.
  let catalogo = [];
  if (Array.isArray(documentos) && documentos.length > 0) {
    catalogo = documentos
      .map((doc) => normalizePlain(doc))
      .filter((doc) => doc)
      .map((doc) => ({ materia: materiaSeleccionada, documento: doc, fechaLimite: fechaNormalizada }));
  }

  // Fallback: usar catálogo por carrera+periodo solo si no hubo selección explícita.
  if (!catalogo.length) {
    catalogo = catalogoRows
      .filter((row, index) => index > 0)
      .filter((row) =>
        normalizeKey(row[0]) === normalizedCarrera &&
        periodoMatches(row[1], normalizedPeriodo, false) &&
        String(row[5] || 'SI').trim().toUpperCase() !== 'NO',
      )
      .map((row) => ({
        materia: normalizePlain(row[2]) || 'GENERAL',
        documento: normalizePlain(row[3]),
        fechaLimite: row[4] || '',
      }))
      .filter((row) => row.documento)
      .filter((row) => materiaSeleccionada === 'GENERAL' || normalizeKey(row.materia) === normalizeKey(materiaSeleccionada));
  }

  // Compatibilidad adicional si catálogo/filtro quedó vacío y llega selección manual.
  if (!catalogo.length && Array.isArray(documentos) && documentos.length > 0) {
    const normalizedMateria = normalizePlain(materia) || 'GENERAL';
    catalogo = documentos

      .map((doc) => normalizePlain(doc))
      .filter((doc) => doc)
      .map((doc) => ({ materia: normalizedMateria, documento: doc, fechaLimite: fechaNormalizada }));
  }

  if (!catalogo.length) {
    return { success: true, created: 0, docentes: 0, message: 'No hay requisitos activos en el catálogo para carrera/período.' };
  }

  const docentes = new Set();
  materiasRows.forEach((row, index) => {
    if (index === 0) return;
    const correo = normalizeKey(row[0]);
    if (!correo) return;
    if (normalizeKey(row[1]) !== normalizedCarrera) return;
    if (!periodoMatches(row[4], normalizedPeriodo, false)) return;
    if (materiaSeleccionada !== 'GENERAL' && normalizeKey(row[3]) !== normalizeKey(materiaSeleccionada)) return;
    if (docenteObjetivo && !emailMatches(correo, docenteObjetivo)) return;
    docentes.add(correo);
  });

  const existing = new Set();
  const existingRowIndexesByKey = new Map();
  tareasRows
    .filter((row, index) => index > 0)
    .forEach((row, idx) => {
      const key = `${normalizeKey(row[1])}::${normalizeKey(row[4])}::${normalizeKey(row[5])}::${normalizePlain(row[3])}`;
      existing.add(key);
      const sheetRowIndex = idx + 2;
      if (!existingRowIndexesByKey.has(key)) existingRowIndexesByKey.set(key, []);
      existingRowIndexesByKey.get(key).push(sheetRowIndex);
    });

  let created = 0;
  let touched = 0;
  let fechaActualizada = 0;

  docentes.forEach((docenteCorreo) => {
    catalogo.forEach((item) => {
      const key = `${docenteCorreo}::${normalizeKey(item.materia)}::${normalizeKey(item.documento)}::${normalizedPeriodo}`;
      if (existing.has(key)) {
        if (item.fechaLimite) {
          const rowIndexes = existingRowIndexesByKey.get(key) || [];
          rowIndexes.forEach((sheetRowIndex) => {
            const currentFecha = normalizePlain(tareasSheet.getRange(sheetRowIndex, 7).getValue());
            if (currentFecha !== item.fechaLimite) {
              tareasSheet.getRange(sheetRowIndex, 7).setValue(item.fechaLimite);
              fechaActualizada += 1;
            }
          });
        }
        touched += 1;
        return;
      }
      const taskId = `TASK-${Utilities.getUuid()}`;
      tareasSheet.appendRow([
        taskId,
        docenteCorreo,
        carrera,
        normalizedPeriodo,
        item.materia,
        item.documento,
        item.fechaLimite,
        'PENDIENTE',
        new Date(),
        asignadoPor || Session.getActiveUser().getEmail(),
      ]);
      created += 1;
      existing.add(key);
      existingRowIndexesByKey.set(key, [tareasSheet.getLastRow()]);
    });
  });

  logEvent(asignadoPor || Session.getActiveUser().getEmail(), 'GENERATE_TAREAS_DOCENTE', `Periodo ${normalizedPeriodo} - docentes ${docentes.size} - creadas ${created} - existentes ${touched}`);
  return { success: true, created, docentes: docentes.size, existing: touched, fechaActualizada };
}

function parseComparableDate(value) {
  if (!value) return null;
  if (Object.prototype.toString.call(value) === '[object Date]') {
    if (Number.isNaN(value.getTime())) return null;
    return new Date(value.getFullYear(), value.getMonth(), value.getDate());
  }
  const raw = normalizePlain(value);
  if (!raw) return null;
  const iso = raw.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (iso) return new Date(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3]));
  const dmy = raw.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (dmy) return new Date(Number(dmy[3]), Number(dmy[2]) - 1, Number(dmy[1]));
  const parsed = new Date(raw);
  if (Number.isNaN(parsed.getTime())) return null;
  return new Date(parsed.getFullYear(), parsed.getMonth(), parsed.getDate());
}

function getLatestRegistroForRequirement(registros, correo, materia, documento, periodo) {
  const normalizedEmail = normalizeKey(correo);
  const normalizedMateria = normalizePlain(materia);
  const normalizedDocumento = normalizePlain(documento);
  const normalizedPeriodo = normalizePlain(periodo);
  let latest = null;
  registros.forEach((row, index) => {
    if (index === 0) return;
    if (!emailMatches(row[1], normalizedEmail)) return;
    if (normalizePlain(row[3]) !== normalizedMateria) return;
    if (normalizePlain(row[4]) !== normalizedDocumento) return;
    if (!periodoMatches(row[8], normalizedPeriodo, false)) return;
    const fecha = parseComparableDate(row[6]);
    if (!latest || (fecha && latest.fecha && fecha.getTime() >= latest.fecha.getTime()) || (fecha && !latest.fecha)) {
      latest = {
        fecha,
        estado: normalizePlain(row[7]).toUpperCase() || 'EN REVISION',
      };
    }
  });
  return latest;
}

function scoreRequirementBySubmission(req, latestRegistro) {
  if (!latestRegistro) return { submitted: false, onTime: false, late: false, score: 0 };
  const fechaLimite = parseComparableDate(req.fechaLimite);
  if (!fechaLimite || !latestRegistro.fecha) {
    return { submitted: true, onTime: true, late: false, score: 1 };
  }
  if (latestRegistro.fecha.getTime() <= fechaLimite.getTime()) {
    return { submitted: true, onTime: true, late: false, score: 1 };
  }
  return { submitted: true, onTime: false, late: true, score: 0.5 };
}

function resolvePuntualidadEstado(total, onTime, late, pending) {
  if (!total) return 'SIN TAREAS';
  if (pending === total) return 'SIN PRESENTACIÓN';
  if (late > 0 && pending > 0) return 'PARCIAL (CON RETRASOS)';
  if (late > 0) return 'CON RETRASOS';
  if (onTime > 0 && pending > 0) return 'PARCIAL (A TIEMPO)';
  if (onTime === total) return 'A TIEMPO';
  return 'EN PROCESO';
}

function getRequisitosByCarreraPeriodo(carrera, periodo) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.sheets.catalogoRequisitos) || ss.getSheetByName(CONFIG.sheets.requisitos);
  if (!sheet) return [];
  const tareasSheet = ss.getSheetByName(CONFIG.sheets.tareasDocentes);
  const rows = sheet.getDataRange().getValues();
  const tareasRows = tareasSheet ? tareasSheet.getDataRange().getValues() : [];
  const normalizedCarrera = String(carrera || '').trim();
  const normalizedPeriodo = String(periodo || '').trim();
  const base = rows
    .filter(
      (row, index) =>
        index > 0 &&
        (!String(row[0] || '').trim() || String(row[0] || '').trim() === normalizedCarrera) &&
        String(row[1] || '').trim() === normalizedPeriodo &&
        String(row[5] || 'SI').trim().toUpperCase() !== 'NO',
    )
    .map((row) => ({
      carrera: row[0],
      materia: row[2],
      documento: row[3],
      fechaLimite: row[4],
      periodo: row[1],
      estado: (row[5] || 'SI').toString().toUpperCase() === 'NO' ? 'INACTIVO' : 'ACTIVO',
    }));

  const direct = tareasRows
    .filter(
      (row, index) =>
        index > 0 &&
        normalizeKey(row[2]) === normalizeKey(normalizedCarrera) &&
        periodoMatches(row[3], normalizedPeriodo, false) &&
        (row[7] || 'PENDIENTE') !== 'INACTIVO',
    )
    .map((row) => ({
      carrera: row[2],
      materia: row[4],
      documento: row[5],
      fechaLimite: row[6],
      periodo: row[3],
      estado: row[7] || 'PENDIENTE',
    }));

  const unique = new Map();
  [...base, ...direct].forEach((item) => {
    const key = `${normalizeKey(item.carrera)}::${normalizeKey(item.materia)}::${normalizeKey(item.documento)}::${normalizePlain(item.periodo)}`;
    if (!unique.has(key)) unique.set(key, item);
  });
  return Array.from(unique.values());
}


function getAsignacionesDocentesByCarreraPeriodo(carrera, periodo) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tareasSheet = ss.getSheetByName(CONFIG.sheets.tareasDocentes);
  if (!tareasSheet) return [];

  const usuariosSheet = ss.getSheetByName(CONFIG.sheets.usuarios);
  const usuariosRows = usuariosSheet ? usuariosSheet.getDataRange().getValues() : [];
  const nombreByCorreo = new Map();
  usuariosRows.forEach((row, index) => {
    if (index === 0) return;
    const correo = normalizeKey(row[2]);
    if (!correo) return;
    nombreByCorreo.set(correo, normalizePlain(row[1]) || row[2]);
  });

  const registrosSheet = ss.getSheetByName(CONFIG.sheets.registroArchivos);
  const registrosRows = registrosSheet ? registrosSheet.getDataRange().getValues() : [];

  const normalizedCarrera = normalizeKey(carrera);
  const normalizedPeriodo = normalizePlain(periodo);
  const rows = tareasSheet.getDataRange().getValues();

  const grouped = new Map();
  rows.forEach((row, index) => {
    if (index === 0) return;
    if (normalizeKey(row[2]) !== normalizedCarrera) return;
    if (!periodoMatches(row[3], normalizedPeriodo, false)) return;
    if ((row[7] || 'PENDIENTE') === 'INACTIVO') return;

    const correoDocente = normalizeKey(row[1]);
    const documento = normalizePlain(row[5]);
    if (!correoDocente || !documento) return;

    const groupKey = `${correoDocente}::${normalizeKey(documento)}::${normalizePlain(row[3])}`;
    if (!grouped.has(groupKey)) {
      grouped.set(groupKey, {
        groupKey,
        periodo: normalizePlain(row[3]),
        carrera: normalizePlain(row[2]),
        correoDocente,
        docente: nombreByCorreo.get(correoDocente) || row[1],
        documento,
        fechaLimite: normalizeFechaLimite(row[6]),
        estados: [],
        taskIds: [],
        materias: new Set(),
        linkArchivo: '',
      });
    }

    const item = grouped.get(groupKey);
    item.estados.push(normalizePlain(row[7]) || 'PENDIENTE');
    item.taskIds.push(normalizePlain(row[0]));
    const materia = normalizePlain(row[4]);
    if (materia && materia !== 'GENERAL') item.materias.add(materia);
    if (!item.fechaLimite && row[6]) item.fechaLimite = normalizeFechaLimite(row[6]);
  });

  // Vincular último archivo subido por docente/documento/periodo.
  registrosRows.forEach((row, index) => {
    if (index === 0) return;
    const correo = normalizeKey(row[1]);
    const documento = normalizePlain(row[4]);
    const periodoRow = normalizePlain(row[8]);
    const key = `${correo}::${normalizeKey(documento)}::${periodoRow}`;
    if (!grouped.has(key)) return;
    const item = grouped.get(key);
    if (!row[5]) return;
    const fechaActual = row[6] ? new Date(row[6]).getTime() : 0;
    const fechaPrev = item._lastUploadAt ? new Date(item._lastUploadAt).getTime() : 0;
    if (!item.linkArchivo || fechaActual >= fechaPrev) {
      item.linkArchivo = row[5];
      item._lastUploadAt = row[6] || '';
    }
  });

  const resolveEstado = (estados) => {
    const uniq = Array.from(new Set(estados.map((v) => normalizeKey(v)).filter(Boolean)));
    if (!uniq.length) return 'PENDIENTE';
    if (uniq.length === 1) return estados[0] || 'PENDIENTE';
    if (uniq.every((v) => v === 'aprobado')) return 'APROBADO';
    if (uniq.some((v) => v === 'rechazado')) return 'RECHAZADO';
    if (uniq.some((v) => v === 'enrevision')) return 'EN REVISION';
    return 'MIXTO';
  };

  const rowsOut = Array.from(grouped.values()).map((item) => {
    const documentoKey = normalizeKey(item.documento);
    const totalMaterias = item.materias.size;
    let observacion = '';
    if ((documentoKey.includes('pea') || documentoKey.includes('plan analitico')) && totalMaterias > 1) {
      observacion = `Debe cargar ${totalMaterias} documentos por separado (uno por cada asignatura a su cargo).`;
    }
    return {
      groupKey: item.groupKey,
      taskIds: item.taskIds.filter((id) => id),
      periodo: item.periodo,
      carrera: item.carrera,
      docente: item.docente,
      correo: item.correoDocente,
      asignaturas: item.materias.size ? Array.from(item.materias).sort((a, b) => a.localeCompare(b)).join(', ') : 'GENERAL',
      documento: item.documento,
      fechaLimite: item.fechaLimite,
      estado: resolveEstado(item.estados),
      linkArchivo: item.linkArchivo || '',
      observacion,
    };
  });

  rowsOut.sort((a, b) => {
    if (a.docente !== b.docente) return a.docente.localeCompare(b.docente);
    if (a.documento !== b.documento) return a.documento.localeCompare(b.documento);
    return a.periodo.localeCompare(b.periodo);
  });

  return rowsOut;
}

function updateTareasEstado(taskIds, nuevoEstado) {
  const estado = normalizePlain(nuevoEstado).toUpperCase();
  const permitidos = new Set(['PENDIENTE', 'EN REVISION', 'APROBADO', 'RECHAZADO']);
  if (!permitidos.has(estado)) throw new Error('Estado no permitido.');

  const ids = Array.isArray(taskIds)
    ? taskIds.map((id) => normalizePlain(id)).filter((id) => id)
    : String(taskIds || '').split('|').map((id) => normalizePlain(id)).filter((id) => id);
  if (!ids.length) throw new Error('No se recibieron tareas para actualizar.');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tareasSheet = ss.getSheetByName(CONFIG.sheets.tareasDocentes);
  if (!tareasSheet) throw new Error('Hoja TAREAS_DOCENTES no existe.');

  const rows = tareasSheet.getDataRange().getValues();
  let updated = 0;
  rows.forEach((row, index) => {
    if (index === 0) return;
    const taskId = normalizePlain(row[0]);
    if (!ids.includes(taskId)) return;
    tareasSheet.getRange(index + 1, 8).setValue(estado);
    updated += 1;
  });

  syncRegistroEstadoByTaskIds(ids, estado);

  logEvent(Session.getActiveUser().getEmail(), 'UPDATE_TAREA_ESTADO', `Tareas ${updated} actualizadas a ${estado}`);
  return { success: true, updated, estado };
}

function syncRegistroEstadoByTaskIds(taskIds, estado) {
  const idsSet = new Set(taskIds.map((id) => normalizePlain(id)));
  if (!idsSet.size) return 0;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tareasSheet = ss.getSheetByName(CONFIG.sheets.tareasDocentes);
  const registrosSheet = ss.getSheetByName(CONFIG.sheets.registroArchivos);
  if (!tareasSheet || !registrosSheet) return 0;

  const tareasRows = tareasSheet.getDataRange().getValues();
  const objetivos = [];
  tareasRows.forEach((row, index) => {
    if (index === 0) return;
    const taskId = normalizePlain(row[0]);
    if (!idsSet.has(taskId)) return;
    objetivos.push({
      correo: normalizeKey(row[1]),
      materia: normalizePlain(row[4]),
      documento: normalizePlain(row[5]),
      periodo: normalizePlain(row[3]),
    });
  });
  if (!objetivos.length) return 0;

  const registrosRows = registrosSheet.getDataRange().getValues();
  let updated = 0;
  objetivos.forEach((target) => {
    let matchIndex = -1;
    registrosRows.forEach((row, index) => {
      if (index === 0) return;
      if (!emailMatches(row[1], target.correo)) return;
      if (normalizePlain(row[4]) !== target.documento) return;
      if (!periodoMatches(row[8], target.periodo, false)) return;
      if (target.materia && target.materia !== 'GENERAL' && normalizePlain(row[3]) !== target.materia) return;
      matchIndex = index;
    });
    if (matchIndex === -1) return;
    registrosSheet.getRange(matchIndex + 1, 8).setValue(estado);
    registrosRows[matchIndex][7] = estado;
    updated += 1;
  });

  return updated;
}

function getPeriodosRegistroCertificados() {
  const periodos = [];
  for (let anio = 2025; anio <= 2030; anio += 1) {
    periodos.push(`${anio}-1P`);
    periodos.push(`${anio}-2P`);
  }
  return periodos;
}

function getCatalogoCertificadosByCarreraPeriodo(carrera) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.catalogoCertificados);
  if (!sheet) return [];
  const normalizedCarrera = normalizeKey(carrera);
  const rows = sheet.getDataRange().getValues();
  return rows
    .filter((row, index) => index > 0)
    .filter((row) => String(row[4] || 'SI').trim().toUpperCase() !== 'NO')
    .filter((row) => {
      const carreraRow = normalizeKey(row[1]);
      return !carreraRow || carreraRow === 'todas' || carreraRow === normalizedCarrera;
    })
    .map((row) => ({
      certTipoId: normalizePlain(row[0]),
      carrera: normalizePlain(row[1]),
      nombreCertificado: normalizePlain(row[2]),
      obligatorio: String(row[3] || 'SI').trim().toUpperCase() === 'NO' ? 'NO' : 'SI',
      activo: String(row[4] || 'SI').trim().toUpperCase() === 'NO' ? 'NO' : 'SI',
    }))
    .filter((row) => row.certTipoId && row.nombreCertificado);
}

function generarCertificadosDelPeriodo(carrera, periodo, _fechaLimite, correoDocenteObjetivo) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  createSheetIfMissing(ss, CONFIG.sheets.certificadosDocente, [
    ['REG_ID', 'PERIODO', 'CORREO_DOCENTE', 'DOCENTE', 'CARRERA', 'CERT_TIPO_ID', 'NOMBRE_CERTIFICADO', 'LINK_DRIVE', 'FECHA_SUBIDA', 'ESTADO', 'VERSION', 'OBSERVACION', 'REVISOR', 'REVISADO_AT'],
  ]);
  const usuariosSheet = ss.getSheetByName(CONFIG.sheets.usuarios);
  if (!usuariosSheet) throw new Error('Faltan hojas base para generar certificados.');

  const normalizedCarrera = normalizeKey(carrera);
  const normalizedPeriodo = normalizePlain(periodo);
  if (!normalizedCarrera || !normalizedPeriodo) throw new Error('Debe seleccionar carrera y periodo de registro.');

  const usuariosRows = usuariosSheet.getDataRange().getValues();
  const certSheet = ss.getSheetByName(CONFIG.sheets.certificadosDocente);
  const certRows = certSheet.getDataRange().getValues();

  const docentes = usuariosRows
    .filter((row, index) => index > 0)
    .filter((row) => normalizeKey(row[3]) === normalizeKey(CONFIG.roles.docente))
    .filter((row) => String(row[6] || 'ACTIVO').toUpperCase() === 'ACTIVO')
    .filter((row) => normalizeKey(row[4]) === normalizedCarrera)
    .filter((row) => !correoDocenteObjetivo || emailMatches(row[2], correoDocenteObjetivo));

  const catalogo = getCatalogoCertificadosByCarreraPeriodo(carrera);
  if (!catalogo.length) return { success: true, created: 0, existentes: 0, docentes: docentes.length, message: 'No hay certificados activos en el catálogo.' };

  const existingKey = new Set(
    certRows
      .filter((r, i) => i > 0)
      .map((r) => `${normalizeKey(r[2])}::${normalizePlain(r[1])}::${normalizeKey(r[5])}`),
  );

  let created = 0;
  let existentes = 0;

  docentes.forEach((docRow) => {
    const correo = normalizeKey(docRow[2]);
    const docente = normalizePlain(docRow[1]) || docRow[2];
    catalogo.forEach((cert) => {
      const key = `${correo}::${normalizedPeriodo}::${normalizeKey(cert.certTipoId)}`;
      if (existingKey.has(key)) {
        existentes += 1;
        return;
      }
      certSheet.appendRow([
        `REG-${Utilities.getUuid()}`,
        normalizedPeriodo,
        correo,
        docente,
        normalizePlain(carrera),
        cert.certTipoId,
        cert.nombreCertificado,
        '',
        '',
        'PENDIENTE',
        1,
        '',
        '',
        '',
      ]);
      created += 1;
      existingKey.add(key);
    });
  });

  Logger.log(`[CERT_GENERAR] carrera=${carrera} periodo=${normalizedPeriodo} created=${created} existentes=${existentes}`);
  logEvent(Session.getActiveUser().getEmail(), 'GENERAR_CERTIFICADOS_PERIODO', `${carrera} ${periodo} creados ${created}`);
  return { success: true, created, existentes, docentes: docentes.length };
}

function getCertificadosDocente(correo, periodo) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const certSheet = ss.getSheetByName(CONFIG.sheets.certificadosDocente);
  const usuariosSheet = ss.getSheetByName(CONFIG.sheets.usuarios);
  const normalizedEmail = normalizeKey(correo);
  const normalizedPeriodo = normalizePlain(periodo);
  if (!normalizedEmail || !normalizedPeriodo) return [];

  let carrera = '';
  let docente = correo;
  if (usuariosSheet) {
    const users = usuariosSheet.getDataRange().getValues();
    const found = users.find((r, i) => i > 0 && emailMatches(r[2], normalizedEmail));
    if (found) {
      docente = normalizePlain(found[1]) || correo;
      carrera = normalizePlain(found[4]);
    }
  }

  const catalogo = getCatalogoCertificadosByCarreraPeriodo(carrera);
  const rows = certSheet ? certSheet.getDataRange().getValues() : [];
  const latestByKey = new Map();
  rows.forEach((row, i) => {
    if (i === 0) return;
    if (!emailMatches(row[2], normalizedEmail)) return;
    if (!periodoMatches(row[1], normalizedPeriodo, false)) return;
    const certTipoId = normalizePlain(row[5]);
    const key = `${normalizeKey(row[2])}::${normalizePlain(row[1])}::${normalizeKey(certTipoId)}`;
    const version = Number(row[10]) || 1;
    const current = latestByKey.get(key);
    if (!current || version >= (Number(current.version) || 1)) {
      latestByKey.set(key, {
        regId: normalizePlain(row[0]),
        periodo: normalizePlain(row[1]),
        correo: normalizePlain(row[2]),
        docente: normalizePlain(row[3]),
        carrera: normalizePlain(row[4]),
        certTipoId,
        nombreCertificado: normalizePlain(row[6]),
        link: row[7] || '',
        fechaSubida: row[8] || '',
        estado: normalizePlain(row[9]) || 'PENDIENTE',
        version,
        observacion: normalizePlain(row[11]) || '',
      });
    }
  });

  return catalogo.map((cat) => {
    const key = `${normalizedEmail}::${normalizedPeriodo}::${normalizeKey(cat.certTipoId)}`;
    const existing = latestByKey.get(key);
    if (!existing) {
      return {
        regId: '',
        periodo: normalizedPeriodo,
        certTipoId: cat.certTipoId,
        nombreCertificado: cat.nombreCertificado,
        obligatorio: cat.obligatorio,
        estado: 'PENDIENTE',
        version: 0,
        link: '',
        observacion: '',
      };
    }
    return Object.assign({ obligatorio: cat.obligatorio }, existing);
  });
}

function uploadCertificadoDocente(payload) {
  const {
    correo,
    docente,
    carrera,
    periodo,
    certTipoId,
    nombreCertificado,
    fileName,
    mimeType,
    fileContent,
  } = payload;

  const normalizedEmail = normalizeKey(correo);
  const normalizedPeriodo = normalizePlain(periodo);
  const normalizedTipo = normalizePlain(certTipoId);
  if (!normalizedEmail || !normalizedPeriodo || !normalizedTipo || !fileContent || !fileName) {
    return { success: false, message: 'Datos incompletos para subir certificado.' };
  }

  const evidenceFolder = ensureEvidenceFolder(carrera, docente || correo, normalizedPeriodo);
  const certFolder = getOrCreateFolder('Certificados', evidenceFolder);
  const blob = Utilities.newBlob(Utilities.base64Decode(fileContent), mimeType, fileName);
  const file = certFolder.createFile(blob);

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const certSheet = ss.getSheetByName(CONFIG.sheets.certificadosDocente);
  if (!certSheet) throw new Error('Hoja CERTIFICADOS_DOCENTE no existe.');
  const rows = certSheet.getDataRange().getValues();

  let maxVersion = 0;
  let prevEstado = 'PENDIENTE';
  rows.forEach((row, i) => {
    if (i === 0) return;
    if (!emailMatches(row[2], normalizedEmail)) return;
    if (!periodoMatches(row[1], normalizedPeriodo, false)) return;
    if (normalizeKey(row[5]) !== normalizeKey(normalizedTipo)) return;
    maxVersion = Math.max(maxVersion, Number(row[10]) || 1);
    prevEstado = normalizePlain(row[9]) || prevEstado;
  });

  const newVersion = maxVersion + 1;
  const regId = `REG-${Utilities.getUuid()}`;
  certSheet.appendRow([
    regId,
    normalizedPeriodo,
    normalizedEmail,
    normalizePlain(docente) || correo,
    normalizePlain(carrera),
    normalizedTipo,
    normalizePlain(nombreCertificado) || normalizedTipo,
    file.getUrl(),
    new Date(),
    'EN REVISION',
    newVersion,
    '',
    '',
    '',
  ]);

  Logger.log(`[CERT_UPLOAD] correo=${normalizedEmail} periodo=${normalizedPeriodo} tipo=${normalizedTipo} version=${newVersion} prevEstado=${prevEstado}`);
  logEvent(normalizedEmail, 'UPLOAD_CERTIFICADO', `${normalizedPeriodo} ${normalizedTipo} v${newVersion}`);
  return { success: true, link: file.getUrl(), version: newVersion, regId };
}

function getCertificadosAdmin(carrera, periodo, estadoFiltro, docenteFiltro, tipoFiltro) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const certSheet = ss.getSheetByName(CONFIG.sheets.certificadosDocente);
  if (!certSheet) return [];
  const rows = certSheet.getDataRange().getValues();
  const normalizedCarrera = normalizeKey(carrera);
  const normalizedPeriodo = normalizePlain(periodo);
  const estadoNorm = normalizeKey(estadoFiltro);
  const docenteNorm = normalizeKey(docenteFiltro);
  const tipoNorm = normalizeKey(tipoFiltro);

  return rows
    .filter((r, i) => i > 0)
    .filter((r) => !normalizedCarrera || normalizeKey(r[4]) === normalizedCarrera)
    .filter((r) => !normalizedPeriodo || periodoMatches(r[1], normalizedPeriodo, false))
    .filter((r) => !estadoNorm || normalizeKey(r[9]) === estadoNorm)
    .filter((r) => !docenteNorm || emailMatches(r[2], docenteNorm) || normalizeKey(r[3]).includes(docenteNorm))
    .filter((r) => !tipoNorm || normalizeKey(r[5]) === tipoNorm)
    .map((r) => ({
      regId: r[0],
      periodo: r[1],
      correo: r[2],
      docente: r[3],
      carrera: r[4],
      certTipoId: r[5],
      nombreCertificado: r[6],
      link: r[7] || '',
      fechaSubida: r[8] || '',
      estado: r[9] || 'PENDIENTE',
      version: Number(r[10]) || 1,
      observacion: r[11] || '',
      revisor: r[12] || '',
      revisadoAt: r[13] || '',
    }));
}

function reviewCertificadoDocente(regId, estado, observacion) {
  const nextEstado = normalizePlain(estado).toUpperCase();
  const permitidos = new Set(['EN REVISION', 'APROBADO', 'RECHAZADO']);
  if (!permitidos.has(nextEstado)) throw new Error('Estado no permitido para revisión.');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const certSheet = ss.getSheetByName(CONFIG.sheets.certificadosDocente);
  if (!certSheet) throw new Error('Hoja CERTIFICADOS_DOCENTE no existe.');

  const rows = certSheet.getDataRange().getValues();
  const idx = rows.findIndex((r, i) => i > 0 && normalizePlain(r[0]) === normalizePlain(regId));
  if (idx === -1) throw new Error('No se encontró certificado docente.');

  certSheet.getRange(idx + 1, 10).setValue(nextEstado);
  certSheet.getRange(idx + 1, 12).setValue(observacion || '');
  certSheet.getRange(idx + 1, 13).setValue(Session.getActiveUser().getEmail());
  certSheet.getRange(idx + 1, 14).setValue(new Date());

  Logger.log(`[CERT_REVIEW] regId=${regId} estado=${nextEstado}`);
  logEvent(Session.getActiveUser().getEmail(), 'REVIEW_CERTIFICADO', `${regId} -> ${nextEstado}`);
  return { success: true, estado: nextEstado };
}

function sendCertificadosReminder(carrera, periodo, estadoList) {
  const estados = Array.isArray(estadoList) && estadoList.length ? estadoList : ['PENDIENTE', 'RECHAZADO'];
  const rows = getCertificadosAdmin(carrera, periodo, '', '', '');
  const target = rows.filter((r) => estados.includes(String(r.estado || '').toUpperCase()));
  const byCorreo = new Map();
  target.forEach((item) => {
    if (!item.correo) return;
    if (!byCorreo.has(item.correo)) byCorreo.set(item.correo, []);
    byCorreo.get(item.correo).push(item);
  });

  let sent = 0;
  byCorreo.forEach((items, correo) => {
    const detalle = items.map((x) => `- ${x.nombreCertificado} [${x.certTipoId}] (${x.estado}) periodo ${x.periodo}`).join('\\n');
    const body = `Estimado/a docente,

Tiene certificados pendientes/rechazados por regularizar:
${detalle}

Por favor, ingrese al sistema y cargue/actualice su certificado en el periodo correspondiente.`;
    MailApp.sendEmail(correo, 'Recordatorio de certificados pendientes/rechazados', body);
    sent += 1;
  });

  Logger.log(`[CERT_REMINDER] carrera=${carrera} periodo=${periodo} correos=${sent}`);
  logEvent(Session.getActiveUser().getEmail(), 'REMINDER_CERTIFICADOS', `${carrera} ${periodo} enviados ${sent}`);
  return { success: true, sent, totalRegistros: target.length };
}

function getAdminDashboardData(carrera, periodo) {
  const rows = buildDashboardData(periodo, carrera);
  let totalDocs = 0;
  let totalSubidos = 0;
  let totalPendientes = 0;
  rows.forEach((row) => {
    totalDocs += Number(row.total) || 0;
    totalSubidos += Number(row.subidos) || 0;
    totalPendientes += Number(row.pendientes) || 0;
  });
  const cumplimiento = totalDocs > 0 ? Math.round((totalSubidos / totalDocs) * 100) : 0;
  const resumenCapacitacion = getCapacitacionesResumen(carrera, periodo);
  return {
    rows: rows.map((row) => ({
      docente: row.docente,
      total: row.total,
      subidos: row.subidos,
      pendientes: row.pendientes,
      cumplimiento: row.cumplimiento,
    })),
    stats: {
      total: rows.length,
      subidos: totalSubidos,
      pendientes: totalPendientes,
      cumplimiento,
      capacitaciones: resumenCapacitacion.total,
    },
  };
}
function getDocenteCumplimientoByPeriodo(correo) {
  const normalizedEmail = normalizeKey(correo);
  if (!normalizedEmail) return [];
  const periodos = getPeriodosByDocente(correo);
  const rows = [];
  periodos.forEach((periodo) => {
    const data = buildDashboardData(periodo, '');
    const item = (data || []).find((row) => normalizeKey(row.correo || '') === normalizedEmail || normalizeKey(row.docente || '') === normalizedEmail);
    if (!item) return;
    rows.push({
      periodo,
      total: item.total || 0,
      subidos: item.subidos || 0,
      pendientes: item.pendientes || 0,
      cumplimiento: item.cumplimiento || 0,
      enFecha: item.enFecha || 0,
      fueraDeFecha: item.fueraDeFecha || 0,
      estadoPuntualidad: item.estadoPuntualidad || 'EN PROCESO',
    });
  });
  rows.sort((a, b) => String(a.periodo).localeCompare(String(b.periodo)));
  return rows;
}


function getCapacitacionesResumen(carrera, periodo) {
  const registrosSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.registroArchivos);
  if (!registrosSheet) return { total: 0, rows: [] };
  const normalizedCarrera = normalizeKey(carrera);
  const normalizedPeriodo = normalizePlain(periodo);
  const rows = registrosSheet.getDataRange().getValues();
  const byDocente = new Map();
  rows.forEach((row, index) => {
    if (index === 0) return;
    if (normalizeKey(row[4]) !== normalizeKey('Certificado de Capacitación Docente')) return;
    if (normalizedCarrera && normalizeKey(row[2]) !== normalizedCarrera) return;
    if (normalizedPeriodo && normalizePlain(row[8]) !== normalizedPeriodo) return;
    const key = normalizeKey(row[1]);
    if (!key) return;
    const current = byDocente.get(key) || { docente: row[0], correo: row[1], total: 0 };
    current.total += 1;
    byDocente.set(key, current);
  });
  return { total: Array.from(byDocente.values()).reduce((acc, item) => acc + item.total, 0), rows: Array.from(byDocente.values()) };
}

function buildDashboardData(periodo, carreraFilter) {
  const normalizedPeriodo = String(periodo || '').trim();
  const materiasSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.materiasDocentes);
  const usuariosSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.usuarios);
  const requisitosSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.catalogoRequisitos)
    || SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.requisitos);
  const registrosSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.registroArchivos);
  if (!materiasSheet || !usuariosSheet || !requisitosSheet || !registrosSheet) return [];

  const materiasRows = materiasSheet.getDataRange().getValues();
  const usuariosRows = usuariosSheet.getDataRange().getValues();
  const requisitosRows = requisitosSheet.getDataRange().getValues();
  const registrosRows = registrosSheet.getDataRange().getValues();
  const docentesIndex = new Map();

  materiasRows.forEach((row, index) => {
    if (index === 0) return;
    const carrera = row[1];
    if (carreraFilter && carrera !== carreraFilter) return;
    if (normalizedPeriodo && String(row[4] || '').trim() !== normalizedPeriodo) return;
    const correo = String(row[0] || '').trim().toLowerCase();
    if (!correo) return;
    const key = `${carrera}::${correo}`;
    const entry = docentesIndex.get(key) || { carrera, correo, materias: new Set() };
    entry.materias.add(row[3]);
    docentesIndex.set(key, entry);
  });

  const usuariosIndex = new Map();
  usuariosRows.forEach((row, index) => {
    if (index === 0) return;
    const correo = String(row[2] || '').trim().toLowerCase();
    if (!correo) return;
    usuariosIndex.set(correo, row);
  });

  const requisitosByCarrera = new Map();
  requisitosRows.forEach((row, index) => {
    if (index === 0) return;
    const carrera = row[0];
    const rowPeriodo = String(row[1] || '').trim();
    const rowMateria = row[2] || 'GENERAL';
    const rowDocumento = row[3];
    const rowActivo = String(row[5] || 'SI').trim().toUpperCase();
    if (carreraFilter && carrera !== carreraFilter) return;
    if (normalizedPeriodo && rowPeriodo !== normalizedPeriodo) return;
    if (rowActivo === 'NO' || rowActivo === 'INACTIVO') return;
    const list = requisitosByCarrera.get(carrera) || [];
    list.push({
      materia: rowMateria,
      documento: rowDocumento,
      periodo: rowPeriodo,
    });
    requisitosByCarrera.set(carrera, list);
  });
return Array.from(docentesIndex.values()).map((entry) => {
    const requisitos = requisitosByCarrera.get(entry.carrera) || [];
    const materiasSet = entry.materias;
    const totalRequisitos = requisitos.filter((req) => req.materia === 'GENERAL' || materiasSet.has(req.materia));
    const total = totalRequisitos.length;
    let subidos = 0;
    let scoreTotal = 0;
    let enFecha = 0;
    let fueraDeFecha = 0;
    totalRequisitos.forEach((req) => {
      const latestRegistro = getLatestRegistroForRequirement(registrosRows, entry.correo, req.materia, req.documento, req.periodo);
      const score = scoreRequirementBySubmission(req, latestRegistro);
      if (score.submitted) subidos += 1;
      if (score.onTime) enFecha += 1;
      if (score.late) fueraDeFecha += 1;
      scoreTotal += score.score;
    });
    const pendientes = Math.max(total - subidos, 0);
    const cumplimiento = total > 0 ? Math.round((scoreTotal / total) * 100) : 0;
    const estadoPuntualidad = resolvePuntualidadEstado(total, enFecha, fueraDeFecha, pendientes);
    const userRow = usuariosIndex.get(entry.correo) || [];
    return {
      carrera: entry.carrera,
      docente: userRow[1] || entry.correo,
      correo: entry.correo,
      total,
      subidos,
      pendientes,
      enFecha,
      fueraDeFecha,
      estadoPuntualidad,
      cumplimiento,
      periodo: normalizedPeriodo || getActivePeriodo() || '',
    };
  });
}

function getCarreras() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.carreras);
  if (!sheet) return [];
  const rows = sheet.getDataRange().getValues();
  return rows.filter((row, index) => index > 0).map((row) => row[1]);
}

function getMateriasByCarrera(carrera, periodo) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.materiasDocentes);
  if (!sheet) return [];
  const rows = sheet.getDataRange().getValues();
  const materias = new Set();
  rows.forEach((row, index) => {
    if (index > 0 && row[1] === carrera && (!periodo || row[4] === periodo)) {
      materias.add(row[3]);
    }
  });
  return ['GENERAL', ...Array.from(materias)];
}

function getPeriodos() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.periodos);
  if (!sheet) return [];
  const rows = sheet.getDataRange().getValues();
  const periodos = rows
    .filter((row, index) => index > 0)
    .map((row) => normalizePlain(row[0]))
    .filter((periodo) => periodo);
  return Array.from(new Set(periodos));
}

function getPeriodosByDocente(correo) {
  const normalizedEmail = normalizeKey(correo);
  if (!normalizedEmail) return [];

  const collect = new Set();
  const pushPeriodo = (value) => {
    const normalized = normalizePlain(value);
    if (normalized) collect.add(normalized);
  };

  const materiasSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.materiasDocentes);
  if (materiasSheet) {
    const rows = materiasSheet.getDataRange().getValues();
    rows.forEach((row, index) => {
      if (index === 0) return;
      if (!emailMatches(row[0], normalizedEmail)) return;
      pushPeriodo(row[4]);
    });
  }

  // Modelo NO destructivo: sumar también periodos detectados por tareas,
  // aunque ya existan periodos en materias académicas.
  const tareasSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.tareasDocentes);
  if (tareasSheet) {
    const rows = tareasSheet.getDataRange().getValues();
    rows.forEach((row, index) => {
      if (index === 0) return;
      if (!emailMatches(row[1], normalizedEmail)) return;
      if ((row[7] || 'PENDIENTE') === 'INACTIVO') return;
      pushPeriodo(row[3]);
    });
  }

  return Array.from(collect);
}

function getDocentesPorCarrera(carrera, periodo) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const materiasSheet = ss.getSheetByName(CONFIG.sheets.materiasDocentes);
  const usuariosSheet = ss.getSheetByName(CONFIG.sheets.usuarios);
  if (!materiasSheet || !usuariosSheet) return [];
  const normalizedPeriodo = String(periodo || '').trim();
  const materiasRows = materiasSheet.getDataRange().getValues();
  const usuariosRows = usuariosSheet.getDataRange().getValues();
  const docentesMap = new Map();

  materiasRows.forEach((row, index) => {
    if (index === 0) return;
    if (row[1] !== carrera) return;
    if (normalizedPeriodo && String(row[4] || '').trim() !== normalizedPeriodo) return;
    const correo = String(row[0] || '').trim().toLowerCase();
    if (!correo) return;
    const current = docentesMap.get(correo) || { materias: 0 };
    docentesMap.set(correo, { materias: current.materias + 1 });
  });

  const usuariosIndex = new Map();
  usuariosRows.forEach((row, index) => {
    if (index === 0) return;
    const correo = String(row[2] || '').trim().toLowerCase();
    if (!correo) return;
    usuariosIndex.set(correo, row);
  });

  const capCount = new Map();
  const registrosSheet = ss.getSheetByName(CONFIG.sheets.registroArchivos);
  if (registrosSheet) {
    const regRows = registrosSheet.getDataRange().getValues();
    regRows.forEach((row, index) => {
      if (index === 0) return;
      if (normalizeKey(row[2]) !== normalizeKey(carrera)) return;
      if (normalizedPeriodo && !periodoMatches(row[8], normalizedPeriodo, false)) return;
      if (normalizeKey(row[4]) !== normalizeKey('Certificado de Capacitación Docente')) return;
      const correo = String(row[1] || '').trim().toLowerCase();
      if (!correo) return;
      capCount.set(correo, (capCount.get(correo) || 0) + 1);
    });
  }

  return Array.from(docentesMap.entries()).map(([correo, data]) => {
    const userRow = usuariosIndex.get(correo) || [];
    return {
      nombre: userRow[1] || correo,
      correo,
      materias: data.materias,
      capacitaciones: capCount.get(correo) || 0,
    };
  });
}
function getMateriasAsignablesAdmin(carrera, periodo, correoDocente) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const materiasSheet = ss.getSheetByName(CONFIG.sheets.materiasDocentes);
  if (!materiasSheet) return [];

  const normalizedCarrera = normalizeKey(carrera);
  const normalizedPeriodo = normalizePlain(periodo);
  const normalizedCorreo = normalizeKey(correoDocente);
  const rows = materiasSheet.getDataRange().getValues();
  const materias = new Set();

  rows.forEach((row, index) => {
    if (index === 0) return;
    if (normalizeKey(row[1]) !== normalizedCarrera) return;
    if (normalizedPeriodo && !periodoMatches(row[4], normalizedPeriodo, false)) return;
    if (normalizedCorreo && !emailMatches(row[0], normalizedCorreo)) return;

    const materia = normalizePlain(row[3]);
    if (!materia || normalizeKey(materia) === 'general') return;
    materias.add(materia);
  });

  return Array.from(materias).sort((a, b) => a.localeCompare(b));
}





function getUsuariosList() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.usuarios);
  if (!sheet) return [];
  const rows = sheet.getDataRange().getValues();
  return rows
    .filter((row, index) => index > 0)
    .map((row) => ({
      nombre: row[1],
      correo: row[2],
      rol: row[3],
      carrera: row[4],
      estado: row[6],
    }));
}

// ========================================================================
// FUNCIONES PARA EL PANEL SUPERADMIN
// ========================================================================

function createUsuario(nombre, correo, password, rol, carrera) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.sheets.usuarios);
  if (!sheet) throw new Error('Hoja USUARIOS no existe.');

  const rows = sheet.getDataRange().getValues();
  const existingUser = rows.find((row, index) => index > 0 && row[2] === correo);
  if (existingUser) {
    throw new Error('El correo ya está registrado.');
  }

  const userId = `USR-${Utilities.getUuid()}`;
  sheet.appendRow([userId, nombre, correo, rol, carrera || '', password, 'ACTIVO']);

  if (rol === CONFIG.roles.docente && carrera) {
    createDocenteFolder(carrera, nombre, correo);
  }

  logEvent(Session.getActiveUser().getEmail(), 'CREATE_USUARIO', `Usuario ${nombre} creado con rol ${rol}`);
  return { success: true, userId };
}

function getCapacitacionesByDocente(correo, periodo) {
  const normalizedEmail = normalizeKey(correo);
  const normalizedPeriodo = normalizePlain(periodo);
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // Fuente 1: hoja CAPACITACIONES (si existe)
  const capSheet = ss.getSheetByName('CAPACITACIONES');
  if (capSheet) {
    const rows = capSheet.getDataRange().getValues();
    const headers = rows[0] || [];
    const idx = (name, fallback) => {
      const i = headers.findIndex((h) => normalizeKey(h) === normalizeKey(name));
      return i >= 0 ? i : fallback;
    };
    const iCorreo = idx('CORREO', 1);
    const iPeriodo = idx('PERIODO', 2);
    const iFecha = idx('FECHA', 0);
    const iNombre = idx('NOMBRE_CERTIFICADO', 3);
    const iHoras = idx('HORAS', 4);
    const iEntidad = idx('ENTIDAD', 5);
    const iLugar = idx('LUGAR', 6);
    const iEstado = idx('ESTADO', 7);
    const iLink = idx('LINK_DRIVE', 8);

    return rows
      .filter((row, index) => index > 0)
      .filter((row) => emailMatches(row[iCorreo], normalizedEmail))
      .filter((row) => !normalizedPeriodo || periodoMatches(row[iPeriodo], normalizedPeriodo, false))
      .map((row) => ({
        fecha: row[iFecha],
        nombreCertificado: normalizePlain(row[iNombre]) || '-',
        horas: normalizePlain(row[iHoras]) || '-',
        entidad: normalizePlain(row[iEntidad]) || '-',
        lugar: normalizePlain(row[iLugar]) || '-',
        estado: normalizePlain(row[iEstado]) || 'EN REVISION',
        link: row[iLink] || '',
      }));
  }

  // Fuente 2: REGISTRO_ARCHIVOS (fallback)
  const registrosSheet = ss.getSheetByName(CONFIG.sheets.registroArchivos);
  if (!registrosSheet) return [];
  const rows = registrosSheet.getDataRange().getValues();
  return rows
    .filter((row, index) => index > 0)
    .filter((row) => emailMatches(row[1], normalizedEmail))
    .filter((row) => normalizeKey(row[4]) === normalizeKey('Certificado de Capacitación Docente'))
    .filter((row) => !normalizedPeriodo || periodoMatches(row[8], normalizedPeriodo, false))
    .map((row) => ({
      fecha: row[6],
      nombreCertificado: (() => {
        const obs = String(row[9] || '');
        const part = obs.split('|').map((x) => x.trim()).find((x) => x.startsWith('Certificado:'));
        return part ? part.replace('Certificado:', '').trim() : 'Certificado de Capacitación Docente';
      })(),
      horas: (() => {
        const obs = String(row[9] || '');
        const part = obs.split('|').map((x) => x.trim()).find((x) => x.startsWith('Horas:'));
        return part ? part.replace('Horas:', '').trim() : '-';
      })(),
      entidad: (() => {
        const obs = String(row[9] || '');
        const part = obs.split('|').map((x) => x.trim()).find((x) => x.startsWith('Entidad:'));
        return part ? part.replace('Entidad:', '').trim() : '-';
      })(),
      lugar: (() => {
        const obs = String(row[9] || '');
        const part = obs.split('|').map((x) => x.trim()).find((x) => x.startsWith('Lugar:'));
        return part ? part.replace('Lugar:', '').trim() : '-';
      })(),
      estado: normalizePlain(row[7]) || 'EN REVISION',
      link: row[5] || '',
    }));
}
function getHistorialDocente(correo, periodo, soloAprobados) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.registroArchivos);
  if (!sheet) return [];
  const normalizedEmail = (correo || '').trim().toLowerCase();
  const normalizedPeriodo = String(periodo || '').trim();
  const onlyApproved = Boolean(soloAprobados);
  const rows = sheet.getDataRange().getValues();
  return rows
    .filter((row, index) =>
      index > 0 &&
      String(row[1] || '').trim().toLowerCase() === normalizedEmail &&
      (!onlyApproved || normalizePlain(row[7]).toUpperCase() === 'APROBADO') &&
      (!normalizedPeriodo || String(row[8] || '').trim() === normalizedPeriodo),
    )
    .map((row) => ({
      docente: row[0],
      correo: row[1],
      carrera: row[2],
      materia: row[3],
      documento: row[4],
      link: row[5],
      fecha: row[6],
      estado: row[7],
      periodo: row[8],
      observacion: row[9],
    }))
    .reverse();
}
