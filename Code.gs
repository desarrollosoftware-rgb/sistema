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
    ['CORREO', 'CARRERA', 'MATERIA', 'DOCUMENTO', 'FECHA_LIMITE', 'PERIODO', 'ESTADO', 'FECHA_ASIGNACION', 'ASIGNADO_POR'],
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
  const sample = normalized.split('\n').slice(0, 5).join('\n');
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
  const folder = ensureEvidenceFolder(carrera, docente, periodo);
  const blob = Utilities.newBlob(Utilities.base64Decode(fileContent), mimeType, fileName);
  const file = folder.createFile(blob);
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.registroArchivos);
  sheet.appendRow([docente, correo, carrera, materia, documento, file.getUrl(), new Date(), 'EN REVISION', periodo, observacion || '']);
  logEvent(correo, 'UPLOAD_EVIDENCIA', `${documento} - ${materia}`);
  return { success: true, link: file.getUrl() };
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
  const materiasDesdeTareas = getMateriasDesdeTareasDocente(normalizedEmail, periodo, fallbackCarrera);
  const materiasAsignadas = getMateriasByDocente(normalizedEmail, periodo);

  const materiasMap = new Map();
  const materiasFuente = materiasDesdeTareas.length > 0
    ? [...materiasDesdeTareas, ...materiasAsignadas]
    : [...materiasAsignadas, ...materiasDesdeTareas];

  materiasFuente.forEach((m) => {
    const key = `${normalizeKey(m.materia)}::${normalizePlain(m.periodo)}`;
    if (!materiasMap.has(key)) materiasMap.set(key, m);
  });

  const materias = Array.from(materiasMap.values());
  const carreras = new Set(
    materias.map((materia) => normalizeKey(materia.carrera)).filter((value) => value),
  );
  if (fallbackCarrera) carreras.add(normalizeKey(fallbackCarrera));
  const requisitos = getRequisitosPendientes(carreras, materias, periodo, normalizedEmail);

  if (materias.length === 0 && requisitos.length > 0) {
    const fakeMaterias = new Map();
    requisitos.forEach((r) => {
      if (r.materia && r.materia !== 'GENERAL') {
        const key = normalizeKey(r.materia);
        if (!fakeMaterias.has(key)) {
          fakeMaterias.set(key, {
            carrera: r.carrera || fallbackCarrera,
            nivel: '-',
            materia: r.materia,
            periodo: r.periodo,
          });
        }
      }
    });
    materias.push(...fakeMaterias.values());
  }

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
  };
}

function getMateriasByDocente(correo, periodo) {
  const normalizedEmail = normalizeKey(correo);
  const normalizedPeriodo = normalizePlain(periodo);

  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName(CONFIG.sheets.materiasDocentes);

  if (!sheet) return [];

  const rows = hydrateMissingEmailInRows(sheet.getDataRange().getValues(), 0);

  return rows
    .filter((row, index) => {
      if (index === 0) return false;
      if (!emailMatches(row[0], normalizedEmail)) return false;

      if (!normalizedPeriodo) return true;
      if (!row[4]) return true;

      const rowPeriodo = normalizePlain(row[4]);
      return periodoMatches(rowPeriodo, normalizedPeriodo, true);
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
  const rows = hydrateMissingEmailInRows(sheet.getDataRange().getValues(), 0);
  const unique = new Map();
  rows.forEach((row, index) => {
    if (index === 0) return;
    if (!emailMatches(row[0], normalizedEmail)) return;
    if (normalizedPeriodo) {
      const rowPeriodo = normalizePlain(row[5]);
      if (!periodoMatches(rowPeriodo, normalizedPeriodo, false)) return;
    }
    const materia = normalizePlain(row[2]);
    if (!materia || materia === 'GENERAL') return;
    const key = `${normalizeKey(materia)}::${normalizePlain(row[5])}`;
    if (unique.has(key)) return;
    unique.set(key, {
      carrera: normalizePlain(row[1]) || carreraFallback || '',
      nivel: '-',
      materia,
      periodo: normalizePlain(row[5]) || normalizedPeriodo || '',
    });
  });
  return Array.from(unique.values());
}

function getRequisitosPendientes(carreras, materias, periodo, correo) {
  const requisitosSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.requisitos);
  const registrosSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.registroArchivos);
  if (!requisitosSheet || !registrosSheet) return [];
  const normalizedPeriodo = normalizePlain(periodo);
  const requisitosRows = requisitosSheet.getDataRange().getValues();
  const registros = registrosSheet.getDataRange().getValues();
  const tareasSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.tareasDocentes);
  const tareasRowsRaw = tareasSheet ? tareasSheet.getDataRange().getValues() : [];
  const tareasRows = hydrateMissingEmailInRows(tareasRowsRaw, 0);
  const materiasSet = new Set(
    materias.map((materia) => normalizeKey(materia.materia)),
  );
  const normalizedEmail = normalizeKey(correo);
  const materiasDesdeTareasSet = new Set(
    tareasRows
      .filter((row, index) =>
        index > 0 &&
        emailMatches(row[0], normalizedEmail) &&
        (!normalizedPeriodo || (() => {
          const rowPeriodo = normalizePlain(row[5]);
          return periodoMatches(rowPeriodo, normalizedPeriodo, true);
        })()) &&
        (row[6] || 'ACTIVO') !== 'INACTIVO',
      )
      .map((row) => normalizeKey(row[2]))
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
      periodoMatches(row[4], normalizedPeriodo, false) &&
      (row[5] || 'ACTIVO') !== 'INACTIVO',
    )
    .filter((row) => {
      const normalizedMateria = normalizePlain(row[1]);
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
      materia: normalizePlain(row[1]) || 'GENERAL',
      documento: normalizePlain(row[2]),
      fechaLimite: row[3],
      periodo: row[4],
      estado: resolveDocumentoEstado(
        registros,
        correo,
        row[1] || 'GENERAL',
        row[2],
        String(row[4] || '').trim(),
      ),
    }));

  const tareasDirectas = tareasRows
    .filter((row, index) =>
      index > 0 &&
      emailMatches(row[0], normalizedEmail) &&
      (!normalizedPeriodo || (() => {
        const rowPeriodo = normalizePlain(row[5]);
        return periodoMatches(rowPeriodo, normalizedPeriodo, true);
      })()) &&
      (row[6] || 'ACTIVO') !== 'INACTIVO',
    )
    .map((row) => ({
      carrera: normalizePlain(row[1]),
      materia: normalizePlain(row[2]) || 'GENERAL',
      documento: normalizePlain(row[3]),
      fechaLimite: row[4],
      periodo: row[5],
      estado: resolveDocumentoEstado(
        registros,
        correo,
        normalizePlain(row[2]) || 'GENERAL',
        normalizePlain(row[3]),
        normalizePlain(row[5]),
      ),
    }));

  const unique = new Map();
  [...requisitosBase, ...tareasDirectas].forEach((item) => {
    const key = `${normalizeKey(item.materia)}::${normalizeKey(item.documento)}::${normalizePlain(item.periodo)}`;
    if (!unique.has(key)) unique.set(key, item);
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
    const rows = hydrateMissingEmailInRows(sheet.getDataRange().getValues(), 0);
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
  const rows = hydrateMissingEmailInRows(sheet.getDataRange().getValues(), 0);
  return rows.some((row, index) =>
    index > 0 &&
    emailMatches(row[0], normalizedEmail) &&
    normalizePlain(row[2]) === normalizedMateria &&
    (!normalizedPeriodo || (() => {
      const rowPeriodo = normalizePlain(row[5]);
      return periodoMatches(rowPeriodo, normalizedPeriodo, true);
    })()) &&
    (row[6] || 'ACTIVO') !== 'INACTIVO',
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

function normalizePeriodoKey(value) {
  return normalizePlain(value)
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '');
}

function periodoMatches(sourcePeriodo, selectedPeriodo, allowEmptySource) {
  const selected = normalizePeriodoKey(selectedPeriodo);
  if (!selected) return true;
  const source = normalizePeriodoKey(sourcePeriodo);
  if (!source) return Boolean(allowEmptySource);
  return source === selected || source.includes(selected) || selected.includes(source);
}

function normalizeEmailIdentity(value) {
  const normalized = normalizePlain(value).toLowerCase();
  if (!normalized) return '';
  const [local] = normalized.split('@');
  return normalizeKey(local || normalized);
}

function emailMatches(left, right) {
  const a = normalizeEmailIdentity(left);
  const b = normalizeEmailIdentity(right);
  return Boolean(a && b && a === b);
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

function exportSheetCsv(sheetName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet) throw new Error(`Hoja ${sheetName} no existe.`);
  const values = sheet.getDataRange().getValues();
  const csv = values.map((row) => row.map((cell) => `"${String(cell).replace(/"/g, '""')}"`).join(',')).join('\n');
  return csv;
}

// ========================================================================
// FUNCIONES PARA EL PANEL DE COORDINADOR (ADMIN)
// ========================================================================

function saveRequisito(carrera, materia, documento, fechaLimite, periodo, estado) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.sheets.requisitos);
  if (!sheet) throw new Error('Hoja REQUISITOS no existe.');
  const rows = sheet.getDataRange().getValues();
  const existingIndex = rows.findIndex((row, index) =>
    index > 0 &&
    row[0] === carrera &&
    row[1] === materia &&
    row[2] === documento &&
    row[4] === periodo,
  );

  if (existingIndex > 0) {
    sheet.getRange(existingIndex + 1, 4).setValue(fechaLimite);
    sheet.getRange(existingIndex + 1, 6).setValue(estado || 'ACTIVO');
  } else {
    sheet.appendRow([carrera, materia, documento, fechaLimite, periodo, estado || 'ACTIVO']);
  }

  logEvent(Session.getActiveUser().getEmail(), 'SAVE_REQUISITO', `${documento} - ${materia} - ${periodo}`);
  return { success: true };
}

function assignTasksToDocentes(carrera, periodo, materia, documentos, fechaLimite, asignadoPor) {
  const normalizedCarrera = normalizeKey(carrera);
  const normalizedPeriodo = normalizePlain(periodo);
  const normalizedMateria = normalizePlain(materia) || 'GENERAL';
  const docs = (documentos || []).map((doc) => normalizePlain(doc)).filter((doc) => doc);
  if (!normalizedCarrera || !normalizedPeriodo || !docs.length) {
    throw new Error('Faltan datos para asignar tareas a docentes.');
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const materiasSheet = ss.getSheetByName(CONFIG.sheets.materiasDocentes);
  if (!materiasSheet) throw new Error('Hoja MATERIAS_DOCENTES no existe.');
  createSheetIfMissing(ss, CONFIG.sheets.tareasDocentes, [
    ['CORREO', 'CARRERA', 'MATERIA', 'DOCUMENTO', 'FECHA_LIMITE', 'PERIODO', 'ESTADO', 'FECHA_ASIGNACION', 'ASIGNADO_POR'],
  ]);
  const tareasSheet = ss.getSheetByName(CONFIG.sheets.tareasDocentes);
  const requisitosSheet = ss.getSheetByName(CONFIG.sheets.requisitos);
  const materiasRows = materiasSheet.getDataRange().getValues();
  const tareasRows = tareasSheet.getDataRange().getValues();
  const requisitosRows = requisitosSheet ? requisitosSheet.getDataRange().getValues() : [];

  const existingRequisitos = new Set(
    requisitosRows
      .filter((row, index) => index > 0)
      .map((row) => `${normalizeKey(row[0])}::${normalizeKey(row[1])}::${normalizeKey(row[2])}::${normalizePlain(row[4])}`),
  );
  docs.forEach((doc) => {
    const reqKey = `${normalizedCarrera}::${normalizeKey(normalizedMateria)}::${normalizeKey(doc)}::${normalizedPeriodo}`;
    if (existingRequisitos.has(reqKey)) return;
    if (requisitosSheet) {
      requisitosSheet.appendRow([carrera, normalizedMateria, doc, fechaLimite || '', normalizedPeriodo, 'ACTIVO']);
      existingRequisitos.add(reqKey);
    }
  });

  const docentes = new Set();
  materiasRows.forEach((row, index) => {
    if (index === 0) return;
    const correo = normalizeKey(row[0]);
    if (!correo) return;
    if (normalizeKey(row[1]) !== normalizedCarrera) return;
    if (normalizePlain(row[4]) !== normalizedPeriodo) return;
    if (normalizedMateria !== 'GENERAL' && normalizePlain(row[3]) !== normalizedMateria) return;
    docentes.add(correo);
  });

  const existing = new Set(
    tareasRows
      .filter((row, index) => index > 0)
      .map((row) => `${normalizeKey(row[0])}::${normalizeKey(row[2])}::${normalizeKey(row[3])}::${normalizePlain(row[5])}`),
  );

  let created = 0;
  docentes.forEach((docenteCorreo) => {
    docs.forEach((doc) => {
      const key = `${docenteCorreo}::${normalizeKey(normalizedMateria)}::${normalizeKey(doc)}::${normalizedPeriodo}`;
      if (existing.has(key)) return;
      tareasSheet.appendRow([
        docenteCorreo,
        carrera,
        normalizedMateria,
        doc,
        fechaLimite || '',
        normalizedPeriodo,
        'ACTIVO',
        new Date(),
        asignadoPor || Session.getActiveUser().getEmail(),
      ]);
      created += 1;
    });
  });

  logEvent(asignadoPor || Session.getActiveUser().getEmail(), 'ASSIGN_TAREAS_DOCENTES', `Tareas creadas: ${created}`);
  return { success: true, created, docentes: docentes.size };
}

function getRequisitosByCarreraPeriodo(carrera, periodo) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.sheets.requisitos);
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
        String(row[4] || '').trim() === normalizedPeriodo,
    )
    .map((row) => ({
      carrera: row[0],
      materia: row[1],
      documento: row[2],
      fechaLimite: row[3],
      periodo: row[4],
      estado: row[5] || 'ACTIVO',
    }));

  const direct = tareasRows
    .filter(
      (row, index) =>
        index > 0 &&
        String(row[1] || '').trim() === normalizedCarrera &&
        String(row[5] || '').trim() === normalizedPeriodo &&
        (row[6] || 'ACTIVO') !== 'INACTIVO',
    )
    .map((row) => ({
      carrera: row[1],
      materia: row[2],
      documento: row[3],
      fechaLimite: row[4],
      periodo: row[5],
      estado: row[6] || 'ACTIVO',
    }));

  const unique = new Map();
  [...base, ...direct].forEach((item) => {
    const key = `${normalizeKey(item.carrera)}::${normalizeKey(item.materia)}::${normalizeKey(item.documento)}::${normalizePlain(item.periodo)}`;
    if (!unique.has(key)) unique.set(key, item);
  });
  return Array.from(unique.values());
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
  const requisitosSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.requisitos);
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
    if (carreraFilter && row[0] !== carreraFilter) return;
    if (normalizedPeriodo && String(row[4] || '').trim() !== normalizedPeriodo) return;
    if ((row[5] || 'ACTIVO') === 'INACTIVO') return;
    const carrera = row[0];
    const list = requisitosByCarrera.get(carrera) || [];
    list.push({
      materia: row[1] || 'GENERAL',
      documento: row[2],
      periodo: row[4],
    });
    requisitosByCarrera.set(carrera, list);
  });

  const registrosIndex = new Map();
  registrosRows.forEach((row, index) => {
    if (index === 0) return;
    if (normalizedPeriodo && String(row[8] || '').trim() !== normalizedPeriodo) return;
    const correo = String(row[1] || '').trim().toLowerCase();
    const carrera = row[2];
    const materia = row[3];
    const documento = row[4];
    const key = `${carrera}::${correo}::${materia}::${documento}`;
    registrosIndex.set(key, true);
  });

  return Array.from(docentesIndex.values()).map((entry) => {
    const requisitos = requisitosByCarrera.get(entry.carrera) || [];
    const materiasSet = entry.materias;
    const totalRequisitos = requisitos.filter((req) => req.materia === 'GENERAL' || materiasSet.has(req.materia));
    const total = totalRequisitos.length;
    let subidos = 0;
    totalRequisitos.forEach((req) => {
      const key = `${entry.carrera}::${entry.correo}::${req.materia}::${req.documento}`;
      if (registrosIndex.has(key)) subidos += 1;
    });
    const pendientes = Math.max(total - subidos, 0);
    const cumplimiento = total > 0 ? Math.round((subidos / total) * 100) : 0;
    const userRow = usuariosIndex.get(entry.correo) || [];
    return {
      carrera: entry.carrera,
      docente: userRow[1] || entry.correo,
      total,
      subidos,
      pendientes,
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
  return rows.filter((row, index) => index > 0).map((row) => row[0]);
}

function getDocentesPorCarrera(carrera, periodo) {
  const materiasSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.materiasDocentes);
  const usuariosSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.usuarios);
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

  return Array.from(docentesMap.entries()).map(([correo, data]) => {
    const userRow = usuariosIndex.get(correo) || [];
    return {
      nombre: userRow[1] || correo,
      correo,
      materias: data.materias,
    };
  });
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

function getHistorialDocente(correo, periodo) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheets.registroArchivos);
  if (!sheet) return [];
  const normalizedEmail = (correo || '').trim().toLowerCase();
  const normalizedPeriodo = String(periodo || '').trim();
  const rows = sheet.getDataRange().getValues();
  return rows
    .filter((row, index) =>
      index > 0 &&
      String(row[1] || '').trim().toLowerCase() === normalizedEmail &&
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
