'use strict';

/*
 * LOGISTIC CONTROL - Módulo 01: Depuración de inventario
 * Procesamiento íntegro en el navegador mediante SheetJS.
 * El libro original nunca se modifica ni se envía a un servidor.
 */

const LOCATION_EXCLUSIONS = [
  'ABILE/Existencias',
  'AMTES/Existencias/COPERATIVA AMATES',
  'ANDRA/Existencias',
  'AVRTL/Existencias',
  'BMERC/Existencias',
  'C95CF/Existencias',
  'CA10F/Existencias',
  'CA11F/Existencias',
  'CA19F/Existencias',
  'CA94F/Existencias',
  'CAASF/Existencias',
  'CACBF/Existencias',
  'CAFAF/Existencias',
  'CAGIF/Existencias',
  'CAJSG/Existencias',
  'CALUF/Existencias',
  'CAM3F/Existencias',
  'CAM4F/Existencias',
  'CAMAF/Existencias',
  'CAMFA/Existencias',
  'CAMOF/Existencias',
  'CAPEF/Existencias',
  'CAREF/Existencias',
  'CDZ12/Existencias',
  'CDZ12/Existencias/APARTADO',
  'CDZ12/Existencias/MANTENIMIENTOS',
  'CDZ12/Existencias/PRODUCTO DAÑADO',
  'CL20F/Existencias',
  'CL21F/Existencias',
  'CL74F/Existencias',
  'ECHPT/Existencias/COOPERATIVA',
  'FTEC1/Existencias',
  'FTECB/Existencias',
  'GLN/Existencias/COOPERATIVA CENTRAL',
  'GLN/Existencias/COOPERATIVA LA ESTACION',
  'INAR2/Existencias',
  'L8ANT/Existencias',
  'L9ANT/Existencias',
  'MORL/Existencias/COOPERATIVA',
  'PBAR/Existencias/COOPERATIVA',
  'PER/Existencias',
  'POPPT/Existencias/APTO MODELO',
  'POPPT/Existencias/COOPERATIVA',
  'PRY1/Existencias',
  'PRY1/Existencias/CONTROL CALIDAD',
  'PRY2/Existencias',
  'PRY2/Existencias/APARTADO',
  'PRY3/Existencias',
  'PRY4/Existencias',
  'PRY5/Existencias',
  'PRY6/Existencias',
  'QCHQ/Existencias',
  'QCYL/Existencias',
  'QMRFL/Existencias',
  'QOAK/Existencias',
  'QPRCO/Existencias',
  'QVRT/Existencias',
  'QVRT/Existencias/APTO MODELO',
  'STEC1/Existencias',
  'STEC1/Existencias/PERDIDA',
  'STEC2/Existencias',
  'STEC2/Existencias/DAÑADO',
  'STEC2/Existencias/MANTENIMIENTO',
  'STEC2/Existencias/REPARACION'
];

// Las exclusiones se aplican en el orden definido. Q Design se elimina por completo.
const DESCRIPTION_RULES = [
  { name: 'Q Design', match: ['q design'], matchMode: 'special', exceptions: [], label: 'Q Design' },
  { name: 'MYM', match: ['mym'], matchMode: 'word', exceptions: [], label: 'MYM' },
  { name: 'Facenco', match: ['facenco'], matchMode: 'word', exceptions: ['almohad'], label: 'Facenco' },
  { name: 'Olympia', match: ['olympia'], matchMode: 'word', exceptions: ['almohad'], label: 'Olympia' },
  { name: 'Ultra', match: ['ultra'], matchMode: 'contains', exceptions: ['almohad', 'celular', 'tablet'], label: 'Ultra' },
  // En el video la marca aparece como CONCEPTS; también admitimos la variante escrita inicialmente como CONCEPS.
  { name: 'Conceps / Concepts', match: ['conceps', 'concepts'], matchMode: 'word', exceptions: [], label: 'Conceps / Concepts' },
  // Se distingue MODERN / MODERNA de MODERNO, que aparece en productos QO y no se selecciona en el procedimiento manual.
  { name: 'Modern', match: ['modern', 'moderna'], matchMode: 'word', exceptions: ['almohad'], label: 'Modern' },
  { name: 'Bonjour', match: ['bonjour'], matchMode: 'word', exceptions: ['almohad', 'sala'], label: 'Bonjour' },
  { name: 'PSH', match: ['psh'], matchMode: 'word', exceptions: [], label: 'PSH' },
  { name: 'FLU', match: ['flu'], matchMode: 'word', exceptions: [], label: 'FLU' },
  { name: 'ACC', match: ['acc'], matchMode: 'contains', exceptions: [], label: 'ACC' }
];

const state = {
  file: null,
  workbook: null,
  rows: null,
  header: null,
  columns: null,
  headerRowIndex: -1,
  sheetName: '',
  result: null
};

const elements = {};

function normalizeText(value) {
  return String(value ?? '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLocaleLowerCase('es')
    .replace(/\s+/g, ' ')
    .trim();
}

function formatNumber(value) {
  return new Intl.NumberFormat('es-GT').format(value || 0);
}

function formatFileSize(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function showMessage(message, type = 'info') {
  elements.validationMessage.textContent = message;
  elements.validationMessage.className = `validation-message ${type}`;
}

function hideMessage() {
  elements.validationMessage.className = 'validation-message hidden';
  elements.validationMessage.textContent = '';
}

function findHeaderRow(workbook) {
  const required = {
    location: ['ubicacion', 'ubicacion interna'],
    // Algunas exportaciones de Odoo muestran este campo como Producto y otras como Código.
    code: ['codigo', 'producto', 'referencia interna', 'referencia'],
    description: ['descripcion', 'nombre del producto'],
    quantity: ['cantidad en inventario']
  };

  for (const sheetName of workbook.SheetNames) {
    const worksheet = workbook.Sheets[sheetName];
    const grid = XLSX.utils.sheet_to_json(worksheet, {
      header: 1,
      raw: true,
      defval: '',
      blankrows: true
    });

    const limit = Math.min(grid.length, 40);
    for (let rowIndex = 0; rowIndex < limit; rowIndex += 1) {
      const normalizedHeaders = grid[rowIndex].map(normalizeText);
      const findColumn = (aliases) => normalizedHeaders.findIndex((header) => aliases.includes(header));
      const location = findColumn(required.location);
      const code = findColumn(required.code);
      const description = findColumn(required.description);
      const quantity = findColumn(required.quantity);

      if (location !== -1 && code !== -1 && description !== -1 && quantity !== -1) {
        return {
          sheetName,
          worksheet,
          grid,
          headerRowIndex: rowIndex,
          columns: { location, code, description, quantity },
          header: grid[rowIndex]
        };
      }
    }
  }
  throw new Error('No se encontraron todos los encabezados requeridos: Ubicación, Producto o Código, Descripción y Cantidad en inventario. Revisa que el Excel contenga esas cuatro columnas.');
}

async function loadExcelFile(file) {
  if (!file) return;
  hideMessage();
  elements.processButton.disabled = true;
  elements.actionHint.textContent = 'Leyendo y verificando la estructura del archivo…';

  try {
    if (!/\.(xlsx|xls|xlsm|xlsb)$/i.test(file.name)) {
      throw new Error('Formato no compatible. Selecciona un archivo Excel (.xlsx, .xls, .xlsm o .xlsb).');
    }
    if (typeof XLSX === 'undefined') {
      throw new Error('No se pudo cargar la biblioteca de Excel. Verifica tu conexión a internet y vuelve a abrir la aplicación.');
    }

    const arrayBuffer = await file.arrayBuffer();
    const workbook = XLSX.read(arrayBuffer, { type: 'array', cellDates: false, dense: false });
    const detected = findHeaderRow(workbook);
    const rows = detected.grid.slice(detected.headerRowIndex + 1).filter((row) => row.some((cell) => cell !== '' && cell !== null && cell !== undefined));

    if (rows.length === 0) {
      throw new Error('Se encontraron los encabezados, pero no hay registros debajo de ellos.');
    }

    state.file = file;
    state.workbook = workbook;
    state.rows = rows;
    // Estandarizamos el encabezado Producto como Código, tal como lo haces antes de crear la tabla dinámica.
    state.header = [...detected.header];
    state.header[detected.columns.code] = 'Código';
    state.columns = detected.columns;
    state.headerRowIndex = detected.headerRowIndex;
    state.sheetName = detected.sheetName;
    state.result = null;

    elements.dropzone.classList.add('hidden');
    elements.selectedFile.classList.remove('hidden');
    elements.fileName.textContent = file.name;
    elements.fileMeta.textContent = `${formatFileSize(file.size)} · Hoja: ${detected.sheetName} · ${formatNumber(rows.length)} registros detectados`;
    elements.processButton.disabled = false;
    elements.actionHint.textContent = `${formatNumber(rows.length)} registros listos para depuración y tabla dinámica.`;
    elements.resultsPanel.classList.add('hidden');
    showMessage(`Archivo reconocido correctamente. Se detectaron Ubicación, Producto/Código, Descripción y Cantidad en inventario en la hoja “${detected.sheetName}”. El campo Producto se normalizará como Código en el resultado.`, 'success');
  } catch (error) {
    resetLoadedFile(false);
    showMessage(error.message || 'Ocurrió un error al leer el archivo.', 'error');
    elements.actionHint.textContent = 'No se pudo leer el archivo. Selecciona otro Excel.';
  }
}

function hasWholeWord(value, term) {
  const escaped = normalizeText(term).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  return new RegExp(`(^|[^a-z0-9])${escaped}($|[^a-z0-9])`).test(value);
}

function findDescriptionExclusion(description) {
  const value = normalizeText(description);
  if (!value) return null;

  // Q Design se elimina completamente, sin excepciones. Se reconocen
  // variantes como Q DESIGN y el error frecuente Q DESING, con o sin
  // separadores (espacio, guion, punto o guion bajo).
  const isQDesign = /(^|[^a-z0-9])q[\s._-]*des(?:ign|ing)($|[^a-z0-9])/.test(value);
  if (isQDesign) return 'Q Design';

  for (const rule of DESCRIPTION_RULES) {
    const hasBrand = rule.match.some((term) => (rule.matchMode === 'word'
      ? hasWholeWord(value, term)
      : value.includes(normalizeText(term))));
    if (!hasBrand) continue;

    const hasException = rule.exceptions.some((term) => {
      if (term === 'sala') return /(^|[^a-z0-9])salas?($|[^a-z0-9])/.test(value);
      return value.includes(normalizeText(term));
    });

    if (!hasException) return rule.label;
  }
  return null;
}

function processRows() {
  const excludedLocations = new Set(LOCATION_EXCLUSIONS.map(normalizeText));
  const stats = {
    original: state.rows.length,
    locationRemoved: 0,
    afterLocation: 0,
    descriptionRemoved: 0,
    afterDescription: 0,
    codeRemoved: 0,
    final: 0,
    descriptionBreakdown: Object.fromEntries(DESCRIPTION_RULES.map((rule) => [rule.label, 0]))
  };

  // Filtro 1: ubicación (coincidencia exacta, sin distinguir mayúsculas ni tildes).
  const afterLocation = [];
  for (const row of state.rows) {
    const location = normalizeText(row[state.columns.location]);
    if (excludedLocations.has(location)) {
      stats.locationRemoved += 1;
    } else {
      afterLocation.push(row);
    }
  }
  stats.afterLocation = afterLocation.length;

  // Filtro 2: descripción y sus excepciones por marca.
  const afterDescription = [];
  for (const row of afterLocation) {
    const matchedRule = findDescriptionExclusion(row[state.columns.description]);
    if (matchedRule) {
      stats.descriptionRemoved += 1;
      stats.descriptionBreakdown[matchedRule] += 1;
    } else {
      afterDescription.push(row);
    }
  }
  stats.afterDescription = afterDescription.length;

  // Filtro 3: código que contenga AC00.
  const finalRows = [];
  for (const row of afterDescription) {
    const code = normalizeText(row[state.columns.code]);
    if (code.includes('ac00')) {
      stats.codeRemoved += 1;
    } else {
      finalRows.push(row);
    }
  }
  stats.final = finalRows.length;

  return { stats, rows: finalRows };
}

function parseQuantity(value) {
  if (typeof value === 'number') return Number.isFinite(value) ? value : 0;
  if (value === null || value === undefined || value === '') return 0;

  let text = String(value).trim().replace(/\s/g, '');
  if (!text) return 0;

  // Admite números exportados como 1234.56, 1,234.56 o 1.234,56.
  if (/^[+-]?\d+(?:\.\d+)?$/.test(text)) return Number(text);
  if (/^[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?$/.test(text)) {
    return Number(text.replace(/,/g, ''));
  }
  if (/^[+-]?\d{1,3}(?:\.\d{3})+(?:,\d+)?$/.test(text)) {
    return Number(text.replace(/\./g, '').replace(',', '.'));
  }
  if (/^[+-]?\d+(?:,\d+)?$/.test(text)) return Number(text.replace(',', '.'));
  return 0;
}

function buildPivotData(rows) {
  const groups = new Map();
  const locations = new Set();
  let grandTotal = 0;

  for (const row of rows) {
    const code = row[state.columns.code] ?? '';
    const description = row[state.columns.description] ?? '';
    const rawLocation = row[state.columns.location];
    const location = String(rawLocation ?? '').trim() || '(Sin ubicación)';
    const quantity = parseQuantity(row[state.columns.quantity]);

    // Código se trata como identificador de texto para no perder ceros iniciales.
    const codeText = String(code ?? '').trim();
    const descriptionText = String(description ?? '').trim();
    const groupKey = JSON.stringify([codeText, descriptionText]);

    if (!groups.has(groupKey)) {
      groups.set(groupKey, {
        code: codeText,
        description: descriptionText,
        quantities: new Map()
      });
    }

    const group = groups.get(groupKey);
    group.quantities.set(location, (group.quantities.get(location) || 0) + quantity);
    locations.add(location);
    grandTotal += quantity;
  }

  const collator = new Intl.Collator('es', { numeric: true, sensitivity: 'base' });
  const sortedLocations = Array.from(locations).sort(collator.compare);
  const sortedGroups = Array.from(groups.values()).sort((a, b) => {
    const codeCompare = collator.compare(a.code, b.code);
    return codeCompare || collator.compare(a.description, b.description);
  });

  // Solo se modifica el texto visible de los encabezados; los datos se siguen agrupando por la ubicación original.
  const locationHeaders = sortedLocations.map((location) => location.replace(/\/Existencias/gi, ''));
  // La tabla dinámica no muestra la columna ni la fila de Total general.
  const header = ['Código', 'Descripción', ...locationHeaders];
  const body = sortedGroups.map((group) => [
    group.code,
    group.description,
    // Las intersecciones sin registros quedan vacías, igual que en la tabla dinámica de Excel.
    ...sortedLocations.map((location) => (group.quantities.has(location) ? group.quantities.get(location) : ''))
  ]);

  return {
    header,
    rows: body,
    locations: sortedLocations,
    productGroups: sortedGroups.length,
    grandTotal
  };
}

function buildOutputWorkbook(result) {
  const outputBook = XLSX.utils.book_new();
  const dataRows = [state.header, ...result.rows];
  const dataSheet = XLSX.utils.aoa_to_sheet(dataRows);

  const columnCount = Math.max(state.header.length, ...result.rows.slice(0, 50).map((row) => row.length));
  dataSheet['!cols'] = Array.from({ length: columnCount }, (_, columnIndex) => {
    const headerText = String(state.header[columnIndex] ?? '');
    let maxLength = headerText.length;
    for (const row of result.rows.slice(0, 250)) {
      maxLength = Math.max(maxLength, String(row[columnIndex] ?? '').length);
    }
    return { wch: Math.min(Math.max(maxLength + 2, 12), 42) };
  });

  if (dataSheet['!ref']) dataSheet['!autofilter'] = { ref: dataSheet['!ref'] };
  XLSX.utils.book_append_sheet(outputBook, dataSheet, 'Inventario depurado');

  // Tabla dinámica resumida: filas = Código + Descripción; columnas = Ubicación;
  // valores = suma de Cantidad en inventario.
  const pivot = result.pivot || buildPivotData(result.rows);
  const pivotSheet = XLSX.utils.aoa_to_sheet([pivot.header, ...pivot.rows]);
  pivotSheet['!cols'] = [
    { wch: 18 },
    { wch: 42 },
    ...pivot.locations.map(() => ({ wch: 17 }))
  ];
  if (pivotSheet['!ref']) pivotSheet['!autofilter'] = { ref: pivotSheet['!ref'] };
  XLSX.utils.book_append_sheet(outputBook, pivotSheet, 'Tabla dinámica');

  const s = result.stats;
  const summaryRows = [
    ['RESUMEN DE DEPURACIÓN DE INVENTARIO'],
    ['Archivo original', state.file.name],
    ['Hoja de origen', state.sheetName],
    ['Fecha de procesamiento', new Date().toLocaleString('es-GT')],
    [],
    ['ETAPA', 'REGISTROS ELIMINADOS', 'REGISTROS RESTANTES'],
    ['Registros originales', 0, s.original],
    ['Filtro de Ubicación', s.locationRemoved, s.afterLocation],
    ['Filtro de Descripción', s.descriptionRemoved, s.afterDescription],
    ['Filtro de Código (AC00)', s.codeRemoved, s.final],
    ['TOTAL', s.original - s.final, s.final],
    [],
    ['RESUMEN DE TABLA DINÁMICA'],
    ['Productos (Código + Descripción)', pivot.productGroups],
    ['Ubicaciones como columnas', pivot.locations.length],
    ['Suma de Cantidad en inventario', pivot.grandTotal],
    [],
    ['DETALLE DE EXCLUSIONES POR DESCRIPCIÓN'],
    ['Regla', 'Registros eliminados'],
    ...Object.entries(s.descriptionBreakdown).map(([name, count]) => [name, count]),
    [],
    ['NOTA', 'Las reglas se aplicaron secuencialmente: Ubicación, Descripción y Código.'],
    ['TABLA DINÁMICA', 'Agrupa Código y Descripción en filas, Ubicación en columnas y suma Cantidad en inventario.']
  ];

  const summarySheet = XLSX.utils.aoa_to_sheet(summaryRows);
  summarySheet['!cols'] = [{ wch: 42 }, { wch: 29 }, { wch: 25 }];
  XLSX.utils.book_append_sheet(outputBook, summarySheet, 'Resumen');
  return outputBook;
}

function renderPreview(rows) {
  const tableHead = elements.previewTable.querySelector('thead');
  const tableBody = elements.previewTable.querySelector('tbody');
  tableHead.replaceChildren();
  tableBody.replaceChildren();

  const headRow = document.createElement('tr');
  state.header.forEach((heading) => {
    const th = document.createElement('th');
    th.textContent = String(heading ?? '');
    headRow.appendChild(th);
  });
  tableHead.appendChild(headRow);

  if (rows.length === 0) {
    const tr = document.createElement('tr');
    const td = document.createElement('td');
    td.colSpan = Math.max(1, state.header.length);
    td.className = 'empty-preview';
    td.textContent = 'No quedaron registros después de aplicar los filtros.';
    tr.appendChild(td);
    tableBody.appendChild(tr);
    return;
  }

  rows.slice(0, 8).forEach((row) => {
    const tr = document.createElement('tr');
    state.header.forEach((_, index) => {
      const td = document.createElement('td');
      const value = row[index];
      td.textContent = value instanceof Date ? value.toLocaleDateString('es-GT') : String(value ?? '');
      tr.appendChild(td);
    });
    tableBody.appendChild(tr);
  });
}

function renderPivotPreview(pivot) {
  const tableHead = elements.pivotPreviewTable.querySelector('thead');
  const tableBody = elements.pivotPreviewTable.querySelector('tbody');
  tableHead.replaceChildren();
  tableBody.replaceChildren();

  const headRow = document.createElement('tr');
  pivot.header.forEach((heading) => {
    const th = document.createElement('th');
    th.textContent = String(heading ?? '');
    headRow.appendChild(th);
  });
  tableHead.appendChild(headRow);

  if (pivot.rows.length === 0) {
    const tr = document.createElement('tr');
    const td = document.createElement('td');
    td.colSpan = Math.max(1, pivot.header.length);
    td.className = 'empty-preview';
    td.textContent = 'No hay registros para construir la tabla dinámica.';
    tr.appendChild(td);
    tableBody.appendChild(tr);
    return;
  }

  // Mostrar las primeras ocho combinaciones, sin fila de Total general.
  const previewRows = pivot.rows.slice(0, 8);
  previewRows.forEach((row) => {
    const tr = document.createElement('tr');
    row.forEach((value, index) => {
      const td = document.createElement('td');
      td.textContent = typeof value === 'number'
        ? formatNumber(value)
        : String(value ?? '');
      if (index >= 2) td.classList.add('numeric-cell');
      tr.appendChild(td);
    });
    tableBody.appendChild(tr);
  });
}

function downloadResult(result) {
  result.pivot = buildPivotData(result.rows);
  const outputBook = buildOutputWorkbook(result);
  const now = new Date();
  const stamp = [now.getFullYear(), String(now.getMonth() + 1).padStart(2, '0'), String(now.getDate()).padStart(2, '0')].join('-');
  const safeBaseName = state.file.name.replace(/\.[^.]+$/, '').replace(/[^a-z0-9_-]+/gi, '_').slice(0, 70);
  const outputName = `${safeBaseName}_DEPURADO_${stamp}.xlsx`;
  XLSX.writeFile(outputBook, outputName, { compression: true });
}

function showResults(result) {
  const s = result.stats;
  elements.statOriginal.textContent = formatNumber(s.original);
  elements.statLocation.textContent = formatNumber(s.locationRemoved);
  elements.statDescription.textContent = formatNumber(s.descriptionRemoved);
  elements.statCode.textContent = formatNumber(s.codeRemoved);
  elements.statFinal.textContent = formatNumber(s.final);
  const percentage = s.original ? (s.final / s.original) * 100 : 0;
  elements.retainedPercent.textContent = `${percentage.toLocaleString('es-GT', { maximumFractionDigits: 1 })}% del archivo original`;
  elements.resultFileName.textContent = `Archivo: ${state.file.name}`;
  renderPreview(result.rows);
  const pivot = result.pivot || buildPivotData(result.rows);
  elements.pivotProductCount.textContent = formatNumber(pivot.productGroups);
  elements.pivotLocationCount.textContent = formatNumber(pivot.locations.length);
  elements.pivotGrandTotal.textContent = formatNumber(pivot.grandTotal);
  renderPivotPreview(pivot);
  elements.resultsPanel.classList.remove('hidden');
  elements.resultsPanel.scrollIntoView({ behavior: 'smooth', block: 'start' });
}

function runProcessing() {
  if (!state.rows || !state.file) {
    showMessage('Primero debes cargar un archivo Excel.', 'error');
    return;
  }
  elements.processButton.disabled = true;
  elements.processButton.querySelector('span:first-child').textContent = 'Procesando…';
  elements.actionHint.textContent = 'Aplicando filtros y construyendo la tabla dinámica.';

  // Se difiere un ciclo para que el navegador pueda actualizar el estado del botón.
  window.setTimeout(() => {
    try {
      const result = processRows();
      state.result = result;
      downloadResult(result);
      showResults(result);
      showMessage('Proceso completado. Se descargó un Excel con el inventario depurado, la tabla dinámica y el resumen.', 'success');
      elements.actionHint.textContent = 'El Excel con el inventario depurado y la tabla dinámica se descargó en tu computadora.';
    } catch (error) {
      showMessage(error.message || 'No fue posible completar la depuración.', 'error');
      elements.actionHint.textContent = 'Ocurrió un error durante el procesamiento.';
    } finally {
      elements.processButton.disabled = false;
      elements.processButton.querySelector('span:first-child').textContent = 'Depurar, crear tabla dinámica y descargar Excel';
    }
  }, 30);
}

function resetLoadedFile(clearMessage = true) {
  state.file = null;
  state.workbook = null;
  state.rows = null;
  state.header = null;
  state.columns = null;
  state.headerRowIndex = -1;
  state.sheetName = '';
  state.result = null;
  elements.excelFile.value = '';
  elements.dropzone.classList.remove('hidden');
  elements.selectedFile.classList.add('hidden');
  elements.resultsPanel.classList.add('hidden');
  elements.processButton.disabled = true;
  elements.actionHint.textContent = 'Carga un archivo Excel para habilitar el procesamiento.';
  if (clearMessage) hideMessage();
}

function initialize() {
  [
    'dropzone', 'excelFile', 'selectedFile', 'fileName', 'fileMeta', 'changeFileButton',
    'validationMessage', 'processButton', 'resetButton', 'actionHint', 'resultsPanel',
    'statOriginal', 'statLocation', 'statDescription', 'statCode', 'statFinal',
    'retainedPercent', 'resultFileName', 'previewTable', 'pivotPreviewTable',
    'pivotProductCount', 'pivotLocationCount', 'pivotGrandTotal'
  ].forEach((id) => { elements[id] = document.getElementById(id); });

  elements.excelFile.addEventListener('change', (event) => loadExcelFile(event.target.files[0]));
  elements.changeFileButton.addEventListener('click', () => elements.excelFile.click());
  elements.processButton.addEventListener('click', runProcessing);
  elements.resetButton.addEventListener('click', () => resetLoadedFile());

  elements.dropzone.addEventListener('dragover', (event) => {
    event.preventDefault();
    elements.dropzone.classList.add('dragover');
  });
  elements.dropzone.addEventListener('dragleave', () => elements.dropzone.classList.remove('dragover'));
  elements.dropzone.addEventListener('drop', (event) => {
    event.preventDefault();
    elements.dropzone.classList.remove('dragover');
    const file = event.dataTransfer.files[0];
    if (file) loadExcelFile(file);
  });
}

document.addEventListener('DOMContentLoaded', initialize);
