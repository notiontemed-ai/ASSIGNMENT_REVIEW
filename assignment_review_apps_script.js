/**
 * TEMED — разметка назначений врача по первичным приемам.
 *
 * Как использовать:
 * 1) Вставить файл в Google Apps Script, привязанный к таблице.
 * 2) Добавить HTML-файл AssignmentReviewPage.html из комплекта.
 * 3) Если в проекте уже есть onOpen/doGet — объединить обертки onOpen/doGet вручную.
 * 4) Задать Script Properties:
 *    - N8N_ASSIGNMENT_REVIEW_TASK_WEBHOOK_URL — webhook n8n для создания задачи Bitrix.
 *    - ASSIGNMENT_REVIEW_FORM_BASE_URL — URL Web App страницы проверки.
 *    - BITRIX_WEBHOOK_BASE_URL — базовый webhook Bitrix, нужен для закрытия задачи.
 *    - ASSIGNMENT_REVIEW_RESPONSIBLE_BITRIX_ID — ответственный за задачи разметки, по умолчанию 72118.
 *    - ASSIGNMENT_REVIEW_BITRIX_GROUP_ID — группа проекта Bitrix, по умолчанию 130.
 */

const AR_MENU_NAME = 'TEMED';

const AR_SOURCE_ASSIGNMENTS_SHEET = 'Назначения';
const AR_SOURCE_PROTOCOLS_SHEET = 'Приемы';

const AR_BASE_ASSIGNMENTS_SHEET = 'База назначений';
const AR_BASE_PROTOCOLS_SHEET = 'База приемов';
const AR_BATCHES_SHEET = 'Пачки проверки назначений';
const AR_RESULTS_SHEET = 'Результат проверки назначений';

const AR_BATCH_SIZE = 10;
const AR_REVIEW_VERSION = 'assignment_review_v1';

const AR_PROP_N8N_TASK_WEBHOOK_URL = 'N8N_ASSIGNMENT_REVIEW_TASK_WEBHOOK_URL';
const AR_PROP_FORM_BASE_URL = 'ASSIGNMENT_REVIEW_FORM_BASE_URL';
const AR_PROP_BITRIX_WEBHOOK_BASE_URL = 'BITRIX_WEBHOOK_BASE_URL';
const AR_PROP_RESPONSIBLE_BITRIX_ID = 'ASSIGNMENT_REVIEW_RESPONSIBLE_BITRIX_ID';
const AR_PROP_BITRIX_GROUP_ID = 'ASSIGNMENT_REVIEW_BITRIX_GROUP_ID';

const AR_DEFAULT_RESPONSIBLE_BITRIX_ID = 72118;
const AR_DEFAULT_BITRIX_GROUP_ID = 130;

const AR_ASSIGNMENT_SERVICE_HEADERS = [
  'assignment_uid',
  'Дата создания строки',
  'Дата обновления',
  'Статус импорта',
  'Ошибка импорта'
];

const AR_PROTOCOL_SERVICE_HEADERS = [
  'protocol_key',
  'Статус обработки',
  'Дата создания строки',
  'Дата обновления',
  'batch_id',
  'Токен пачки',
  'ID задачи Bitrix',
  'Ссылка на задачу Bitrix',
  'Статус проверки',
  'Дата проверки',
  'Ошибка обработки'
];

const AR_BATCH_HEADERS = [
  'batch_id',
  'Дата создания',
  'Дата обновления',
  'Токен пачки',
  'ID задачи Bitrix',
  'Ссылка на задачу Bitrix',
  'Статус пачки',
  'Количество приемов в пачке',
  'Количество отправленных оценок',
  'Ответственный Bitrix ID',
  'Ссылка на страницу проверки',
  'Ключи протоколов JSON',
  'Ошибка обработки'
];

const AR_RESULT_HEADERS = [
  'review_id',
  'Дата создания',
  'Дата обновления',
  'Версия разметки',
  'batch_id',
  'Токен пачки',
  'protocol_key',
  'ID задачи Bitrix',
  'Ссылка на задачу Bitrix',

  'Дата приема',
  'Врач',
  'Пациент',
  'КлиентКод',

  'Оценка проверяющего',
  'Комментарий проверяющего',
  'Проверяющий',
  'ID проверяющего Bitrix',
  'Дата оценки',

  'Жалобы',
  'Текущий статус пациента',
  'Данные МРТ исследования',
  'Запрос пациента',
  'Ожидаемый результат, сроки',
  'Анамнез заболевания',

  'Статус сопоставления назначений',
  'Количество планов назначений',
  'УИДы планов назначений',
  'Сумма назначений',
  'Сводка назначений',
  'JSON назначений'
];

/**
 * Если в проекте уже есть onOpen, не вставляйте второй onOpen.
 * Вместо этого вызовите arAddAssignmentReviewMenuItems_(existingMenu) внутри существующего меню.
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  const menu = ui.createMenu(AR_MENU_NAME);
  arAddAssignmentReviewMenuItems_(menu);
  menu.addToUi();
}

function arAddAssignmentReviewMenuItems_(menu) {
  return menu
    .addSeparator()
    .addItem('Проверка назначений: создать/проверить служебные листы', 'arEnsureAssignmentReviewSheets')
    .addItem('Проверка назначений: импортировать исходные данные', 'arImportAssignmentReviewSources')
    .addSeparator()
    .addItem('Проверка назначений: создать задачу на одну пачку', 'arCreateOneAssignmentReviewTask')
    .addItem('Проверка назначений: обработать все пачки', 'arCreateAllAssignmentReviewTasks')
    .addSeparator()
    .addItem('Проверка назначений: полный цикл — одна пачка', 'arRunAssignmentReviewOneBatchCycle')
    .addItem('Проверка назначений: полный цикл — все пачки', 'arRunAssignmentReviewFullCycle');
}

/**
 * Если в проекте уже есть doGet, нужно объединить маршрутизацию.
 * Для страницы проверки достаточно, чтобы doGet возвращал arDoGet(e).
 */
function doGet(e) {
  return arDoGet(e);
}

function arDoGet(e) {
  const template = HtmlService.createTemplateFromFile('AssignmentReviewPage');
  template.token = String(e && e.parameter && e.parameter.token || '').trim();
  template.reviewerName = String(e && e.parameter && e.parameter.reviewer_name || '').trim();
  template.reviewerBitrixUserId = String(e && e.parameter && e.parameter.reviewer_bitrix_user_id || '').trim();

  return template
    .evaluate()
    .setTitle('Проверка назначений')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function arRunAssignmentReviewFullCycle() {
  arImportAssignmentReviewSources();
  arCreateAllAssignmentReviewTasks();
}

function arRunAssignmentReviewOneBatchCycle() {
  arImportAssignmentReviewSources();
  arCreateOneAssignmentReviewTask();
}

function arEnsureAssignmentReviewSheets() {
  const ss = SpreadsheetApp.getActive();
  const assignmentSourceHeaders = arGetSourceHeadersIfSheetExists_(ss, AR_SOURCE_ASSIGNMENTS_SHEET);
  const protocolSourceHeaders = arGetSourceHeadersIfSheetExists_(ss, AR_SOURCE_PROTOCOLS_SHEET);

  arEnsureSheetWithHeaders_(ss, AR_BASE_ASSIGNMENTS_SHEET, arMergeHeaders_(AR_ASSIGNMENT_SERVICE_HEADERS, assignmentSourceHeaders));
  arEnsureSheetWithHeaders_(ss, AR_BASE_PROTOCOLS_SHEET, arMergeHeaders_(AR_PROTOCOL_SERVICE_HEADERS, protocolSourceHeaders));
  arEnsureSheetWithHeaders_(ss, AR_BATCHES_SHEET, AR_BATCH_HEADERS);
  arEnsureSheetWithHeaders_(ss, AR_RESULTS_SHEET, AR_RESULT_HEADERS);

  SpreadsheetApp.getUi().alert('Служебные листы проверки назначений созданы/проверены.');
}

function arImportAssignmentReviewSources() {
  const ss = SpreadsheetApp.getActive();
  const assignmentsSourceSheet = ss.getSheetByName(AR_SOURCE_ASSIGNMENTS_SHEET);
  const protocolsSourceSheet = ss.getSheetByName(AR_SOURCE_PROTOCOLS_SHEET);

  if (!assignmentsSourceSheet) throw new Error('Не найден исходный лист: ' + AR_SOURCE_ASSIGNMENTS_SHEET);
  if (!protocolsSourceSheet) throw new Error('Не найден исходный лист: ' + AR_SOURCE_PROTOCOLS_SHEET);

  const assignmentsResult = arImportAssignments_(ss, assignmentsSourceSheet);
  const protocolsResult = arImportProtocols_(ss, protocolsSourceSheet);

  arEnsureSheetWithHeaders_(ss, AR_BATCHES_SHEET, AR_BATCH_HEADERS);
  arEnsureSheetWithHeaders_(ss, AR_RESULTS_SHEET, AR_RESULT_HEADERS);

  SpreadsheetApp.getUi().alert([
    'Импорт проверки назначений завершен.',
    '',
    'Назначения:',
    '  добавлено строк: ' + assignmentsResult.appendedRows,
    '  пропущено по уже существующему УИД: ' + assignmentsResult.skippedExistingUidRows,
    '  пропущено дублей внутри выгрузки: ' + assignmentsResult.skippedDuplicateRows,
    '  пропущено без УИД: ' + assignmentsResult.skippedMissingUidRows,
    '',
    'Приемы:',
    '  добавлено строк: ' + protocolsResult.appendedRows,
    '  пропущено уже существующих protocol_key: ' + protocolsResult.skippedExistingRows,
    '  пропущено дублей внутри выгрузки: ' + protocolsResult.skippedDuplicateRows,
    '  пропущено без Дата приема/КлиентКод: ' + protocolsResult.skippedInvalidRows
  ].join('\n'));
}

function arImportAssignments_(ss, sourceSheet) {
  const sourceData = arReadSheetAsObjects_(sourceSheet);
  if (!sourceData.rows.length) {
    return { appendedRows: 0, skippedExistingUidRows: 0, skippedDuplicateRows: 0, skippedMissingUidRows: 0 };
  }

  arRequireSourceHeaders_(sourceData.headers, ['УИД']);

  const baseHeaders = arMergeHeaders_(AR_ASSIGNMENT_SERVICE_HEADERS, sourceData.headers);
  const baseSheet = arEnsureSheetWithHeaders_(ss, AR_BASE_ASSIGNMENTS_SHEET, baseHeaders);
  const headers = arGetSheetHeaders_(baseSheet);
  const existingUids = arReadColumnSet_(baseSheet, 'assignment_uid');
  const now = new Date();
  const rowsToAppend = [];
  const seenSourceRows = {};

  let skippedExistingUidRows = 0;
  let skippedDuplicateRows = 0;
  let skippedMissingUidRows = 0;

  sourceData.rows.forEach(row => {
    const uid = String(row['УИД'] || '').trim();
    if (!uid) {
      skippedMissingUidRows++;
      return;
    }

    if (existingUids.has(uid)) {
      skippedExistingUidRows++;
      return;
    }

    const sourceRowKey = uid + '||' + sourceData.headers.map(h => arValueToStableText_(row[h])).join('||');
    if (seenSourceRows[sourceRowKey]) {
      skippedDuplicateRows++;
      return;
    }
    seenSourceRows[sourceRowKey] = true;

    rowsToAppend.push(headers.map(header => {
      if (header === 'assignment_uid') return uid;
      if (header === 'Дата создания строки') return now;
      if (header === 'Дата обновления') return now;
      if (header === 'Статус импорта') return 'imported';
      if (header === 'Ошибка импорта') return '';
      return Object.prototype.hasOwnProperty.call(row, header) ? row[header] : '';
    }));
  });

  if (rowsToAppend.length) {
    baseSheet.getRange(baseSheet.getLastRow() + 1, 1, rowsToAppend.length, headers.length).setValues(rowsToAppend);
  }

  return {
    appendedRows: rowsToAppend.length,
    skippedExistingUidRows,
    skippedDuplicateRows,
    skippedMissingUidRows
  };
}

function arImportProtocols_(ss, sourceSheet) {
  const sourceData = arReadSheetAsObjects_(sourceSheet);
  if (!sourceData.rows.length) {
    return { appendedRows: 0, skippedExistingRows: 0, skippedDuplicateRows: 0, skippedInvalidRows: 0 };
  }

  arRequireSourceHeaders_(sourceData.headers, ['Дата приема', 'КлиентКод']);

  const baseHeaders = arMergeHeaders_(AR_PROTOCOL_SERVICE_HEADERS, sourceData.headers);
  const baseSheet = arEnsureSheetWithHeaders_(ss, AR_BASE_PROTOCOLS_SHEET, baseHeaders);
  const headers = arGetSheetHeaders_(baseSheet);
  const existingProtocolKeys = arReadColumnSet_(baseSheet, 'protocol_key');
  const seenProtocolKeys = {};
  const now = new Date();
  const rowsToAppend = [];

  let skippedExistingRows = 0;
  let skippedDuplicateRows = 0;
  let skippedInvalidRows = 0;

  sourceData.rows.forEach(row => {
    const dateReception = row['Дата приема'];
    const clientCode = row['КлиентКод'];

    if (!dateReception || !clientCode) {
      skippedInvalidRows++;
      return;
    }

    let protocolKey = '';
    try {
      protocolKey = arBuildProtocolKey_(dateReception, clientCode);
    } catch (e) {
      skippedInvalidRows++;
      return;
    }

    if (existingProtocolKeys.has(protocolKey)) {
      skippedExistingRows++;
      return;
    }

    if (seenProtocolKeys[protocolKey]) {
      skippedDuplicateRows++;
      return;
    }
    seenProtocolKeys[protocolKey] = true;

    rowsToAppend.push(headers.map(header => {
      if (header === 'protocol_key') return protocolKey;
      if (header === 'Статус обработки') return 'new';
      if (header === 'Дата создания строки') return now;
      if (header === 'Дата обновления') return now;
      if (header === 'batch_id') return '';
      if (header === 'Токен пачки') return '';
      if (header === 'ID задачи Bitrix') return '';
      if (header === 'Ссылка на задачу Bitrix') return '';
      if (header === 'Статус проверки') return 'pending';
      if (header === 'Дата проверки') return '';
      if (header === 'Ошибка обработки') return '';
      return Object.prototype.hasOwnProperty.call(row, header) ? row[header] : '';
    }));
  });

  if (rowsToAppend.length) {
    baseSheet.getRange(baseSheet.getLastRow() + 1, 1, rowsToAppend.length, headers.length).setValues(rowsToAppend);
  }

  return {
    appendedRows: rowsToAppend.length,
    skippedExistingRows,
    skippedDuplicateRows,
    skippedInvalidRows
  };
}

function arCreateOneAssignmentReviewTask() {
  const result = arCreateAssignmentReviewTasksCore_(1);
  SpreadsheetApp.getUi().alert(arFormatAssignmentTaskCreationSummary_(result));
}

function arCreateAllAssignmentReviewTasks() {
  const result = arCreateAssignmentReviewTasksCore_(null);
  SpreadsheetApp.getUi().alert(arFormatAssignmentTaskCreationSummary_(result));
}

function arCreateAssignmentReviewTasks() {
  arCreateAllAssignmentReviewTasks();
}

function arCreateAssignmentReviewTasksCore_(maxBatches) {
  const ss = SpreadsheetApp.getActive();
  const baseSheet = arEnsureSheetWithHeaders_(ss, AR_BASE_PROTOCOLS_SHEET, AR_PROTOCOL_SERVICE_HEADERS);
  const batchSheet = arEnsureSheetWithHeaders_(ss, AR_BATCHES_SHEET, AR_BATCH_HEADERS);
  arEnsureSheetWithHeaders_(ss, AR_RESULTS_SHEET, AR_RESULT_HEADERS);

  const emptyResult = {
    candidateRows: 0,
    chunksToProcess: 0,
    createdBatches: 0,
    createdTasks: 0,
    failedBatches: 0
  };

  const values = baseSheet.getDataRange().getValues();
  if (values.length < 2) {
    return emptyResult;
  }

  const headers = values[0].map(String);
  const idx = arMakeHeaderIndex_(headers);
  arRequireHeadersInIndex_(idx, ['protocol_key', 'Статус обработки', 'batch_id', 'Токен пачки', 'ID задачи Bitrix', 'Ссылка на задачу Bitrix', 'Ошибка обработки']);

  const candidateRowIndexes = [];
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const protocolKey = String(row[idx['protocol_key']] || '').trim();
    if (!protocolKey) continue;

    const batchId = String(row[idx['batch_id']] || '').trim();
    const taskId = String(row[idx['ID задачи Bitrix']] || '').trim();
    const status = String(row[idx['Статус обработки']] || '').trim();

    if (batchId || taskId) continue;
    if (['task_created', 'review_completed'].includes(status)) continue;

    candidateRowIndexes.push(r);
  }

  let chunks = arChunkArray_(candidateRowIndexes, AR_BATCH_SIZE);
  if (maxBatches !== null && maxBatches !== undefined) {
    chunks = chunks.slice(0, Number(maxBatches));
  }

  const now = new Date();
  const batchRowsToAppend = [];

  let createdBatches = 0;
  let createdTasks = 0;
  let failedBatches = 0;

  chunks.forEach((chunk, chunkIndex) => {
    const batchId = arBuildBatchId_(chunkIndex + 1);
    const token = arGenerateBatchToken_(batchId);
    const protocolKeys = chunk.map(rowIndex => String(values[rowIndex][idx['protocol_key']] || '').trim()).filter(Boolean);
    const reviewUrl = arBuildAssignmentReviewUrl_(token);
    const responsibleId = arGetOptionalProperty_(AR_PROP_RESPONSIBLE_BITRIX_ID) || String(AR_DEFAULT_RESPONSIBLE_BITRIX_ID);

    const batchPayload = arBuildN8nTaskPayload_(ss, values, idx, chunk, batchId, token, reviewUrl, responsibleId);

    try {
      const n8nResult = arCallN8nCreateTask_(batchPayload);
      const taskId = String(n8nResult.task_id || n8nResult.taskId || '').trim();
      if (!taskId) {
        throw new Error('n8n не вернул task_id: ' + JSON.stringify(n8nResult));
      }
      const taskUrl = String(n8nResult.task_url || n8nResult.taskUrl || '').trim() || arBuildBitrixTaskUrl_(taskId);

      chunk.forEach(rowIndex => {
        values[rowIndex][idx['Статус обработки']] = 'task_created';
        values[rowIndex][idx['Дата обновления']] = now;
        values[rowIndex][idx['batch_id']] = batchId;
        values[rowIndex][idx['Токен пачки']] = token;
        values[rowIndex][idx['ID задачи Bitrix']] = taskId;
        values[rowIndex][idx['Ссылка на задачу Bitrix']] = taskUrl;
        values[rowIndex][idx['Ошибка обработки']] = '';
        if (idx['Статус проверки'] !== undefined) values[rowIndex][idx['Статус проверки']] = 'pending';
      });

      batchRowsToAppend.push(AR_BATCH_HEADERS.map(header => {
        if (header === 'batch_id') return batchId;
        if (header === 'Дата создания') return now;
        if (header === 'Дата обновления') return now;
        if (header === 'Токен пачки') return token;
        if (header === 'ID задачи Bitrix') return taskId;
        if (header === 'Ссылка на задачу Bitrix') return taskUrl;
        if (header === 'Статус пачки') return 'task_created';
        if (header === 'Количество приемов в пачке') return protocolKeys.length;
        if (header === 'Количество отправленных оценок') return 0;
        if (header === 'Ответственный Bitrix ID') return responsibleId;
        if (header === 'Ссылка на страницу проверки') return reviewUrl;
        if (header === 'Ключи протоколов JSON') return JSON.stringify(protocolKeys);
        if (header === 'Ошибка обработки') return '';
        return '';
      }));

      createdBatches++;
      createdTasks++;
    } catch (e) {
      failedBatches++;
      const message = String(e && e.message ? e.message : e);
      chunk.forEach(rowIndex => {
        values[rowIndex][idx['Статус обработки']] = 'task_create_error';
        values[rowIndex][idx['Дата обновления']] = now;
        values[rowIndex][idx['Ошибка обработки']] = message;
      });
    }
  });

  baseSheet.getRange(1, 1, values.length, headers.length).setValues(values);

  if (batchRowsToAppend.length) {
    batchSheet.getRange(batchSheet.getLastRow() + 1, 1, batchRowsToAppend.length, AR_BATCH_HEADERS.length).setValues(batchRowsToAppend);
  }

  return {
    candidateRows: candidateRowIndexes.length,
    chunksToProcess: chunks.length,
    createdBatches: createdBatches,
    createdTasks: createdTasks,
    failedBatches: failedBatches
  };
}

function arFormatAssignmentTaskCreationSummary_(result) {
  return [
    'Создание задач проверки назначений завершено.',
    'Найдено приемов без пачки: ' + (result.candidateRows || 0),
    'Пачек выбрано к обработке: ' + (result.chunksToProcess || 0),
    'Создано пачек: ' + (result.createdBatches || 0),
    'Создано задач Bitrix: ' + (result.createdTasks || 0),
    'Ошибок пачек: ' + (result.failedBatches || 0)
  ].join('\n');
}

function arBuildN8nTaskPayload_(ss, values, idx, rowIndexes, batchId, token, reviewUrl, responsibleId) {
  const protocols = rowIndexes.map(rowIndex => {
    const row = values[rowIndex];
    return {
      protocol_key: String(row[idx['protocol_key']] || '').trim(),
      date_reception: arFormatValueForText_(arGetByIndex_(row, idx, 'Дата приема')),
      patient: String(arGetByIndex_(row, idx, 'Пациент') || arGetByIndex_(row, idx, 'Клиент') || '').trim(),
      client_code: String(arGetByIndex_(row, idx, 'КлиентКод') || '').trim(),
      doctor: String(arGetByIndex_(row, idx, 'Врач') || '').trim()
    };
  });

  const first = protocols[0] || {};
  const title = 'Проверить назначения: пачка ' + batchId + ' (' + protocols.length + ')';
  const description = [
    '[B]Проверка назначений по первичным приемам[/B]',
    '',
    'Пачка: ' + batchId,
    'Количество приемов: ' + protocols.length,
    '',
    '[URL=' + reviewUrl + ']Открыть страницу проверки[/URL]',
    '',
    '[B]Как проверять:[/B]',
    'По каждому приему откройте блок, сопоставьте жалобы/статус/МРТ/запрос пациента с планом назначений и нажмите «Верно» или «Есть вопросы».',
    'Каждая оценка отправляется отдельно в Google-таблицу.',
    'Когда будут отправлены все оценки по пачке, задача закроется автоматически.',
    '',
    '[B]Первый прием в пачке:[/B]',
    'Пациент: ' + arSanitizeBitrixText_(first.patient || 'не указан'),
    'Дата приема: ' + arSanitizeBitrixText_(first.date_reception || 'не указана'),
    'Врач: ' + arSanitizeBitrixText_(first.doctor || 'не указан')
  ].join('\n');

  return {
    source: 'google_apps_script',
    action: 'assignment_review_create_bitrix_task',
    spreadsheet_id: ss.getId(),
    batch_id: batchId,
    token: token,
    review_url: reviewUrl,
    bitrix_webhook_base_url: arGetRequiredProperty_(AR_PROP_BITRIX_WEBHOOK_BASE_URL),
    responsible_bitrix_id: Number(responsibleId || AR_DEFAULT_RESPONSIBLE_BITRIX_ID),
    created_by: AR_DEFAULT_RESPONSIBLE_BITRIX_ID,
    bitrix_group_id: Number(arGetOptionalProperty_(AR_PROP_BITRIX_GROUP_ID) || AR_DEFAULT_BITRIX_GROUP_ID),
    task_title: title,
    task_description: description,
    task_tags: ['AI-разметка назначений'],
    protocols: protocols
  };
}

function arCallN8nCreateTask_(payload) {
  const url = arGetRequiredProperty_(AR_PROP_N8N_TASK_WEBHOOK_URL);
  const response = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const code = response.getResponseCode();
  const body = response.getContentText();
  if (code < 200 || code >= 300) {
    throw new Error('n8n HTTP ' + code + ': ' + body);
  }

  const parsed = arTryParseJson_(body);
  if (!parsed) {
    throw new Error('n8n вернул не JSON: ' + body);
  }
  if (parsed.ok === false || parsed.error) {
    throw new Error('n8n error: ' + (parsed.error || JSON.stringify(parsed)));
  }

  return parsed;
}

/**
 * Серверная функция для HTML-страницы.
 */
function arGetAssignmentReviewBatchForClient(token) {
  token = String(token || '').trim();
  if (!token) throw new Error('Не передан токен пачки.');

  const ss = SpreadsheetApp.getActive();
  const batch = arFindBatchByToken_(ss, token);
  if (!batch) throw new Error('Пачка проверки не найдена по токену.');

  const protocolsSheet = arEnsureSheetWithHeaders_(ss, AR_BASE_PROTOCOLS_SHEET, AR_PROTOCOL_SERVICE_HEADERS);
  const assignmentsSheet = arEnsureSheetWithHeaders_(ss, AR_BASE_ASSIGNMENTS_SHEET, AR_ASSIGNMENT_SERVICE_HEADERS);
  const resultsSheet = arEnsureSheetWithHeaders_(ss, AR_RESULTS_SHEET, AR_RESULT_HEADERS);

  const protocolsData = arSheetToRowsWithHeaders_(protocolsSheet);
  const assignmentsData = arSheetToRowsWithHeaders_(assignmentsSheet);
  const existingReviews = arReadExistingReviewsForBatch_(resultsSheet, batch.batch_id);

  const cases = protocolsData.rows
    .filter(row => String(row['Токен пачки'] || '').trim() === token)
    .map(row => {
      const assignmentSummary = arBuildAssignmentSummaryForProtocol_(row, assignmentsData.rows);
      const protocolKey = String(row['protocol_key'] || '').trim();
      const review = existingReviews[protocolKey] || null;

      return {
        protocol_key: protocolKey,
        date_reception: arFormatValueForText_(row['Дата приема']),
        doctor: String(row['Врач'] || '').trim(),
        patient: String(row['Пациент'] || row['Клиент'] || '').trim(),
        client_code: String(row['КлиентКод'] || '').trim(),
        complaints: String(row['Жалобы'] || '').trim(),
        patient_request: String(row['Запрос пациента'] || '').trim(),
        expected_result: String(row['Ожидаемый результат, сроки'] || '').trim(),
        anamnesis: String(row['Анамнез заболевания'] || '').trim(),
        current_status: String(row['Текущий статус пациента'] || '').trim(),
        mri_data: String(row['Данные МРТ исследования'] || '').trim(),
        assignment_match_status: assignmentSummary.matchStatus,
        assignment_summary_lines: assignmentSummary.lines,
        assignment_summary_text: assignmentSummary.summaryText,
        assignment_summary_groups: assignmentSummary.groups || [],
        assignment_total: assignmentSummary.total,
        assignment_total_formatted: arFormatMoney_(assignmentSummary.total),
        assignment_uids: assignmentSummary.uids,
        assignment_plans_count: assignmentSummary.uids.length,
        reviewed: Boolean(review),
        saved_review: review
      };
    });

  return {
    ok: true,
    batch: {
      batch_id: batch.batch_id,
      token: token,
      task_id: batch.task_id,
      task_url: batch.task_url,
      status: batch.status,
      expected_count: batch.expected_count,
      submitted_count: arCountReviewedCases_(cases)
    },
    cases: cases
  };
}

/**
 * Серверная функция для HTML-страницы. Сохраняет одну оценку одного приема.
 */
function arSubmitAssignmentReviewFromClient(payload) {
  payload = payload || {};
  const token = String(payload.token || '').trim();
  const protocolKey = String(payload.protocol_key || '').trim();
  const evaluation = String(payload.evaluation || '').trim();
  const comment = String(payload.comment || '').trim();
  const reviewerName = String(payload.reviewer_name || '').trim();
  const reviewerBitrixUserId = String(payload.reviewer_bitrix_user_id || '').trim();

  if (!token) throw new Error('Не передан токен пачки.');
  if (!protocolKey) throw new Error('Не передан protocol_key.');
  if (!['Верно', 'Есть вопросы'].includes(evaluation)) {
    throw new Error('Некорректная оценка: ' + evaluation);
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const ss = SpreadsheetApp.getActive();
    const batch = arFindBatchByToken_(ss, token);
    if (!batch) throw new Error('Пачка проверки не найдена по токену.');

    const protocolRow = arFindProtocolByTokenAndKey_(ss, token, protocolKey);
    if (!protocolRow) throw new Error('protocol_key не относится к этой пачке: ' + protocolKey);

    const assignmentsSheet = arEnsureSheetWithHeaders_(ss, AR_BASE_ASSIGNMENTS_SHEET, AR_ASSIGNMENT_SERVICE_HEADERS);
    const assignmentsData = arSheetToRowsWithHeaders_(assignmentsSheet);
    const assignmentSummary = arBuildAssignmentSummaryForProtocol_(protocolRow.rowObject, assignmentsData.rows);

    const resultSheet = arEnsureSheetWithHeaders_(ss, AR_RESULTS_SHEET, AR_RESULT_HEADERS);
    const now = new Date();
    const reviewId = batch.batch_id + '__' + protocolKey;
    const rowObject = arBuildResultRowObject_(reviewId, now, batch, protocolRow.rowObject, assignmentSummary, evaluation, comment, reviewerName, reviewerBitrixUserId);
    arUpsertResultRow_(resultSheet, reviewId, rowObject);

    arMarkProtocolReviewed_(ss, token, protocolKey, now);
    const batchUpdate = arRefreshBatchReviewProgress_(ss, batch.batch_id);

    return {
      ok: true,
      review_id: reviewId,
      protocol_key: protocolKey,
      submitted_at: arFormatValueForText_(now),
      batch_completed: batchUpdate.completed,
      submitted_count: batchUpdate.submittedCount,
      expected_count: batchUpdate.expectedCount,
      task_closed: batchUpdate.taskClosed
    };
  } finally {
    lock.releaseLock();
  }
}

function arBuildResultRowObject_(reviewId, now, batch, protocol, assignmentSummary, evaluation, comment, reviewerName, reviewerBitrixUserId) {
  return {
    'review_id': reviewId,
    'Дата создания': now,
    'Дата обновления': now,
    'Версия разметки': AR_REVIEW_VERSION,
    'batch_id': batch.batch_id,
    'Токен пачки': batch.token,
    'protocol_key': String(protocol['protocol_key'] || '').trim(),
    'ID задачи Bitrix': batch.task_id,
    'Ссылка на задачу Bitrix': batch.task_url,

    'Дата приема': arFormatValueForText_(protocol['Дата приема']),
    'Врач': String(protocol['Врач'] || '').trim(),
    'Пациент': String(protocol['Пациент'] || protocol['Клиент'] || '').trim(),
    'КлиентКод': String(protocol['КлиентКод'] || '').trim(),

    'Оценка проверяющего': evaluation,
    'Комментарий проверяющего': comment,
    'Проверяющий': reviewerName,
    'ID проверяющего Bitrix': reviewerBitrixUserId,
    'Дата оценки': now,

    'Жалобы': String(protocol['Жалобы'] || '').trim(),
    'Текущий статус пациента': String(protocol['Текущий статус пациента'] || '').trim(),
    'Данные МРТ исследования': String(protocol['Данные МРТ исследования'] || '').trim(),
    'Запрос пациента': String(protocol['Запрос пациента'] || '').trim(),
    'Ожидаемый результат, сроки': String(protocol['Ожидаемый результат, сроки'] || '').trim(),
    'Анамнез заболевания': String(protocol['Анамнез заболевания'] || '').trim(),

    'Статус сопоставления назначений': assignmentSummary.matchStatus,
    'Количество планов назначений': assignmentSummary.uids.length,
    'УИДы планов назначений': assignmentSummary.uids.join(', '),
    'Сумма назначений': assignmentSummary.total,
    'Сводка назначений': assignmentSummary.summaryText,
    'JSON назначений': JSON.stringify(assignmentSummary.rawRows)
  };
}

function arUpsertResultRow_(sheet, reviewId, rowObject) {
  const headers = arGetSheetHeaders_(sheet);
  const idx = arMakeHeaderIndex_(headers);
  const lastRow = sheet.getLastRow();
  let targetRow = 0;
  let existingCreatedAt = '';

  if (lastRow >= 2) {
    const reviewIdCol = idx['review_id'] + 1;
    const values = sheet.getRange(2, reviewIdCol, lastRow - 1, 1).getValues();
    for (let i = 0; i < values.length; i++) {
      if (String(values[i][0] || '').trim() === reviewId) {
        targetRow = i + 2;
        break;
      }
    }

    if (targetRow && idx['Дата создания'] !== undefined) {
      existingCreatedAt = sheet.getRange(targetRow, idx['Дата создания'] + 1).getValue();
    }
  }

  if (existingCreatedAt) rowObject['Дата создания'] = existingCreatedAt;

  const rowValues = headers.map(h => Object.prototype.hasOwnProperty.call(rowObject, h) ? rowObject[h] : '');

  if (targetRow) {
    sheet.getRange(targetRow, 1, 1, headers.length).setValues([rowValues]);
  } else {
    sheet.getRange(sheet.getLastRow() + 1, 1, 1, headers.length).setValues([rowValues]);
  }
}

function arMarkProtocolReviewed_(ss, token, protocolKey, now) {
  const sheet = ss.getSheetByName(AR_BASE_PROTOCOLS_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return;

  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(String);
  const idx = arMakeHeaderIndex_(headers);

  for (let r = 1; r < values.length; r++) {
    if (String(values[r][idx['Токен пачки']] || '').trim() !== token) continue;
    if (String(values[r][idx['protocol_key']] || '').trim() !== protocolKey) continue;

    if (idx['Статус проверки'] !== undefined) values[r][idx['Статус проверки']] = 'reviewed';
    if (idx['Дата проверки'] !== undefined) values[r][idx['Дата проверки']] = now;
    if (idx['Дата обновления'] !== undefined) values[r][idx['Дата обновления']] = now;
    break;
  }

  sheet.getRange(1, 1, values.length, headers.length).setValues(values);
}

function arRefreshBatchReviewProgress_(ss, batchId) {
  const batchSheet = arEnsureSheetWithHeaders_(ss, AR_BATCHES_SHEET, AR_BATCH_HEADERS);
  const resultSheet = arEnsureSheetWithHeaders_(ss, AR_RESULTS_SHEET, AR_RESULT_HEADERS);

  const batchValues = batchSheet.getDataRange().getValues();
  const batchHeaders = batchValues[0].map(String);
  const bIdx = arMakeHeaderIndex_(batchHeaders);
  let batchRowIndex = -1;

  for (let r = 1; r < batchValues.length; r++) {
    if (String(batchValues[r][bIdx['batch_id']] || '').trim() === batchId) {
      batchRowIndex = r;
      break;
    }
  }
  if (batchRowIndex < 1) throw new Error('Не найдена пачка: ' + batchId);

  const expectedCount = Number(batchValues[batchRowIndex][bIdx['Количество приемов в пачке']] || 0);
  const submittedCount = arCountResultRowsForBatch_(resultSheet, batchId);
  const now = new Date();
  const taskId = String(batchValues[batchRowIndex][bIdx['ID задачи Bitrix']] || '').trim();
  let status = String(batchValues[batchRowIndex][bIdx['Статус пачки']] || '').trim();
  let taskClosed = false;

  batchValues[batchRowIndex][bIdx['Количество отправленных оценок']] = submittedCount;
  batchValues[batchRowIndex][bIdx['Дата обновления']] = now;

  const completed = expectedCount > 0 && submittedCount >= expectedCount;
  if (completed && status !== 'completed') {
    try {
      if (taskId) {
        arCompleteBitrixTask_(taskId);
        arAddBitrixTaskComment_(taskId, 'Проверка назначений завершена. Отправлены все оценки по пачке: ' + submittedCount + '/' + expectedCount + '.');
        taskClosed = true;
      }
      batchValues[batchRowIndex][bIdx['Статус пачки']] = 'completed';
      batchValues[batchRowIndex][bIdx['Ошибка обработки']] = '';
      arMarkBatchProtocolsCompleted_(ss, batchId, now);
    } catch (e) {
      batchValues[batchRowIndex][bIdx['Статус пачки']] = 'task_close_error';
      batchValues[batchRowIndex][bIdx['Ошибка обработки']] = String(e && e.message ? e.message : e);
    }
  } else if (!completed && status === 'task_created') {
    batchValues[batchRowIndex][bIdx['Статус пачки']] = 'in_progress';
  }

  batchSheet.getRange(1, 1, batchValues.length, batchHeaders.length).setValues(batchValues);

  return { completed, submittedCount, expectedCount, taskClosed };
}

function arMarkBatchProtocolsCompleted_(ss, batchId, now) {
  const sheet = ss.getSheetByName(AR_BASE_PROTOCOLS_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return;

  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(String);
  const idx = arMakeHeaderIndex_(headers);

  for (let r = 1; r < values.length; r++) {
    if (String(values[r][idx['batch_id']] || '').trim() !== batchId) continue;
    values[r][idx['Статус обработки']] = 'review_completed';
    values[r][idx['Дата обновления']] = now;
  }

  sheet.getRange(1, 1, values.length, headers.length).setValues(values);
}

function arCountResultRowsForBatch_(sheet, batchId) {
  if (!sheet || sheet.getLastRow() < 2) return 0;
  const headers = arGetSheetHeaders_(sheet);
  const idx = arMakeHeaderIndex_(headers);
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).getValues();
  const seen = {};
  values.forEach(row => {
    if (String(row[idx['batch_id']] || '').trim() !== batchId) return;
    const key = String(row[idx['protocol_key']] || '').trim();
    if (key) seen[key] = true;
  });
  return Object.keys(seen).length;
}

function arReadExistingReviewsForBatch_(sheet, batchId) {
  const map = {};
  if (!sheet || sheet.getLastRow() < 2) return map;

  const headers = arGetSheetHeaders_(sheet);
  const idx = arMakeHeaderIndex_(headers);
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).getValues();

  values.forEach(row => {
    if (String(row[idx['batch_id']] || '').trim() !== batchId) return;
    const protocolKey = String(row[idx['protocol_key']] || '').trim();
    if (!protocolKey) return;
    map[protocolKey] = {
      evaluation: String(row[idx['Оценка проверяющего']] || '').trim(),
      comment: String(row[idx['Комментарий проверяющего']] || '').trim(),
      submitted_at: arFormatValueForText_(row[idx['Дата оценки']])
    };
  });

  return map;
}

function arFindBatchByToken_(ss, token) {
  const sheet = arEnsureSheetWithHeaders_(ss, AR_BATCHES_SHEET, AR_BATCH_HEADERS);
  if (sheet.getLastRow() < 2) return null;

  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(String);
  const idx = arMakeHeaderIndex_(headers);

  for (let r = 1; r < values.length; r++) {
    if (String(values[r][idx['Токен пачки']] || '').trim() !== token) continue;
    return {
      rowIndex: r + 1,
      batch_id: String(values[r][idx['batch_id']] || '').trim(),
      token: token,
      task_id: String(values[r][idx['ID задачи Bitrix']] || '').trim(),
      task_url: String(values[r][idx['Ссылка на задачу Bitrix']] || '').trim(),
      status: String(values[r][idx['Статус пачки']] || '').trim(),
      expected_count: Number(values[r][idx['Количество приемов в пачке']] || 0),
      submitted_count: Number(values[r][idx['Количество отправленных оценок']] || 0),
      review_url: String(values[r][idx['Ссылка на страницу проверки']] || '').trim()
    };
  }

  return null;
}

function arFindProtocolByTokenAndKey_(ss, token, protocolKey) {
  const sheet = arEnsureSheetWithHeaders_(ss, AR_BASE_PROTOCOLS_SHEET, AR_PROTOCOL_SERVICE_HEADERS);
  if (sheet.getLastRow() < 2) return null;

  const data = arSheetToRowsWithHeaders_(sheet);
  for (let i = 0; i < data.rows.length; i++) {
    const row = data.rows[i];
    if (String(row['Токен пачки'] || '').trim() !== token) continue;
    if (String(row['protocol_key'] || '').trim() !== protocolKey) continue;
    return { rowObject: row, rowIndex: i + 2 };
  }

  return null;
}

function arBuildAssignmentSummaryForProtocol_(protocolRow, assignmentRows) {
  const clientCode = arNormalizeCode_(protocolRow['КлиентКод']);
  const protocolDoctorKey = arNormalizeFioKey_(protocolRow['Врач']);
  const protocolDateKey = arDateOnlyKey_(protocolRow['Дата приема']);

  if (!clientCode || !protocolDoctorKey || !protocolDateKey) {
    return {
      matchStatus: 'match_error',
      uids: [],
      lines: ['Нет назначений'],
      summaryText: 'Нет назначений',
      total: 0,
      rawRows: [],
      groups: []
    };
  }

  const matched = assignmentRows.filter(row => {
    const rowClientCode = arNormalizeCode_(row['Пациент.Код']);
    const rowDoctorKey = arNormalizeFioKey_(row['Врач']);
    const rowDateKey = arDateOnlyKey_(row['Дата']);
    return rowClientCode === clientCode && rowDoctorKey === protocolDoctorKey && rowDateKey === protocolDateKey;
  });

  if (!matched.length) {
    return {
      matchStatus: 'no_assignments',
      uids: [],
      lines: ['Нет назначений'],
      summaryText: 'Нет назначений',
      total: 0,
      rawRows: [],
      groups: []
    };
  }

  const uidsMap = {};
  matched.forEach(row => {
    const uid = String(row['УИД'] || row['assignment_uid'] || '').trim();
    if (uid) uidsMap[uid] = true;
  });

  const visibleMatched = matched.filter(row => {
    const nomenclature = String(row['Номенклатура'] || '').trim();
    return nomenclature && !arIsTechnicalSessionNomenclature_(nomenclature);
  });

  if (visibleMatched.length === 0) {
    return {
      matchStatus: 'matched',
      uids: Object.keys(uidsMap).sort(),
      lines: ['Нет назначений'],
      summaryText: 'Нет назначений',
      total: 0,
      rawRows: matched,
      groups: []
    };
  }

  const groupedByStandard = {};

  visibleMatched.forEach(row => {
    const standard = String(row['Стандарт лечения'] || '').trim() || 'Без стандарта лечения';
    const rawNomenclature = String(row['Номенклатура'] || '').trim();
    const cleanedNomenclature = arCleanNomenclatureForDisplay_(rawNomenclature);
    const nomenclature = cleanedNomenclature || rawNomenclature || 'Без названия';
    const price = arParseMoney_(row['Цена']);
    const rowKey = nomenclature + '||' + price;

    if (!groupedByStandard[standard]) {
      groupedByStandard[standard] = {};
    }

    if (!groupedByStandard[standard][rowKey]) {
      groupedByStandard[standard][rowKey] = {
        nomenclature: nomenclature,
        count: 0,
        price: price,
        total: 0
      };
    }

    groupedByStandard[standard][rowKey].count++;
    groupedByStandard[standard][rowKey].total += price;
  });

  const groups = [];
  const lines = [];
  let total = 0;

  Object.keys(groupedByStandard).sort().forEach(standard => {
    const rowsMap = groupedByStandard[standard];
    const rows = [];
    let groupTotal = 0;

    Object.keys(rowsMap).sort().forEach(key => {
      const item = rowsMap[key];
      groupTotal += item.total;

      rows.push({
        nomenclature: item.nomenclature,
        count: item.count,
        price: item.price,
        priceFormatted: arFormatMoney_(item.price),
        total: item.total,
        totalFormatted: arFormatMoney_(item.total)
      });
    });

    total += groupTotal;

    groups.push({
      standard: standard,
      rows: rows,
      total: groupTotal,
      totalFormatted: arFormatMoney_(groupTotal)
    });

    lines.push(standard);
    rows.forEach(item => {
      lines.push(
        item.nomenclature +
        ' — ' +
        item.count +
        ' шт × ' +
        item.priceFormatted +
        ' = ' +
        item.totalFormatted
      );
    });
    lines.push('Итого по стандарту: ' + arFormatMoney_(groupTotal));
    lines.push('');
  });

  lines.push('Итого: ' + arFormatMoney_(total));

  return {
    matchStatus: 'matched',
    uids: Object.keys(uidsMap).sort(),
    lines: lines,
    summaryText: lines.join('\n').trim(),
    total: total,
    rawRows: matched,
    groups: groups
  };
}

function arIsTechnicalSessionNomenclature_(value) {
  return /сеанс/i.test(String(value || ''));
}

function arCleanNomenclatureForDisplay_(value) {
  return String(value || '')
    .replace(/\s*\|.*$/u, '')
    .trim();
}

function arCountReviewedCases_(cases) {
  return cases.filter(c => c.reviewed).length;
}

function arCompleteBitrixTask_(taskId) {
  try {
    return arCallBitrix_('tasks.task.complete', { taskId: Number(taskId) });
  } catch (e) {
    return arCallBitrix_('tasks.task.update', {
      taskId: Number(taskId),
      fields: { STATUS: 5 }
    });
  }
}

function arAddBitrixTaskComment_(taskId, message) {
  try {
    return arCallBitrix_('task.commentitem.add', {
      TASKID: Number(taskId),
      FIELDS: {
        POST_MESSAGE: String(message || '')
      }
    });
  } catch (e) {
    Logger.log('Не удалось добавить комментарий в задачу Bitrix: ' + String(e && e.message ? e.message : e));
    return null;
  }
}

function arCallBitrix_(method, payload) {
  const baseUrl = arGetRequiredProperty_(AR_PROP_BITRIX_WEBHOOK_BASE_URL).replace(/\/$/, '');
  const url = baseUrl + '/' + method + '.json';

  const response = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload || {}),
    muteHttpExceptions: true
  });

  const code = response.getResponseCode();
  const body = response.getContentText();
  if (code < 200 || code >= 300) {
    throw new Error('Bitrix HTTP ' + code + ': ' + body);
  }

  const parsed = arTryParseJson_(body);
  if (!parsed) throw new Error('Bitrix вернул не JSON: ' + body);
  if (parsed.error) throw new Error('Bitrix error: ' + parsed.error + ' ' + (parsed.error_description || ''));

  return parsed;
}

function arBuildBitrixTaskUrl_(taskId) {
  return 'https://kte.bitrix24.ru/company/personal/user/' + AR_DEFAULT_RESPONSIBLE_BITRIX_ID + '/tasks/task/view/' + taskId + '/';
}

function arBuildAssignmentReviewUrl_(token) {
  const baseUrl = arGetRequiredProperty_(AR_PROP_FORM_BASE_URL).replace(/\/$/, '');
  return baseUrl + '?token=' + encodeURIComponent(token);
}

function arBuildBatchId_(index) {
  const ts = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
  return 'assignments_' + ts + '_' + String(index).padStart(3, '0');
}

function arGenerateBatchToken_(batchId) {
  const raw = batchId + '__assignment_review__' + new Date().getTime() + '__' + Math.random();
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw))
    .replace(/=/g, '')
    .substring(0, 32);
}

function arBuildProtocolKey_(dateReception, clientCode) {
  const datePart = arNormalizeDateTimeToKey_(dateReception);
  const clientPart = String(clientCode || '').replace(/\D/g, '');

  if (!clientPart) {
    throw new Error('Не удалось сформировать protocol_key: пустой КлиентКод');
  }

  return datePart + clientPart;
}

function arNormalizeDateTimeToKey_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyyMMddHHmmss');
  }

  const text = String(value || '').trim();
  let m = text.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
  if (m) {
    return [m[3], arPad2_(m[2]), arPad2_(m[1]), arPad2_(m[4] || '0'), arPad2_(m[5] || '0'), arPad2_(m[6] || '0')].join('');
  }

  m = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T\s]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
  if (m) {
    return [m[1], arPad2_(m[2]), arPad2_(m[3]), arPad2_(m[4] || '0'), arPad2_(m[5] || '0'), arPad2_(m[6] || '0')].join('');
  }

  throw new Error('Не удалось распознать дату приема: ' + text);
}

function arDateOnlyKey_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyyMMdd');
  }

  const text = String(value || '').trim();
  let m = text.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})/);
  if (m) return [m[3], arPad2_(m[2]), arPad2_(m[1])].join('');

  m = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return [m[1], arPad2_(m[2]), arPad2_(m[3])].join('');

  return '';
}

function arReadSheetAsObjects_(sheet) {
  const range = sheet.getDataRange();
  const values = range.getValues();
  const displayValues = range.getDisplayValues();

  if (values.length < 2) return { headers: values.length ? values[0].map(String) : [], rows: [] };

  const headers = values[0].map(h => String(h || '').trim());
  const rows = [];

  for (let r = 1; r < values.length; r++) {
    const obj = {};
    let hasAnyValue = false;

    headers.forEach((header, c) => {
      if (!header) return;
      const raw = values[r][c];
      const display = displayValues[r][c];
      const value = raw instanceof Date ? raw : display;
      if (value !== '' && value !== null && value !== undefined) hasAnyValue = true;
      obj[header] = value;
    });

    if (hasAnyValue) rows.push(obj);
  }

  return { headers, rows };
}

function arSheetToRowsWithHeaders_(sheet) {
  return arReadSheetAsObjects_(sheet);
}

function arEnsureSheetWithHeaders_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    return sheet;
  }

  if (sheet.getLastRow() === 0 || sheet.getLastColumn() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    return sheet;
  }

  const existingHeaders = arGetSheetHeaders_(sheet);
  const missing = headers.filter(h => !existingHeaders.includes(h));
  if (missing.length) {
    sheet.getRange(1, existingHeaders.length + 1, 1, missing.length).setValues([missing]);
  }
  sheet.setFrozenRows(1);
  return sheet;
}

function arGetSheetHeaders_(sheet) {
  if (!sheet || sheet.getLastColumn() < 1) return [];
  return sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h || '').trim());
}

function arGetSourceHeadersIfSheetExists_(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 1) return [];
  return arGetSheetHeaders_(sheet).filter(Boolean);
}

function arReadColumnSet_(sheet, header) {
  const set = new Set();
  if (!sheet || sheet.getLastRow() < 2) return set;

  const headers = arGetSheetHeaders_(sheet);
  const idx = arMakeHeaderIndex_(headers);
  if (idx[header] === undefined) return set;

  const values = sheet.getRange(2, idx[header] + 1, sheet.getLastRow() - 1, 1).getValues();
  values.forEach(row => {
    const value = String(row[0] || '').trim();
    if (value) set.add(value);
  });
  return set;
}

function arMakeHeaderIndex_(headers) {
  const idx = {};
  headers.forEach((h, i) => idx[String(h || '').trim()] = i);
  return idx;
}

function arMergeHeaders_(serviceHeaders, sourceHeaders) {
  const seen = {};
  const result = [];
  (serviceHeaders || []).concat(sourceHeaders || []).forEach(header => {
    const h = String(header || '').trim();
    if (!h || seen[h]) return;
    seen[h] = true;
    result.push(h);
  });
  return result;
}

function arRequireSourceHeaders_(headers, required) {
  const missing = required.filter(h => !headers.includes(h));
  if (missing.length) throw new Error('В исходном листе не найдены обязательные колонки: ' + missing.join(', '));
}

function arRequireHeadersInIndex_(idx, required) {
  const missing = required.filter(h => idx[h] === undefined);
  if (missing.length) throw new Error('В листе не найдены обязательные колонки: ' + missing.join(', '));
}

function arGetByIndex_(row, idx, header) {
  return idx[header] === undefined ? '' : row[idx[header]];
}

function arNormalizeCode_(value) {
  return String(value || '').replace(/\D/g, '');
}

function arNormalizeFioKey_(fio) {
  return arNormalizeDoctorFio_(fio)
    .toLowerCase()
    .replace(/ё/g, 'е')
    .replace(/[^а-яa-z0-9]+/g, ' ')
    .trim();
}

function arNormalizeDoctorFio_(fio) {
  return arNormalizeJoinedCapitalWords_(fio);
}

function arNormalizeJoinedCapitalWords_(value) {
  const text = String(value || '').trim();
  if (!text) return '';
  return text
    .replace(/([^\s])([А-ЯЁA-Z])/g, '$1 $2')
    .replace(/\s+/g, ' ')
    .trim();
}

function arParseMoney_(value) {
  if (typeof value === 'number') return value;
  const text = String(value || '')
    .replace(/\s+/g, '')
    .replace(',', '.')
    .replace(/[^0-9.-]/g, '');
  const n = Number(text);
  return isNaN(n) ? 0 : n;
}

function arFormatMoney_(value) {
  const n = Number(value || 0);
  return Math.round(n).toLocaleString('ru-RU') + ' ₽';
}

function arFormatValueForText_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'dd.MM.yyyy HH:mm:ss');
  }
  return String(value || '').trim();
}

function arValueToStableText_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  return String(value === null || value === undefined ? '' : value).trim();
}

function arSanitizeBitrixText_(value) {
  return String(value || '').replace(/\[/g, '【').replace(/\]/g, '】');
}

function arTryParseJson_(text) {
  try {
    return JSON.parse(text);
  } catch (e) {
    return null;
  }
}

function arGetRequiredProperty_(name) {
  const value = PropertiesService.getScriptProperties().getProperty(name);
  if (!value) throw new Error('Не задано Script Property: ' + name);
  return value;
}

function arGetOptionalProperty_(name) {
  return String(PropertiesService.getScriptProperties().getProperty(name) || '').trim();
}

function arPad2_(value) {
  return String(value).padStart(2, '0');
}

function arChunkArray_(arr, size) {
  const result = [];
  for (let i = 0; i < arr.length; i += size) result.push(arr.slice(i, i + size));
  return result;
}
