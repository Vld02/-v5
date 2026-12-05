/**
 * Изолированный тест связи GitHub Pages ↔ Google Apps Script.
 * Не обращается к таблицам, Drive, персональным данным или настройкам основного сайта.
 */

function doGet(e) {
  const params = e && e.parameter ? e.parameter : {};
  const view = params.view || '';

  if (view === 'localShellBridge') {
    return HtmlService
      .createHtmlOutputFromFile('LocalShellBridge')
      .setTitle('ДБВv5 — тест связи')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  if (view === 'localShellJsonp') {
    return createLocalShellJsonpOutput_(params.callback || '');
  }

  return ContentService.createTextOutput(
    'ДБВv5: тестовый Apps Script работает. Для проверки используй GitHub Pages.'
  );
}

/** Возвращает технический ответ сервера. */
function localShellBridgePing() {
  return {
    ok: true,
    message: 'Apps Script отвечает',
    serverTime: new Date().toISOString()
  };
}

/** Возвращает тестовую строку обратно клиенту. Максимальная длина — 1000 символов. */
function localShellBridgeEcho(value) {
  const text = validateBridgeTestValue_(value);
  return {
    ok: true,
    receivedValue: text,
    length: text.length,
    serverTime: new Date().toISOString()
  };
}

/**
 * Возвращает строку после заданной задержки.
 * Используется только для проверки параллельных запросов и сопоставления ответов.
 */
function localShellBridgeDelayedEcho(value, delayMs, requestTag) {
  const text = validateBridgeTestValue_(value);
  const delay = Number(delayMs);

  if (!Number.isInteger(delay) || delay < 0 || delay > 3000) {
    throw new Error('Задержка тестового запроса должна быть от 0 до 3000 мс.');
  }
  if (typeof requestTag !== 'string' || !/^[A-C]$/.test(requestTag)) {
    throw new Error('Некорректная метка параллельного запроса.');
  }

  // Метки времени нужны, чтобы увидеть реальное пересечение исполнений на сервере.
  const startedAtMs = Date.now();
  if (delay > 0) Utilities.sleep(delay);
  const finishedAtMs = Date.now();

  return {
    ok: true,
    requestTag: requestTag,
    receivedValue: text,
    requestedDelayMs: delay,
    startedAtMs: startedAtMs,
    finishedAtMs: finishedAtMs,
    executionMs: finishedAtMs - startedAtMs,
    serverTime: new Date(finishedAtMs).toISOString()
  };
}

/** Преднамеренно возвращает серверную ошибку для проверки failure handler. */
function localShellBridgeFail() {
  throw new Error('Преднамеренная тестовая ошибка Apps Script.');
}

/** Проверяет и ограничивает тестовую строку. */
function validateBridgeTestValue_(value) {
  if (typeof value !== 'string') {
    throw new Error('Тестовое значение должно быть строкой.');
  }
  if (value.length > 1000) {
    throw new Error('Тестовая строка не должна превышать 1000 символов.');
  }
  return value;
}

/** Возвращает JSONP-ответ только для тестового ping. */
function createLocalShellJsonpOutput_(callback) {
  if (!/^window\.__DBV5_LOCAL_SHELL_[A-Za-z0-9_]+$/.test(callback)) {
    return ContentService
      .createTextOutput('throw new Error("Invalid JSONP callback");')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }

  const payload = JSON.stringify(localShellBridgePing());
  return ContentService
    .createTextOutput(callback + '(' + payload + ');')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}
