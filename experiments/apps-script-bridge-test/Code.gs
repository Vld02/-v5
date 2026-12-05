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


/**
 * Получает файл через HTML-форму внутри Apps Script iframe.
 * Ничего не сохраняет: только возвращает метаданные и SHA-256 содержимого.
 * Максимальный размер диагностического файла — 1 MiB.
 */
function localShellBridgeInspectForm(formObject) {
  const blob = formObject && formObject.attachmentFile;
  if (!blob || typeof blob.getBytes !== 'function') {
    throw new Error('Apps Script не получил Blob из поля attachmentFile.');
  }

  return inspectBridgeTestBlob_(blob);
}

/**
 * Альтернативный маршрут: получает Base64, восстанавливает байты и проверяет файл.
 * Используется для сравнения с передачей File через HTML-форму.
 */
function localShellBridgeInspectBase64(fileName, mimeType, base64, clientSize, clientSha256) {
  if (typeof fileName !== 'string' || !fileName || fileName.length > 180) {
    throw new Error('Некорректное имя тестового файла.');
  }
  if (typeof mimeType !== 'string' || mimeType.length > 120) {
    throw new Error('Некорректный MIME-тип тестового файла.');
  }
  if (typeof base64 !== 'string' || base64.length > 1500000) {
    throw new Error('Размер Base64-представления превышает предел теста.');
  }

  const bytes = Utilities.base64Decode(base64);
  if (bytes.length > 1024 * 1024) {
    throw new Error('Тестовый файл превышает ограничение 1 MiB.');
  }
  if (Number(clientSize) !== bytes.length) {
    throw new Error('Размер файла после Base64-декодирования не совпал с исходным.');
  }

  const blob = Utilities.newBlob(bytes, mimeType || 'application/octet-stream', fileName);
  const result = inspectBridgeTestBlob_(blob);
  if (clientSha256 && result.sha256 !== clientSha256) {
    throw new Error('Контрольная сумма после Base64-декодирования не совпала.');
  }
  return result;
}

/** Проверяет фактическое содержимое Blob без записи в Drive или таблицы. */
function inspectBridgeTestBlob_(blob) {
  const bytes = blob.getBytes();
  if (!bytes || bytes.length === 0) {
    throw new Error('Сервер получил пустой файл.');
  }
  if (bytes.length > 1024 * 1024) {
    throw new Error('Тестовый файл превышает ограничение 1 MiB.');
  }

  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes);
  const sha256 = digest.map(value =>
    ('0' + ((value + 256) % 256).toString(16)).slice(-2)
  ).join('');

  return {
    ok: true,
    fileName: blob.getName() || '',
    mimeType: blob.getContentType() || 'application/octet-stream',
    size: bytes.length,
    sha256: sha256,
    serverTime: new Date().toISOString()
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
