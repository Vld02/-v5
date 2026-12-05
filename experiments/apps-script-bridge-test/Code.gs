/**
 * Изолированный тест связи GitHub Pages ↔ Google Apps Script.
 * Не обращается к таблицам, данным спортсменов или настройкам основного сайта.
 * Google Drive используется только после явного вызова теста сохранения и только для трёх фиксированных синтетических файлов.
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



/**
 * Готовит отдельную папку Google Drive для теста файлов.
 * Этот метод не обращается к данным приложения и создаёт папку только по явному вызову.
 */
function localShellBridgePrepareDriveTest() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    throw new Error('Не удалось получить блокировку подготовки тестовой папки.');
  }

  try {
    const folder = getOrCreateLocalShellDriveTestFolder_();
    return {
      ok: true,
      folderName: folder.getName(),
      folderUrl: folder.getUrl(),
      serverTime: new Date().toISOString()
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Сохраняет строго один из трёх известных синтетических файлов в тестовую папку.
 * Форма передаётся единственным аргументом google.script.run.
 * Повтор с тем же uploadRequestId возвращает прежний файл, не создавая копию.
 */
function localShellBridgeSaveDriveForm(formObject) {
  const blob = formObject && formObject.attachmentFile;
  if (!blob || typeof blob.getBytes !== 'function') {
    throw new Error('Apps Script не получил Blob из поля attachmentFile.');
  }

  const fileName = blob.getName() || '';
  const requestId = formObject && formObject.uploadRequestId;
  const spec = getLocalShellDriveTestSpec_(fileName, requestId);
  const bytes = blob.getBytes();

  validateLocalShellSyntheticBytes_(bytes, spec);
  const sourceSha256 = getLocalShellSha256_(bytes);

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    throw new Error('Не удалось получить блокировку сохранения тестового файла.');
  }

  try {
    const folder = getOrCreateLocalShellDriveTestFolder_();
    const marker = getLocalShellDriveTestMarker_(requestId);
    const matches = findLocalShellDriveTestFiles_(folder, marker);

    if (matches.length > 1) {
      throw new Error('В тестовой папке уже есть несколько файлов с одним uploadRequestId. Автоматически удалять их небезопасно.');
    }

    if (matches.length === 1) {
      const existing = verifyLocalShellStoredFile_(matches[0], spec, sourceSha256);
      return {
        ok: true,
        created: false,
        duplicate: true,
        fileName: existing.fileName,
        fileId: existing.fileId,
        fileUrl: existing.fileUrl,
        folderUrl: folder.getUrl(),
        size: existing.size,
        sha256: existing.sha256,
        readBackSha256: existing.sha256,
        fileCount: 1,
        requestId: requestId,
        serverTime: new Date().toISOString()
      };
    }

    const storedBlob = Utilities.newBlob(
      bytes,
      'application/octet-stream',
      spec.fileName
    );
    const file = folder.createFile(storedBlob);
    file.setDescription(marker);

    const saved = verifyLocalShellStoredFile_(file, spec, sourceSha256);
    return {
      ok: true,
      created: true,
      duplicate: false,
      fileName: saved.fileName,
      fileId: saved.fileId,
      fileUrl: saved.fileUrl,
      folderUrl: folder.getUrl(),
      size: saved.size,
      sha256: saved.sha256,
      readBackSha256: saved.sha256,
      fileCount: 1,
      requestId: requestId,
      serverTime: new Date().toISOString()
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Проверяет состояние сохранения по тому же uploadRequestId.
 * Для готового файла повторно читает байты из Google Drive и проверяет SHA-256.
 */
function localShellBridgeGetDriveFileStatus(fileName, requestId) {
  const spec = getLocalShellDriveTestSpec_(fileName, requestId);
  const folder = getOrCreateLocalShellDriveTestFolder_();
  const marker = getLocalShellDriveTestMarker_(requestId);
  const matches = findLocalShellDriveTestFiles_(folder, marker);

  if (matches.length > 1) {
    throw new Error('Найдено несколько файлов с одним uploadRequestId.');
  }

  if (matches.length === 0) {
    return {
      ok: true,
      status: 'not_found',
      fileName: spec.fileName,
      requestId: requestId,
      fileCount: 0,
      serverTime: new Date().toISOString()
    };
  }

  const saved = verifyLocalShellStoredFile_(matches[0], spec, null);
  return {
    ok: true,
    status: 'complete',
    fileName: saved.fileName,
    fileId: saved.fileId,
    fileUrl: saved.fileUrl,
    folderUrl: folder.getUrl(),
    size: saved.size,
    sha256: saved.sha256,
    readBackSha256: saved.sha256,
    fileCount: 1,
    requestId: requestId,
    serverTime: new Date().toISOString()
  };
}

const LOCAL_SHELL_DRIVE_TEST_FOLDER_NAME_ = 'ДБВv5 — тест передачи файлов';
const LOCAL_SHELL_DRIVE_TEST_FOLDER_PROPERTY_ = 'LOCAL_SHELL_DRIVE_TEST_FOLDER_ID';
const LOCAL_SHELL_DRIVE_TEST_FILE_SPECS_ = {
  'dbv5-transport-test-16kb.bin': {
    size: 16 * 1024,
    requestId: 'dbv5-drive-test-v1-16kb'
  },
  'dbv5-transport-test-250kb.bin': {
    size: 250 * 1024,
    requestId: 'dbv5-drive-test-v1-250kb'
  },
  'dbv5-transport-test-1mb.bin': {
    size: 1024 * 1024,
    requestId: 'dbv5-drive-test-v1-1mb'
  }
};

function getOrCreateLocalShellDriveTestFolder_() {
  const properties = PropertiesService.getScriptProperties();
  const savedId = properties.getProperty(LOCAL_SHELL_DRIVE_TEST_FOLDER_PROPERTY_);

  if (savedId) {
    try {
      return DriveApp.getFolderById(savedId);
    } catch (error) {
      // Папка могла быть удалена вручную; в этом случае создаём новую.
    }
  }

  const folder = DriveApp.createFolder(LOCAL_SHELL_DRIVE_TEST_FOLDER_NAME_);
  properties.setProperty(LOCAL_SHELL_DRIVE_TEST_FOLDER_PROPERTY_, folder.getId());
  return folder;
}

function getLocalShellDriveTestSpec_(fileName, requestId) {
  const spec = LOCAL_SHELL_DRIVE_TEST_FILE_SPECS_[fileName];
  if (!spec || spec.requestId !== requestId) {
    throw new Error('Разрешены только три предопределённых синтетических файла и их фиксированные uploadRequestId.');
  }
  return {
    fileName: fileName,
    size: spec.size,
    requestId: spec.requestId
  };
}

function getLocalShellDriveTestMarker_(requestId) {
  return 'DBV5_LOCAL_SHELL_DRIVE_TEST_V1|' + requestId;
}

function findLocalShellDriveTestFiles_(folder, marker) {
  const matches = [];
  const iterator = folder.getFiles();
  while (iterator.hasNext()) {
    const file = iterator.next();
    if (file.getDescription() === marker) matches.push(file);
  }
  return matches;
}

function validateLocalShellSyntheticBytes_(bytes, spec) {
  if (!bytes || bytes.length !== spec.size) {
    throw new Error('Размер файла не совпадает с заданным тестовым размером.');
  }

  for (let i = 0; i < bytes.length; i++) {
    const actual = bytes[i] & 0xff;
    const expected = (i * 31 + 17) & 0xff;
    if (actual !== expected) {
      throw new Error('Содержимое не совпадает с искусственным тестовым файлом. Произвольные файлы запрещены.');
    }
  }
}

function getLocalShellSha256_(bytes) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes);
  return digest.map(value =>
    ('0' + ((value + 256) % 256).toString(16)).slice(-2)
  ).join('');
}

function verifyLocalShellStoredFile_(file, spec, expectedSha256) {
  if (file.getName() !== spec.fileName) {
    throw new Error('Имя сохранённого файла не совпадает с тестовым.');
  }

  const bytes = file.getBlob().getBytes();
  validateLocalShellSyntheticBytes_(bytes, spec);

  const sha256 = getLocalShellSha256_(bytes);
  if (expectedSha256 && sha256 !== expectedSha256) {
    throw new Error('SHA-256 файла после чтения из Google Drive не совпал с исходным.');
  }

  return {
    fileName: file.getName(),
    fileId: file.getId(),
    fileUrl: file.getUrl(),
    size: bytes.length,
    sha256: sha256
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
