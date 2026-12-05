(() => {
  'use strict';

  const STORAGE = {
    fio: 'dbv5LocalShellExperimentFioV1',
    scriptUrl: 'dbv5LocalShellExperimentScriptUrlV1'
  };
  const CHANNEL = 'DBV5_LOCAL_SHELL_BRIDGE';
  const BRIDGE_TIMEOUT_MS = 15000;

  const fioInput = document.getElementById('fio');
  const appScriptInput = document.getElementById('app-script-url');
  const testValueInput = document.getElementById('bridge-test-value');
  const testButton = document.getElementById('test-connection');
  const fileTestButton = document.getElementById('test-files');
  const fileTestResults = document.getElementById('file-test-results');
  const driveTestButton = document.getElementById('test-drive-save');
  const driveTestResults = document.getElementById('drive-test-results');
  const cacheStatus = document.getElementById('cache-status');
  const jsonpResult = document.getElementById('jsonp-result');
  const bridgeResult = document.getElementById('bridge-result');
  const echoResult = document.getElementById('echo-result');
  const parallelResult = document.getElementById('parallel-result');
  const errorResult = document.getElementById('error-result');
  const bridgeFrame = document.getElementById('apps-script-bridge');

  let requestCounter = 0;
  let bridgeSession = null;
  let bridgeReadyWaiter = null;
  const pendingRequests = new Map();

  function safeRead(key) {
    try { return localStorage.getItem(key) || ''; } catch (_) { return ''; }
  }

  function safeWrite(key, value) {
    try { localStorage.setItem(key, value); } catch (_) { /* storage may be disabled */ }
  }

  fioInput.value = safeRead(STORAGE.fio);
  appScriptInput.value = safeRead(STORAGE.scriptUrl);

  fioInput.addEventListener('input', () => safeWrite(STORAGE.fio, fioInput.value));
  appScriptInput.addEventListener('change', () => safeWrite(STORAGE.scriptUrl, appScriptInput.value.trim()));

  function normalizeAppsScriptUrl(value) {
    let url;
    try {
      url = new URL(value.trim());
    } catch (_) {
      throw new Error('Введи полный URL тестового веб-приложения Apps Script.');
    }

    if (url.protocol !== 'https:' ||
        url.hostname !== 'script.google.com' ||
        !/^\/macros\/s\/[^/]+\/exec\/?$/.test(url.pathname)) {
      throw new Error('Ожидается HTTPS-ссылка вида https://script.google.com/macros/s/…/exec');
    }

    return url.origin + url.pathname.replace(/\/$/, '');
  }

  function setResult(element, text, state) {
    element.textContent = text;
    element.dataset.state = state || 'neutral';
  }

  function isGoogleAppsScriptOrigin(origin) {
    try {
      const host = new URL(origin).hostname;
      return host === 'script.google.com' || host.endsWith('.googleusercontent.com');
    } catch (_) {
      return false;
    }
  }

  function testJsonp(baseUrl) {
    return new Promise((resolve, reject) => {
      const callbackName = '__DBV5_LOCAL_SHELL_' +
        Date.now().toString(36) + '_' +
        Math.random().toString(36).slice(2, 9);
      const script = document.createElement('script');
      const endpoint = new URL(baseUrl);

      let finished = false;
      let timer = 0;

      function finish(error, result) {
        if (finished) return;
        finished = true;
        clearTimeout(timer);
        script.remove();
        try { delete window[callbackName]; } catch (_) { window[callbackName] = undefined; }
        if (error) reject(error);
        else resolve(result);
      }

      window[callbackName] = result => finish(null, result);
      endpoint.searchParams.set('view', 'localShellJsonp');
      endpoint.searchParams.set('callback', 'window.' + callbackName);

      script.async = true;
      script.src = endpoint.toString();
      script.onerror = () => finish(new Error('Не удалось загрузить JSONP-ответ.'));
      script.onload = () => {
        if (!finished) finish(new Error('Скрипт загружен, но JSONP-ответ не получен.'));
      };

      timer = window.setTimeout(
        () => finish(new Error('Истекло время ожидания JSONP-ответа.')),
        12000
      );
      document.head.appendChild(script);
    });
  }

  function onBridgeMessage(event) {
    const message = event.data;
    if (!message || message.channel !== CHANNEL) return;

    if (message.type === 'ready') {
      if (!isGoogleAppsScriptOrigin(event.origin) || !event.source) return;

      bridgeSession = {
        source: event.source,
        origin: event.origin
      };

      if (bridgeReadyWaiter) {
        clearTimeout(bridgeReadyWaiter.timer);
        const resolve = bridgeReadyWaiter.resolve;
        bridgeReadyWaiter = null;
        resolve();
      }
      return;
    }

    if (message.type !== 'result' && message.type !== 'error') return;

    const pending = pendingRequests.get(message.requestId);
    if (!pending) return;
    if (event.source !== pending.source || event.origin !== pending.origin) return;

    clearTimeout(pending.timer);
    pendingRequests.delete(message.requestId);

    if (message.type === 'result') {
      pending.resolve(message.result);
    } else {
      pending.reject(new Error(message.error || 'Apps Script вернул ошибку.'));
    }
  }

  window.addEventListener('message', onBridgeMessage);

  function openBridge(baseUrl) {
    return new Promise((resolve, reject) => {
      if (bridgeReadyWaiter) {
        reject(new Error('Предыдущая установка связи ещё выполняется.'));
        return;
      }

      bridgeSession = null;
      const timer = window.setTimeout(() => {
        bridgeReadyWaiter = null;
        reject(new Error('Apps Script не сообщил о готовности iframe за 15 секунд.'));
      }, BRIDGE_TIMEOUT_MS);

      bridgeReadyWaiter = {
        timer,
        resolve: resolve,
        reject: reject
      };

      const endpoint = new URL(baseUrl);
      endpoint.searchParams.set('view', 'localShellBridge');
      bridgeFrame.src = endpoint.toString();
    });
  }

  function closeBridge() {
    if (bridgeReadyWaiter) {
      clearTimeout(bridgeReadyWaiter.timer);
      bridgeReadyWaiter.reject(new Error('Соединение закрыто.'));
      bridgeReadyWaiter = null;
    }

    for (const [requestId, pending] of pendingRequests) {
      clearTimeout(pending.timer);
      pending.reject(new Error('Соединение закрыто до получения ответа.'));
      pendingRequests.delete(requestId);
    }

    bridgeSession = null;
    bridgeFrame.removeAttribute('src');
  }

  function callBridge(method, payload, timeoutMs = BRIDGE_TIMEOUT_MS) {
    if (!bridgeSession) {
      return Promise.reject(new Error('Нет активного соединения с Apps Script.'));
    }

    const requestId = 'req-' + Date.now().toString(36) + '-' + (++requestCounter);
    const session = bridgeSession;

    return new Promise((resolve, reject) => {
      const timer = window.setTimeout(() => {
        pendingRequests.delete(requestId);
        reject(new Error('Истекло время ожидания ответа на запрос ' + requestId + '.'));
      }, timeoutMs);

      pendingRequests.set(requestId, {
        resolve,
        reject,
        timer,
        source: session.source,
        origin: session.origin
      });

      try {
        session.source.postMessage({
          channel: CHANNEL,
          type: 'call',
          method,
          requestId,
          payload: payload || {}
        }, session.origin);
      } catch (error) {
        clearTimeout(timer);
        pendingRequests.delete(requestId);
        reject(error);
      }
    });
  }

  async function runBridgeTests(baseUrl) {
    await openBridge(baseUrl);

    const ping = await callBridge('ping');
    if (!ping || !ping.ok || !ping.serverTime) {
      throw new Error('Ответ ping не соответствует ожидаемому формату.');
    }
    setResult(bridgeResult, 'Сервер ответил: ' + ping.serverTime, 'success');

    const value = testValueInput.value;
    if (!value.trim()) {
      setResult(echoResult, 'Введи тестовую строку.', 'warning');
    } else {
      const echo = await callBridge('echo', { value });
      if (!echo || !echo.ok || echo.receivedValue !== value) {
        throw new Error('Полученная строка не совпала с отправленной.');
      }
      setResult(
        echoResult,
        'Строка совпала. Длина: ' + echo.length + ' символов. Сервер: ' + echo.serverTime,
        'success'
      );
    }

    // Одинаковая задержка делает проверку перекрытия серверных исполнений наглядной.
    const jobs = [
      { name: 'A', value: 'Параллельный запрос A', delayMs: 1400 },
      { name: 'B', value: 'Параллельный запрос B', delayMs: 1400 },
      { name: 'C', value: 'Параллельный запрос C', delayMs: 1400 }
    ];
    const completionOrder = [];

    const parallelResponses = await Promise.all(jobs.map(async job => {
      const result = await callBridge('delayedEcho', {
        value: job.value,
        delayMs: job.delayMs,
        requestTag: job.name
      });

      if (!result || !result.ok ||
          result.receivedValue !== job.value ||
          result.requestTag !== job.name ||
          result.requestedDelayMs !== job.delayMs ||
          !Number.isFinite(result.startedAtMs) ||
          !Number.isFinite(result.finishedAtMs) ||
          result.finishedAtMs < result.startedAtMs) {
        throw new Error('Ответ параллельного запроса ' + job.name + ' не совпал с отправленным или не содержит корректные метки времени.');
      }

      completionOrder.push(job.name);
      return result;
    }));

    const timeline = [];
    parallelResponses.forEach(result => {
      timeline.push({ time: result.startedAtMs, change: 1 });
      timeline.push({ time: result.finishedAtMs, change: -1 });
    });
    timeline.sort((left, right) => left.time - right.time || left.change - right.change);

    let activeExecutions = 0;
    let maxConcurrentExecutions = 0;
    timeline.forEach(event => {
      activeExecutions += event.change;
      maxConcurrentExecutions = Math.max(maxConcurrentExecutions, activeExecutions);
    });

    const concurrencyMessage =
      'Получены 3 ответа; все сопоставлены правильно. Максимум одновременно выполнялось на сервере: ' +
      maxConcurrentExecutions + ' из 3. Длительность: ' +
      parallelResponses.map(result => result.requestTag + ' — ' + result.executionMs + ' мс').join('; ') +
      '. Порядок прихода ответов: ' + completionOrder.join(' → ') + '.';

    setResult(
      parallelResult,
      concurrencyMessage,
      maxConcurrentExecutions === 3 ? 'success' : (maxConcurrentExecutions === 2 ? 'warning' : 'error')
    );

    try {
      await callBridge('fail');
      setResult(errorResult, 'Сервер не вернул ожидаемую тестовую ошибку.', 'error');
    } catch (error) {
      const message = error && error.message ? error.message : String(error);
      if (message.includes('Преднамеренная тестовая ошибка Apps Script')) {
        setResult(errorResult, 'Преднамеренная ошибка получена через failure handler: ' + message, 'success');
      } else {
        setResult(errorResult, 'Получена другая ошибка вместо ожидаемой: ' + message, 'error');
      }
    }

    return parallelResponses.length;
  }

  testButton.addEventListener('click', async () => {
    let baseUrl;
    try {
      baseUrl = normalizeAppsScriptUrl(appScriptInput.value);
      safeWrite(STORAGE.scriptUrl, baseUrl);
    } catch (error) {
      setResult(jsonpResult, error.message, 'error');
      setResult(bridgeResult, 'Не запускалось', 'neutral');
      return;
    }

    testButton.disabled = true;
    fileTestButton.disabled = true;
    driveTestButton.disabled = true;
    testButton.textContent = 'Проверяю…';
    for (const element of [jsonpResult, bridgeResult, echoResult, parallelResult, errorResult]) {
      setResult(element, 'Проверка…', 'pending');
    }

    try {
      const jsonp = await testJsonp(baseUrl);
      if (!jsonp || !jsonp.ok) throw new Error('JSONP вернул неожиданный ответ.');
      setResult(jsonpResult, 'Сервер ответил: ' + jsonp.serverTime, 'success');
    } catch (error) {
      setResult(jsonpResult, error.message || String(error), 'error');
    }

    try {
      await runBridgeTests(baseUrl);
    } catch (error) {
      const message = error && error.message ? error.message : String(error);
      const stages = [bridgeResult, echoResult, parallelResult, errorResult];
      const firstPending = stages.find(element => element.dataset.state === 'pending');
      let failedStageReached = false;

      stages.forEach(element => {
        if (element === firstPending) {
          setResult(element, message, 'error');
          failedStageReached = true;
        } else if (failedStageReached && element.dataset.state === 'pending') {
          setResult(element, 'Не проверялось: предыдущий этап завершился ошибкой.', 'neutral');
        }
      });
    } finally {
      closeBridge();
      testButton.disabled = false;
      fileTestButton.disabled = false;
      driveTestButton.disabled = false;
      testButton.textContent = 'Проверить передачу данных';
    }
  });


  function createSyntheticFile(sizeBytes) {
    const bytes = new Uint8Array(sizeBytes);
    for (let i = 0; i < bytes.length; i++) {
      bytes[i] = (i * 31 + 17) & 0xff;
    }

    const sizeLabel = sizeBytes === 16 * 1024
      ? '16kb'
      : sizeBytes === 250 * 1024
        ? '250kb'
        : '1mb';

    return new File([bytes], 'dbv5-transport-test-' + sizeLabel + '.bin', {
      type: 'application/octet-stream',
      lastModified: 1700000000000
    });
  }

  async function getFileSha256(file) {
    if (!window.crypto || !window.crypto.subtle) {
      throw new Error('В браузере недоступен расчёт SHA-256.');
    }
    const digest = await crypto.subtle.digest('SHA-256', await file.arrayBuffer());
    return Array.from(new Uint8Array(digest))
      .map(value => value.toString(16).padStart(2, '0'))
      .join('');
  }

  async function fileToBase64(file) {
    const bytes = new Uint8Array(await file.arrayBuffer());
    const chunkSize = 0x8000;
    let binary = '';
    for (let offset = 0; offset < bytes.length; offset += chunkSize) {
      binary += String.fromCharCode(...bytes.subarray(offset, offset + chunkSize));
    }
    return btoa(binary);
  }

  function appendFileTestLine(text) {
    fileTestResults.textContent += (fileTestResults.textContent ? '\n' : '') + text;
  }

  function validateFileEcho(result, file, expectedSha256) {
    return Boolean(
      result &&
      result.ok === true &&
      result.fileName === file.name &&
      result.size === file.size &&
      result.sha256 === expectedSha256
    );
  }

  async function runFileTransferTests(baseUrl) {
    const sizes = [16 * 1024, 250 * 1024, 1024 * 1024];
    let passed = 0;
    let failed = 0;

    await openBridge(baseUrl);
    fileTestResults.textContent = 'Создаю тестовые файлы…';

    try {
      for (const size of sizes) {
        const file = createSyntheticFile(size);
        const sha256 = await getFileSha256(file);
        const label = file.name.replace('dbv5-transport-test-', '').replace('.bin', '');

        appendFileTestLine('\n' + label + ' — ' + file.size.toLocaleString('ru-RU') + ' байт');

        try {
          const result = await callBridge('inspectForm', { file }, 90000);
          if (!validateFileEcho(result, file, sha256)) {
            throw new Error('Размер, имя или SHA-256 не совпали с исходным файлом.');
          }
          appendFileTestLine('  File → iframe → HTML form → Blob: OK; SHA-256 совпал.');
          passed++;
        } catch (error) {
          appendFileTestLine('  File → iframe → HTML form → Blob: ОШИБКА — ' +
            (error && error.message ? error.message : String(error)));
          failed++;
        }

        try {
          const base64 = await fileToBase64(file);
          const result = await callBridge('inspectBase64', {
            fileName: file.name,
            mimeType: file.type,
            size: file.size,
            sha256,
            base64
          }, 90000);
          if (!validateFileEcho(result, file, sha256)) {
            throw new Error('Размер, имя или SHA-256 не совпали с исходным файлом.');
          }
          appendFileTestLine('  File → Base64 → Blob: OK; SHA-256 совпал.');
          passed++;
        } catch (error) {
          appendFileTestLine('  File → Base64 → Blob: ОШИБКА — ' +
            (error && error.message ? error.message : String(error)));
          failed++;
        }
      }
    } finally {
      closeBridge();
    }

    appendFileTestLine('\nИТОГО: успешно ' + passed + ' из 6; ошибок ' + failed + '.');
    return { passed, failed };
  }


  fileTestButton.addEventListener('click', async () => {
    if (testButton.disabled || fileTestButton.disabled) return;

    let baseUrl;
    try {
      baseUrl = normalizeAppsScriptUrl(appScriptInput.value);
      safeWrite(STORAGE.scriptUrl, baseUrl);
    } catch (error) {
      fileTestResults.textContent = error.message || String(error);
      return;
    }

    testButton.disabled = true;
    fileTestButton.disabled = true;
    driveTestButton.disabled = true;
    fileTestButton.textContent = 'Проверяю файлы…';
    fileTestResults.textContent = 'Подключаюсь к Apps Script…';

    try {
      await runFileTransferTests(baseUrl);
    } catch (error) {
      appendFileTestLine('\nОбщая ошибка проверки: ' +
        (error && error.message ? error.message : String(error)));
    } finally {
      testButton.disabled = false;
      fileTestButton.disabled = false;
      driveTestButton.disabled = false;
      fileTestButton.textContent = 'Проверить передачу файлов';
    }
  });



  const DRIVE_TEST_REQUEST_IDS = {
    '16kb': 'dbv5-drive-test-v1-16kb',
    '250kb': 'dbv5-drive-test-v1-250kb',
    '1mb': 'dbv5-drive-test-v1-1mb'
  };

  function getDriveTestLabel(file) {
    return file.name.replace('dbv5-transport-test-', '').replace('.bin', '');
  }

  function assertDriveStatus(status, file, expectedSha256, requestId) {
    if (!status || status.ok !== true || status.requestId !== requestId) {
      throw new Error('Статус файла имеет неожиданный формат.');
    }

    if (status.status === 'not_found' && status.fileCount === 0) return false;

    if (status.status !== 'complete' ||
        status.fileName !== file.name ||
        status.size !== file.size ||
        status.sha256 !== expectedSha256 ||
        status.readBackSha256 !== expectedSha256 ||
        status.fileCount !== 1 ||
        !status.fileId) {
      throw new Error('Состояние файла в Google Drive не прошло проверку размера, количества или SHA-256.');
    }
    return true;
  }

  function assertDriveSaveResult(result, file, expectedSha256, requestId) {
    if (!result ||
        result.ok !== true ||
        result.requestId !== requestId ||
        result.fileName !== file.name ||
        result.size !== file.size ||
        result.sha256 !== expectedSha256 ||
        result.readBackSha256 !== expectedSha256 ||
        result.fileCount !== 1 ||
        !result.fileId ||
        !result.fileUrl) {
      throw new Error('Ответ сохранения не подтвердил точное содержимое файла в Google Drive.');
    }
  }

  async function runDriveSaveTests(baseUrl) {
    const sizes = [16 * 1024, 250 * 1024, 1024 * 1024];
    let passed = 0;
    let failed = 0;

    await openBridge(baseUrl);
    driveTestResults.textContent = 'Подготавливаю отдельную папку Google Drive…';

    try {
      const prepared = await callBridge('prepareDriveTest', {}, 45000);
      if (!prepared || prepared.ok !== true || !prepared.folderUrl) {
        throw new Error('Apps Script не подтвердил подготовку тестовой папки Google Drive.');
      }

      appendDriveTestLine('Папка: ' + prepared.folderName);
      appendDriveTestLine('Адрес: ' + prepared.folderUrl);
      appendDriveTestLine('Сохраняются только три фиксированных синтетических файла.');

      for (const size of sizes) {
        const file = createSyntheticFile(size);
        const sha256 = await getFileSha256(file);
        const label = getDriveTestLabel(file);
        const requestId = DRIVE_TEST_REQUEST_IDS[label];

        appendDriveTestLine('\n' + label + ' — ' + file.size.toLocaleString('ru-RU') + ' байт');

        try {
          const before = await callBridge('driveStatus', {
            fileName: file.name,
            requestId
          }, 45000);
          const alreadyExists = assertDriveStatus(before, file, sha256, requestId);

          appendDriveTestLine(
            alreadyExists
              ? '  До отправки: файл уже существует; содержимое проверено.'
              : '  До отправки: файл отсутствует.'
          );

          const saved = await callBridge('saveDriveForm', {
            file,
            requestId
          }, 90000);
          assertDriveSaveResult(saved, file, sha256, requestId);

          if (alreadyExists && (saved.created !== false || saved.duplicate !== true)) {
            throw new Error('Повторная загрузка существующего файла не распознана как дубликат.');
          }
          if (!alreadyExists && (saved.created !== true || saved.duplicate !== false)) {
            throw new Error('Первое сохранение не вернуло признак создания нового файла.');
          }

          appendDriveTestLine(
            saved.created
              ? '  Сохранение: создан новый файл.'
              : '  Сохранение: найден ранее сохранённый файл, повторной записи нет.'
          );

          const after = await callBridge('driveStatus', {
            fileName: file.name,
            requestId
          }, 45000);
          assertDriveStatus(after, file, sha256, requestId);
          if (after.fileId !== saved.fileId) {
            throw new Error('Статус после загрузки вернул другой файл.');
          }
          appendDriveTestLine('  Чтение из Drive: OK; размер и SHA-256 совпали.');

          const repeated = await callBridge('saveDriveForm', {
            file,
            requestId
          }, 90000);
          assertDriveSaveResult(repeated, file, sha256, requestId);
          if (repeated.created !== false ||
              repeated.duplicate !== true ||
              repeated.fileId !== saved.fileId) {
            throw new Error('Повтор того же uploadRequestId создал новый файл или вернул другой файл.');
          }

          const finalStatus = await callBridge('driveStatus', {
            fileName: file.name,
            requestId
          }, 45000);
          assertDriveStatus(finalStatus, file, sha256, requestId);
          if (finalStatus.fileId !== saved.fileId) {
            throw new Error('После повтора статус указывает на другой файл.');
          }

          appendDriveTestLine('  Повтор запроса: OK; тот же fileId, файлов с этим ключом — 1.');
          passed++;
        } catch (error) {
          appendDriveTestLine('  ОШИБКА — ' +
            (error && error.message ? error.message : String(error)));
          failed++;
        }
      }
    } finally {
      closeBridge();
    }

    appendDriveTestLine('\nИТОГО: успешно ' + passed + ' из 3; ошибок ' + failed + '.');
    return { passed, failed };
  }

  function appendDriveTestLine(text) {
    driveTestResults.textContent += (driveTestResults.textContent ? '\n' : '') + text;
  }

  driveTestButton.addEventListener('click', async () => {
    if (testButton.disabled || fileTestButton.disabled || driveTestButton.disabled) return;

    let baseUrl;
    try {
      baseUrl = normalizeAppsScriptUrl(appScriptInput.value);
      safeWrite(STORAGE.scriptUrl, baseUrl);
    } catch (error) {
      driveTestResults.textContent = error.message || String(error);
      return;
    }

    testButton.disabled = true;
    fileTestButton.disabled = true;
    driveTestButton.disabled = true;
    driveTestButton.textContent = 'Проверяю сохранение…';
    driveTestResults.textContent = 'Подключаюсь к Apps Script…';

    try {
      await runDriveSaveTests(baseUrl);
    } catch (error) {
      appendDriveTestLine('\nОбщая ошибка проверки: ' +
        (error && error.message ? error.message : String(error)));
    } finally {
      testButton.disabled = false;
      fileTestButton.disabled = false;
      driveTestButton.disabled = false;
      driveTestButton.textContent = 'Проверить сохранение в Google Drive';
    }
  });


  async function registerLocalShell() {
    if (!('serviceWorker' in navigator)) {
      cacheStatus.textContent = 'Этот браузер не поддерживает Service Worker.';
      return;
    }

    try {
      const hadController = Boolean(navigator.serviceWorker.controller);
      await navigator.serviceWorker.register('./sw.js', { scope: './' });
      await navigator.serviceWorker.ready;

      cacheStatus.textContent = hadController
        ? 'Страница уже открывается под управлением локального Service Worker.'
        : 'Service Worker установлен. Следующее открытие сможет использовать локальную копию.';
      cacheStatus.dataset.state = 'success';
    } catch (error) {
      cacheStatus.textContent = 'Не удалось установить Service Worker: ' + (error.message || String(error));
      cacheStatus.dataset.state = 'error';
    }
  }

  registerLocalShell();
})();
