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

  function callBridge(method, payload) {
    if (!bridgeSession) {
      return Promise.reject(new Error('Нет активного соединения с Apps Script.'));
    }

    const requestId = 'req-' + Date.now().toString(36) + '-' + (++requestCounter);
    const session = bridgeSession;

    return new Promise((resolve, reject) => {
      const timer = window.setTimeout(() => {
        pendingRequests.delete(requestId);
        reject(new Error('Истекло время ожидания ответа на запрос ' + requestId + '.'));
      }, BRIDGE_TIMEOUT_MS);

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

    const durations = parallelResponses
      .map(result => result.executionMs)
      .sort((left, right) => left - right);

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
      testButton.textContent = 'Проверить передачу данных';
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
