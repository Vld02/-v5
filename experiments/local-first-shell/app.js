(() => {
  'use strict';

  const STORAGE = {
    fio: 'dbv5LocalShellExperimentFioV1',
    scriptUrl: 'dbv5LocalShellExperimentScriptUrlV1'
  };
  const CHANNEL = 'DBV5_LOCAL_SHELL_BRIDGE';

  const fioInput = document.getElementById('fio');
  const appScriptInput = document.getElementById('app-script-url');
  const testButton = document.getElementById('test-connection');
  const cacheStatus = document.getElementById('cache-status');
  const jsonpResult = document.getElementById('jsonp-result');
  const bridgeResult = document.getElementById('bridge-result');
  const bridgeFrame = document.getElementById('apps-script-bridge');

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

  function isGoogleAppsScriptOrigin(origin) {
    try {
      const host = new URL(origin).hostname;
      return host === 'script.google.com' || host.endsWith('.googleusercontent.com');
    } catch (_) {
      return false;
    }
  }

  function testIframeBridge(baseUrl) {
    return new Promise((resolve, reject) => {
      const requestId = 'ping-' + Date.now().toString(36);
      let bridgeOrigin = '';
      let bridgeWindow = null;
      let finished = false;
      let timer = 0;

      function cleanup() {
        clearTimeout(timer);
        window.removeEventListener('message', onMessage);
        bridgeFrame.removeAttribute('src');
        bridgeWindow = null;
        bridgeOrigin = '';
      }

      function finish(error, result) {
        if (finished) return;
        finished = true;
        cleanup();
        if (error) reject(error);
        else resolve(result);
      }

      function onMessage(event) {
        const message = event.data;
        if (!message || message.channel !== CHANNEL) return;

        // Сообщение ready может прийти не от внешнего iframe, а от вложенного
        // sandbox-окна, в котором Google исполняет HTML Service.
        if (message.type === 'ready') {
          if (!isGoogleAppsScriptOrigin(event.origin) || !event.source) return;

          bridgeOrigin = event.origin;
          bridgeWindow = event.source;
          bridgeWindow.postMessage({
            channel: CHANNEL,
            type: 'ping',
            requestId: requestId
          }, bridgeOrigin);
          return;
        }

        if (!bridgeWindow || event.source !== bridgeWindow) return;
        if (event.origin !== bridgeOrigin || message.requestId !== requestId) return;

        if (message.type === 'result') {
          finish(null, message.result);
        } else if (message.type === 'error') {
          finish(new Error(message.error || 'Apps Script вернул ошибку.'));
        }
      }

      window.addEventListener('message', onMessage);
      timer = window.setTimeout(
        () => finish(new Error('Вложенная страница Apps Script не отправила ответ за 15 секунд.')),
        15000
      );

      const endpoint = new URL(baseUrl);
      endpoint.searchParams.set('view', 'localShellBridge');
      bridgeFrame.src = endpoint.toString();
    });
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
    setResult(jsonpResult, 'Проверка…', 'pending');
    setResult(bridgeResult, 'Проверка…', 'pending');

    const tests = [
      ['JSONP', jsonpResult, testJsonp],
      ['Iframe + postMessage', bridgeResult, testIframeBridge]
    ];

    await Promise.all(tests.map(async ([name, element, test]) => {
      try {
        const result = await test(baseUrl);
        const detail = result && result.serverTime
          ? 'Сервер ответил: ' + result.serverTime
          : 'Получен ответ от Apps Script';
        setResult(element, detail, result && result.ok ? 'success' : 'warning');
      } catch (error) {
        setResult(element, error.message || String(error), 'error');
      }
    }));

    testButton.disabled = false;
    testButton.textContent = 'Проверить два способа связи';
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
