(() => {
  'use strict';

  const STORAGE = {
    appScriptUrl: 'dbv5LocalShellExperimentScriptUrlV1',
    savedLogin: 'savedLogin',
    savedDate: 'savedDate',
    savedSnils: 'savedSnils'
  };
  const dom = {
    login: document.getElementById('login'),
    password: document.getElementById('password'),
    snils: document.getElementById('snils'),
    panel: document.getElementById('staticShellConnection'),
    message: document.getElementById('staticShellConnectionMessage'),
    appScriptUrl: document.getElementById('staticShellAppScriptUrl'),
    retry: document.getElementById('staticShellRetry')
  };

  function safeRead(key) {
    try { return localStorage.getItem(key) || ''; } catch (_) { return ''; }
  }

  function safeWrite(key, value) {
    try { localStorage.setItem(key, value); } catch (_) { /* Локальное хранилище может быть недоступно. */ }
  }

  function restoreAndPersistEarlyInputs() {
    const values = [
      [dom.login, STORAGE.savedLogin],
      [dom.password, STORAGE.savedDate],
      [dom.snils, STORAGE.savedSnils]
    ];

    for (const [input, key] of values) {
      if (!input) continue;
      if (!input.value) input.value = safeRead(key);
      input.addEventListener('input', () => safeWrite(key, input.value));
    }
  }

  function normalizeAppsScriptUrl(value) {
    let url;
    try {
      url = new URL(String(value || '').trim());
    } catch (_) {
      throw new Error('Введите полный URL веб-приложения Apps Script.');
    }

    if (url.protocol !== 'https:' ||
        url.hostname !== 'script.google.com' ||
        !/^\/macros\/s\/[^/]+\/exec\/?$/.test(url.pathname)) {
      throw new Error('Ожидается HTTPS-ссылка вида https://script.google.com/macros/s/…/exec');
    }

    return url.origin + url.pathname.replace(/\/$/, '');
  }

  function showConnectionPanel(message) {
    dom.message.textContent = message;
    dom.panel.hidden = false;
  }

  function requestPublicConfig(baseUrl) {
    return new Promise((resolve, reject) => {
      const callbackName = '__DBV5_PUBLIC_CONFIG_' +
        Date.now().toString(36) + '_' +
        Math.random().toString(36).slice(2, 10);
      const endpoint = new URL(baseUrl);
      const script = document.createElement('script');
      let finished = false;
      let timer = 0;

      function finish(error, result) {
        if (finished) return;
        finished = true;
        window.clearTimeout(timer);
        script.remove();
        try { delete window[callbackName]; }
        catch (_) { window[callbackName] = undefined; }
        if (error) reject(error);
        else resolve(result);
      }

      window[callbackName] = result => finish(null, result);
      endpoint.searchParams.set('view', 'publicConfig');
      endpoint.searchParams.set('callback', 'window.' + callbackName);

      script.async = true;
      script.src = endpoint.toString();
      script.onerror = () => finish(new Error('Не удалось загрузить ответ Apps Script.'));
      script.onload = () => {
        if (!finished) finish(new Error('Сервер не вернул публичную конфигурацию.'));
      };

      timer = window.setTimeout(
        () => finish(new Error('Истекло время ожидания публичной конфигурации.')),
        15000
      );
      document.head.appendChild(script);
    });
  }

  function applyPublicConfig(response) {
    if (!response || response.ok !== true || !response.config ||
        response.config.version !== 1 || !response.config.app || !response.config.client) {
      throw new Error(response && response.error
        ? response.error
        : 'Получен ответ с неподдерживаемым форматом настроек.');
    }

    const app = response.config.app;
    const client = response.config.client;
    window.APP_PUBLIC_CONFIG = app;
    window.CLIENT_CONFIG = client;

    document.title = app.title || 'ДБВv5';

    const themeMeta = document.getElementById('appThemeColor');
    if (themeMeta && app.themeColor) themeMeta.content = app.themeColor;

    const iconBindings = [
      ['appIcon32', app.iconUrls && app.iconUrls.icon32],
      ['appIcon72', app.iconUrls && app.iconUrls.icon72],
      ['appIcon192', app.iconUrls && app.iconUrls.icon192],
      ['appIcon512', app.iconUrls && app.iconUrls.icon512],
      ['appAppleIcon180', app.iconUrls && app.iconUrls.icon192],
      ['appAppleIcon512', app.iconUrls && app.iconUrls.icon512]
    ];
    for (const [id, url] of iconBindings) {
      const link = document.getElementById(id);
      if (link && url) link.href = url;
    }

    for (const element of document.querySelectorAll('[data-app-section]')) {
      const key = element.dataset.appSection;
      const label = app.sectionNames && app.sectionNames[key];
      if (label) element.textContent = label;
    }

    const attendanceFrame = document.getElementById('attendanceTableIframe');
    if (attendanceFrame) {
      attendanceFrame.title = client.ui.attendanceIframeTitle || 'Таблица посещаемости';
      attendanceFrame.src = client.urls.attendanceTable || 'about:blank';
    }

    const visibleCount = document.getElementById('trainingVisibleCountInput');
    if (visibleCount && Number.isFinite(Number(client.ui.initialTrainingVisibleCount))) {
      visibleCount.value = String(client.ui.initialTrainingVisibleCount);
    }

    const root = document.documentElement;
    const responsive = client.responsive;
    if (responsive) {
      root.style.setProperty('--page-max-width', String(responsive.pageMaxWidth) + 'px');
      const hoverMedia = window.matchMedia && window.matchMedia('(hover: hover)');
      root.classList.toggle('supports-hover', Boolean(hoverMedia && hoverMedia.matches));

      const updateInterfaceScale = () => {
        const viewportWidth = root.clientWidth || window.innerWidth;
        const compactRange = responsive.compactModeWidth - responsive.compactMinViewportWidth;
        const compactProgress = Math.max(0, Math.min(1,
          (responsive.compactModeWidth - viewportWidth) / compactRange
        ));
        const scale = 1 - (1 - responsive.minimumInterfaceScale) * compactProgress;
        root.style.setProperty('--base-font-size', String(scale) + 'rem');
      };

      updateInterfaceScale();
      window.addEventListener('resize', updateInterfaceScale, { passive: true });
      if (hoverMedia && hoverMedia.addEventListener) {
        hoverMedia.addEventListener('change', event => {
          root.classList.toggle('supports-hover', event.matches);
        });
      }
    }
  }

  let bridgeClientPromise = null;
  let applicationScriptPromise = null;
  let applicationScriptLoaded = false;
  let connectionAttemptInProgress = false;

  function loadBridgeClient() {
    if (window.DBV5Bridge) return Promise.resolve();
    if (bridgeClientPromise) return bridgeClientPromise;

    bridgeClientPromise = new Promise((resolve, reject) => {
      const script = document.createElement('script');
      script.src = './bridge-client.js';
      script.async = true;
      script.onload = () => {
        if (window.DBV5Bridge) resolve();
        else reject(new Error('Клиентский адаптер iframe bridge не инициализировался.'));
      };
      script.onerror = () => {
        bridgeClientPromise = null;
        reject(new Error('Не удалось загрузить клиентский адаптер iframe bridge.'));
      };
      document.body.appendChild(script);
    });

    return bridgeClientPromise;
  }

  function loadApplicationScript() {
    if (applicationScriptLoaded) return Promise.resolve();
    if (applicationScriptPromise) return applicationScriptPromise;

    applicationScriptPromise = new Promise((resolve, reject) => {
      const script = document.createElement('script');
      script.src = './app.js';
      script.async = true;
      script.onload = () => {
        applicationScriptLoaded = true;
        resolve();
      };
      script.onerror = () => {
        applicationScriptPromise = null;
        script.remove();
        reject(new Error('Настройки и серверный мост подключены, но клиентский код не удалось загрузить.'));
      };
      document.body.appendChild(script);
    });

    return applicationScriptPromise;
  }

  async function connectToAppsScript(value) {
    if (connectionAttemptInProgress) return;
    connectionAttemptInProgress = true;
    dom.retry.disabled = true;

    let baseUrl;
    let configLoaded = false;

    try {
      baseUrl = normalizeAppsScriptUrl(value);
      safeWrite(STORAGE.appScriptUrl, baseUrl);
      dom.appScriptUrl.value = baseUrl;
      showConnectionPanel('Получаю публичные настройки. Поля ввода уже доступны.');

      const response = await requestPublicConfig(baseUrl);
      applyPublicConfig(response);
      configLoaded = true;

      showConnectionPanel('Настройки получены. Устанавливаю постоянное соединение с Apps Script…');
      await loadBridgeClient();
      await window.DBV5Bridge.connect(baseUrl);
      await loadApplicationScript();

      dom.panel.hidden = true;
    } catch (error) {
      const message = error && error.message ? error.message : String(error);
      if (configLoaded) {
        showConnectionPanel(
          'Публичные настройки получены, но серверный мост не подключён: ' + message +
          ' Проверьте обновлённую версию тестового Apps Script и повторите подключение.'
        );
      } else {
        showConnectionPanel(
          message + ' Ввод в форме сохранён; можно исправить адрес и повторить подключение.'
        );
      }
    } finally {
      connectionAttemptInProgress = false;
      dom.retry.disabled = false;
    }
  }

  restoreAndPersistEarlyInputs();

  const savedScriptUrl = safeRead(STORAGE.appScriptUrl);
  if (savedScriptUrl) dom.appScriptUrl.value = savedScriptUrl;

  dom.retry.addEventListener('click', () => {
    connectToAppsScript(dom.appScriptUrl.value);
  });

  if (savedScriptUrl) {
    connectToAppsScript(savedScriptUrl);
  } else {
    showConnectionPanel('Не найден адрес тестового Apps Script. Введите его ниже, чтобы загрузить публичные настройки.');
  }

  if ('serviceWorker' in navigator && location.protocol === 'https:') {
    navigator.serviceWorker.register('./sw.js').catch(() => undefined);
  }
})();
