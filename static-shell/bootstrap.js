(() => {
  'use strict';

  const APPS_SCRIPT_URL = 'https://script.google.com/macros/s/AKfycbyePbAF-70-BUer5OepEgclPHfAS2MCrpgt4o7o0pY8JsM86SYEzI23X0UzH_tTQ8w/exec';
  const PUBLIC_CONFIG_STORAGE_KEY = 'dbv5StaticShellPublicConfigV1';
  const STORAGE = {
    savedLogin: 'savedLogin',
    savedDate: 'savedDate',
    savedSnils: 'savedSnils'
  };

  const dom = {
    login: document.getElementById('login'),
    password: document.getElementById('password'),
    snils: document.getElementById('snils'),
    toastContainer: document.getElementById('toastContainer')
  };

  function safeRead(key) {
    try { return localStorage.getItem(key) || ''; } catch (_) { return ''; }
  }

  function safeWrite(key, value) {
    try { localStorage.setItem(key, value); } catch (_) { /* Локальное хранилище может быть недоступно. */ }
  }

  function isValidPublicConfig(config) {
    return Boolean(config &&
      config.version === 1 &&
      config.app && typeof config.app === 'object' &&
      config.client && typeof config.client === 'object' &&
      config.client.storageKeys &&
      config.client.timings &&
      config.client.urls &&
      config.client.documentSections);
  }

  function readStartupConfig() {
    const fallback = window.DBV5_STATIC_CONFIG;
    const cachedText = safeRead(PUBLIC_CONFIG_STORAGE_KEY);

    if (cachedText) {
      try {
        const cached = JSON.parse(cachedText);
        if (isValidPublicConfig(cached)) return cached;
      } catch (_) {}
    }

    if (isValidPublicConfig(fallback)) return fallback;
    throw new Error('Не найдена локальная конфигурация интерфейса ДБВv5.');
  }

  function applyPublicConfigToDocument(config) {
    const app = config.app;
    const client = config.client;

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

  function requestPublicConfig(baseUrl) {
    return new Promise((resolve, reject) => {
      const callbackName = '__DBV5_PUBLIC_CONFIG_' +
        Date.now().toString(36) + '_' +
        Math.random().toString(36).slice(2, 10);
      let endpoint;

      try {
        endpoint = new URL(baseUrl);
      } catch (error) {
        reject(error);
        return;
      }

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
      script.onerror = () => finish(new Error('Не удалось загрузить публичную конфигурацию Apps Script.'));
      script.onload = () => {
        if (!finished) finish(new Error('Сервер не вернул публичную конфигурацию.'));
      };

      timer = window.setTimeout(
        () => finish(new Error('Истекло время ожидания публичной конфигурации.')),
        12000
      );
      document.head.appendChild(script);
    });
  }

  async function refreshPublicConfigCache() {
    try {
      const response = await requestPublicConfig(APPS_SCRIPT_URL);
      if (!response || response.ok !== true || !isValidPublicConfig(response.config)) return;
      safeWrite(PUBLIC_CONFIG_STORAGE_KEY, JSON.stringify(response.config));
    } catch (_) {
      // При отсутствии сети продолжает использоваться локальный снимок конфигурации.
    }
  }

  function loadScript(src, errorMessage) {
    return new Promise((resolve, reject) => {
      const script = document.createElement('script');
      script.src = src;
      script.async = true;
      script.onload = () => resolve();
      script.onerror = () => {
        script.remove();
        reject(new Error(errorMessage));
      };
      document.body.appendChild(script);
    });
  }

  function loadBridgeClient() {
    if (window.DBV5Bridge) return Promise.resolve();
    return loadScript('./bridge-client.js', 'Не удалось загрузить клиентский адаптер серверного моста.');
  }

  function loadApplicationScript() {
    return loadScript('./app.js', 'Не удалось загрузить клиентский код приложения.');
  }

  function installUnavailableGoogleScriptRun() {
    window.google = window.google || {};
    window.google.script = window.google.script || {};

    const createRunner = handlers => new Proxy(Object.create(null), {
      get(_target, property) {
        if (property === 'withSuccessHandler') {
          return callback => createRunner({ ...handlers, successHandler: callback });
        }
        if (property === 'withFailureHandler') {
          return callback => createRunner({ ...handlers, failureHandler: callback });
        }
        if (property === 'withUserObject') {
          return userObject => createRunner({ ...handlers, userObject });
        }
        if (property === 'then' || property === 'catch' || property === 'finally') return undefined;
        if (typeof property !== 'string') return undefined;

        return () => window.setTimeout(() => {
          if (typeof handlers.failureHandler === 'function') {
            handlers.failureHandler(
              new Error('Серверный мост недоступен. Локальный интерфейс продолжает работать.'),
              handlers.userObject
            );
          }
        }, 0);
      }
    });

    try {
      Object.defineProperty(window.google.script, 'run', {
        configurable: true,
        enumerable: true,
        get: () => createRunner({})
      });
    } catch (_) {}
  }

  function showConnectionError(message) {
    if (!dom.toastContainer) return;
    if (document.getElementById('staticShellConnectionError')) return;

    const toast = document.createElement('div');
    toast.id = 'staticShellConnectionError';
    toast.className = 'toast error';
    toast.setAttribute('role', 'alert');
    toast.textContent = 'Нет связи с Google Apps Script. Локальные элементы интерфейса доступны, но операции с данными требуют подключения. ' +
      (message ? String(message) + ' ' : '') +
      'Обновите страницу, чтобы повторить подключение.';
    dom.toastContainer.appendChild(toast);
  }

  function removeConnectionError() {
    const toast = document.getElementById('staticShellConnectionError');
    if (toast) toast.remove();
  }

  function registerServiceWorker() {
    if ('serviceWorker' in navigator && location.protocol === 'https:') {
      navigator.serviceWorker.register('./sw.js').catch(() => undefined);
    }
  }

  async function initialize() {
    restoreAndPersistEarlyInputs();

    let initialConfig;
    try {
      initialConfig = readStartupConfig();
      applyPublicConfigToDocument(initialConfig);
    } catch (error) {
      showConnectionError(error.message);
      return;
    }

    // Обновление публичного снимка не блокирует интерфейс и не требуется для офлайн-запуска.
    refreshPublicConfigCache();

    let connectionPromise = null;
    try {
      await loadBridgeClient();
      connectionPromise = window.DBV5Bridge.connect(APPS_SCRIPT_URL);
      connectionPromise.then(() => {
        removeConnectionError();
        window.dispatchEvent(new CustomEvent('dbv5:bridge-connected'));
      }).catch(error => {
        showConnectionError(error && error.message ? error.message : String(error));
      });
    } catch (error) {
      installUnavailableGoogleScriptRun();
      showConnectionError(error && error.message ? error.message : String(error));
    }

    try {
      // Важно: app.js запускается независимо от результата подключения к Google.
      // Все локальные обработчики регистрируются сразу; обращения к серверу
      // ставятся в очередь bridge, пока выполняется handshake.
      await loadApplicationScript();
    } catch (error) {
      showConnectionError(error && error.message ? error.message : String(error));
    }

    registerServiceWorker();
    if (connectionPromise) await connectionPromise.catch(() => undefined);
  }

  initialize();
})();
