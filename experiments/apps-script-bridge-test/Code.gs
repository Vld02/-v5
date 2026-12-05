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

/** Возвращает только технический ответ сервера. */
function localShellBridgePing() {
  return {
    ok: true,
    message: 'Apps Script отвечает',
    serverTime: new Date().toISOString()
  };
}

/** Возвращает JSONP-ответ только для тестового ping. */
function createLocalShellJsonpOutput_(callback) {
  if (!/^window\\.__DBV5_LOCAL_SHELL_[A-Za-z0-9_]+$/.test(callback)) {
    return ContentService
      .createTextOutput('throw new Error("Invalid JSONP callback");')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }

  const payload = JSON.stringify(localShellBridgePing());
  return ContentService
    .createTextOutput(callback + '(' + payload + ');')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}
