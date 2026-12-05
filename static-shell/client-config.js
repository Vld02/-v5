/*
 * Публичная конфигурация интерфейса ДБВv5.
 * Это безопасный офлайн-снимок настроек, которые сервер также отдаёт через buildPublicClientConfig_().
 * Персональные данные, закрытые идентификаторы таблиц/папок и секреты здесь не хранятся.
 * При изменении публичной клиентской конфигурации в Config.gs / ConfigTraining.gs /
 * ConfigDocuments.gs / TechnicalConfig.gs обновляйте этот снимок.
 */
window.DBV5_STATIC_CONFIG = {
  version: 1,
  app: {
    title: 'ДБВv5',
    themeColor: '#179bcf',
    iconUrls: {
      icon32: 'https://raw.githubusercontent.com/Vld02/-v5/refs/heads/main/32.png',
      icon72: 'https://raw.githubusercontent.com/Vld02/-v5/refs/heads/main/72.png',
      icon192: 'https://raw.githubusercontent.com/Vld02/-v5/refs/heads/main/192.png',
      icon512: 'https://raw.githubusercontent.com/Vld02/-v5/refs/heads/main/512.png'
    },
    sectionNames: {
      docs: 'ДБВv5 Документы',
      attendance: 'ДБВv5 Посещаемость',
      gear: 'ДБВv5 Снаряжение'
    }
  },
  client: {
    storageKeys: {
      savedLogin: 'savedLogin',
      savedDate: 'savedDate',
      savedSnils: 'savedSnils',
      documentAthletes: 'documentAthletesV1',
      isLoggedIn: 'isLoggedIn',
      activeTab: 'activeTab',
      attendanceRows: 'attendanceRowsDraftV1',
      attendanceDraftDeleteAfter: 'attendanceDraftDeleteAfterAtV1',
      lastSilentSync: 'lastSilentSyncAt',
      trainingHistory: 'trainingHistoryItemsV1',
      documentEditDrafts: 'documentEditDraftsV1',
      trainingFillAccess: 'trainingFillAccessV1'
    },
    storageRetention: {
      documentAthleteDirectoryMonths: 1
    },
    timings: {
      toastAutoHideMs: 3500,
      authLoadingAnimationMs: 450,
      suggestionBlurDelayMs: 120,
      fieldHelpImageResetDelayMs: 2000,
      attendanceDraftTtlMs: 1800000,
      silentSyncIntervalMs: 900000,
      nameMatchDebounceMs: 400,
      attendanceNoticeMs: 1800,
      trainingSyncSuccessMs: 950,
      attachmentObjectUrlLifetimeMs: 60000,
      documentDraftSaveDebounceMs: 400
    },
    urls: {
      ipLookup: 'https://api.ipify.org?format=json',
      attendanceTable: 'https://docs.google.com/spreadsheets/d/e/2PACX-1vQAnNOAevcu7f79FGp8ol6XHXki2BUa_zXnujvbk-g3EzvQBXkVqFuK-SKMTfDHhMlRikuu220nf77D/pubhtml?gid=866330013&single=true&widget=true&headers=false',
      attendanceForm: 'https://docs.google.com/forms/d/e/1FAIpQLSdGwQQhPaY3wXjT90TX2daQx7U-mjnfkoL_7VZ9nJ8NUqbKtw/viewform?entry.286976530',
      trainingSheet: 'https://docs.google.com/spreadsheets/d/1K1TtjIL2retzFoXBlQaePKbeKIEkMZZedZX-Ans4VjY/edit?usp=sharing'
    },
    authFields: {
      login: 'Фамилия Имя Отчество (С)',
      password: 'Дата рождения (С)',
      snils: 'СНИЛС: номер (С)'
    },
    ui: {
      initialTrainingVisibleCount: 5,
      attendanceIframeTitle: 'Таблица посещаемости'
    },
    noGroupLabel: 'Без группы',
    validation: {
      enrollmentYearMin: 1950,
      enrollmentYearOffset: 1
    },
    responsive: {
      pageMaxWidth: 1088,
      compactModeWidth: 1080,
      compactMinViewportWidth: 1020,
      minimumInterfaceScale: 1
    },
    documentSections: {
      groups: {
        '(С)': { id: 'athlete', title: 'Спортсмен' },
        '(П)': { id: 'father', title: 'Отец' },
        '(М)': { id: 'mother', title: 'Мать' },
        '(Д)': { id: 'otherGuardian', title: 'Другой законный представитель' }
      }
    }
  }
};
