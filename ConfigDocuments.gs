/*************************************************
 * ДОКУМЕНТЫ
 *************************************************/
const DOCUMENTS_CONFIG = Object.freeze({
  // Ссылка на корневую папку для прикрепляемых файлов:
  attachmentsFolderUrl: 'https://drive.google.com/drive/folders/1AyjWNspWbBVswPdrSy0M-JEbvZBzsjq1',
  // Название столбца, куда записывать дату обновления информации о школе:
  schoolInfoUpdatedHeader: 'Дата обн. инф. о школе (С)',
  // Название папки пользователя:
  userFolder: Object.freeze({
    template: '{Фамилия Имя Отчество (С)} - {Дата рождения (С)} - {Год набора (С)}'
  }),
  // Настройки отдельных файлов:
  files: Object.freeze({
    'Свидетельство: скан (С)': Object.freeze({ template: 'Свидетельство - {Фамилия Имя Отчество (С)}' }),
    'Паспорт: скан (С)': Object.freeze({ template: 'Паспорт (С) - {Фамилия Имя Отчество (С)}' }),
    'СНИЛС: Скан (С)': Object.freeze({ template: 'СНИЛС - {Фамилия Имя Отчество (С)}' }),
    'Полис: Скан (С)': Object.freeze({ template: 'Полис - {Фамилия Имя Отчество (С)}' }),
    'Страховка: Скан (С)': Object.freeze({ template: 'Страховка - до{Страховка: Действительна до (С)}' }),
    'Мед допуск: Скан (С)': Object.freeze({ template: 'Мед допуск - до {Мед допуск до (С)} - {Фамилия Имя Отчество (С)}' }),
    'РУСАДА: Скан (С)': Object.freeze({ template: 'РУСАДА - {Фамилия Имя Отчество (С)}' }),
    'Паспорт: Скан (П)': Object.freeze({ template: 'Паспорт (П) - {Фамилия Имя Отчество (П)}' }),
    'Паспорт: Скан (М)': Object.freeze({ template: 'Паспорт (М) - {Фамилия Имя Отчество (М)}' }),
    'Паспорт: Скан (Д)': Object.freeze({ template: 'Паспорт (Д) - {Фамилия Имя Отчество (Д)}' }),
    'СнОПД (С)': Object.freeze({
      template: 'СнОПД - {Фамилия Имя Отчество (С)}',
      templateUrl: 'https://disk.yandex.ru/i/vJwmv6RohxZt3Q'
    }),
    'СнФиВ (С)': Object.freeze({
      template: 'СнФиВ - {Фамилия Имя Отчество (С)}',
      templateUrl: 'https://disk.yandex.ru/i/8Z3eDlC8YjFCIg'
    }),
    'ЛКО (С)': Object.freeze({
      template: 'ЛКО - {Фамилия Имя Отчество (С)}',
      templateUrl: 'https://disk.yandex.ru/i/OyMC_fyXzb8d6Q'
    }),
    'ЗнЗвСШ (С)': Object.freeze({
      template: 'ЗнЗвСШ - {Фамилия Имя Отчество (С)}',
      templateUrl: 'https://disk.yandex.ru/i/0H75ijwxwDvXbQ'
    }),
    'Фото (С)': Object.freeze({ template: 'Фото - {Фамилия Имя Отчество (С)}' })
    
  }),
  // Ссылки, показываемые рядом с названиями соответствующих полей.
  // Они не меняют значение ячейки и открываются в отдельной вкладке.
  fieldLinks: Object.freeze({
    'ИАС «Спорт» ID (С)': Object.freeze({
      url: 'https://sportregister.ru/authorizedperson/profile',
      label: 'Профиль ИАС «Спорт»'
    }),
    'ID номер МГФСО (С)': Object.freeze({
      url: 'https://sportregister.ru/authorizedperson/profile',
      label: 'Профиль ИАС «Спорт»'
    }),
    'Регистрация ИАС «Спорт» ID (С)': Object.freeze({
      url: 'https://sportregister.ru/',
      label: 'sportregister.ru'
    })
  }),
  // Публичные настройки документов:
  client: Object.freeze({
    timings: Object.freeze({
      // Время действия временной ссылки на открываемый файл, миллисекунд:
      attachmentObjectUrlLifetimeMs: 60 * 1000,

      // Задержка перед сохранением черновика редактирования документов в браузере:
      documentDraftSaveDebounceMs: 400
    }),
    documentSections: Object.freeze({
      // Метки в конце заголовков таблицы определяют группу поля.
      // title — название раздела, отображаемое пользователю.
      groups: Object.freeze({
        '(С)': Object.freeze({ id: 'athlete', title: 'Спортсмен' }),
        '(П)': Object.freeze({ id: 'father', title: 'Отец' }),
        '(М)': Object.freeze({ id: 'mother', title: 'Мать' }),
        '(Д)': Object.freeze({ id: 'otherGuardian', title: 'Другой законный представитель' })
      })
    })
  })
});

/* ============================================================
   НАБОР ПРАВИЛ РЕДАКТИРОВАНИЯ — СЕРВЕРНЫЙ ИСТОЧНИК ПРОВЕРКИ

   Серверная копия той же архитектуры, которую использует браузер
   для удобства ввода. В Apps Script HTML и Code.gs выполняются в
   разных контекстах, поэтому сервер обязан иметь собственный доступ
   к конфигурации и никогда не доверять объектам, изменённым в браузере.

   ВАЖНО: именно этот блок защищает запись в Google Таблицу. Перед
   setValue() updateResultCell() проверяет существование поля,
   editable, required и regex по EDIT_CONFIG.fields + EDIT_CONFIG.rules.
   ============================================================ */
const EDIT_CONFIG = Object.freeze({
  // КАТАЛОГ ВАРИАНТОВ rule:
  // TEXT — любой текст; SUGGEST_TEXT — любой текст с подсказками из suggestions.
  // FULL_NAME_RU — три русских слова: «Иванов Иван Иванович».
  // YEAR — 4 цифры в настроенном диапазоне года набора.
  // CLASS_COURSE — 0–11 либо римские I–VI; RU_UPPER_LETTER — одна А–Я/Ё.
  // PHONE_RU — строго «+7 999 123-45-67»; EMAIL — адрес с @ и доменом.
  // CERTIFICATE_RU — «IV-АБ № 123456»; DATE_RU — «ДД.ММ.ГГГГ» с реальной датой.
  // SNILS — 11 цифр, дефисы/пробелы допускаются; PASSPORT_RU — «12 34 567890».
  // PASSPORT_DIVISION_CODE — «123-456»; MED_POLICY_NUMBER — 16 цифр группами 4.
  // MGFSO_ID — ровно 7 цифр; FILE — загрузка файла, текст вручную не принимается.
  rules: Object.freeze({
    // TEXT: Любая последовательность символов, включая цифры и пробелы.
    TEXT: { title: 'Текст', placeholder: '', regex: '^.*$', special: '' },
    // SUGGEST_TEXT: Текст можно ввести вручную или выбрать подсказку; обязательно задайте suggestions у поля.
    SUGGEST_TEXT: { title: 'Текст из подсказок', placeholder: '', regex: '^.*$', special: 'suggest' },
    // FULL_NAME_RU: Ровно три слова с русской заглавной буквы: фамилия, имя и отчество.
    FULL_NAME_RU: { title: 'ФИО', placeholder: 'Иванов Иван Иванович', regex: '^\\s*[А-ЯЁ][а-яё]+\\s+[А-ЯЁ][а-яё]+\\s+[А-ЯЁ][а-яё]+\\s*$', special: 'fullname' },
    // YEAR: Ровно четыре цифры в настроенном диапазоне года набора.
    YEAR: { title: 'Год', placeholder: '2024', regex: '^\\d{4}$', special: 'year', min: 1950, maxOffset: 1 },
    // CLASS_COURSE: Арабское число 0–11 или римское обозначение I, II, III, IV, V, VI.
    CLASS_COURSE: { title: 'Класс / курс', placeholder: '7', regex: '^(?:[0-9]|1[01]|I|II|III|IV|V|VI)$', maxLength: 2, special: 'classCourse' },
    // RU_UPPER_LETTER: Одна заглавная русская буква, включая Ё.
    RU_UPPER_LETTER: { title: 'Русская заглавная буква', placeholder: 'А', regex: '^[А-ЯЁ]$', special: 'singleRuUpper' },
    // PHONE_RU: Только формат +7 999 123-45-67; пробелы и дефисы обязательны.
    PHONE_RU: { title: 'Номер телефона', placeholder: '+7 999 123-45-67', regex: '^\\+7\\s\\d{3}\\s\\d{3}-\\d{2}-\\d{2}$', special: 'phoneRu' },
    // EMAIL: Обычный e-mail с @ и доменной частью после точки.
    EMAIL: { title: 'Электронная почта', placeholder: 'name@example.ru', regex: '^[A-Za-z0-9.!#$%&\'*+/=?^_`{|}~-]+@[A-Za-z0-9-]+(?:\\.[A-Za-z0-9-]+)+$', special: 'email' },
    // CERTIFICATE_RU: Серия римскими цифрами, русские буквы, знак № и шесть цифр.
    CERTIFICATE_RU: { title: 'Свидетельство о рождении', placeholder: 'IV-АБ № 123456', regex: '^([VIX]{1,4}-[А-ЯЁ]{1,3}\\s*№\\s*\\d{6})$', special: 'certificate' },
    // DATE_RU: Формат ДД.ММ.ГГГГ; дополнительно проверяется существование даты.
    DATE_RU: { title: 'Дата', placeholder: 'ДД.ММ.ГГГГ', regex: '^\\d{2}\\.\\d{2}\\.\\d{4}$', special: 'date' },
    // SNILS: 11 цифр; допускаются дефисы или пробелы между группами.
    SNILS: { title: 'СНИЛС', placeholder: '000-000-000-00', regex: '^\\d{3}[-\\s]?\\d{3}[-\\s]?\\d{3}[-\\s]?\\d{2}$', special: 'snils' },
    // PASSPORT_RU: Две цифры, пробел, две цифры, пробел, шесть цифр.
    PASSPORT_RU: { title: 'Паспорт РФ', placeholder: '12 34 567890', regex: '^\\d{2}\\s\\d{2}\\s\\d{6}$', special: 'passportRu' },
    // PASSPORT_DIVISION_CODE: Три цифры, дефис, три цифры.
    PASSPORT_DIVISION_CODE: { title: 'Код подразделения', placeholder: '123-456', regex: '^\\d{3}-\\d{3}$', special: 'passportDivisionCode' },
    // MED_POLICY_NUMBER: 16 цифр, разделённые пробелами на четыре группы по четыре.
    MED_POLICY_NUMBER: { title: 'Номер медполиса', placeholder: '1234 5678 9012 3456', regex: '^\\d{4}\\s\\d{4}\\s\\d{4}\\s\\d{4}$', special: 'medPolicyNumber' },
    // MGFSO_ID: Семизначный ID спортсмена в ИАС «Спорт».
    MGFSO_ID: { title: 'ИАС «Спорт» ID', placeholder: '1234567', regex: '^\\d{7}
    // FILE: Кнопка прикрепления файла; ручной текст для ячейки запрещён.
    FILE: { title: 'Файл', placeholder: '', regex: '^$', special: 'file' }
  }),

  /* ============================================================
   СООТВЕТСТВИЕ ПОЛЕЙ И ПРАВИЛ — СЕРВЕРНАЯ КАРТА ДОСТУПА

   КАЖДАЯ строка ниже — разрешение на редактирование одного столбца.
   Ключ слева — ТОЧНЫЙ заголовок в первой строке листа «Результат».
   Если его нет в карте, запись в него запрещена — это безопасное значение
   по умолчанию. Чтобы добавить столбец, скопируйте любую строку, замените
   ключ и подберите rule из полного списка выше.

   ПАРАМЕТРЫ КАЖДОЙ СТРОКИ:
   - editable: true — пользователь может сохранить значение; false — поле
     показывается, но сервер запрещает его изменение.
   - rule: один из TEXT, SUGGEST_TEXT, FULL_NAME_RU, YEAR, CLASS_COURSE,
     RU_UPPER_LETTER, PHONE_RU, EMAIL, CERTIFICATE_RU, DATE_RU, SNILS,
     PASSPORT_RU, PASSPORT_DIVISION_CODE, MED_POLICY_NUMBER, MGFSO_ID, FILE.
     Полное объяснение каждого варианта находится непосредственно над картой.
   - required: true — пустое значение нельзя сохранить; false — очистка поля
     разрешена. required не отменяет проверку rule.
   - isIdentityField: true — изменение обновляет текущие данные входа
     пользователя; используйте только для ФИО спортсмена, даты рождения и СНИЛС.
   - description — подсказка пользователю; example — пример корректного ввода.
   - suggestions — только для SUGGEST_TEXT: sourceSheet — лист-источник,
     sourceHeader — его точный заголовок, startRow — первая строка данных
     (обычно 2, если первая строка содержит заголовки).
   - aliases — прежние заголовки таблицы, которые должны использовать ту же
     настройку поля во время переименования без потери совместимости.
   - displayTitle — название поля в интерфейсе, если оно отличается от заголовка
     столбца в таблице.
   - onSave: 'UPDATE_SCHOOL_DATE' — после сохранения школы выполняет
     встроенное действие обновления даты школы. Не указывайте другое значение:
     других действий в коде нет.

   Существующие строки намеренно содержат только допустимые варианты. Для
   запрета уже существующего поля смените editable: true на editable: false;
   для полного запрета удалите строку из карты.
   ============================================================ */
  fields: Object.freeze({
    'Фамилия Имя Отчество (С)': { editable: true, rule: 'FULL_NAME_RU', required: true, isIdentityField: true, description: 'Фамилия, имя и отчество занимающегося.' },
    'Дата рождения (С)': { editable: true, rule: 'DATE_RU', required: true, isIdentityField: true, description: 'Дата рождения занимающегося.' },
    'Год набора (С)': { editable: false, rule: 'YEAR', required: false, isIdentityField: false, description: 'Год набора зачисления секцию.' },
    'Школа (С)': { editable: true, rule: 'SUGGEST_TEXT', required: false, isIdentityField: false, onSave: 'UPDATE_SCHOOL_DATE', description: 'Если школы нет в списке, то укажите полное название школы.', suggestions: { sourceSheet: 'Списки данных', sourceHeader: 'Школы', startRow: 2 } },
    'Класс / курс (С)': { editable: true, rule: 'CLASS_COURSE', required: false, isIdentityField: false, description: 'Курс пишется римскими цифрами' },
    'Литера класса (буква) (С)': { editable: true, rule: 'RU_UPPER_LETTER', required: false, isIdentityField: false},
    'Директор школы: Фамилия Имя Отчество (С)': { editable: true, rule: 'FULL_NAME_RU', required: false, isIdentityField: false},
    'Адрес регистрации / Прописка (С)': { editable: true, rule: 'TEXT', required: false, isIdentityField: false, description: 'Адрес регистрации (прописка). Необходим для зачисления в спортивную школу МГФСО.', example: 'г. Москва, ул. Халтуринская, д. 6, кв. 000' },
    'Телефон +7 (С)': { editable: true, rule: 'PHONE_RU', required: false, isIdentityField: false, description: 'Личный номер телефона занимающегося. Телефон родителей здесь не указывать.' },
    'Электронная почта (С)': { editable: true, rule: 'EMAIL', required: false, isIdentityField: false, description: 'Личная электронная почта занимающегося. Электронную почту родителей здесь не указывать.' },
    'Фамилия Имя Отчество (П)': { editable: true, rule: 'FULL_NAME_RU', required: false, isIdentityField: false, description: 'Фамилия, имя и отчество отца.' },
    'Телефон +7 (П)': { editable: true, rule: 'PHONE_RU', required: false, isIdentityField: false, description: 'Номер телефона отца для обратной связи. Необходим для зачисления в спортивную школу МГФСО.' },
    'Электронная почта (П)': { editable: true, rule: 'EMAIL', required: false, isIdentityField: false, description: 'Электронная почта отца. Необходима для зачисления в спортивную школу МГФСО.' },
    'Дата рождения (П)': { editable: true, rule: 'DATE_RU', required: false, isIdentityField: false, description: 'Дата рождения отца. Необходима для зачисления в спортивную школу МГФСО.' },
    'Паспорт: Серия, номер (П)': { editable: true, rule: 'PASSPORT_RU', required: false, isIdentityField: false, description: 'Серия и номер паспорта отца. Необходимы для зачисления в спортивную школу МГФСО.', example: '12 34 567890' },
    'Паспорт: Кем выдан (С)': { editable: true, rule: 'SUGGEST_TEXT', required: false, isIdentityField: false, description: 'Произвольный текст с подсказками.', example: 'Значение из списка', suggestions: { sourceSheet: 'Результат', sourceHeader: 'Паспорт: Кем выдан (С)', startRow: 2 } },
    'Паспорт: Кем выдан (П)': { editable: true, rule: 'SUGGEST_TEXT', required: false, isIdentityField: false, description: 'Кем выдан паспорт отца. Необходимо для зачисления в спортивную школу МГФСО.', example: 'Укажите орган, выдавший паспорт.', suggestions: { sourceSheet: 'Результат', sourceHeader: 'Паспорт: Кем выдан (П)', startRow: 2 } },
    'Паспорт: Когда выдан (П)': { editable: true, rule: 'DATE_RU', required: false, isIdentityField: false, description: 'Дата выдачи паспорта отца. Необходима для зачисления в спортивную школу МГФСО.' },
    'Паспорт: Прописка (П)': { editable: true, rule: 'TEXT', required: false, isIdentityField: false, description: 'Адрес регистрации (прописка) отца. Необходим для зачисления в спортивную школу МГФСО.', example: 'г. Москва, ул. Халтуринская, д. 6, кв. 1' },
    'Паспорт: Код подразделения (П)': { editable: true, rule: 'PASSPORT_DIVISION_CODE', required: false, isIdentityField: false, description: 'Код подразделения паспорта отца. Необходим для зачисления в спортивную школу МГФСО.', example: '123-456' },
    'Марка автомобиля (П)': { editable: true, rule: 'TEXT', required: false, isIdentityField: false, description: 'Необязательно. Нужна для оформления пропуска на спортивные объекты.' },
    'гос. номер автомобиля (П)': { editable: true, rule: 'TEXT', required: false, isIdentityField: false, description: 'Необязательно. Нужен для оформления пропуска на спортивные объекты.' },
    'Фамилия Имя Отчество (М)': { editable: true, rule: 'FULL_NAME_RU', required: false, isIdentityField: false, description: 'Фамилия, имя и отчество матери.' },
    'Телефон +7 (М)': { editable: true, rule: 'PHONE_RU', required: false, isIdentityField: false, description: 'Номер телефона матери для обратной связи. Необходим для зачисления в спортивную школу МГФСО.' },
    'Электронная почта (М)': { editable: true, rule: 'EMAIL', required: false, isIdentityField: false, description: 'Электронная почта матери. Необходима для зачисления в спортивную школу МГФСО.' },
    'Дата рождения (М)': { editable: true, rule: 'DATE_RU', required: false, isIdentityField: false, description: 'Дата рождения матери. Необходима для зачисления в спортивную школу МГФСО.' },
    'Паспорт: Серия, номер (М)': { editable: true, rule: 'PASSPORT_RU', required: false, isIdentityField: false, description: 'Серия и номер паспорта матери. Необходимы для зачисления в спортивную школу МГФСО.', example: '12 34 567890' },
    'Паспорт: Кем выдан (М)': { editable: true, rule: 'SUGGEST_TEXT', required: false, isIdentityField: false, description: 'Кем выдан паспорт матери. Необходимо для зачисления в спортивную школу МГФСО.', example: 'Укажите орган, выдавший паспорт.', suggestions: { sourceSheet: 'Результат', sourceHeader: 'Паспорт: Кем выдан (М)', startRow: 2 } },
    'Паспорт: Когда выдан (М)': { editable: true, rule: 'DATE_RU', required: false, isIdentityField: false, description: 'Дата выдачи паспорта матери. Необходима для зачисления в спортивную школу МГФСО.' },
    'Паспорт: Прописка (М)': { editable: true, rule: 'TEXT', required: false, isIdentityField: false, description: 'Адрес регистрации (прописка) матери. Необходим для зачисления в спортивную школу МГФСО.', example: 'г. Москва, ул. Халтуринская, д. 6, кв. 1' },
    'Паспорт: Код подразделения (М)': { editable: true, rule: 'PASSPORT_DIVISION_CODE', required: false, isIdentityField: false, description: 'Код подразделения паспорта матери. Необходим для зачисления в спортивную школу МГФСО.', example: '123-456' },
    'Марка автомобиля (М)': { editable: true, rule: 'TEXT', required: false, isIdentityField: false, description: 'Необязательно. Нужна для оформления пропуска на спортивные объекты.' },
    'гос. номер автомобиля (М)': { editable: true, rule: 'TEXT', required: false, isIdentityField: false, description: 'Необязательно. Нужен для оформления пропуска на спортивные объекты.' },
    'Фамилия Имя Отчество (Д)': { editable: true, rule: 'FULL_NAME_RU', required: false, isIdentityField: false, description: 'Фамилия, имя и отчество другого законного представителя.' },
    'Телефон +7 (Д)': { editable: true, rule: 'PHONE_RU', required: false, isIdentityField: false, description: 'Номер телефона другого законного представителя для обратной связи. Необходим для зачисления в спортивную школу МГФСО.' },
    'Электронная почта (Д)': { editable: true, rule: 'EMAIL', required: false, isIdentityField: false, description: 'Электронная почта другого законного представителя. Поле необязательное.' },
    'Дата рождения (Д)': { editable: true, rule: 'DATE_RU', required: false, isIdentityField: false, description: 'Дата рождения другого законного представителя. Необходима для зачисления в спортивную школу МГФСО.' },
    'Паспорт: Серия, номер (Д)': { editable: true, rule: 'PASSPORT_RU', required: false, isIdentityField: false, description: 'Серия и номер паспорта другого законного представителя. Необходимы для зачисления в спортивную школу МГФСО.', example: '12 34 567890' },
    'Паспорт: Кем выдан (Д)': { editable: true, rule: 'SUGGEST_TEXT', required: false, isIdentityField: false, description: 'Кем выдан паспорт другого законного представителя. Необходимо для зачисления в спортивную школу МГФСО.', example: 'Укажите орган, выдавший паспорт.', suggestions: { sourceSheet: 'Результат', sourceHeader: 'Паспорт: Кем выдан (Д)', startRow: 2 } },
    'Паспорт: Когда выдан (Д)': { editable: true, rule: 'DATE_RU', required: false, isIdentityField: false, description: 'Дата выдачи паспорта другого законного представителя. Необходима для зачисления в спортивную школу МГФСО.' },
    'Паспорт: Прописка (Д)': { editable: true, rule: 'TEXT', required: false, isIdentityField: false, description: 'Адрес регистрации (прописка) другого законного представителя. Необходим для зачисления в спортивную школу МГФСО.', example: 'г. Москва, ул. Халтуринская, д. 6, кв. 1' },
    'Паспорт: Код подразделения (Д)': { editable: true, rule: 'PASSPORT_DIVISION_CODE', required: false, isIdentityField: false, description: 'Код подразделения паспорта другого законного представителя. Необходим для зачисления в спортивную школу МГФСО.', example: '123-456' },
    'Марка автомобиля (Д)': { editable: true, rule: 'TEXT', required: false, isIdentityField: false, description: 'Необязательно. Нужна для оформления пропуска на спортивные объекты.' },
    'гос. номер автомобиля (Д)': { editable: true, rule: 'TEXT', required: false, isIdentityField: false, description: 'Необязательно. Нужен для оформления пропуска на спортивные объекты.' },
    'Свидетельство: Серия, номер (С)': { editable: true, rule: 'CERTIFICATE_RU', required: false, isIdentityField: false, description: 'Необходимо для зачисления в спортивную школу МГФСО и для покупки билетов в поезд.', example: 'IV-АБ № 123456' },
    'Паспорт: Серия, номер (С)': { editable: true, rule: 'PASSPORT_RU', required: false, isIdentityField: false, description: 'Необходимо для зачисления в спортивную школу МГФСО и для покупки билетов в поезд.', example: '12 34 567890' },
    'Свидетельство: скан (С)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан свидетельства о рождении.' },
    'Паспорт: скан (С)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан паспорта занимающегося.' },
    'СНИЛС: Скан (С)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан СНИЛС.' },
    'Полис: Скан (С)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан медицинского полиса.' },
    'Страховка: Скан (С)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан страховки.' },
    'Мед допуск: Скан (С)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан медицинского допуска.' },
    'РУСАДА: Скан (С)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан документа РУСАДА.' },
    'Паспорт: Скан (П)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан паспорта отца.' },
    'Паспорт: Скан (М)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан паспорта матери.' },
    'Паспорт: Скан (Д)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан паспорта другого законного представителя.' },
    'Свидетельство: Кем выдан (С)': { editable: true, rule: 'SUGGEST_TEXT', required: false, isIdentityField: false, description: 'Орган, выдавший свидетельство о рождении. Необходимо для зачисления в спортивную школу МГФСО.', example: 'Укажите орган, выдавший свидетельство.', suggestions: { sourceSheet: 'Результат', sourceHeader: 'Свидетельство: Кем выдан (С)', startRow: 2 } },
    'Свидетельство: Когда выдан (С)': { editable: true, rule: 'DATE_RU', required: false, isIdentityField: false, description: 'Дата выдачи свидетельства о рождении. Необходима для зачисления в спортивную школу МГФСО.' },
    'Паспорт: Когда выдан (С)': { editable: true, rule: 'DATE_RU', required: false, isIdentityField: false, description: 'Дата выдачи паспорта. Необходима для зачисления в спортивную школу МГФСО.' },
    'Паспорт: Код подразделения (С)': { editable: true, rule: 'PASSPORT_DIVISION_CODE', required: false, isIdentityField: false, description: 'Код подразделения паспорта. Необходим для зачисления в спортивную школу МГФСО.', example: '123-456' },
    'СНИЛС: номер (С)': { editable: true, rule: 'SNILS', required: false, isIdentityField: true, description: 'Номер СНИЛС. Необходим для зачисления в спортивную школу МГФСО.', example: '000-000-000-00' },
    'Полис: Страховая компания (С)': { editable: true, rule: 'SUGGEST_TEXT', required: false, isIdentityField: false, description: 'Укажите страховую компанию по медицинскому полису. Необходимо для зачисления в спортивную школу МГФСО.', example: 'Название страховой компании', suggestions: { sourceSheet: 'Результат', sourceHeader: 'Полис: Страховая компания (С)', startRow: 2 } },
    'Тренировочная группа (С)': { editable: false, rule: 'SUGGEST_TEXT', required: false, isIdentityField: false, description: 'Произвольный текст с подсказками.', example: 'Значение из списка', suggestions: { sourceSheet: 'Списки данных', sourceHeader: 'Группы тренировки', startRow: 5 } },
    'МГФСО группа (С)': { editable: false, rule: 'SUGGEST_TEXT', required: false, isIdentityField: false, description: 'группа в МГФСО', example: 'Значение из списка', suggestions: { sourceSheet: 'Списки данных', sourceHeader: 'Группы МГФСО', startRow: 2 } },
    'Тренер МГФСО (С)': { editable: false, rule: 'SUGGEST_TEXT', required: false, isIdentityField: false, description: 'Тренер в МГФСО', example: 'Значение из списка', suggestions: { sourceSheet: 'Списки данных', sourceHeader: 'Тренер МГФСО', startRow: 2 } },
    'Разряд (С)': { editable: true, rule: 'SUGGEST_TEXT', required: false, isIdentityField: false, description: 'Произвольный текст с подсказками.', example: 'Значение из списка', suggestions: { sourceSheet: 'Списки данных', sourceHeader: 'Список разрядов', startRow: 2 } },
    'Полис: Номер (С)': { editable: true, rule: 'MED_POLICY_NUMBER', required: false, isIdentityField: false, description: 'Номер медицинского полиса. Необходим для зачисления в спортивную школу МГФСО.', example: '1234 5678 9012 3456' },
    'Дата зачисления в МГФСО (С)': { editable: true, rule: 'DATE_RU', required: false, isIdentityField: false, description: 'Дата зачисления в МГФСО.' },
    'Дата получения разряда (С)': { editable: true, rule: 'DATE_RU', required: false, isIdentityField: false, description: 'Дата получения спортивного разряда.' },
    'Страховка: Действительна до (С)': { editable: true, rule: 'DATE_RU', required: false, isIdentityField: false, description: 'Дата, до которой действует страховка.' },
    'Страховка: Номер и компаия (С)': { editable: true, rule: 'TEXT', required: false, isIdentityField: false, description: 'Номер и название страховой компании.' },
    'ИАС «Спорт» ID (С)': {
      editable: true,
      rule: 'MGFSO_ID',
      required: false,
      isIdentityField: false,
      aliases: Object.freeze(['ID номер МГФСО (С)']),
      displayTitle: 'ИАС «Спорт» ID',
      description: 'ID спортсмена в электронной зачетной книжки спортсмена',
      example: '1234567'
    },
    'Регистрация ИАС «Спорт» ID (С)': {
      editable: false,
      rule: 'TEXT',
      required: false,
      isIdentityField: false
    },
    'Мед допуск до (С)': { editable: true, rule: 'DATE_RU', required: false, isIdentityField: false, description: 'Дата, до которой действует медицинский допуск.' },
    'РУСАДА (С)': { editable: true, rule: 'YEAR', required: false, isIdentityField: false, description: 'Год прохождения РУСАДА.' },
    'ЛКО (С)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан личной карточки обучающегося.' },
    'ЗнЗвСШ (С)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите заявление на зачисление в спортивную школу.' },
    'СнОПД (С)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан Согласия на обработку персональных данных' },
    'СнФиВ (С)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан Согласия на фото и видеосъемку' },
    'Фото (С)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан личного фото спортсмена' }
  })
});
, special: 'mgfsoId' },
    // FILE: Кнопка прикрепления файла; ручной текст для ячейки запрещён.
    FILE: { title: 'Файл', placeholder: '', regex: '^$', special: 'file' }
  }),

  /* ============================================================
   СООТВЕТСТВИЕ ПОЛЕЙ И ПРАВИЛ — СЕРВЕРНАЯ КАРТА ДОСТУПА

   КАЖДАЯ строка ниже — разрешение на редактирование одного столбца.
   Ключ слева — ТОЧНЫЙ заголовок в первой строке листа «Результат».
   Если его нет в карте, запись в него запрещена — это безопасное значение
   по умолчанию. Чтобы добавить столбец, скопируйте любую строку, замените
   ключ и подберите rule из полного списка выше.

   ПАРАМЕТРЫ КАЖДОЙ СТРОКИ:
   - editable: true — пользователь может сохранить значение; false — поле
     показывается, но сервер запрещает его изменение.
   - rule: один из TEXT, SUGGEST_TEXT, FULL_NAME_RU, YEAR, CLASS_COURSE,
     RU_UPPER_LETTER, PHONE_RU, EMAIL, CERTIFICATE_RU, DATE_RU, SNILS,
     PASSPORT_RU, PASSPORT_DIVISION_CODE, MED_POLICY_NUMBER, MGFSO_ID, FILE.
     Полное объяснение каждого варианта находится непосредственно над картой.
   - required: true — пустое значение нельзя сохранить; false — очистка поля
     разрешена. required не отменяет проверку rule.
   - isIdentityField: true — изменение обновляет текущие данные входа
     пользователя; используйте только для ФИО спортсмена, даты рождения и СНИЛС.
   - description — подсказка пользователю; example — пример корректного ввода.
   - suggestions — только для SUGGEST_TEXT: sourceSheet — лист-источник,
     sourceHeader — его точный заголовок, startRow — первая строка данных
     (обычно 2, если первая строка содержит заголовки).
   - onSave: 'UPDATE_SCHOOL_DATE' — после сохранения школы выполняет
     встроенное действие обновления даты школы. Не указывайте другое значение:
     других действий в коде нет.

   Существующие строки намеренно содержат только допустимые варианты. Для
   запрета уже существующего поля смените editable: true на editable: false;
   для полного запрета удалите строку из карты.
   ============================================================ */
  fields: Object.freeze({
    'Фамилия Имя Отчество (С)': { editable: true, rule: 'FULL_NAME_RU', required: true, isIdentityField: true, description: 'Фамилия, имя и отчество занимающегося.' },
    'Дата рождения (С)': { editable: true, rule: 'DATE_RU', required: true, isIdentityField: true, description: 'Дата рождения занимающегося.' },
    'Год набора (С)': { editable: false, rule: 'YEAR', required: false, isIdentityField: false, description: 'Год набора зачисления секцию.' },
    'Школа (С)': { editable: true, rule: 'SUGGEST_TEXT', required: false, isIdentityField: false, onSave: 'UPDATE_SCHOOL_DATE', description: 'Если школы нет в списке, то укажите полное название школы.', suggestions: { sourceSheet: 'Списки данных', sourceHeader: 'Школы', startRow: 2 } },
    'Класс / курс (С)': { editable: true, rule: 'CLASS_COURSE', required: false, isIdentityField: false, description: 'Курс пишется римскими цифрами' },
    'Литера класса (буква) (С)': { editable: true, rule: 'RU_UPPER_LETTER', required: false, isIdentityField: false},
    'Директор школы: Фамилия Имя Отчество (С)': { editable: true, rule: 'FULL_NAME_RU', required: false, isIdentityField: false},
    'Адрес регистрации / Прописка (С)': { editable: true, rule: 'TEXT', required: false, isIdentityField: false, description: 'Адрес регистрации (прописка). Необходим для зачисления в спортивную школу МГФСО.', example: 'г. Москва, ул. Халтуринская, д. 6, кв. 000' },
    'Телефон +7 (С)': { editable: true, rule: 'PHONE_RU', required: false, isIdentityField: false, description: 'Личный номер телефона занимающегося. Телефон родителей здесь не указывать.' },
    'Электронная почта (С)': { editable: true, rule: 'EMAIL', required: false, isIdentityField: false, description: 'Личная электронная почта занимающегося. Электронную почту родителей здесь не указывать.' },
    'Фамилия Имя Отчество (П)': { editable: true, rule: 'FULL_NAME_RU', required: false, isIdentityField: false, description: 'Фамилия, имя и отчество отца.' },
    'Телефон +7 (П)': { editable: true, rule: 'PHONE_RU', required: false, isIdentityField: false, description: 'Номер телефона отца для обратной связи. Необходим для зачисления в спортивную школу МГФСО.' },
    'Электронная почта (П)': { editable: true, rule: 'EMAIL', required: false, isIdentityField: false, description: 'Электронная почта отца. Необходима для зачисления в спортивную школу МГФСО.' },
    'Дата рождения (П)': { editable: true, rule: 'DATE_RU', required: false, isIdentityField: false, description: 'Дата рождения отца. Необходима для зачисления в спортивную школу МГФСО.' },
    'Паспорт: Серия, номер (П)': { editable: true, rule: 'PASSPORT_RU', required: false, isIdentityField: false, description: 'Серия и номер паспорта отца. Необходимы для зачисления в спортивную школу МГФСО.', example: '12 34 567890' },
    'Паспорт: Кем выдан (С)': { editable: true, rule: 'SUGGEST_TEXT', required: false, isIdentityField: false, description: 'Произвольный текст с подсказками.', example: 'Значение из списка', suggestions: { sourceSheet: 'Результат', sourceHeader: 'Паспорт: Кем выдан (С)', startRow: 2 } },
    'Паспорт: Кем выдан (П)': { editable: true, rule: 'SUGGEST_TEXT', required: false, isIdentityField: false, description: 'Кем выдан паспорт отца. Необходимо для зачисления в спортивную школу МГФСО.', example: 'Укажите орган, выдавший паспорт.', suggestions: { sourceSheet: 'Результат', sourceHeader: 'Паспорт: Кем выдан (П)', startRow: 2 } },
    'Паспорт: Когда выдан (П)': { editable: true, rule: 'DATE_RU', required: false, isIdentityField: false, description: 'Дата выдачи паспорта отца. Необходима для зачисления в спортивную школу МГФСО.' },
    'Паспорт: Прописка (П)': { editable: true, rule: 'TEXT', required: false, isIdentityField: false, description: 'Адрес регистрации (прописка) отца. Необходим для зачисления в спортивную школу МГФСО.', example: 'г. Москва, ул. Халтуринская, д. 6, кв. 1' },
    'Паспорт: Код подразделения (П)': { editable: true, rule: 'PASSPORT_DIVISION_CODE', required: false, isIdentityField: false, description: 'Код подразделения паспорта отца. Необходим для зачисления в спортивную школу МГФСО.', example: '123-456' },
    'Марка автомобиля (П)': { editable: true, rule: 'TEXT', required: false, isIdentityField: false, description: 'Необязательно. Нужна для оформления пропуска на спортивные объекты.' },
    'гос. номер автомобиля (П)': { editable: true, rule: 'TEXT', required: false, isIdentityField: false, description: 'Необязательно. Нужен для оформления пропуска на спортивные объекты.' },
    'Фамилия Имя Отчество (М)': { editable: true, rule: 'FULL_NAME_RU', required: false, isIdentityField: false, description: 'Фамилия, имя и отчество матери.' },
    'Телефон +7 (М)': { editable: true, rule: 'PHONE_RU', required: false, isIdentityField: false, description: 'Номер телефона матери для обратной связи. Необходим для зачисления в спортивную школу МГФСО.' },
    'Электронная почта (М)': { editable: true, rule: 'EMAIL', required: false, isIdentityField: false, description: 'Электронная почта матери. Необходима для зачисления в спортивную школу МГФСО.' },
    'Дата рождения (М)': { editable: true, rule: 'DATE_RU', required: false, isIdentityField: false, description: 'Дата рождения матери. Необходима для зачисления в спортивную школу МГФСО.' },
    'Паспорт: Серия, номер (М)': { editable: true, rule: 'PASSPORT_RU', required: false, isIdentityField: false, description: 'Серия и номер паспорта матери. Необходимы для зачисления в спортивную школу МГФСО.', example: '12 34 567890' },
    'Паспорт: Кем выдан (М)': { editable: true, rule: 'SUGGEST_TEXT', required: false, isIdentityField: false, description: 'Кем выдан паспорт матери. Необходимо для зачисления в спортивную школу МГФСО.', example: 'Укажите орган, выдавший паспорт.', suggestions: { sourceSheet: 'Результат', sourceHeader: 'Паспорт: Кем выдан (М)', startRow: 2 } },
    'Паспорт: Когда выдан (М)': { editable: true, rule: 'DATE_RU', required: false, isIdentityField: false, description: 'Дата выдачи паспорта матери. Необходима для зачисления в спортивную школу МГФСО.' },
    'Паспорт: Прописка (М)': { editable: true, rule: 'TEXT', required: false, isIdentityField: false, description: 'Адрес регистрации (прописка) матери. Необходим для зачисления в спортивную школу МГФСО.', example: 'г. Москва, ул. Халтуринская, д. 6, кв. 1' },
    'Паспорт: Код подразделения (М)': { editable: true, rule: 'PASSPORT_DIVISION_CODE', required: false, isIdentityField: false, description: 'Код подразделения паспорта матери. Необходим для зачисления в спортивную школу МГФСО.', example: '123-456' },
    'Марка автомобиля (М)': { editable: true, rule: 'TEXT', required: false, isIdentityField: false, description: 'Необязательно. Нужна для оформления пропуска на спортивные объекты.' },
    'гос. номер автомобиля (М)': { editable: true, rule: 'TEXT', required: false, isIdentityField: false, description: 'Необязательно. Нужен для оформления пропуска на спортивные объекты.' },
    'Фамилия Имя Отчество (Д)': { editable: true, rule: 'FULL_NAME_RU', required: false, isIdentityField: false, description: 'Фамилия, имя и отчество другого законного представителя.' },
    'Телефон +7 (Д)': { editable: true, rule: 'PHONE_RU', required: false, isIdentityField: false, description: 'Номер телефона другого законного представителя для обратной связи. Необходим для зачисления в спортивную школу МГФСО.' },
    'Электронная почта (Д)': { editable: true, rule: 'EMAIL', required: false, isIdentityField: false, description: 'Электронная почта другого законного представителя. Поле необязательное.' },
    'Дата рождения (Д)': { editable: true, rule: 'DATE_RU', required: false, isIdentityField: false, description: 'Дата рождения другого законного представителя. Необходима для зачисления в спортивную школу МГФСО.' },
    'Паспорт: Серия, номер (Д)': { editable: true, rule: 'PASSPORT_RU', required: false, isIdentityField: false, description: 'Серия и номер паспорта другого законного представителя. Необходимы для зачисления в спортивную школу МГФСО.', example: '12 34 567890' },
    'Паспорт: Кем выдан (Д)': { editable: true, rule: 'SUGGEST_TEXT', required: false, isIdentityField: false, description: 'Кем выдан паспорт другого законного представителя. Необходимо для зачисления в спортивную школу МГФСО.', example: 'Укажите орган, выдавший паспорт.', suggestions: { sourceSheet: 'Результат', sourceHeader: 'Паспорт: Кем выдан (Д)', startRow: 2 } },
    'Паспорт: Когда выдан (Д)': { editable: true, rule: 'DATE_RU', required: false, isIdentityField: false, description: 'Дата выдачи паспорта другого законного представителя. Необходима для зачисления в спортивную школу МГФСО.' },
    'Паспорт: Прописка (Д)': { editable: true, rule: 'TEXT', required: false, isIdentityField: false, description: 'Адрес регистрации (прописка) другого законного представителя. Необходим для зачисления в спортивную школу МГФСО.', example: 'г. Москва, ул. Халтуринская, д. 6, кв. 1' },
    'Паспорт: Код подразделения (Д)': { editable: true, rule: 'PASSPORT_DIVISION_CODE', required: false, isIdentityField: false, description: 'Код подразделения паспорта другого законного представителя. Необходим для зачисления в спортивную школу МГФСО.', example: '123-456' },
    'Марка автомобиля (Д)': { editable: true, rule: 'TEXT', required: false, isIdentityField: false, description: 'Необязательно. Нужна для оформления пропуска на спортивные объекты.' },
    'гос. номер автомобиля (Д)': { editable: true, rule: 'TEXT', required: false, isIdentityField: false, description: 'Необязательно. Нужен для оформления пропуска на спортивные объекты.' },
    'Свидетельство: Серия, номер (С)': { editable: true, rule: 'CERTIFICATE_RU', required: false, isIdentityField: false, description: 'Необходимо для зачисления в спортивную школу МГФСО и для покупки билетов в поезд.', example: 'IV-АБ № 123456' },
    'Паспорт: Серия, номер (С)': { editable: true, rule: 'PASSPORT_RU', required: false, isIdentityField: false, description: 'Необходимо для зачисления в спортивную школу МГФСО и для покупки билетов в поезд.', example: '12 34 567890' },
    'Свидетельство: скан (С)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан свидетельства о рождении.' },
    'Паспорт: скан (С)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан паспорта занимающегося.' },
    'СНИЛС: Скан (С)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан СНИЛС.' },
    'Полис: Скан (С)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан медицинского полиса.' },
    'Страховка: Скан (С)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан страховки.' },
    'Мед допуск: Скан (С)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан медицинского допуска.' },
    'РУСАДА: Скан (С)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан документа РУСАДА.' },
    'Паспорт: Скан (П)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан паспорта отца.' },
    'Паспорт: Скан (М)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан паспорта матери.' },
    'Паспорт: Скан (Д)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан паспорта другого законного представителя.' },
    'Свидетельство: Кем выдан (С)': { editable: true, rule: 'SUGGEST_TEXT', required: false, isIdentityField: false, description: 'Орган, выдавший свидетельство о рождении. Необходимо для зачисления в спортивную школу МГФСО.', example: 'Укажите орган, выдавший свидетельство.', suggestions: { sourceSheet: 'Результат', sourceHeader: 'Свидетельство: Кем выдан (С)', startRow: 2 } },
    'Свидетельство: Когда выдан (С)': { editable: true, rule: 'DATE_RU', required: false, isIdentityField: false, description: 'Дата выдачи свидетельства о рождении. Необходима для зачисления в спортивную школу МГФСО.' },
    'Паспорт: Когда выдан (С)': { editable: true, rule: 'DATE_RU', required: false, isIdentityField: false, description: 'Дата выдачи паспорта. Необходима для зачисления в спортивную школу МГФСО.' },
    'Паспорт: Код подразделения (С)': { editable: true, rule: 'PASSPORT_DIVISION_CODE', required: false, isIdentityField: false, description: 'Код подразделения паспорта. Необходим для зачисления в спортивную школу МГФСО.', example: '123-456' },
    'СНИЛС: номер (С)': { editable: true, rule: 'SNILS', required: false, isIdentityField: true, description: 'Номер СНИЛС. Необходим для зачисления в спортивную школу МГФСО.', example: '000-000-000-00' },
    'Полис: Страховая компания (С)': { editable: true, rule: 'SUGGEST_TEXT', required: false, isIdentityField: false, description: 'Укажите страховую компанию по медицинскому полису. Необходимо для зачисления в спортивную школу МГФСО.', example: 'Название страховой компании', suggestions: { sourceSheet: 'Результат', sourceHeader: 'Полис: Страховая компания (С)', startRow: 2 } },
    'Тренировочная группа (С)': { editable: false, rule: 'SUGGEST_TEXT', required: false, isIdentityField: false, description: 'Произвольный текст с подсказками.', example: 'Значение из списка', suggestions: { sourceSheet: 'Списки данных', sourceHeader: 'Группы тренировки', startRow: 5 } },
    'МГФСО группа (С)': { editable: false, rule: 'SUGGEST_TEXT', required: false, isIdentityField: false, description: 'группа в МГФСО', example: 'Значение из списка', suggestions: { sourceSheet: 'Списки данных', sourceHeader: 'Группы МГФСО', startRow: 2 } },
    'Тренер МГФСО (С)': { editable: false, rule: 'SUGGEST_TEXT', required: false, isIdentityField: false, description: 'Тренер в МГФСО', example: 'Значение из списка', suggestions: { sourceSheet: 'Списки данных', sourceHeader: 'Тренер МГФСО', startRow: 2 } },
    'Разряд (С)': { editable: true, rule: 'SUGGEST_TEXT', required: false, isIdentityField: false, description: 'Произвольный текст с подсказками.', example: 'Значение из списка', suggestions: { sourceSheet: 'Списки данных', sourceHeader: 'Список разрядов', startRow: 2 } },
    'Полис: Номер (С)': { editable: true, rule: 'MED_POLICY_NUMBER', required: false, isIdentityField: false, description: 'Номер медицинского полиса. Необходим для зачисления в спортивную школу МГФСО.', example: '1234 5678 9012 3456' },
    'Дата зачисления в МГФСО (С)': { editable: true, rule: 'DATE_RU', required: false, isIdentityField: false, description: 'Дата зачисления в МГФСО.' },
    'Дата получения разряда (С)': { editable: true, rule: 'DATE_RU', required: false, isIdentityField: false, description: 'Дата получения спортивного разряда.' },
    'Страховка: Действительна до (С)': { editable: true, rule: 'DATE_RU', required: false, isIdentityField: false, description: 'Дата, до которой действует страховка.' },
    'Страховка: Номер и компаия (С)': { editable: true, rule: 'TEXT', required: false, isIdentityField: false, description: 'Номер и название страховой компании.' },
    'ID номер МГФСО (С)': { editable: true, rule: 'MGFSO_ID', required: false, isIdentityField: false, description: 'ID занимающегося в МГФСО. Содержит 7 цифр.', example: '1234567' },
    'Мед допуск до (С)': { editable: true, rule: 'DATE_RU', required: false, isIdentityField: false, description: 'Дата, до которой действует медицинский допуск.' },
    'РУСАДА (С)': { editable: true, rule: 'YEAR', required: false, isIdentityField: false, description: 'Год прохождения РУСАДА.' },
    'ЛКО (С)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан личной карточки обучающегося.' },
    'ЗнЗвСШ (С)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите заявление на зачисление в спортивную школу.' },
    'СнОПД (С)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан Согласия на обработку персональных данных' },
    'СнФиВ (С)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан Согласия на фото и видеосъемку' },
    'Фото (С)': { editable: true, rule: 'FILE', required: false, isIdentityField: false, description: 'Загрузите скан личного фото спортсмена' }
  })
});
