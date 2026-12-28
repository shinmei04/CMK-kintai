const COURSE_CONFIG = {
  lessonContentOptions: [
    'CB',
    'CS',
    'MJ',
    'MS',
    'CE',
    'プラコ',
    '体験会',
    '振替',
    '補講',
    'キャンプ',
    'その他・要確認',
  ],
  lessonBillingRules: {
    CB: '通常コマ',
    CS: '通常コマ',
    MJ: '通常コマ',
    MS: '通常コマ',
    CE: '通常コマ',
    'プラコ': '通常コマ',
    '体験会': '通常コマ',
    '振替': '通常コマ',
    '補講': '通常コマ',
    'キャンプ': 'キャンプ',
    'その他・要確認': 'その他・要確認',
  },
  lessonContentLabels: {
    CB: 'コマンドブースター',
    CS: 'コマンドスタンダード',
    MJ: 'マイプロジュニア',
    MS: 'マイプロスタンダード',
    CE: 'CE',
    'プラコ': 'プライベートコース',
    '体験会': '体験会',
    '振替': '振替',
    '補講': '補講',
    'キャンプ': 'キャンプ',
    'その他・要確認': 'その他・要確認',
  },
  lessonContentAliases: {
    'キャンプ10時': 'キャンプ',
    'キャンプその他': 'キャンプ',
    'キャンプ(10時)': 'キャンプ',
  },
};

const APP_CONFIG = {
  timeZone: 'Asia/Tokyo',
  logSheetName: '勤怠ログ',
  summarySheetName: '月次集計',
  headers: [
    'ID',
    '種別',
    '日付',
    '開始',
    '終了',
    '内容',
    '分類',
    'コマ数',
    '分',
    '時間',
    'メモ',
    '作成日時',
    '更新日時',
  ],
  lessonType: 'レッスン',
  workType: '講師外業務',
  lessonCategories: ['通常コマ', 'キャンプ', 'その他・要確認'],
  lessonItemOptions: COURSE_CONFIG.lessonContentOptions,
  lessonBillingRules: COURSE_CONFIG.lessonBillingRules,
  lessonContentLabels: COURSE_CONFIG.lessonContentLabels,
  lessonContentAliases: COURSE_CONFIG.lessonContentAliases,
  workCategories: ['教材開発', 'SNS', '研修', 'カスタマーサポート', 'MTG', 'その他'],
  workQuickItemsPropertyKey: 'workQuickItems',
  defaultWorkQuickItems: ['ULMTG', 'CBULMTG', 'チームMTG', 'UL業務'],
  maxWorkQuickItems: 4,
  lessonPayPerKoma: 1800,
  campLessonPayPerKoma: 1950,
  workHourlyPay: 1226,
};

const COL = {
  id: 1,
  type: 2,
  date: 3,
  start: 4,
  end: 5,
  content: 6,
  category: 7,
  koma: 8,
  minutes: 9,
  hours: 10,
  note: 11,
  createdAt: 12,
  updatedAt: 13,
};

function doGet() {
  ensureSheets_();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('勤怠・請求メモ')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('勤怠アプリ')
    .addItem('初期設定を実行', 'setup')
    .addToUi();
}

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(APP_CONFIG.timeZone);

  const logSheet = ss.getSheetByName(APP_CONFIG.logSheetName) || ss.insertSheet(APP_CONFIG.logSheetName);
  prepareLogSheet_(logSheet, true);

  const summarySheet = ss.getSheetByName(APP_CONFIG.summarySheetName) || ss.insertSheet(APP_CONFIG.summarySheetName);
  prepareSummarySheet_(summarySheet, true);

  return {
    ok: true,
    message: '初期設定が完了しました',
  };
}

// One spreadsheet and one set of preferences per installation.
const SETTINGS_KEY = 'attendance.settings.v1';
const RATE_HEADERS = ['通常単価', 'キャンプ単価', '講師外時給'];

function defaultRates_() {
  return [APP_CONFIG.lessonPayPerKoma, APP_CONFIG.campLessonPayPerKoma, APP_CONFIG.workHourlyPay];
}

function validRates_(rates) {
  return Array.isArray(rates) && rates.length === 3 &&
    rates.every(n => Number.isInteger(n) && n >= 0 && n <= 999999);
}

function readSettings_() {
  const raw = PropertiesService.getScriptProperties().getProperty(SETTINGS_KEY);
  const saved = raw ? JSON.parse(raw) : {};
  const options = APP_CONFIG.lessonItemOptions;
  const order = (saved.order || []).filter(item => options.includes(item));
  const items = (saved.items || []).filter(item => options.includes(item));
  return {
    rates: validRates_(saved.rates) ? saved.rates : defaultRates_(),
    items: items.length ? items : [options[0]],
    order: order.concat(options.filter(item => !order.includes(item))),
  };
}

function saveSettings(settings) {
  return withLock_(function () {
    const options = APP_CONFIG.lessonItemOptions;
    if (!settings || !validRates_(settings.rates) ||
        !Array.isArray(settings.items) || settings.items.length < 1 || settings.items.length > 4 ||
        !settings.items.every(item => options.includes(item)) ||
        !Array.isArray(settings.order) || settings.order.length !== options.length ||
        !options.every(item => settings.order.includes(item))) {
      throw new Error('設定内容を確認してください');
    }
    const value = {rates: settings.rates, items: settings.items, order: settings.order};
    PropertiesService.getScriptProperties().setProperty(SETTINGS_KEY, JSON.stringify(value));
    return value;
  });
}

function getInitialData() {
  ensureSheets_();
  const now = new Date();
  const currentMonth = formatDate_(now, 'yyyy-MM');
  const target = parseMonth_(currentMonth);
  const logs = readLogObjects_();
  const monthlySummary = buildMonthlySummaryFromLogs_(target, logs);
  return {
    todayIso: formatDate_(now, 'yyyy-MM-dd'),
    todayDisplay: formatDate_(now, 'yyyy年M月d日'),
    currentMonth: currentMonth,
    lessonCategories: APP_CONFIG.lessonCategories,
    workCategories: APP_CONFIG.workCategories,
    lessonItemOptions: APP_CONFIG.lessonItemOptions,
    lessonContentOptions: APP_CONFIG.lessonItemOptions,
    lessonBillingRules: APP_CONFIG.lessonBillingRules,
    lessonContentLabels: APP_CONFIG.lessonContentLabels,
    lessonQuickItems: APP_CONFIG.lessonItemOptions,
    workQuickItems: getWorkQuickItems_(),
    activeWork: findActiveWorkFromLogs_(logs),
    historyLogs: getLogsByMonthFromLogs_(target.monthValue, logs),
    monthlySummary: monthlySummary,
    settings: readSettings_(),
  };
}

function getCurrentStatus() {
  ensureSheets_();
  const now = new Date();
  return {
    todayIso: formatDate_(now, 'yyyy-MM-dd'),
    todayDisplay: formatDate_(now, 'yyyy年M月d日'),
    currentMonth: formatDate_(now, 'yyyy-MM'),
    activeWork: findActiveWork_(),
  };
}

function saveWorkQuickItems(items) {
  const normalized = normalizeWorkQuickItems_(items);
  PropertiesService.getUserProperties().setProperty(
    APP_CONFIG.workQuickItemsPropertyKey,
    JSON.stringify(normalized)
  );
  return {
    ok: true,
    message: 'クイック入力を保存しました',
    workQuickItems: normalized,
  };
}

function saveLesson(payload) {
  return withLock_(function () {
    ensureSheets_();
    payload = payload || {};
    const date = parseDateInput_(formatDate_(new Date(), 'yyyy-MM-dd'));
    const lessonItems = normalizeLessonItems_(payload.lessonItems);
    const category = getLessonCategoryByItems_(lessonItems);
    const koma = Number(payload.koma);
    const note = trim_(payload.note);
    const content = lessonItems.join(' / ');

    if (!koma || koma < 1 || koma > 4) {
      throw new Error('コマ数は1から4の範囲で選んでください');
    }
    if (lessonItems.length !== koma) {
      throw new Error('コマ数とコマ内容の数が一致していません');
    }

    const now = new Date();
    const row = [
      createId_(),
      APP_CONFIG.lessonType,
      date,
      '',
      '',
      content,
      category,
      koma,
      '',
      '',
      note,
      now,
      now,
    ];
    const sheet = getLogSheet_();
    const rowNumber = appendLogRow_(sheet, row, trialValue_(lessonItems, payload.trialTimes));
    applyLogRowFormats_(sheet, rowNumber);

    return {
      ok: true,
      message: 'レッスンを保存しました',
    };
  });
}

function startWork(payload) {
  return withLock_(function () {
    ensureSheets_();
    const active = findActiveWork_();
    if (active) {
      throw new Error('未終了の講師外業務があるため、先に終了してください');
    }

    payload = payload || {};
    const content = trim_(payload.content);
    const category = payload.category
      ? assertInList_(payload.category, APP_CONFIG.workCategories, '講師外業務分類')
      : 'その他';
    const note = trim_(payload.note);

    if (!content) {
      throw new Error('出勤時に内容を入力してください');
    }

    const now = new Date();
    const today = parseDateInput_(formatDate_(now, 'yyyy-MM-dd'));
    const row = [
      createId_(),
      APP_CONFIG.workType,
      today,
      formatDate_(now, 'HH:mm'),
      '',
      content,
      category,
      '',
      '',
      '',
      note,
      now,
      now,
    ];
    const sheet = getLogSheet_();
    const rowNumber = appendLogRow_(sheet, row);
    applyLogRowFormats_(sheet, rowNumber);

    return {
      ok: true,
      message: '出勤しました',
      activeWork: toClientLog_(rowToLog_(row, rowNumber)),
    };
  });
}

function prepareFinishWork() {
  ensureSheets_();
  const active = findActiveWork_();
  if (!active) {
    throw new Error('開始中の講師外業務がありません');
  }

  const now = new Date();
  return {
    endIso: formatDate_(now, "yyyy-MM-dd'T'HH:mm:ss"),
    endDisplay: formatDate_(now, 'yyyy/MM/dd HH:mm'),
  };
}

function finishWork(payload) {
  return withLock_(function () {
    ensureSheets_();
    const activeRow = findActiveWorkRow_();
    if (!activeRow) {
      throw new Error('開始中の講師外業務がありません');
    }

    payload = payload || {};
    const endAt = payload.endIso ? parseLocalDateTime_(payload.endIso) : new Date();
    endAt.setSeconds(0, 0);
    const startAt = buildDateTime_(activeRow.values[COL.date - 1], activeRow.values[COL.start - 1]);

    if (!startAt) {
      throw new Error('開始時刻を読み取れないため、ログを確認してください');
    }
    if (endAt.getTime() < startAt.getTime()) {
      throw new Error('終了時刻が開始時刻より前になっています');
    }

    const minutes = Math.round((endAt.getTime() - startAt.getTime()) / 60000);
    const hours = roundHours_(minutes);
    const sheet = getLogSheet_();
    const row = activeRow.rowNumber;
    const values = activeRow.values.slice();

    values[COL.end - 1] = formatDate_(endAt, 'HH:mm');
    if (payload.content) {
      values[COL.content - 1] = trim_(payload.content);
    }
    if (payload.category) {
      values[COL.category - 1] = assertInList_(payload.category, APP_CONFIG.workCategories, '講師外業務分類');
    }
    if (payload.note) {
      values[COL.note - 1] = trim_(payload.note);
    }
    values[COL.minutes - 1] = minutes;
    values[COL.hours - 1] = hours;
    values[COL.updatedAt - 1] = new Date();
    sheet.getRange(row, 1, 1, APP_CONFIG.headers.length).setValues([values]);
    applyLogRowFormats_(sheet, row);

    return {
      ok: true,
      message: '退勤しました',
      activeWork: null,
    };
  });
}

function cancelActiveWork() {
  return withLock_(function () {
    ensureSheets_();
    const activeRow = findActiveWorkRow_();
    if (!activeRow) {
      throw new Error('取り消せる未退勤の出勤がありません');
    }

    getLogSheet_().deleteRow(activeRow.rowNumber);
    return {
      ok: true,
      message: '出勤を取り消しました',
      activeWork: null,
    };
  });
}

function deleteLog(id) {
  return withLock_(function () {
    ensureSheets_();
    const found = findRowById_(id);
    if (!found) {
      throw new Error('削除対象のログが見つかりません');
    }
    getLogSheet_().deleteRow(found.rowNumber);
    return {
      ok: true,
      message: 'ログを削除しました',
      activeWork: findActiveWork_(),
    };
  });
}

function updateLog(payload) {
  return withLock_(function () {
    ensureSheets_();
    payload = payload || {};
    const found = findRowById_(payload.id);
    if (!found) {
      throw new Error('編集対象のログが見つかりません');
    }

    const type = found.values[COL.type - 1];
    const date = parseDateInput_(payload.date);
    const content = trim_(payload.content);
    const note = trim_(payload.note);

    if (!date) {
      throw new Error('日付を入力してください');
    }

    const sheet = getLogSheet_();
    const row = found.rowNumber;
    let trialValue;

    if (type === APP_CONFIG.lessonType) {
      const koma = Number(payload.koma);
      if (!koma || koma < 1 || koma > 4) {
        throw new Error('コマ数は1から4の範囲で選んでください');
      }

      const lessonItems = Array.isArray(payload.lessonItems)
        ? normalizeLessonItems_(payload.lessonItems)
        : normalizeLessonItems_(String(content || '').split('/'));
      if (lessonItems.length !== koma) {
        throw new Error('コマ数とコマ内容の数が一致していません');
      }
      trialValue = trialValue_(lessonItems, payload.trialTimes);
      if (trialValue) ensureTrialColumn_(sheet);
      const lessonContent = lessonItems.join(' / ');
      const category = getLessonCategoryByItems_(lessonItems);

      found.values.splice(COL.date - 1, 9,
        date,
        '',
        '',
        lessonContent,
        category,
        koma,
        '',
        '',
        note
      );
    } else if (type === APP_CONFIG.workType) {
      const start = normalizeTimeText_(payload.start);
      const end = normalizeTimeText_(payload.end);
      const category = payload.category ? assertInList_(payload.category, APP_CONFIG.workCategories, '講師外業務分類') : '';
      if (!start) {
        throw new Error('開始時刻を入力してください');
      }
      if (end && (!content || !category)) {
        throw new Error('終了済みの講師外業務は内容と分類を入力してください');
      }

      let minutes = '';
      let hours = '';
      if (end) {
        const startAt = buildDateTime_(date, start);
        const endDate = payload.endDate ? parseDateInput_(payload.endDate) : dateOnly_(date);
        if (!endDate) {
          throw new Error('終了日を入力してください');
        }
        const endAt = buildDateTime_(endDate, end);
        if (!startAt || !endAt) {
          throw new Error('勤務時間を計算できませんでした');
        }
        if (endAt.getTime() < startAt.getTime()) {
          if (payload.endDate) {
            throw new Error('終了日時は開始日時以降にしてください');
          }
          endAt.setDate(endAt.getDate() + 1);
        }
        minutes = Math.round((endAt.getTime() - startAt.getTime()) / 60000);
        hours = roundHours_(minutes);
      } else if (hasOtherActiveWork_(payload.id)) {
        throw new Error('別の未退勤ログがあるため、終了時刻を空欄にできません');
      }

      found.values.splice(COL.date - 1, 9,
        date,
        start,
        end,
        content,
        category,
        '',
        minutes,
        hours,
        note
      );
    } else {
      throw new Error('不明な種別のログです');
    }

    found.values[COL.updatedAt - 1] = new Date();
    sheet.getRange(row, 1, 1, APP_CONFIG.headers.length).setValues([found.values]);
    if (trialValue !== undefined && sheet.getMaxColumns() >= TRIAL_COLUMN &&
        sheet.getRange(1, TRIAL_COLUMN).getValue() === TRIAL_HEADER) {
      sheet.getRange(row, TRIAL_COLUMN).setValue(trialValue);
    }
    applyLogRowFormats_(sheet, row);

    return {
      ok: true,
      message: 'ログを更新しました',
      activeWork: findActiveWork_(),
    };
  });
}

function getLogsByMonth(month) {
  ensureSheets_();
  const target = parseMonth_(month);
  return getLogsByMonthFromLogs_(target.monthValue, readLogObjects_());
}

function getLogsByMonthFromLogs_(month, logs) {
  return logs
    .filter(function (log) {
      return log.month === month;
    })
    .sort(function (a, b) {
      const dateCompare = String(b.dateIso || '').localeCompare(String(a.dateIso || ''));
      if (dateCompare !== 0) {
        return dateCompare;
      }
      return (getLogSortMinutes_(b) - getLogSortMinutes_(a)) || (b.sortTime - a.sortTime) || (b.rowNumber - a.rowNumber);
    })
    .map(function (log) {
      return toClientLog_(log);
    });
}

function getMonthlySummary(month) {
  ensureSheets_();
  const target = parseMonth_(month);
  const logs = readLogObjects_();
  const summary = buildMonthlySummaryFromLogs_(target, logs);
  writeMonthlySummary_(summary);
  return summary;
}

function buildMonthlySummaryFromLogs_(target, logs) {
  const summary = createEmptySummary_(target);

  logs.forEach(function (log) {
    if (log.month !== target.monthValue) {
      return;
    }

    if (log.type === APP_CONFIG.lessonType) {
      aggregateLesson_(summary, log);
      return;
    }

    if (log.type === APP_CONFIG.workType) {
      aggregateWork_(summary, log);
    }
  });

  finalizeSummary_(summary);
  summary.salarySummary = buildSalarySummaryFromLogs_(target, logs);
  // Reuse the same sheet read. Send monthly amounts and worked dates only.
  const groups = new Map();
  const days = new Set();
  const first = Math.min(target.year * 12 + target.monthNumber - 6, target.year * 12);
  for (const log of logs) {
    if (log.isActive || !log.dateIso || log.month > target.monthValue) continue;
    days.add(log.dateIso);
    const [y,m] = log.month.split('-').map(Number);
    if (y*12 + m-1 < first) continue;
    if (!groups.has(log.month)) groups.set(log.month, []);
    groups.get(log.month).push(log);
  }
  summary.workedDates = Array.from(days);
  summary.monthlyPay = Array.from(groups, ([month, entries]) => [month,
    month === target.monthValue ? summary.salarySummary.totalPay :
      buildSalarySummaryFromLogs_(parseMonth_(month),entries).totalPay]);
  return summary;
}

function buildSalarySummary_(month) {
  const target = parseMonth_(month);
  return buildSalarySummaryFromLogs_(target, readLogObjects_());
}

function buildSalarySummaryFromLogs_(target, logs) {
  let weightedMinutes = 0;
  const summary = {
    month: target.monthValue,
    monthLabel: target.monthLabel,
    lessonKoma: 0,
    normalLessonKoma: 0,
    campLessonKoma: 0,
    workMinutes: 0,
    workHours: '0.00',
    lessonPay: 0,
    workPay: 0,
    totalPay: 0,
    lessonPayPerKoma: APP_CONFIG.lessonPayPerKoma,
    campLessonPayPerKoma: APP_CONFIG.campLessonPayPerKoma,
    workHourlyPay: APP_CONFIG.workHourlyPay,
  };

  logs.forEach(function (log) {
    if (log.month !== target.monthValue) {
      return;
    }

    // Historical rows may have only some of N–P. A stored zero is a valid rate.
    const [regular, camp, hourly] = defaultRates_().map((fallback, i) => {
      const value = log.rates && log.rates[i];
      return Number.isInteger(value) && value >= 0 && value <= 999999 ? value : fallback;
    });
    if (log.type === APP_CONFIG.lessonType) {
      const contents = extractLessonContents_(log);
      contents.forEach(function (content) {
        const category = getLessonBillingCategory_(content);
        summary.lessonKoma += 1;
        if (category === 'キャンプ') {
          summary.campLessonKoma += 1;
          summary.lessonPay += camp;
        } else if (category === '通常コマ') {
          summary.normalLessonKoma += 1;
          summary.lessonPay += regular;
        }
      });
      return;
    }

    if (log.type === APP_CONFIG.workType && log.end) {
      let minutes = Number(log.minutes || 0);
      if (!minutes && log.start && log.end) {
        const startAt = buildDateTime_(log.dateIso, log.start);
        const endAt = buildDateTime_(log.dateIso, log.end);
        if (startAt && endAt) {
          if (endAt.getTime() < startAt.getTime()) {
            endAt.setDate(endAt.getDate() + 1);
          }
          minutes = Math.round((endAt.getTime() - startAt.getTime()) / 60000);
        }
      }
      summary.workMinutes += minutes;
      weightedMinutes += minutes * hourly;
    }
  });

  summary.workHours = roundHours_(summary.workMinutes).toFixed(2);
  summary.workPay = Math.round(weightedMinutes / 60);
  summary.totalPay = summary.lessonPay + summary.workPay;
  return summary;
}

function ensureSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName(APP_CONFIG.logSheetName) || ss.insertSheet(APP_CONFIG.logSheetName);
  const summarySheet = ss.getSheetByName(APP_CONFIG.summarySheetName) || ss.insertSheet(APP_CONFIG.summarySheetName);
  prepareLogSheet_(logSheet, false);
  prepareSummarySheet_(summarySheet, false);
}

function prepareLogSheet_(sheet, forceFormatting) {
  const isEmpty = sheet.getLastRow() === 0;
  if (isEmpty) {
    sheet.appendRow(APP_CONFIG.headers);
  } else if (forceFormatting) {
    sheet.getRange(1, 1, 1, APP_CONFIG.headers.length).setValues([APP_CONFIG.headers]);
  }
  if (isEmpty || forceFormatting) {
    sheet.setFrozenRows(1);
    applySheetFormats_();
  }
}

function prepareSummarySheet_(sheet, forceFormatting) {
  const isEmpty = sheet.getLastRow() === 0;
  if (isEmpty) {
    sheet.getRange(1, 1, 1, 2).setValues([['項目', '値']]);
  }
  if (isEmpty || forceFormatting) {
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, 8);
  }
}

function getWorkQuickItems_() {
  const stored = PropertiesService.getUserProperties().getProperty(APP_CONFIG.workQuickItemsPropertyKey);
  if (!stored) {
    return APP_CONFIG.defaultWorkQuickItems.slice();
  }

  try {
    const parsed = JSON.parse(stored);
    return normalizeWorkQuickItems_(parsed);
  } catch (error) {
    return APP_CONFIG.defaultWorkQuickItems.slice();
  }
}

function normalizeWorkQuickItems_(items) {
  if (!Array.isArray(items)) {
    throw new Error('クイック入力の形式が正しくありません');
  }

  const seen = {};
  const normalized = [];
  items.forEach(function (item) {
    const text = trim_(item);
    if (!text || seen[text]) {
      return;
    }
    seen[text] = true;
    normalized.push(text.slice(0, 40));
  });

  return normalized.slice(0, APP_CONFIG.maxWorkQuickItems);
}

function normalizeLessonItems_(items) {
  if (!Array.isArray(items)) {
    throw new Error('コマ内容を選択してください');
  }

  return items.map(function (item) {
    return normalizeLessonContent_(item);
  });
}

function getLessonCategoryByItems_(items) {
  const categories = items.map(function (item) {
    return getLessonBillingCategory_(item);
  });

  if (categories.some(function (category) {
    return category === 'その他・要確認';
  })) {
    return 'その他・要確認';
  }

  const hasCamp = categories.some(function (category) {
    return category === 'キャンプ';
  });
  const hasNormal = categories.some(function (category) {
    return category === '通常コマ';
  });

  if (hasCamp && !hasNormal) {
    return 'キャンプ';
  }
  return '通常コマ';
}

function normalizeLessonContent_(value) {
  const text = trim_(value);
  const normalized = APP_CONFIG.lessonContentAliases[text] || text;
  if (!APP_CONFIG.lessonItemOptions.includes(normalized)) {
    throw new Error('コマ内容を選択してください');
  }
  return normalized;
}

function getLessonBillingCategory_(content) {
  return APP_CONFIG.lessonBillingRules[normalizeLessonContent_(content)] || 'その他・要確認';
}

function extractLessonContents_(log) {
  const expectedKoma = Number(log.koma || 0);
  const values = String(log.content || '')
    .split('/')
    .map(function (item) {
      return trim_(item);
    })
    .filter(Boolean)
    .map(function (item) {
      const normalized = APP_CONFIG.lessonContentAliases[item] || item;
      return APP_CONFIG.lessonItemOptions.includes(normalized) ? normalized : '';
    })
    .filter(Boolean);

  if (values.length > 0) {
    return expectedKoma > 0 ? values.slice(0, expectedKoma) : values;
  }

  if (APP_CONFIG.lessonCategories.includes(log.category) || log.category === 'キャンプ10時') {
    const fallback = getFallbackLessonContent_(log.category);
    return Array.from({ length: expectedKoma }, function () {
      return fallback;
    });
  }

  return [];
}

function getFallbackLessonContent_(category) {
  if (category === 'キャンプ' || category === 'キャンプ10時') return 'キャンプ';
  if (category === 'その他・要確認') return 'その他・要確認';
  return 'CB';
}

function getLogSheet_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(APP_CONFIG.logSheetName);
}

function getSummarySheet_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(APP_CONFIG.summarySheetName);
}

function applySheetFormats_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(APP_CONFIG.logSheetName);
  if (!sheet) {
    return;
  }
  const dataRows = Math.max(sheet.getLastRow() - 1, 1);
  sheet.getRange(2, COL.date, dataRows, 1).setNumberFormat('yyyy/mm/dd');
  sheet.getRange(2, COL.minutes, dataRows, 1).setNumberFormat('0');
  sheet.getRange(2, COL.hours, dataRows, 1).setNumberFormat('0.00');
  sheet.getRange(2, COL.createdAt, dataRows, 2).setNumberFormat('yyyy/mm/dd hh:mm');
  sheet.autoResizeColumns(1, APP_CONFIG.headers.length);
}

function applyLogRowFormats_(sheet, rowNumber) {
  sheet.getRange(rowNumber, 1, 1, APP_CONFIG.headers.length).setNumberFormats([[
    '@',
    '@',
    'yyyy/mm/dd',
    '@',
    '@',
    '@',
    '@',
    '0',
    '0',
    '0.00',
    '@',
    'yyyy/mm/dd hh:mm',
    'yyyy/mm/dd hh:mm',
  ]]);
}

const TRIAL_HEADER = '体験会開始時刻';
const TRIAL_COLUMN = APP_CONFIG.headers.length + RATE_HEADERS.length + 1;

function trialValue_(items, times) {
  if (!items.includes('体験会')) return '';
  return JSON.stringify(items.map(function (item, index) {
    if (item !== '体験会') return '';
    const value = Array.isArray(times) && times[index];
    if (!/^(?:[01]\d|2[0-3]):[0-5]\d$/.test(value)) throw new Error('体験会の開始時刻を入力してください');
    return value;
  }));
}

function ensureTrialColumn_(sheet) {
  const width = sheet.getMaxColumns();
  if (width < TRIAL_COLUMN) sheet.insertColumnsAfter(width, TRIAL_COLUMN - width);
  const header = sheet.getRange(1, TRIAL_COLUMN);
  if (header.getValue() === TRIAL_HEADER) return;
  if (!sheet.getRange(1, TRIAL_COLUMN, sheet.getLastRow(), 1).isBlank()) {
    throw new Error('勤怠ログのQ列に別のデータがあります。体験会の保存を中止しました');
  }
  header.setValue(TRIAL_HEADER);
}

function appendLogRow_(sheet, values, trialValue) {
  // Preserve the rate at registration, even if the log is edited later.
  const width = APP_CONFIG.headers.length;
  const required = width + RATE_HEADERS.length;
  const columns = sheet.getMaxColumns();
  if (columns < required) sheet.insertColumnsAfter(columns, required - columns);
  const headers = sheet.getRange(1, width + 1, 1, RATE_HEADERS.length);
  if (!headers.getValues()[0].every((value, i) => value === RATE_HEADERS[i])) {
    if (!sheet.getRange(1, width + 1, sheet.getLastRow(), RATE_HEADERS.length).isBlank()) {
      throw new Error('勤怠ログのN〜P列に単価保存用の空き列が必要です');
    }
    headers.setValues([RATE_HEADERS]);
  }
  const rowNumber = sheet.getLastRow() + 1;
  const record = values.concat(readSettings_().rates);
  if (trialValue) {
    ensureTrialColumn_(sheet);
    record.push(trialValue);
  }
  sheet.getRange(rowNumber, 1, 1, record.length).setValues([record]);
  return rowNumber;
}

function readLogObjects_() {
  const sheet = getLogSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return [];
  }

  const width = APP_CONFIG.headers.length;
  const columns = Math.min(sheet.getMaxColumns(), TRIAL_COLUMN);
  const rows = sheet.getRange(1, 1, lastRow, columns).getValues();
  const headers = rows.shift();
  const hasRates = RATE_HEADERS.every((name, i) => headers[width + i] === name);
  return rows
    .map(function (values, index) {
      const log = rowToLog_(hasRates ? values : values.slice(0, width), index + 2);
      log.trialTimes = [];
      if (headers[TRIAL_COLUMN-1] === TRIAL_HEADER && values[TRIAL_COLUMN-1]) {
        try {
          const times = JSON.parse(values[TRIAL_COLUMN-1]);
          if (Array.isArray(times)) log.trialTimes = times;
        } catch (error) { /* Missing times are flagged in monthly reports. */ }
      }
      return log;
    })
    .filter(function (log) {
      return Boolean(log.id);
    });
}

function rowToLog_(values, rowNumber) {
  const dateValue = values[COL.date - 1];
  const createdAt = values[COL.createdAt - 1];
  const updatedAt = values[COL.updatedAt - 1];
  const minutes = toNumberOrBlank_(values[COL.minutes - 1]);
  const hours = toNumberOrBlank_(values[COL.hours - 1]);

  return {
    rates: values.slice(APP_CONFIG.headers.length, APP_CONFIG.headers.length + RATE_HEADERS.length),
    rowNumber: rowNumber,
    id: String(values[COL.id - 1] || ''),
    type: String(values[COL.type - 1] || ''),
    dateIso: formatValueDate_(dateValue, 'yyyy-MM-dd'),
    dateDisplay: formatValueDate_(dateValue, 'yyyy/MM/dd'),
    month: formatValueDate_(dateValue, 'yyyy-MM'),
    start: formatTimeValue_(values[COL.start - 1]),
    end: formatTimeValue_(values[COL.end - 1]),
    content: String(values[COL.content - 1] || ''),
    category: values[COL.category - 1] === 'その他MTGなど' ? 'その他' : String(values[COL.category - 1] || ''),
    legacyCategory: values[COL.category - 1] === 'その他MTGなど',
    koma: toNumberOrBlank_(values[COL.koma - 1]),
    minutes: minutes,
    hours: hours === '' ? '' : Number(hours).toFixed(2),
    note: String(values[COL.note - 1] || ''),
    createdDisplay: formatValueDate_(createdAt, 'yyyy/MM/dd HH:mm'),
    updatedDisplay: formatValueDate_(updatedAt, 'yyyy/MM/dd HH:mm'),
    sortTime: Math.max(dateValueToMillis_(updatedAt), dateValueToMillis_(createdAt), rowNumber),
    isActive: values[COL.type - 1] === APP_CONFIG.workType && Boolean(values[COL.start - 1]) && !values[COL.end - 1],
  };
}

function getRecentLogs_(limit) {
  return readLogObjects_()
    .sort(function (a, b) {
      return (b.sortTime - a.sortTime) || (b.rowNumber - a.rowNumber);
    })
    .slice(0, limit || 5);
}

function toClientLog_(log) {
  return {
    trialTimes: log.trialTimes || [],
    id: log.id,
    type: log.type,
    dateIso: log.dateIso,
    dateDisplay: log.dateDisplay,
    month: log.month,
    start: log.start,
    end: log.end,
    content: log.content,
    category: log.category,
    koma: log.koma,
    minutes: log.minutes,
    hours: log.hours,
    note: log.note,
    createdDisplay: log.createdDisplay,
    updatedDisplay: log.updatedDisplay,
    lessonItems: log.type === APP_CONFIG.lessonType ? extractLessonContents_(log) : [],
    isActive: log.isActive,
  };
}

function getLogSortMinutes_(log) {
  const normalized = normalizeTimeText_(log.start || log.end || '');
  if (!normalized) {
    return -1;
  }
  const parts = normalized.split(':').map(Number);
  return parts[0] * 60 + parts[1];
}

function findActiveWork_() {
  const activeRow = findActiveWorkRow_();
  return activeRow ? toClientLog_(rowToLog_(activeRow.values, activeRow.rowNumber)) : null;
}

function findActiveWorkFromLogs_(logs) {
  const active = logs.find(function (log) {
    return log.isActive;
  });
  return active ? toClientLog_(active) : null;
}

function findActiveWorkRow_() {
  const sheet = getLogSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return null;
  }

  const values = sheet.getRange(2, 1, lastRow - 1, APP_CONFIG.headers.length).getValues();
  for (let i = 0; i < values.length; i += 1) {
    const row = values[i];
    if (row[COL.type - 1] === APP_CONFIG.workType && row[COL.start - 1] && !row[COL.end - 1]) {
      return {
        rowNumber: i + 2,
        values: row,
      };
    }
  }
  return null;
}

function hasOtherActiveWork_(excludeId) {
  const sheet = getLogSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return false;
  }

  return sheet
    .getRange(2, 1, lastRow - 1, APP_CONFIG.headers.length)
    .getValues()
    .some(function (row) {
      return row[COL.type - 1] === APP_CONFIG.workType &&
        row[COL.start - 1] &&
        !row[COL.end - 1] &&
        String(row[COL.id - 1]) !== String(excludeId);
    });
}

function findRowById_(id) {
  const sheet = getLogSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return null;
  }

  const values = sheet.getRange(2, 1, lastRow - 1, APP_CONFIG.headers.length).getValues();
  for (let i = 0; i < values.length; i += 1) {
    if (String(values[i][COL.id - 1]) === String(id)) {
      return {
        rowNumber: i + 2,
        values: values[i],
      };
    }
  }
  return null;
}

function createEmptySummary_(target) {
  return {
    month: target.monthValue,
    monthLabel: target.monthLabel,
    normalKoma: 0,
    campKoma: 0,
    camp10Koma: 0,
    otherConfirmKoma: 0,
    lessonTotalKoma: 0,
    trials: {},
    workMinutes: Object.fromEntries(APP_CONFIG.workCategories.map(name => [name, 0])),
    workHours: Object.fromEntries(APP_CONFIG.workCategories.map(name => [name, '0.00'])),
    workTotalMinutes: 0,
    workTotalHours: '0.00',
    unclassifiedCount: 0,
    unfinishedCount: 0,
    otherConfirmCount: 0,
    details: [],
    confirmNotes: [],
    warnings: [],
  };
}

function aggregateLesson_(summary, log) {
  const contents = extractLessonContents_(log);
  if (contents.length === 0) {
    summary.unclassifiedCount += 1;
    summary.confirmNotes.push('未分類: ' + log.dateDisplay + ' レッスン ' + (log.content || '内容なし'));
    return;
  }

  contents.forEach(function (content, index) {
    if (content === '体験会') {
      const time = (log.trialTimes || [])[index] || '';
      if (!summary.trials[log.dateIso]) summary.trials[log.dateIso] = [];
      summary.trials[log.dateIso].push(time);
      if (!time) summary.confirmNotes.push(log.dateDisplay + ' 履歴で体験会の開始時刻を入力してください');
    }
    const category = getLessonBillingCategory_(content);
    if (category === '通常コマ') {
      summary.normalKoma += 1;
    } else if (category === 'キャンプ') {
      summary.campKoma += 1;
      summary.camp10Koma = summary.campKoma;
    } else if (category === 'その他・要確認') {
      summary.otherConfirmKoma += 1;
      summary.otherConfirmCount += 1;
      summary.confirmNotes.push('その他・要確認: ' + log.dateDisplay + ' ' + content + noteSuffix_(log.note));
    }
  });
}

function aggregateWork_(summary, log) {
  if (!log.end) {
    summary.unfinishedCount += 1;
    summary.confirmNotes.push('終了漏れ: ' + log.dateDisplay + ' ' + (log.start || '--:--') + '開始 ' + (log.content || '内容未入力'));
    return;
  }

  if (!APP_CONFIG.workCategories.includes(log.category)) {
    summary.unclassifiedCount += 1;
    summary.confirmNotes.push('未分類: ' + log.dateDisplay + ' 講師外業務 ' + (log.content || '内容なし'));
    return;
  }

  let minutes = Number(log.minutes || 0);
  if (!minutes && log.start && log.end) {
    const startAt = buildDateTime_(log.dateIso, log.start);
    const endAt = buildDateTime_(log.dateIso, log.end);
    if (startAt && endAt) {
      if (endAt.getTime() < startAt.getTime()) {
        endAt.setDate(endAt.getDate() + 1);
      }
      minutes = Math.round((endAt.getTime() - startAt.getTime()) / 60000);
    }
  }
  if (log.legacyCategory) summary.confirmNotes.push(log.dateDisplay + ' 旧分類「その他MTGなど」は「その他」に集計。必要に応じ履歴で分類を変更してください');
  summary.workMinutes[log.category] += minutes;
  summary.details.push({
    date: log.dateDisplay,
    shortDate: shortDate_(log.dateIso),
    start: log.start,
    end: log.end,
    content: log.content,
    category: log.category,
    minutes: minutes,
    hours: roundHours_(minutes).toFixed(2),
    note: log.note,
  });
}

function finalizeSummary_(summary) {
  summary.camp10Koma = summary.campKoma;
  summary.lessonTotalKoma = summary.normalKoma + summary.campKoma;

  APP_CONFIG.workCategories.forEach(function (category) {
    const minutes = summary.workMinutes[category] || 0;
    summary.workTotalMinutes += minutes;
    summary.workHours[category] = roundHours_(minutes).toFixed(2);
  });
  summary.workTotalHours = roundHours_(summary.workTotalMinutes).toFixed(2);

  if (summary.otherConfirmCount > 0) {
    summary.warnings.push('その他・要確認のレッスンがあります 内容を確認してください');
  }
  if (summary.unfinishedCount > 0) {
    summary.warnings.push('終了漏れの講師外業務があります 勤怠ログを確認してください');
  }
  if (summary.unclassifiedCount > 0) {
    summary.warnings.push('未分類のログがあります 分類を確認してください');
  }
}

function writeMonthlySummary_(summary) {
  const sheet = getSummarySheet_();
  sheet.getDataRange().clearContent();

  const rows = [
    ['項目', '値'],
    ['対象月', summary.monthLabel],
    ['通常コマ数', summary.normalKoma],
    ['キャンプコマ数', summary.campKoma],
    ['レッスン合計コマ数', summary.lessonTotalKoma],
    ['要確認コマ数', summary.otherConfirmKoma],
    ['教材開発時間', summary.workHours['教材開発']],
    ['SNS時間', summary.workHours.SNS],
    ['研修時間', summary.workHours['研修']],
    ...['カスタマーサポート','MTG','その他'].map(name => [name+'時間',summary.workHours[name]]),
    ['講師外業務合計時間', summary.workTotalHours],
    ['未分類件数', summary.unclassifiedCount],
    ['終了漏れ件数', summary.unfinishedCount],
  ];

  const salaryStart = rows.length + 1;
  if (summary.salarySummary) {
    rows.push(['レッスン分給与', summary.salarySummary.lessonPay]);
    rows.push(['講師外業務分給与', summary.salarySummary.workPay]);
    rows.push(['給与見込み合計', summary.salarySummary.totalPay]);
  }

  if (summary.confirmNotes.length > 0) {
    rows.push([]);
    rows.push(['要確認メモ']);
    summary.confirmNotes.forEach(function (note) {
      rows.push([note]);
    });
  }

  const width = Math.max.apply(null, rows.map(function (row) {
    return row.length;
  }));
  const padded = rows.map(function (row) {
    const copy = row.slice();
    while (copy.length < width) {
      copy.push('');
    }
    return copy;
  });

  sheet.getRange(1, 1, padded.length, width).setValues(padded);
  if (summary.salarySummary) sheet.getRange(salaryStart, 2, 3, 1).setNumberFormat('#,##0');
  sheet.getRange(1, 1, 1, width).setFontWeight('bold');
}

function parseMonth_(month) {
  const match = String(month || '').match(/^(\d{4})-(\d{2})$/);
  if (!match) {
    throw new Error('対象月を選択してください');
  }
  const year = Number(match[1]);
  const monthNumber = Number(match[2]);
  if (monthNumber < 1 || monthNumber > 12) {
    throw new Error('対象月が正しくありません');
  }
  return {
    year: year,
    monthNumber: monthNumber,
    monthValue: match[1] + '-' + match[2],
    monthLabel: year + '年' + monthNumber + '月',
  };
}

function parseDateInput_(value) {
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) {
    return dateOnly_(value);
  }

  const match = String(value || '').match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (!match) {
    return null;
  }
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const parsed = new Date(year, month - 1, day);
  if (parsed.getFullYear() !== year || parsed.getMonth() !== month - 1 || parsed.getDate() !== day) {
    return null;
  }
  return parsed;
}

function parseLocalDateTime_(value) {
  const match = String(value || '').match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})(?::(\d{2}))?$/);
  if (!match) {
    throw new Error('終了時刻を読み取れませんでした');
  }
  const date = parseDateInput_(match[1] + '-' + match[2] + '-' + match[3]);
  const hour = Number(match[4]);
  const minute = Number(match[5]);
  const second = Number(match[6] || 0);
  if (!date || hour > 23 || minute > 59 || second > 59) {
    throw new Error('終了時刻を読み取れませんでした');
  }
  return new Date(date.getFullYear(), date.getMonth(), date.getDate(), hour, minute, second);
}

function buildDateTime_(dateValue, timeValue) {
  const date = parseDateInput_(formatValueDate_(dateValue, 'yyyy-MM-dd'));
  const time = normalizeTimeText_(timeValue);
  if (!date || !time) {
    return null;
  }
  const parts = time.split(':').map(Number);
  return new Date(date.getFullYear(), date.getMonth(), date.getDate(), parts[0], parts[1], 0, 0);
}

function normalizeTimeText_(value) {
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) {
    return formatDate_(value, 'HH:mm');
  }

  const match = String(value || '').trim().match(/^(\d{1,2}):(\d{2})$/);
  if (!match) {
    return '';
  }
  const hour = Number(match[1]);
  const minute = Number(match[2]);
  if (hour < 0 || hour > 23 || minute < 0 || minute > 59) {
    return '';
  }
  return String(hour).padStart(2, '0') + ':' + String(minute).padStart(2, '0');
}

function assertInList_(value, list, label) {
  const text = trim_(value);
  if (!list.includes(text)) {
    throw new Error(label + 'を選択してください');
  }
  return text;
}

function withLock_(callback) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    return callback();
  } finally {
    lock.releaseLock();
  }
}

function createId_() {
  return formatDate_(new Date(), 'yyyyMMddHHmmss') + '-' + Math.floor(Math.random() * 100000);
}

function dateOnly_(date) {
  return new Date(date.getFullYear(), date.getMonth(), date.getDate());
}

function formatDate_(date, pattern) {
  return Utilities.formatDate(date, APP_CONFIG.timeZone, pattern);
}

function formatValueDate_(value, pattern) {
  if (!value) {
    return '';
  }
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) {
    return formatDate_(value, pattern);
  }
  const parsed = parseDateInput_(value);
  return parsed ? formatDate_(parsed, pattern) : String(value);
}

function formatTimeValue_(value) {
  if (!value) {
    return '';
  }
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) {
    return formatDate_(value, 'HH:mm');
  }
  return normalizeTimeText_(value) || String(value);
}

function shortDate_(dateIso) {
  const match = String(dateIso || '').match(/^\d{4}-(\d{2})-(\d{2})$/);
  if (!match) {
    return '';
  }
  return Number(match[1]) + '/' + Number(match[2]);
}

function toNumberOrBlank_(value) {
  if (value === '' || value === null || typeof value === 'undefined') {
    return '';
  }
  const number = Number(value);
  return isNaN(number) ? '' : number;
}

function dateValueToMillis_(value) {
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) {
    return value.getTime();
  }
  const parsed = new Date(String(value || ''));
  return isNaN(parsed.getTime()) ? 0 : parsed.getTime();
}

function roundHours_(minutes) {
  return Math.round((Number(minutes || 0) / 60) * 100) / 100;
}

function trim_(value) {
  return String(value || '').trim();
}

function noteSuffix_(note) {
  return note ? ' / メモ: ' + note : '';
}
