(() => {
  "use strict";

  const DAILY_SHEET_NAME = /^\d{2}\.\d{2}\.\d{4}\.?$/;
  const REPORT_SHEET_NAME = /^(Звіт за|Місячний звіт за)\s+(\d{2})\.(\d{4})\.?$/;
  const STATUS_SHOWS_FIELDS = new Set(["погоджено", "потребує уточнення"]);
  const DAILY_TABLE_RANGE = "B5:S500";
  const DAILY_GRAY_FILL_COLOR = "#E7E6E6";
  const DAILY_GRAY_FONT_COLOR = "#666666";
  const DAILY_GRAY_HIGHLIGHT_FORMULA =
    '=AND($C5<>"",OR($I5="",IFERROR(NUMBERVALUE($I5,","," ")=0,FALSE)),OR($N5="",IFERROR(NUMBERVALUE($N5,","," ")=0,FALSE)))';
  const DATE_RANGE = "H5:H500";
  const DAILY_PROTECTION_PASSWORD = "0147";
  const WORKERS_SHEET_NAME = "Робочі";
  const WORKERS_NAME_RANGE = "B4:B500";
  const WORKERS_SERVICE_RANGE = "C4:C500";
  const SERVICES_SHEET_NAME = "Послуги";
  const SERVICES_LIST_RANGE = "B4:B500";
  const WORKERS_SERVICE_LIST_SOURCE = "='Послуги'!$B$4:$B$500";

  const stateElement = document.getElementById("state");
  const retryButton = document.getElementById("retry");
  const periodReportButton = document.getElementById("periodReport");
  const instructionsButton = document.getElementById("loadInstructions");
  const subscribedSheetNames = new Set();
  const pendingSheetNames = new Set();
  let worksheetDeleteSubscribed = false;
  let fullSynchronizationPending = false;
  let synchronizationRunning = false;
  let internalUpdateInProgress = false;
  let workersSheetSubscribed = false;
  let workerSortPending = false;
  let workerSortRunning = false;
  let workerServicesRestorationStarted = false;
  let periodReportSubscribed = false;
  let periodReportRefreshRunning = false;
  const grayHighlightRuleConfigured = new Set();
  let operationStage = "запуск";

  function setState(message, isError = false) {
    stateElement.textContent = message;
    stateElement.classList.toggle("error", isError);
  }

  async function withInternalUpdate(operation) {
    const previousState = internalUpdateInProgress;
    internalUpdateInProgress = true;
    try {
      return await operation();
    } finally {
      internalUpdateInProgress = previousState;
      if (!internalUpdateInProgress && workerSortPending && !workerSortRunning) {
        void drainWorkerSortQueue();
      }
    }
  }

  function text(value) {
    return value === null || value === undefined ? "" : String(value);
  }

  function normalized(value) {
    return text(value).trim().toLowerCase().replace(/\s+/g, " ");
  }

  function isDailySheetName(name) {
    return DAILY_SHEET_NAME.test(text(name).trim());
  }

  // Берёт дату из имени листа, например 01.07.2026 -> число даты Excel.
  function sheetDateSerial(name) {
    const match = /^(\d{2})\.(\d{2})\.(\d{4})\.?$/.exec(text(name).trim());
    if (!match) {
      return null;
    }

    const year = Number(match[3]);
    const month = Number(match[2]);
    const day = Number(match[1]);
    const date = Date.UTC(year, month - 1, day);
    return Number.isFinite(date) ? Math.floor(date / 86400000) + 25569 : null;
  }

  function dateNumberFormats() {
    return Array.from({ length: 496 }, () => ["dd.mm.yyyy"]);
  }

  function dailyDateParts(name) {
    const match = /^(\d{2})\.(\d{2})\.(\d{4})\.?$/.exec(text(name).trim());
    if (!match) {
      return null;
    }

    const day = Number(match[1]);
    const month = Number(match[2]);
    const year = Number(match[3]);
    if (month < 1 || month > 12 || day < 1 || day > 31) {
      return null;
    }

    return { day, month, year, label: `${String(month).padStart(2, "0")}.${year}` };
  }

  function cellDateSerial(value) {
    if (typeof value === "number" && Number.isFinite(value)) {
      return Math.floor(value);
    }

    const match = /^(\d{2})[.-](\d{2})[.-](\d{4})\.?$/.exec(text(value).trim());
    if (!match) {
      return null;
    }

    const year = Number(match[3]);
    const month = Number(match[2]);
    const day = Number(match[1]);
    if (month < 1 || month > 12 || day < 1 || day > 31) {
      return null;
    }

    return Math.floor(Date.UTC(year, month - 1, day) / 86400000) + 25569;
  }

  function reportDateLabel(serial) {
    const date = new Date((serial - 25569) * 86400000);
    return `${String(date.getUTCDate()).padStart(2, "0")}.${String(date.getUTCMonth() + 1).padStart(2, "0")}.${date.getUTCFullYear()}`;
  }

  function addressTouchesPeriodDates(address) {
    const rawAddress = text(address).replace(/\$/g, "");
    const lastSheetSeparator = rawAddress.lastIndexOf("!");
    const rangeAddress = lastSheetSeparator >= 0
      ? rawAddress.slice(lastSheetSeparator + 1)
      : rawAddress;
    const parts = rangeAddress.split(":");
    const start = parseCellAddress(parts[0]);
    const end = parseCellAddress(parts[1] || parts[0]);
    if (!start || !end) {
      return true;
    }

    const firstColumn = Math.min(start.column, end.column);
    const lastColumn = Math.max(start.column, end.column);
    const firstRow = Math.min(start.row, end.row);
    const lastRow = Math.max(start.row, end.row);
    return firstColumn <= 5 && lastColumn >= 2 && firstRow <= 3 && lastRow >= 3;
  }

  function isExactCellAddress(address, expectedAddress) {
    const rawAddress = text(address).replace(/\$/g, "").trim();
    const lastSheetSeparator = rawAddress.lastIndexOf("!");
    const cellAddress = lastSheetSeparator >= 0
      ? rawAddress.slice(lastSheetSeparator + 1)
      : rawAddress;
    return cellAddress.toUpperCase() === expectedAddress.toUpperCase();
  }

  function reportPeriodFromName(name) {
    const match = REPORT_SHEET_NAME.exec(text(name).trim());
    if (!match) {
      return null;
    }

    const month = Number(match[2]);
    const year = Number(match[3]);
    if (month < 1 || month > 12) {
      return null;
    }

    return {
      month,
      year,
      label: `${String(month).padStart(2, "0")}.${year}`,
      legacy: match[1] === "Місячний звіт за",
    };
  }

  function reportName(period) {
    return `Звіт за ${period.label}`;
  }

  function surnameKey(value) {
    const trimmed = text(value).trim();
    return (trimmed.split(/\s+/)[0] || "").toLocaleLowerCase("uk");
  }

  // Считает пустое значение, 0 и текст «0,00» нулевыми часами.
  function isZeroOrBlankHour(value) {
    const rawValue = text(value).trim();
    if (rawValue === "") {
      return true;
    }

    const numberValue = Number(rawValue.replace(",", "."));
    return Number.isFinite(numberValue) && numberValue === 0;
  }

  function numericValue(value) {
    if (isZeroOrBlankHour(value)) {
      return 0;
    }

    const numberValue = Number(text(value).trim().replace(",", "."));
    return Number.isFinite(numberValue) ? numberValue : 0;
  }

  function hashText(value) {
    let hash = 2166136261;
    for (let index = 0; index < value.length; index += 1) {
      hash ^= value.charCodeAt(index);
      hash = Math.imul(hash, 16777619);
    }
    return (hash >>> 0).toString(16);
  }

  function errorText(error) {
    const message = error && error.message ? error.message : text(error);
    return message || "неизвестная ошибка";
  }

  function statusShowsFields(status) {
    return STATUS_SHOWS_FIELDS.has(normalized(status));
  }

  // Разбирает одну ячейку в адресе Excel, например C5.
  function parseCellAddress(value) {
    const match = /^([A-Z]+)(\d+)$/.exec(text(value).replace(/\$/g, "").toUpperCase());
    if (!match) {
      return null;
    }

    let column = 0;
    for (const letter of match[1]) {
      column = column * 26 + letter.charCodeAt(0) - 64;
    }

    return { column, row: Number(match[2]) };
  }

  // Проверяет, пересекает ли изменение статус или входные данные дневного листа.
  function addressTouchesWatchedCells(address) {
    const rawAddress = text(address).replace(/\$/g, "");
    const lastSheetSeparator = rawAddress.lastIndexOf("!");
    const rangeAddress = lastSheetSeparator >= 0
      ? rawAddress.slice(lastSheetSeparator + 1)
      : rawAddress;
    const parts = rangeAddress.split(":");
    const start = parseCellAddress(parts[0]);
    const end = parseCellAddress(parts[1] || parts[0]);

    // Если Excel не передал адрес, безопаснее выполнить ограниченную проверку листа.
    if (!start || !end) {
      return true;
    }

    const firstColumn = Math.min(start.column, end.column);
    const lastColumn = Math.max(start.column, end.column);
    const firstRow = Math.min(start.row, end.row);
    const lastRow = Math.max(start.row, end.row);
    const includesStatus = firstColumn <= 3 && lastColumn >= 3 && firstRow <= 1 && lastRow >= 1;
    const includesWorkerRows = firstRow <= 500 && lastRow >= 5;
    const includesReportInput = firstColumn <= 16 && lastColumn >= 3;

    // Отчёт использует ПІБ, ЦФО, услугу, часы и тарифы из C:P.
    // Любое изменение в этом диапазоне должно обновить отчёт.
    return includesStatus || (includesWorkerRows && includesReportInput);
  }

  // Проверяет, относится ли изменение к списку работников на листе «Робочі».
  function addressTouchesWorkerList(address) {
    const rawAddress = text(address).replace(/\$/g, "");
    const lastSheetSeparator = rawAddress.lastIndexOf("!");
    const rangeAddress = lastSheetSeparator >= 0
      ? rawAddress.slice(lastSheetSeparator + 1)
      : rawAddress;
    const parts = rangeAddress.split(":");
    const start = parseCellAddress(parts[0]);
    const end = parseCellAddress(parts[1] || parts[0]);

    // Если Excel не передал адрес, безопаснее проверить список работников.
    if (!start || !end) {
      return true;
    }

    const firstColumn = Math.min(start.column, end.column);
    const lastColumn = Math.max(start.column, end.column);
    const firstRow = Math.min(start.row, end.row);
    const lastRow = Math.max(start.row, end.row);
    return firstColumn <= 2 && lastColumn >= 2 && firstRow <= 500 && lastRow >= 4;
  }

  function hasCellContent(value, formula) {
    return text(formula).trim() !== "" || (value !== null && value !== undefined && text(value).trim() !== "");
  }

  function falseValues(rowCount) {
    return Array.from({ length: rowCount }, () => [false]);
  }

  // Добавляет правило к существующей подсветке, не меняя обычную заливку строк.
  // NUMBERVALUE с запятой распознаёт и число 0, и текстовое значение «0,00».
  function updateDailyGrayHighlight(worksheet, sheetName, rows) {
    if (!Array.isArray(rows) || rows.length === 0 || grayHighlightRuleConfigured.has(sheetName)) {
      return;
    }

    const range = worksheet.getRange(DAILY_TABLE_RANGE);
    const conditionalFormat = range.conditionalFormats.add(Excel.ConditionalFormatType.custom);
    conditionalFormat.custom.rule.formula = DAILY_GRAY_HIGHLIGHT_FORMULA;
    conditionalFormat.custom.format.fill.color = DAILY_GRAY_FILL_COLOR;
    conditionalFormat.custom.format.font.color = DAILY_GRAY_FONT_COLOR;
    grayHighlightRuleConfigured.add(sheetName);
  }

  async function enableLoadOnOpen() {
    if (!Office.addin || !Office.StartupBehavior || typeof Office.addin.setStartupBehavior !== "function") {
      throw new Error("Excel не предоставил настройку запуска при открытии.");
    }

    await Office.addin.setStartupBehavior(Office.StartupBehavior.load);
  }

  async function getDailySheetNames() {
    return Excel.run(async (context) => {
      const worksheets = context.workbook.worksheets;
      worksheets.load("items/name");
      await context.sync();
      return worksheets.items
        .map((worksheet) => worksheet.name)
        .filter(isDailySheetName);
    });
  }

  async function subscribeToDailySheets() {
    const names = await getDailySheetNames();
    const newNames = names.filter((name) => !subscribedSheetNames.has(name));

    if (!worksheetDeleteSubscribed) {
      await Excel.run(async (context) => {
        const worksheetCollection = context.workbook.worksheets;
        if (worksheetCollection.onDeleted && typeof worksheetCollection.onDeleted.add === "function") {
          worksheetCollection.onDeleted.add(() => {
            if (internalUpdateInProgress) {
              return;
            }

            fullSynchronizationPending = true;
            void drainSynchronizationQueue();
          });
        }
        await context.sync();
      });
      worksheetDeleteSubscribed = true;
    }

    if (newNames.length === 0) {
      return names;
    }

    await Excel.run(async (context) => {
      for (const sheetName of newNames) {
        const worksheet = context.workbook.worksheets.getItem(sheetName);
        worksheet.onChanged.add((event) => {
          if (internalUpdateInProgress) {
            return;
          }

          if (!addressTouchesWatchedCells(event && event.address)) {
            return;
          }

          pendingSheetNames.add(sheetName);
          void drainSynchronizationQueue();
        });
        worksheet.onNameChanged.add(() => {
          if (internalUpdateInProgress) {
            return;
          }

          // После переименования старое имя больше нельзя использовать.
          fullSynchronizationPending = true;
          void drainSynchronizationQueue();
        });
      }

      await context.sync();
    });

    newNames.forEach((name) => subscribedSheetNames.add(name));
    return names;
  }

  async function subscribeToPeriodReport() {
    if (periodReportSubscribed) {
      return;
    }

    const subscribed = await Excel.run(async (context) => {
      const report = context.workbook.worksheets.getItemOrNullObject("Звіт за період");
      report.load("isNullObject");
      await context.sync();
      if (report.isNullObject) {
        return false;
      }

      report.onChanged.add((event) => {
        if (internalUpdateInProgress || !addressTouchesPeriodDates(event && event.address)) {
          return;
        }

        // Изменение периода должно сразу пересобрать отчёт из текущих листов.
        fullSynchronizationPending = true;
        void drainSynchronizationQueue();
      });
      if (report.onSelectionChanged && typeof report.onSelectionChanged.add === "function") {
        report.onSelectionChanged.add((event) => {
          void handlePeriodReportSelection(event);
        });
      }
      await context.sync();
      return true;
    });

    periodReportSubscribed = subscribed;
  }

  async function ensureWorkersServiceDropdown() {
    operationStage = "настройка списка услуг";
    return withInternalUpdate(() => Excel.run(async (context) => {
      const workers = context.workbook.worksheets.getItemOrNullObject(WORKERS_SHEET_NAME);
      const services = context.workbook.worksheets.getItemOrNullObject(SERVICES_SHEET_NAME);
      workers.load("isNullObject");
      services.load("isNullObject");
      await context.sync();

      if (workers.isNullObject) {
        throw new Error("Лист «Робочі» не найден.");
      }
      if (services.isNullObject) {
        throw new Error("Лист «Послуги» не найден.");
      }

      const workersProtection = workers.protection;
      const serviceHeader = workers.getRange("C3");
      workersProtection.load("protected");
      serviceHeader.load("values");
      await context.sync();
      const wasProtected = workersProtection.protected;
      if (wasProtected) {
        workersProtection.unprotect(DAILY_PROTECTION_PASSWORD);
        await context.sync();
      }

      try {
        const currentHeader = text(serviceHeader.values[0]?.[0]).trim();
        if (currentHeader === "" || normalized(currentHeader) === normalized("ПІБ")) {
          serviceHeader.values = [["Послуга"]];
        }
        const target = workers.getRange(WORKERS_SERVICE_RANGE);
        target.dataValidation.rule = {
          list: {
            inCellDropDown: true,
            source: WORKERS_SERVICE_LIST_SOURCE,
          },
        };
        target.dataValidation.ignoreBlanks = true;
      } finally {
        if (wasProtected) {
          workersProtection.protect(null, DAILY_PROTECTION_PASSWORD);
        }
        await context.sync();
      }
    }));
  }

  function isWorkerServiceCopy(value, formula, workerName, rowNumber) {
    if (text(value).trim() === workerName) {
      return true;
    }

    const normalizedFormula = text(formula)
      .replace(/\s+/g, "")
      .replace(/\$/g, "")
      .toUpperCase();
    return normalizedFormula === `=B${rowNumber}`;
  }

  async function restoreWorkersServicesOnce() {
    if (workerServicesRestorationStarted) {
      return { restoredRows: 0, missingRows: 0 };
    }
    workerServicesRestorationStarted = true;
    operationStage = "восстановление услуг работников";

    return withInternalUpdate(async () => {
      return Excel.run(async (context) => {
        const workers = context.workbook.worksheets.getItemOrNullObject(WORKERS_SHEET_NAME);
        const services = context.workbook.worksheets.getItemOrNullObject(SERVICES_SHEET_NAME);
        workers.load("isNullObject");
        services.load("isNullObject");
        await context.sync();
        if (workers.isNullObject) {
          return { restoredRows: 0, missingRows: 0 };
        }
        if (services.isNullObject) {
          throw new Error("Лист «Послуги» не найден.");
        }

        const serviceValuesRange = services.getRange(SERVICES_LIST_RANGE);
        const workerNames = workers.getRange(WORKERS_NAME_RANGE);
        const workerServices = workers.getRange(WORKERS_SERVICE_RANGE);
        const protection = workers.protection;
        serviceValuesRange.load("values");
        workerNames.load("values");
        workerServices.load("values,formulas");
        protection.load("protected");
        await context.sync();

        const serviceValues = serviceValuesRange.values
          .map((values) => text(values[0]).trim())
          .filter(Boolean);

        const updates = [];
        let missingRows = 0;
        let serviceIndex = 0;
        for (let index = 0; index < workerNames.values.length; index += 1) {
          const workerName = text(workerNames.values[index]?.[0]).trim();
          if (!workerName) {
            continue;
          }

          const rowNumber = index + 4;
          const currentValue = workerServices.values[index]?.[0];
          const currentFormula = workerServices.formulas[index]?.[0];
          const currentIsEmpty = text(currentValue).trim() === "" && text(currentFormula).trim() === "";
          const currentIsKnownCopy = isWorkerServiceCopy(currentValue, currentFormula, workerName, rowNumber);
          if (!currentIsEmpty && !currentIsKnownCopy) {
            continue;
          }

          if (serviceValues.length === 0) {
            missingRows += 1;
            continue;
          }

          updates.push({
            rowNumber,
            service: serviceValues[serviceIndex % serviceValues.length],
          });
          serviceIndex += 1;
        }

        if (updates.length === 0) {
          return { restoredRows: 0, missingRows };
        }

        const wasProtected = protection.protected;
        if (wasProtected) {
          protection.unprotect(DAILY_PROTECTION_PASSWORD);
          await context.sync();
        }

        try {
          for (const update of updates) {
            workers.getRange(`C${update.rowNumber}`).values = [[update.service]];
          }
        } finally {
          if (wasProtected) {
            protection.protect(null, DAILY_PROTECTION_PASSWORD);
          }
          await context.sync();
        }

        return { restoredRows: updates.length, missingRows };
      });
    });
  }

  function compareWorkerNames(left, right) {
    return surnameKey(left).localeCompare(surnameKey(right), "uk") ||
      text(left).trim().localeCompare(text(right).trim(), "uk");
  }

  function workerNamesAreSorted(values) {
    let previousName = null;
    let blankSeen = false;

    for (const row of values) {
      const name = text(row[0]).trim();
      if (!name) {
        blankSeen = true;
        continue;
      }
      if (blankSeen || (previousName !== null && compareWorkerNames(previousName, name) > 0)) {
        return false;
      }
      previousName = name;
    }

    return true;
  }

  async function sortWorkersSheet() {
    operationStage = "сортировка списка работников";
    return withInternalUpdate(() => Excel.run(async (context) => {
      const workers = context.workbook.worksheets.getItemOrNullObject(WORKERS_SHEET_NAME);
      workers.load("isNullObject");
      await context.sync();

      if (workers.isNullObject) {
        return;
      }

      const names = workers.getRange(WORKERS_NAME_RANGE);
      const used = workers.getUsedRangeOrNullObject(true);
      const protection = workers.protection;
      names.load("values");
      used.load("isNullObject,rowIndex,columnIndex,rowCount,columnCount");
      protection.load("protected");
      await context.sync();

      if (used.isNullObject || workerNamesAreSorted(names.values)) {
        return;
      }

      const firstDataRow = 3;
      const lastAllowedRow = 499;
      const lastUsedRow = Math.min(lastAllowedRow, used.rowIndex + used.rowCount - 1);
      if (lastUsedRow < firstDataRow) {
        return;
      }

      // Сортируем всю используемую ширину строки, а не только ПІБ и услугу.
      // Поэтому услуги, формулы и скрытые данные остаются у своего работника.
      const lastUsedColumn = Math.max(1, used.columnIndex + used.columnCount - 1);
      const sortRange = workers.getRangeByIndexes(
        firstDataRow,
        0,
        lastUsedRow - firstDataRow + 1,
        lastUsedColumn + 1
      );
      const wasProtected = protection.protected;
      if (wasProtected) {
        protection.unprotect(DAILY_PROTECTION_PASSWORD);
        await context.sync();
      }

      try {
        sortRange.sort.apply(
          [{ key: 1, ascending: true }],
          false,
          false,
          Excel.SortOrientation.rows
        );
      } finally {
        if (wasProtected) {
          protection.protect(null, DAILY_PROTECTION_PASSWORD);
        }
        await context.sync();
      }
    }));
  }

  async function drainWorkerSortQueue() {
    if (workerSortRunning || internalUpdateInProgress) {
      return;
    }

    workerSortRunning = true;
    try {
      while (workerSortPending) {
        workerSortPending = false;
        await sortWorkersSheet();
      }
    } catch (error) {
      console.error("Сбой сортировки списка работников", error);
      setState(`Список работников не отсортирован: ${errorText(error)}`, true);
    } finally {
      workerSortRunning = false;
    }
  }

  async function subscribeToWorkersSheet() {
    if (workersSheetSubscribed) {
      return;
    }

    const subscribed = await Excel.run(async (context) => {
      const workers = context.workbook.worksheets.getItemOrNullObject(WORKERS_SHEET_NAME);
      workers.load("isNullObject");
      await context.sync();
      if (workers.isNullObject) {
        return false;
      }

      workers.onChanged.add((event) => {
        if (workerSortRunning) {
          return;
        }
        if (!addressTouchesWorkerList(event && event.address)) {
          return;
        }

        workerSortPending = true;
        if (!internalUpdateInProgress) {
          void drainWorkerSortQueue();
        }
      });
      await context.sync();
      return true;
    });

    workersSheetSubscribed = subscribed;
  }

  function buildMonthlyRows(sources) {
    const grouped = new Map();
    for (const source of sources) {
      for (const values of source.range.values) {
        const worker = text(values[0]).trim();
        if (!worker) {
          continue;
        }

        const row = {
          date: source.serial,
          worker,
          cfo: text(values[3]).trim(),
          service: text(values[4]).trim(),
          dayHours: numericValue(values[6]),
          dayNet: numericValue(values[7]),
          dayVat: numericValue(values[8]),
          nightHours: numericValue(values[11]),
          nightNet: numericValue(values[12]),
          nightVat: numericValue(values[13]),
        };
        const key = JSON.stringify([
          row.worker,
          row.cfo,
          row.service,
          row.dayNet,
          row.dayVat,
          row.nightNet,
          row.nightVat,
        ]);
        const current = grouped.get(key);
        if (current) {
          current.dayHours += row.dayHours;
          current.nightHours += row.nightHours;
        } else {
          grouped.set(key, row);
        }
      }
    }

    return Array.from(grouped.values()).sort((left, right) =>
      surnameKey(left.worker).localeCompare(surnameKey(right.worker), "uk") ||
      left.worker.localeCompare(right.worker, "uk") ||
      left.cfo.localeCompare(right.cfo, "uk") ||
      left.service.localeCompare(right.service, "uk")
    );
  }

  function buildPeriodRows(sources) {
    const rows = [];
    for (const source of sources) {
      for (const values of source.range.values) {
        const worker = text(values[0]).trim();
        if (!worker || worker.startsWith("#")) {
          continue;
        }

        const dayHours = numericValue(values[6]);
        const dayNet = numericValue(values[7]);
        const dayVat = numericValue(values[8]);
        const nightHours = numericValue(values[11]);
        const nightNet = numericValue(values[12]);
        const nightVat = numericValue(values[13]);
        rows.push({
          date: source.serial,
          worker,
          cfo: text(values[3]).trim(),
          service: text(values[4]).trim(),
          hours: dayHours + nightHours,
          withoutVat: dayHours * dayNet + nightHours * nightNet,
          withVat: dayHours * dayVat + nightHours * nightVat,
        });
      }
    }

    return rows.sort((left, right) =>
      left.date - right.date ||
      surnameKey(left.worker).localeCompare(surnameKey(right.worker), "uk") ||
      left.worker.localeCompare(right.worker, "uk") ||
      left.cfo.localeCompare(right.cfo, "uk") ||
      left.service.localeCompare(right.service, "uk")
    );
  }

  async function handlePeriodReportSelection(event) {
    if (internalUpdateInProgress || !isExactCellAddress(event && event.address, "G3")) {
      return;
    }

    try {
      const triggerText = await Excel.run(async (context) => {
        const report = context.workbook.worksheets.getItem("Звіт за період");
        const triggerCell = report.getRange("G3");
        triggerCell.load("values");
        await context.sync();
        return text(triggerCell.values[0][0]).trim().toLowerCase();
      });

      if (!["сформувати", "сформировать"].includes(triggerText)) {
        return;
      }

      await requestPeriodReportRefresh();
    } catch (error) {
      console.error("Не удалось сформировать отчёт по выбору G3", error);
      setState(`Отчёт за период не сформирован: ${errorText(error)}`, true);
    }
  }

  async function refreshPeriodReport() {
    if (periodReportRefreshRunning) {
      return { status: "busy" };
    }

    periodReportRefreshRunning = true;
    operationStage = "обновление отчёта за период";
    try {
      return await withInternalUpdate(() => Excel.run(async (context) => {
      const worksheets = context.workbook.worksheets;
      worksheets.load("items/name");
      const report = worksheets.getItemOrNullObject("Звіт за період");
      const startCell = report.getRange("B3");
      const endCell = report.getRange("E3");
      const protection = report.protection;
      report.load("isNullObject");
      startCell.load("values");
      endCell.load("values");
      protection.load("protected");
      await context.sync();

      if (report.isNullObject) {
        return { status: "missing-report" };
      }

      const start = cellDateSerial(startCell.values[0][0]);
      const end = cellDateSerial(endCell.values[0][0]);
      if (start === null || end === null || start > end) {
        return { status: "invalid-period" };
      }

      const tables = report.tables;
      tables.load("items");
      const sources = [];
      for (const worksheet of worksheets.items) {
        const date = dailyDateParts(worksheet.name);
        if (!date) {
          continue;
        }

        const serial = sheetDateSerial(worksheet.name);
        if (serial === null || serial < start || serial > end) {
          continue;
        }

        const range = worksheet.getRange("C5:P500");
        range.load("values");
        sources.push({ worksheet, range, serial });
      }

      await context.sync();
      const rows = buildPeriodRows(sources);
      const reportWasProtected = protection.protected;
      if (reportWasProtected) {
        protection.unprotect(DAILY_PROTECTION_PASSWORD);
        await context.sync();
      }

      try {
        report.getRange("A7:G4000").clear(Excel.ClearApplyTo.contents);
        report.getRange("I2:K4000").clear(Excel.ClearApplyTo.contents);
        report.getRange("A1").values = [["Звіт по працівниках за період"]];
        report.getRange("A6:G6").values = [[
          "Дата", "ПІБ", "ЦФО", "Послуга", "Усього годин", "Вартість без ПДВ", "Вартість з ПДВ",
        ]];

        if (rows.length === 0) {
          report.getRange("A7").values = [["Немає даних за вибраний період."]];
        } else {
          report.getRange(`A7:G${rows.length + 6}`).values = rows.map((row) => [
            row.date,
            row.worker,
            row.cfo,
            row.service,
            row.hours,
            row.withoutVat,
            row.withVat,
          ]);
          report.getRange(`A7:A${rows.length + 6}`).numberFormat = rows.map(() => ["dd.mm.yyyy"]);
          report.getRange(`E7:G${rows.length + 6}`).numberFormat = rows.map(() => [
            "#,##0.00", "#,##0.00", "#,##0.00",
          ]);
        }

        const totals = new Map();
        for (const row of rows) {
          const date = new Date((row.date - 25569) * 86400000);
          const label = `${String(date.getUTCMonth() + 1).padStart(2, "0")}.${date.getUTCFullYear()}`;
          const current = totals.get(label);
          if (current) {
            current.hours += row.hours;
            current.withoutVat += row.withoutVat;
          } else {
            totals.set(label, { label, hours: row.hours, withoutVat: row.withoutVat });
          }
        }
        const monthTotals = Array.from(totals.values()).sort((left, right) => left.label.localeCompare(right.label));
        report.getRange("I2:K2").values = [["Місяць", "Години", "Вартість без ПДВ"]];
        if (monthTotals.length > 0) {
          report.getRange(`I3:K${monthTotals.length + 2}`).values = monthTotals.map((item) => [
            item.label, item.hours, item.withoutVat,
          ]);
          report.getRange(`J3:K${monthTotals.length + 2}`).numberFormat = monthTotals.map(() => [
            "#,##0.00", "#,##0.00",
          ]);
        }

        report.getRange("A1:G1").format.font.bold = true;
        report.getRange("A6:G6").format.font.bold = true;
        report.getRange("I2:K2").format.font.bold = true;
        tables.items.forEach((table) => {
          table.clearFilters();
        });
        const reportAutoFilter = report.autoFilter;
        if (reportAutoFilter && typeof reportAutoFilter.clearCriteria === "function") {
          reportAutoFilter.clearCriteria();
        }
      } finally {
        if (reportWasProtected) {
          protection.protect(null, DAILY_PROTECTION_PASSWORD);
        }
        await context.sync();
      }

      const oldSource = worksheets.getItemOrNullObject("_Дані_звіту");
      oldSource.load("isNullObject");
      await context.sync();
      if (!oldSource.isNullObject) {
        const used = oldSource.getUsedRangeOrNullObject(true);
        used.load("isNullObject");
        await context.sync();
        if (!used.isNullObject) {
          used.clear(Excel.ClearApplyTo.contents);
        }
        oldSource.visibility = Excel.SheetVisibility.hidden;
        await context.sync();
      }
      return { status: "updated", rowCount: rows.length, sourceCount: sources.length };
    }));
    } finally {
      periodReportRefreshRunning = false;
    }
  }

  async function requestPeriodReportRefresh() {
    if (synchronizationRunning || periodReportRefreshRunning) {
      setState("Отчёт уже формируется или синхронизация ещё выполняется.");
      return;
    }

    periodReportButton.disabled = true;
    setState("Формирование отчёта…");
    try {
      const result = await refreshPeriodReport();
      if (!result || result.status === "updated") {
        setState("Отчёт за период сформирован.");
      } else if (result.status === "missing-report") {
        setState("Лист «Звіт за період» не найден.", true);
      } else if (result.status === "invalid-period") {
        setState("Укажите даты начала и конца в ячейках B3 и E3.", true);
      } else if (result.status === "busy") {
        setState("Отчёт уже формируется.");
      }
    } catch (error) {
      console.error("Не удалось сформировать отчёт вручную", error);
      setState(`Отчёт за период не сформирован: ${errorText(error)}`, true);
    } finally {
      periodReportButton.disabled = false;
    }
  }

  function queueMonthlyReportWrite(report, period, sheetCount, rows, fingerprint) {
    const header = [
      "", "№", "ПІБ", "ЦФО", "Послуга", "Період", "День, год",
      "Тариф день без ПДВ", "Тариф день з ПДВ", "До отримання день без ПДВ",
      "До отримання день з ПДВ", "Ніч, год", "Тариф ніч без ПДВ", "Тариф ніч з ПДВ",
      "До отримання ніч без ПДВ", "До отримання ніч з ПДВ", "Всього годин",
      "Всього без ПДВ", "Всього з ПДВ",
    ];
    const first = 5;
    const last = first + rows.length - 1;
    const periodText = period.label;

    report.getRange("A1:U4000").clear(Excel.ClearApplyTo.contents);
    report.getRange("A1").values = [[reportName(period)]];
    report.getRange("A2").values = [[`Джерело: денні листи; листів ${sheetCount}; груп ${rows.length}.`]];
    report.getRange("B3:F3").values = [["", "Итого", "", "", periodText]];
    report.getRange("A4:S4").values = [header];

    if (rows.length === 0) {
      report.getRange("A5").values = [["Немає даних за вибраний місяць."]];
    } else {
      const values = rows.map((row, index) => [
        null, index + 1, row.worker, row.cfo, row.service, periodText,
        row.dayHours, row.dayNet, row.dayVat, null, null, row.nightHours,
        row.nightNet, row.nightVat, null, null, null, null, null,
      ]);
      report.getRange(`A${first}:S${last}`).values = values;
      report.getRange(`J${first}:K${last}`).formulas = rows.map((_, index) => {
        const row = first + index;
        return [`=G${row}*H${row}`, `=G${row}*I${row}`];
      });
      report.getRange(`O${first}:P${last}`).formulas = rows.map((_, index) => {
        const row = first + index;
        return [`=L${row}*M${row}`, `=L${row}*N${row}`];
      });
      report.getRange(`Q${first}:S${last}`).formulas = rows.map((_, index) => {
        const row = first + index;
        return [`=G${row}+L${row}`, `=J${row}+O${row}`, `=K${row}+P${row}`];
      });
      report.getRange("G3:S3").formulas = [[
        `=SUM(G${first}:G${last})`, "", "", `=SUM(J${first}:J${last})`,
        `=SUM(K${first}:K${last})`, `=SUM(L${first}:L${last})`, "", "",
        `=SUM(O${first}:O${last})`, `=SUM(P${first}:P${last})`,
        `=SUM(Q${first}:Q${last})`, `=SUM(R${first}:R${last})`, `=SUM(S${first}:S${last})`,
      ]];
      report.getRange(`G3:S${last}`).numberFormat = Array.from(
        { length: last - 2 },
        () => Array.from({ length: 13 }, () => "#,##0.00")
      );
      report.getRange("B3:S3").format.font.bold = true;
    }

    report.getRange("A1:S1").format.fill.color = "#1F4E78";
    report.getRange("A1:S1").format.font.color = "#FFFFFF";
    report.getRange("A1:S1").format.font.bold = true;
    report.getRange("A4:S4").format.fill.color = "#5B9BD5";
    report.getRange("A4:S4").format.font.color = "#FFFFFF";
    report.getRange("A4:S4").format.font.bold = true;
    report.getRange("XFD1").values = [[fingerprint]];
    report.getRange("A:XFD").format.protection.locked = true;
    report.protection.protect(null, DAILY_PROTECTION_PASSWORD);
  }

  async function normalizeMonthlyReportNames() {
    await Excel.run(async (context) => {
      const worksheets = context.workbook.worksheets;
      worksheets.load("items/name");
      await context.sync();

      const names = new Set(worksheets.items.map((worksheet) => worksheet.name));
      const candidates = [];
      for (const worksheet of worksheets.items) {
        const period = reportPeriodFromName(worksheet.name);
        if (!period || !period.legacy || names.has(reportName(period))) {
          continue;
        }

        const protection = worksheet.protection;
        protection.load("protected");
        candidates.push({ worksheet, period, protection });
        names.add(reportName(period));
      }

      if (candidates.length === 0) {
        return;
      }

      await context.sync();
      for (const candidate of candidates) {
        if (candidate.protection.protected) {
          candidate.protection.unprotect(DAILY_PROTECTION_PASSWORD);
        }
        candidate.worksheet.name = reportName(candidate.period);
      }
      await context.sync();
    });
  }

  async function refreshMonthlyReports() {
    operationStage = "обновление месячных отчётов";
    return withInternalUpdate(async () => {
      await normalizeMonthlyReportNames();
      await Excel.run(async (context) => {
      const worksheets = context.workbook.worksheets;
      worksheets.load("items/name");
      await context.sync();

      const reports = [];
      const sources = [];
      for (const worksheet of worksheets.items) {
        const reportPeriod = reportPeriodFromName(worksheet.name);
        if (reportPeriod) {
          const marker = worksheet.getRange("XFD1");
          const protection = worksheet.protection;
          marker.load("values");
          protection.load("protected");
          reports.push({ worksheet, period: reportPeriod, marker, protection });
          continue;
        }

        const date = dailyDateParts(worksheet.name);
        if (!date) {
          continue;
        }

        const range = worksheet.getRange("C5:P500");
        range.load("values");
        sources.push({
          worksheet,
          name: worksheet.name,
          month: date.month,
          year: date.year,
          serial: sheetDateSerial(worksheet.name),
          range,
        });
      }

      await context.sync();
      const updates = [];
      for (const report of reports) {
        const periodSources = sources.filter((source) =>
          source.month === report.period.month && source.year === report.period.year
        );
        const rows = buildMonthlyRows(periodSources);
        const fingerprint = `v2:totals-row-3:${hashText(JSON.stringify({
          period: report.period.label,
          sheets: periodSources.map((source) => source.name).sort(),
          rows,
        }))}`;
        const currentFingerprint = text(report.marker.values[0][0]);
        if (currentFingerprint !== fingerprint) {
          updates.push({ report, periodSources, rows, fingerprint });
        }
      }

      if (updates.length === 0) {
        return;
      }

      for (const update of updates) {
        if (update.report.protection.protected) {
          update.report.protection.unprotect(DAILY_PROTECTION_PASSWORD);
        }
      }
      await context.sync();
      for (const update of updates) {
        queueMonthlyReportWrite(
          update.report.worksheet,
          update.report.period,
          update.periodSources.length,
          update.rows,
          update.fingerprint
        );
      }
      await context.sync();
      });
    });
  }

  async function synchronizeSheet(sheetName) {
    operationStage = `обработка листа ${sheetName}`;
    return withInternalUpdate(() => Excel.run(async (context) => {
      const worksheet = context.workbook.worksheets.getItem(sheetName);
      const dateSerial = sheetDateSerial(sheetName);
      const statusCell = worksheet.getRange("C1");
      const workerNames = worksheet.getRange("C5:C500");
      const checkboxCells = worksheet.getRange("D5:D500");
      const dailyRows = worksheet.getRange(DAILY_TABLE_RANGE);
      const visibleColumns = worksheet.getRange("D:E");
      const dateCells = worksheet.getRange(DATE_RANGE);
      const shapes = worksheet.shapes;
      const protection = worksheet.protection;

      operationStage = `обработка листа ${sheetName}: чтение данных`;
      statusCell.load("values");
      workerNames.load("values");
      checkboxCells.load("values,formulas");
      dailyRows.load("values");
      visibleColumns.load("columnHidden");
      shapes.load("items/type,items/name,items/visible");
      protection.load("protected");
      await context.sync();

      // Сначала временно снимаем защиту, чтобы надстройка могла обновить
      // даты, скрытие колонок и флажки. После обновления защита возвращается.
      if (protection.protected) {
        operationStage = `обработка листа ${sheetName}: снятие защиты`;
        protection.unprotect(DAILY_PROTECTION_PASSWORD);
        await context.sync();
      }

      if (dateSerial !== null) {
        operationStage = `обработка листа ${sheetName}: запись дат`;
        dateCells.values = workerNames.values.map((row) => [
          text(row[0]).trim() === "" ? "" : dateSerial,
        ]);
        dateCells.numberFormat = dateNumberFormats();
        await context.sync();
      }

      const showFields = statusShowsFields(statusCell.values[0][0]);
      operationStage = `обработка листа ${sheetName}: видимость колонок`;
      if (visibleColumns.columnHidden !== !showFields) {
        visibleColumns.columnHidden = !showFields;
      }
      await context.sync();

      operationStage = `обработка листа ${sheetName}: кнопка`;
      // В книге кнопка — единственная геометрическая фигура на дневном листе.
      // Не читаем textFrame: Excel Online отклоняет этот запрос для некоторых фигур.
      const sendButtonShape = shapes.items.find((shape) => shape.type === "GeometricShape");
      if (sendButtonShape && sendButtonShape.visible !== showFields) {
        sendButtonShape.visible = showFields;
      }
      await context.sync();

      operationStage = `обработка листа ${sheetName}: флажки`;
      const names = workerNames.values;
      const values = checkboxCells.values;
      const formulas = checkboxCells.formulas;
      let runStart = null;
      let runHasName = null;

      // Создаёт короткие диапазоны и всегда задаёт правильный тип управления D.
      const applyRun = (runEnd) => {
        if (runStart === null) {
          return;
        }

        const rowCount = runEnd - runStart + 1;
        const range = worksheet.getRangeByIndexes(runStart, 3, rowCount, 1);
        let shouldClear = false;
        const falseRanges = [];
        let falseRunStart = null;

        const applyFalseRun = (runOffsetEnd) => {
          if (falseRunStart === null) {
            return;
          }

          const falseRowCount = runOffsetEnd - falseRunStart + 1;
          const falseRange = worksheet.getRangeByIndexes(
            runStart + falseRunStart,
            3,
            falseRowCount,
            1
          );
          falseRanges.push({ range: falseRange, rowCount: falseRowCount });
          falseRunStart = null;
        };

        for (let offset = 0; offset < rowCount; offset += 1) {
          const index = runStart - 4 + offset;
          const hasFormula = text(formulas[index][0]).trim() !== "";
          const currentValue = values[index][0];
          if (runHasName) {
            const needsFalse = hasFormula || (currentValue !== true && currentValue !== false);
            if (needsFalse && falseRunStart === null) {
              falseRunStart = offset;
            }
            if (!needsFalse) {
              applyFalseRun(offset - 1);
            }
          } else {
            shouldClear = shouldClear || hasCellContent(currentValue, formulas[index][0]);
          }
        }

        if (runHasName) {
          applyFalseRun(rowCount - 1);
          falseRanges.forEach(({ range: falseRange, rowCount: falseRowCount }) => {
            falseRange.values = falseValues(falseRowCount);
          });
          // Запись false сама по себе не создаёт checkbox.
          range.control = { type: Excel.CellControlType.checkbox };
        } else {
          if (shouldClear) {
            range.clear(Excel.ClearApplyTo.contents);
          }
          range.control = { type: Excel.CellControlType.empty };
        }
      };

      for (let index = 0; index < names.length; index += 1) {
        const hasName = text(names[index][0]).trim() !== "";

        if (runHasName === null) {
          runStart = index + 4;
          runHasName = hasName;
          continue;
        }

        if (hasName !== runHasName) {
          applyRun(index + 4 - 1);
          runStart = index + 4;
          runHasName = hasName;
        }
      }
      applyRun(names.length + 4 - 1);

      operationStage = `обработка листа ${sheetName}: серая подсветка`;
      updateDailyGrayHighlight(worksheet, sheetName, dailyRows.values);
      await context.sync();

      operationStage = `обработка листа ${sheetName}: установка защиты`;
      // Защищаем весь дневной лист. Свободными остаются целиком колонки C:E:
      // в них находятся статус, ПІБ, флажок и комментарий.
      worksheet.getRange("A:XFD").format.protection.locked = true;
      worksheet.getRange("C:E").format.protection.locked = false;
      protection.protect(null, DAILY_PROTECTION_PASSWORD);
      await context.sync();
    }));
  }

  async function drainSynchronizationQueue() {
    if (synchronizationRunning) {
      return;
    }

    synchronizationRunning = true;
    retryButton.disabled = true;
    try {
      while (fullSynchronizationPending || pendingSheetNames.size > 0) {
        if (fullSynchronizationPending) {
          fullSynchronizationPending = false;
          const names = await subscribeToDailySheets();
          for (const name of names) {
            await synchronizeSheet(name);
          }
        } else {
          const names = Array.from(pendingSheetNames);
          pendingSheetNames.clear();
          for (const name of names) {
            await synchronizeSheet(name);
          }
        }
      }

      await refreshMonthlyReports();
      await refreshPeriodReport();
      setState("Синхронизация завершена.");
    } catch (error) {
      console.error("Сбой синхронизации на шаге", operationStage, error);
      setState(`Синхронизация не выполнена: ${errorText(error)} (шаг: ${operationStage})`, true);
    } finally {
      synchronizationRunning = false;
      retryButton.disabled = false;
    }
  }

  async function requestFullSynchronization() {
    fullSynchronizationPending = true;
    await drainSynchronizationQueue();
  }

  async function loadInstructions() {
    instructionsButton.disabled = true;
    try {
      operationStage = "загрузка инструкции";
      const response = await fetch("instruction-tab.tsv?version=20260829", { cache: "no-store" });
      if (!response.ok) {
        throw new Error(`Файл инструкции недоступен: ${response.status}`);
      }

      const raw = await response.text();
      const lines = raw.replace(/^\uFEFF/, "").split(/\r?\n/).filter((line) => line.trim() !== "");
      const parsedRows = lines.map((line) => line.split("\t"));
      const width = Math.max(7, ...parsedRows.map((row) => row.length));
      const rows = parsedRows.map((row) => Array.from({ length: width }, (_, index) => row[index] || ""));

      await Excel.run(async (context) => {
        const worksheet = context.workbook.worksheets.getItemOrNullObject("Инструкция");
        worksheet.load("isNullObject");
        await context.sync();
        if (worksheet.isNullObject) {
          throw new Error("Лист «Инструкция» не найден.");
        }

        const used = worksheet.getUsedRangeOrNullObject();
        used.load("isNullObject");
        await context.sync();
        if (!used.isNullObject) {
          used.clear(Excel.ClearApplyTo.contents);
        }

        const target = worksheet.getRangeByIndexes(0, 0, rows.length, width);
        target.values = rows;
        target.format.wrapText = true;
        const columnWidths = [120, 190, 270, 320, 360, 270, 340];
        columnWidths.forEach((columnWidth, index) => {
          worksheet.getRangeByIndexes(0, index, rows.length, 1).format.columnWidth = columnWidth;
        });
        target.format.autofitRows();

        const title = worksheet.getRangeByIndexes(0, 0, 1, width);
        title.merge(false);
        title.format.wrapText = false;
        title.format.font.bold = true;
        title.format.font.size = 14;
        const header = worksheet.getRangeByIndexes(4, 0, 1, width);
        header.format.font.bold = true;
        header.format.fill.color = "#D9EAF7";
        await context.sync();
      });

      setState("Инструкция записана на лист «Инструкция».");
    } catch (error) {
      console.error("Не удалось записать инструкцию", error);
      setState(`Инструкция не записана: ${errorText(error)}`, true);
    } finally {
      instructionsButton.disabled = false;
    }
  }

  async function start() {
    retryButton.disabled = true;
    periodReportButton.disabled = true;

    let startupWarning = "";
    try {
      operationStage = "включение запуска при открытии";
      await enableLoadOnOpen();
    } catch (error) {
      startupWarning = ` Запуск при открытии не включён: ${errorText(error)}`;
    }

    try {
      await ensureWorkersServiceDropdown();
    } catch (error) {
      startupWarning += ` Список услуг не настроен: ${errorText(error)}`;
    }

    try {
      const restoration = await restoreWorkersServicesOnce();
      if (restoration.restoredRows > 0) {
        startupWarning += ` Восстановлено услуг: ${restoration.restoredRows}.`;
      }
      if (restoration.missingRows > 0) {
        startupWarning += ` Услуга не найдена для строк: ${restoration.missingRows}.`;
      }
    } catch (error) {
      startupWarning += ` Услуги не восстановлены: ${errorText(error)}`;
    }

    try {
      await subscribeToWorkersSheet();
    } catch (error) {
      startupWarning += ` Сортировка листа «Робочі» не включена: ${errorText(error)}`;
    }

    try {
      operationStage = "подписка на изменения листов";
      await subscribeToPeriodReport();
      const names = await subscribeToDailySheets();
      if (names.length === 0) {
        await refreshMonthlyReports();
        await refreshPeriodReport();
        setState(`Дневные листы не найдены.${startupWarning}`, Boolean(startupWarning));
        retryButton.disabled = false;
        periodReportButton.disabled = false;
        return;
      }

      operationStage = "первичная синхронизация листов";
      fullSynchronizationPending = true;
      await drainSynchronizationQueue();
      if (startupWarning) {
        setState(`Готово, но${startupWarning}`, true);
      }
      periodReportButton.disabled = false;
    } catch (error) {
      console.error("Сбой надстройки на шаге", operationStage, error);
      setState(`Надстройка не запустилась: ${errorText(error)}${startupWarning}`, true);
      retryButton.disabled = false;
      periodReportButton.disabled = false;
    }
  }

  retryButton.addEventListener("click", () => {
    void requestFullSynchronization();
  });

  periodReportButton.addEventListener("click", () => {
    void requestPeriodReportRefresh();
  });

  instructionsButton.addEventListener("click", () => {
    void loadInstructions();
  });

  if (typeof Office === "undefined") {
    setState("Страница открыта не внутри Excel Online.", true);
    retryButton.disabled = true;
    periodReportButton.disabled = true;
    instructionsButton.disabled = true;
    return;
  }

  Office.onReady((info) => {
    if (!info || info.host !== Office.HostType.Excel) {
      setState("Надстройка работает только в Excel Online.", true);
      periodReportButton.disabled = true;
      instructionsButton.disabled = true;
      return;
    }

    instructionsButton.disabled = false;
    periodReportButton.disabled = false;
    void start();
  });
})();
