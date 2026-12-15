/** Sheet-only identity validation. Existing-data migration belongs to the worker EXE. */
const DUPLICATE_SCHEDULE_GUIDANCE = '請等候本機同步辨認原排程，若仍有警示再核對複製的列。';

function newScheduleSyncId_() {
  const value = String(Utilities.getUuid()).replace(/-/g, '').toLowerCase();
  if (!/^[a-f0-9]{32}$/.test(value)) throw new Error('無法產生有效排程識別碼。');
  return value;
}

function getScheduleIdentitySheetInfo_(sheet) {
  const name = sheet.getName();
  const archive = isAnnualArchiveSheet_(sheet);
  const kind = archive ? 'ARCHIVE' : isMainTrackingSheetName_(name) ? 'FU'
    : isMonthlySheetName_(name) ? 'MONTHLY' : '';
  if (!kind) return null;
  const headerRow = archive ? ANNUAL_ARCHIVE_HEADER_ROW : 1;
  const managed = archive ? null :
    kind === 'FU' ? getFuColumnInfo_(sheet) : getMonthlyColumnInfo_(sheet);
  const headers = (managed ? managed.headers :
    sheet.getRange(headerRow, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0]
  ).map(toCellText_);
  const lastColumn = headers.length;
  const byHeader = {};
  headers.forEach((value, index) => {
    if (!value) return;
    if (archive && LEGACY_EVENT_ID_HEADERS.includes(value)) value = CONFIG.MONTHLY_FIELD_HEADERS.EVENT_ID;
    if (byHeader[value]) throw new Error(`${name} 欄名重複：${value}。`);
    byHeader[value] = index + 1;
  });
  const headerByKey = kind === 'FU' ? CONFIG.FIELD_HEADERS : CONFIG.MONTHLY_FIELD_HEADERS;
  const columns = {};
  if (kind !== 'ARCHIVE') {
    assertUniqueHeaders_(managed, name);
    Object.assign(columns, managed.columns);
  } else {
    Object.keys(headerByKey).forEach(key => { columns[key] = byHeader[headerByKey[key]] || 0; });
  }
  if (!columns.CHART_NO || !columns.NAME || (kind === 'MONTHLY' && !columns.TIME)) {
    throw new Error(`${name} 缺少辨識病人／刀日的必要欄位，請先修復標題。`);
  }
  const firstRow = headerRow + 1;
  const count = Math.max(0, sheet.getLastRow() - headerRow);
  const values = count ? sheet.getRange(firstRow, 1, count, lastColumn).getValues() : [];
  return { sheet, name, kind, headerRow, headers, byHeader, columns, managed, lastColumn, firstRow, values };
}

function classifyScheduleIdentityRow_(info, values) {
  if (info.kind === 'ARCHIVE') {
    const rowType = toCellText_(values[(info.byHeader[ANNUAL_ARCHIVE_ROW_TYPE_HEADER] || 0) - 1]);
    return rowType === ARCHIVE_ROW_TYPES.PATIENT ? 'PATIENT'
      : rowType === ARCHIVE_ROW_TYPES.DATE ? 'DATE_HEADER' : '';
  }
  const chart = toCellText_(getRowFieldValue_(values, info.columns, 'CHART_NO'));
  const name = toCellText_(getRowFieldValue_(values, info.columns, 'NAME'));
  if (info.kind === 'MONTHLY') {
    const classification = classifyMonthlyRowValues_(values, info.columns);
    if (classification.type === MONTHLY_ROW_TYPES.HYBRID_CONFLICT) {
      throw new Error(`${info.name} 有不完整或混合刀日標題，請先修復。`);
    }
    if (classification.type === MONTHLY_ROW_TYPES.DATE_HEADER) {
      return 'DATE_HEADER';
    }
  }
  return chart || name ? 'PATIENT' : '';
}

// Adding a day without moving any data to a new block needs only the
// current month's locked preview. Cross-tab reconciliation remains the
// monitor's job. Reassignments still use the full preflight below.
function checkEmptyDayInsertion_(preview, syncId) {
  const { columns, scan } = preview;
  if (preview.affectedRows.length) throw new Error('有資料將改歸新刀日，需先核對跨表綁定。');
  const ids = new Map(), events = new Set();
  const month = formatMonthKey_(preview.date);
  scan.values.forEach((values, index) => {
    const text = key => toCellText_(getRowFieldValue_(values, columns, key));
    const id = text('SYNC_ID'), event = text('EVENT_ID');
    const location = `${month} 第 ${scan.firstRow + index} 列`;
    if (id && !/^[a-f0-9]{32}$/.test(id)) throw new Error(location + '識別碼格式無效。');
    if (id && ids.has(id)) {
      throw new Error(`${ids.get(id)} 與 ${location}識別碼重複。${DUPLICATE_SCHEDULE_GUIDANCE}`);
    }
    if (event && events.has(event)) throw new Error(location + ' CalendarEventId 重複。');
    if ((id || event) && !text('CHART_NO') && !text('NAME')) {
      throw new Error(location + '只剩識別碼，請核對玫紅色列是否為改期或取消。');
    }
    if (id) ids.set(id, location);
    if (event) events.add(event);
  });
  if (ids.has(syncId)) throw new Error('新刀日識別碼重複，未插入刀日。');
}

function scanScheduleIdentities_(spreadsheet, dayInsertion) {
  const sheets = spreadsheet.getSheets().map(getScheduleIdentitySheetInfo_).filter(Boolean);
  const seen = Object.create(null);
  const conflicts = [];
  const warnings = [];
  let assigned = 0;
  let missing = 0;
  sheets.forEach(info => {
    info.rows = [];
    info.values.forEach((values, index) => {
      const row = info.firstRow + index;
      const type = classifyScheduleIdentityRow_(info, values);
      const id = toCellText_(getRowFieldValue_(values, info.columns, 'SYNC_ID'));
      if (id) {
        if (!/^[a-f0-9]{32}$/.test(id)) conflicts.push(`${info.name} 第 ${row} 列識別碼格式無效`);
        if (seen[id]) conflicts.push(
          `${seen[id]} 與 ${info.name} 第 ${row} 列識別碼重複。${DUPLICATE_SCHEDULE_GUIDANCE}`);
        else seen[id] = `${info.name} 第 ${row} 列`;
        if (!type) {
          // Only a different, untouched month can be downgraded to a warning.
          // Both IDs still participate in workbook-wide duplicate checks.
          const unrelated = dayInsertion && info.kind === 'MONTHLY' &&
            info.sheet.getSheetId() !== dayInsertion.sheetId &&
            values.every((value, i) => i + 1 === info.columns.SYNC_ID ||
              i + 1 === info.columns.EVENT_ID || !toCellText_(value));
          const detail = info.kind === 'MONTHLY'
            ? '病歷號與姓名皆空白，請核對是否曾移動或清除病人資料。請保留隱藏欄。'
            : '需人工確認。';
          (unrelated ? warnings : conflicts).push(`${info.name} 第 ${row} 列只剩識別碼，${detail}`);
        }
        assigned++;
      } else if (type) missing++;
      info.rows.push({ row, type, id });
    });
  });
  if (dayInsertion && seen[dayInsertion.syncId]) {
    conflicts.push('新刀日識別碼重複，未插入刀日。');
  }
  return { sheets, conflicts, assigned, missing, warnings };
}
