/** Sheet-only integrity and formatting. No Calendar engine or registry. */
function parseScheduleDate_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return value.getFullYear() >= 2000 && value.getFullYear() <= 2099
      ? new Date(value.getFullYear(), value.getMonth(), value.getDate()) : null;
  }
  return parseFullDate_(value);
}

function scanScheduleEventBindings_(spreadsheet, snapshot) {
  const eventLocations = Object.create(null), structuralActions = [], structuralConflicts = [];
  const infos = snapshot || spreadsheet.getSheets().map(getScheduleIdentitySheetInfo_).filter(Boolean);
  const archives = [];
  infos.forEach(info => {
    const { sheet, name, kind, managed, values, lastColumn } = info;
    if (kind === 'ARCHIVE') {
      if (isMonthlySheetName_(name) || isMainTrackingSheetName_(name)) {
        throw new Error(`${name} 同時具有排程名稱與封存標記，請先核對。`);
      }
      archives.push(sheet);
      return;
    }
    const columns = kind === 'FU' ? getRequiredFuColumns_(sheet, managed)
      : getRequiredMonthlyColumns_(sheet, managed);
    const sheetId = sheet.getSheetId();
    values.forEach((row, index) => {
      const id = toCellText_(getRowFieldValue_(row, columns, 'EVENT_ID'));
      if (id) {
        if (!eventLocations[id]) eventLocations[id] = [];
        eventLocations[id].push({ sheetId, row: index + 2, eventId: id });
      }
    });
    if (kind === 'MONTHLY') {
      const scan = scanMonthlyBlocksFromValues_(sheet, columns, values, 2, lastColumn, values.length + 1);
      getMonthlyStructureIssues_(sheet, scan).forEach(issue =>
        (issue.severity === 'action' ? structuralActions : structuralConflicts).push(issue));
    }
  });
  getAnnualArchiveEventIdLocations_(spreadsheet, archives).forEach(location => {
    if (!eventLocations[location.eventId]) eventLocations[location.eventId] = [];
    eventLocations[location.eventId].push(location);
  });
  return { eventLocations, structuralActions, structuralConflicts,
    duplicateIds: Object.keys(eventLocations).filter(id => eventLocations[id].length > 1) };
}

function assertScheduleIntegrity_(spreadsheet, options) {
  const settings = options || {};
  // One fresh snapshot per check. Do not reuse it across a dialog or a write.
  const identities = scanScheduleIdentities_(spreadsheet, settings.dayInsertion);
  const scan = scanScheduleEventBindings_(spreadsheet, identities.sheets);
  const issues = [...identities.conflicts, ...(scan.duplicateIds.length ? ['CalendarEventId 重複，請先核對舊版刀表。'] : []),
    ...scan.structuralConflicts.map(issue => issue.message || '刀日結構衝突')];
  if (!settings.allowRepairableStructureActions && scan.structuralActions.length) issues.push('刀日標題需修復');
  if (issues.length) throw new Error(issues.join('\n'));
  return { ok: true, eventCount: Object.keys(scan.eventLocations).length,
    assigned: identities.assigned, warnings: identities.warnings };
}

function buildScheduleRowSnapshot_(sheet, patient, block, columns) {
  const values = patient.values;
  const chartNo = toCellText_(getRowFieldValue_(values, columns, 'CHART_NO'));
  const patientName = toCellText_(getRowFieldValue_(values, columns, 'NAME'));
  const timeInfo = resolveScheduleTime_(getRowFieldValue_(values, columns, 'TIME'));
  const invalidReason = !block ? 'no_block' : !(chartNo || patientName) ? 'no_identity'
    : timeInfo.errorMessage ? 'invalid_time' : '';
  return { chartNo, patientName, valid: !invalidReason, invalidReason,
    eventId: toCellText_(getRowFieldValue_(values, columns, 'EVENT_ID')),
    syncId: toCellText_(getRowFieldValue_(values, columns, 'SYNC_ID')),
    blockKey: block ? block.blockKey : '',
    rowHash: sha256Hex_(JSON.stringify(values.map(normalizeSortFingerprintCell_))) };
}

function readMonthlyCancelledRows_(sheet, columns, startRow, rowCount) {
  const firstRow = Number(startRow) || 2, count = Math.max(0, Number(rowCount) || 0);
  const cancelled = {};
  if (count && columns.CHART_NO) {
    sheet.getRange(firstRow, columns.CHART_NO, count, 1).getFontLines().forEach((row, index) => {
      if (toCellText_(row[0]).toLowerCase() === 'line-through') cancelled[firstRow + index] = true;
    });
  }
  return cancelled;
}

function buildMonthlyCondition_(data, date) {
  const value = data || {};
  const side = toSingleLineText_(value.side);
  const diagnosis = toSingleLineText_(value.diagnosis);
  const grade = toSingleLineText_(value.grade);
  const procedure = toSingleLineText_(value.procedure);
  const iol = toSingleLineText_(value.iol);
  const target = toSingleLineText_(value.iolTarget);
  const finalValue = toSingleLineText_(value.iolFinal);
  const axisRaw = toSingleLineText_(value.axis).replace(/^@/, '');
  const sidePattern = /(?:^|\s)(OD|OS|OU)(?:\s|$)/i;
  const diagnosisSide = side && !sidePattern.test(diagnosis) ? ` ${side}` : '';
  const procedureSide = side && !sidePattern.test(procedure) ? ` ${side}` : '';
  const diagnosisText = diagnosis
    ? `${diagnosis}${grade ? `(${grade})` : ''}${diagnosisSide}`
    : '';
  const iolParts = [iol, target, finalValue, axisRaw ? `@${axisRaw}` : '']
    .filter(Boolean);
  const procedureText = procedure
    ? `${procedure}${iolParts.length ? `(${iolParts.join(' ')})` : ''}${procedureSide}`
    : iolParts.join(' ');
  const segments = [];
  if (diagnosisText) segments.push(diagnosisText);
  if (procedureText) {
    if (segments.length) segments.push('s/p');
    segments.push(procedureText);
  }
  const compactDate = formatCompactDate_(date);
  if (compactDate) segments.push(compactDate);
  return segments.join(' ').replace(/\s+/g, ' ').trim();
}

function processScheduleEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const sheetName = sheet.getName();
  const isFu = isMainTrackingSheetName_(sheetName);
  const isMonthly = isMonthlySheetName_(sheetName);
  if (!isFu && !isMonthly) return;
  if (isAnnualArchiveTransactionActive_() || isAnnualArchiveSheet_(sheet)) return;
  const kind = isFu ? 'FU' : 'MONTHLY';
  const columns = isFu
    ? getRequiredFuColumns_(sheet)
    : getRequiredMonthlyColumns_(sheet);
  const wrapKeys = isFu ? FU_WRAP_KEYS : MONTHLY_WRAP_KEYS;
  const standardKeys = isFu
    ? CONFIG.FIELD_KEYS
    : CONFIG.MONTHLY_FIELD_KEYS;
  const touchedKeys = getTouchedManagedKeys_(
    e.range,
    columns,
    standardKeys
  );
  const wrapTouched = touchedKeys.some(key => {
    return wrapKeys.indexOf(key) !== -1;
  });
  const start = Math.max(2, e.range.getRow());
  const end = e.range.getRow() + e.range.getNumRows() - 1;
  if (touchedKeys.length) {
    const rows = [];
    for (let row = start; row <= end; row++) rows.push(row);
    applyTouchedManagedRowsFormatBatch_(
      sheet,
      rows,
      kind,
      columns,
      touchedKeys
    );
  }

  // Time normalization already checks every edited row for day headers,
  // including pastes that also span the hospital and marker columns.
  if (touchedKeys.includes('TIME')) {
    normalizeEditedTimes_(e, sheet, kind, columns);
  } else if (isMonthly && (touchedKeys.includes('HOSPITAL') || touchedKeys.includes('CHART_NO'))) {
    const lastColumn = Math.max(...Object.values(columns));
    const rowCount = Math.max(0, end - start + 1);
    const values = rowCount
      ? sheet.getRange(start, 1, rowCount, lastColumn).getValues()
      : [];
    values.forEach((rowValues, index) => {
      if (!needsMonthlyHeaderPresentation_(rowValues, columns)) return;
      ensureMonthlyHeaderPresentation_(
        sheet,
        start + index,
        columns,
        rowValues
      );
    });
  }
  if (wrapTouched && end >= start) sheet.autoResizeRows(start, end - start + 1);
}

// Only installed historical trigger names remain. A previous onEdit delegates
// to sheet formatting; retired Calendar/export triggers are inert until their
// installer removes them. No menu, migration, repair or Calendar engine lives here.
function processRowChange(e) { return processScheduleEdit(e); }
function processCalendarStructureChange() {}
function retryPendingCalendarSync() {}
function processMonthlyStructureChange() {}
function processCalendarChange() {}
function exportUpcomingWeekData() {}
function runPendingUpcomingWeekExport() {}
function autoExportByEdit() {}
