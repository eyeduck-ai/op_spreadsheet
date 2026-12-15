'use strict';
// Export cells produced by real GAS month/day/patient writes, then read them in
// the main program and shared Calendar parser. Only Sheet services are synthetic.
const assert = require('node:assert/strict');
const fs = require('node:fs'), path = require('node:path');
const { call, evaluate, plain, FakeSheet, makeFakeSpreadsheet, context } = require('./smoke');

function nativeSheet(name, id, rows) {
  const sheet = new FakeSheet(name, id, rows);
  sheet.hideColumns = () => {};
  sheet.insertRowsBefore = (row, count) => {
    sheet.rows.splice(row - 1, 0, ...Array.from({ length: count }, () => []));
    ['notes', 'formulas', 'fontLines', 'validations'].forEach(field => {
      const shifted = {};
      Object.entries(sheet[field]).forEach(([key, value]) => {
        const [oldRow, column] = key.split(':').map(Number);
        shifted[`${oldRow >= row ? oldRow + count : oldRow}:${column}`] = value;
      });
      sheet[field] = shifted;
    });
  };
  sheet.insertRowBefore = row => sheet.insertRowsBefore(row, 1);
  return sheet;
}

function cells(sheet) {
  return {
    name: sheet.getName(), id: sheet.getSheetId(),
    rows: sheet.rows.map(row => {
      const values = row.map(value => value instanceof Date
        ? Date.UTC(value.getFullYear(), value.getMonth(), value.getDate()) / 86400000 + 25569 : value);
      while (values.length && values[values.length - 1] === '') values.pop();
      return values;
    })
  };
}

function workflowContract() {
  const config = plain(evaluate('CONFIG'));
  const labels = ['ScheduleSyncId', '人工備註', ...config.MONTHLY_HEADERS.filter(value =>
    value !== 'ScheduleSyncId')];
  const legacy = [labels[0], 'CalendarEventId', ...labels.slice(1)];
  const template = nativeSheet('202610', 1, [legacy]);
  template.setNoteAt(1, 3, '人工表頭註記');
  template.getColumnWidth = col => 100 + col;
  const oldColumns = call('getRequiredMonthlyColumns_', template);
  const oldSummary = call('buildMonthlyDiagnosisSummaryFormula_', oldColumns);
  template.setFormulaAt(1, oldColumns.DIAGNOSIS, oldSummary);
  const sheets = [template], spreadsheet = makeFakeSpreadsheet(sheets);
  spreadsheet.insertSheet = name => {
    const sheet = nativeSheet(name, sheets.length + 1, [[]]);
    sheets.push(sheet);
    return sheet;
  };
  const prototype = Object.getPrototypeOf(template.getRange(1, 1));
  const savedCopy = prototype.copyTo, savedFormat = context.applyMonthlyFormatting_;
  const savedUuid = context.Utilities.getUuid;
  let nextId = 1;
  context.Utilities.getUuid = () => (nextId++).toString(16).padStart(32, '0');
  prototype.copyTo = function(target) {
    for (let offset = 0; offset < this.numColumns; offset++) {
      const column = this.column + offset, out = target.column + offset;
      target.sheet.setValueAt(target.row, out, this.sheet.valueAt(this.row, column));
      target.sheet.setFormulaAt(target.row, out, this.sheet.formulaAt(this.row, column));
      target.sheet.setNoteAt(target.row, out, this.sheet.noteAt(this.row, column));
    }
  };
  // Display formatting is covered by sheet_contract.js; all data writes below
  // execute the deployed functions unchanged, including default day creation.
  context.applyMonthlyFormatting_ = sheet => ({ columns: call('getRequiredMonthlyColumns_', sheet) });
  try {
    const created = call('createOrInitializeMonthlySheet_', spreadsheet, '202611');
    assert.strictEqual(created.created, true);
    assert.strictEqual(created.addedBlocks, 4);
    const sheet = created.sheet, columns = created.columns;
    assert.deepStrictEqual(sheet.rows[0], labels);
    assert.strictEqual(sheet.noteAt(1, 2), '人工表頭註記');
    assert.strictEqual(sheet.columnWidths[1], 101);
    assert.strictEqual(sheet.columnWidths[2], 103);
    assert.strictEqual(template.formulaAt(1, oldColumns.DIAGNOSIS), oldSummary);
    assert.notStrictEqual(sheet.formulaAt(1, columns.DIAGNOSIS), oldSummary);
    assert.strictEqual(sheet.formulaAt(1, columns.DIAGNOSIS),
      call('buildMonthlyDiagnosisSummaryFormula_', columns));
    const date = new Date(2026, 10, 16);
    const high = call('findOrCreateMonthlyBlock_', sheet, date, '高榮', columns);
    const union = call('findOrCreateMonthlyBlock_', sheet, date, '聯醫', columns);
    assert.notStrictEqual(high.row, union.row);
    assert.strictEqual(call('findOrCreateMonthlyBlock_', sheet, date, '高榮', columns).row, high.row);
    const newRow = call('insertPatientAtBlockEnd_', sheet, union,
      { CHART_NO: 'TEST001', NAME: '合成甲', TIME: '08:30', HOSPITAL: '高榮', EVENT_ID: 'must-not-copy' }, columns);
    assert.strictEqual(newRow, union.row + 1);
    assert.strictEqual(sheet.valueAt(newRow, columns.HOSPITAL), '');
    assert.strictEqual(columns.EVENT_ID, undefined);
    assert.strictEqual(sheet.rows[newRow - 1].includes('must-not-copy'), false);
    assert.deepStrictEqual(template.rows[0], legacy);
    const syncId = sheet.valueAt(newRow, columns.SYNC_ID);
    sheet.setValueAt(newRow, 2, '人工欄位保留');
    const creation = sheets.map(cells);
    // Optional manual values survive moves; routing still follows the day header.
    sheet.setValueAt(newRow, columns.HOSPITAL, '聯醫');

    // Empty-display formulas and notes must force insertion of a complete row.
    const blankRow = newRow + 1;
    sheet.setFormulaAt(blankRow, 2, '=IF(TRUE,"","")');
    sheet.setNoteAt(blankRow, 2, '不可覆寫');
    const another = call('insertPatientAtBlockEnd_', sheet, union,
      { CHART_NO: 'TEST002', NAME: '合成乙' }, columns);
    assert.strictEqual(another, blankRow);
    assert.strictEqual(sheet.formulaAt(blankRow + 1, 2), '=IF(TRUE,"","")');
    assert.strictEqual(sheet.noteAt(blankRow + 1, 2), '不可覆寫');
    assert.notStrictEqual(sheet.valueAt(another, columns.SYNC_ID), syncId);

    const destination = call('createOrInitializeMonthlySheet_', spreadsheet, '202612').sheet;
    const targetCols = call('getRequiredMonthlyColumns_', destination);
    const target = call('findOrCreateMonthlyBlock_', destination, new Date(2026, 11, 7), '高榮', targetCols);
    const moved = sheet.rows.splice(newRow - 1, 1)[0];
    destination.rows[target.row] = moved;
    const located = call('locateCachedMonthlySchedule_', spreadsheet, { syncId }, { chartNo: 'TEST001' });
    assert.strictEqual(located.sheet, destination);
    assert.strictEqual(targetCols.EVENT_ID, undefined);
    assert.strictEqual(destination.valueAt(located.row, targetCols.SYNC_ID), syncId);
    assert.strictEqual(destination.valueAt(located.row, targetCols.TIME), '08:30');
    assert.strictEqual(destination.valueAt(located.row, targetCols.HOSPITAL), '聯醫');
    assert.strictEqual(destination.valueAt(located.row, 2), '人工欄位保留');
    assert.throws(() => call('locateCachedMonthlySchedule_', spreadsheet, { syncId }, { chartNo: 'WRONG' }), /病人已變更/);
    assert.strictEqual(call('scanScheduleIdentities_', spreadsheet).conflicts.length, 0);
    return { schema: 1, creation, moved: sheets.map(cells), patient_sync_id: syncId,
      patient_event_id: '', creation_date: '2026-11-16', creation_hospital: '聯醫',
      moved_date: '2026-12-07', moved_hospital: '高榮',
      patient_hospital_cells: { creation: '', moved: '聯醫' } };
  } finally {
    prototype.copyTo = savedCopy;
    context.applyMonthlyFormatting_ = savedFormat;
    context.Utilities.getUuid = savedUuid;
  }
}

module.exports = { workflowContract };
if (require.main === module) {
  const file = path.join(__dirname, 'fixtures/workflow_contract.json'), actual = workflowContract();
  if (process.argv.includes('--record')) fs.writeFileSync(file, JSON.stringify(actual, null, 2) + '\n');
  else assert.deepStrictEqual(actual, JSON.parse(fs.readFileSync(file, 'utf8')));
  console.log('Workflow contract passed (new month, date/campus, empty row, notes/formulas, permanent ID retry and cross-month move)');
}
