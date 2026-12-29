const Stream = require('readable-stream');

const Excel = verquire('exceljs');

describe('Workbook Writer', () => {
  it('can look up a streaming worksheet by name regardless of case', async () => {
    const wb = new Excel.stream.xlsx.WorkbookWriter();
    const sheet = wb.addWorksheet('Totals');

    expect(wb.getWorksheet('totals')).to.equal(undefined);
    expect(wb.getWorksheet('totals', {caseInsensitive: true})).to.equal(sheet);
    await wb.commit();
  });

  it('returns undefined for non-existant sheet', () => {
    const stream = new Stream.Writable({
      write: function noop() {},
    });
    const wb = new Excel.stream.xlsx.WorkbookWriter({
      stream,
    });
    wb.addWorksheet('first');
    expect(wb.getWorksheet('w00t')).to.equal(undefined);
  });
});
