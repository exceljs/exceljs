const {PassThrough} = require('readable-stream');

const ExcelJS = verquire('exceljs');

describe('github issues', () => {
  describe('issue 3135 - formula string results are xml decoded twice', () => {
    let buffer;

    before(async () => {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('Test');
      ws.addRow(['R&amp;D', 'R&D']);
      ws.addRow([
        {formula: 'A1', result: 'R&amp;D'},
        {formula: 'B1', result: 'R&D'},
      ]);
      buffer = await wb.xlsx.writeBuffer();
    });

    it('keeps the cached result when loading', async () => {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(buffer);
      const ws = wb.getWorksheet('Test');
      expect(ws.getCell('A2').result).to.equal('R&amp;D');
      expect(ws.getCell('B2').result).to.equal('R&D');
    });

    it('keeps the cached result when streaming', async () => {
      const stream = new PassThrough();
      stream.end(Buffer.from(buffer));
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(stream, {
        worksheets: 'emit',
      });
      const results = [];
      for await (const worksheet of reader) {
        for await (const row of worksheet) {
          if (row.number === 2) {
            results.push(row.getCell(1).result, row.getCell(2).result);
          }
        }
      }
      expect(results).to.deep.equal(['R&amp;D', 'R&D']);
    });
  });
});
