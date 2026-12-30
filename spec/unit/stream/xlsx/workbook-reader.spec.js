const ExcelJS = verquire('exceljs');

describe('WorkbookReader', () => {
  ['worksheets/sheet2.xml', '/xl/worksheets/sheet2.xml'].forEach(target => {
    it(`resolves worksheet metadata from ${target}`, () => {
      const reader = new ExcelJS.stream.xlsx.WorkbookReader();
      reader.workbookRels = [{Id: 'rId3', Target: target}];
      reader.model = {
        sheets: [{rId: 'rId3', id: 7, name: 'Summary', state: 'hidden'}],
      };

      const [{value: sheet}] = [...reader._parseWorksheet([], '2')];
      expect(sheet.id).to.equal(7);
      expect(sheet.name).to.equal('Summary');
      expect(sheet.state).to.equal('hidden');
    });
  });
});
