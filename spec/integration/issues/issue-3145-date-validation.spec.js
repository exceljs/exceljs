const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

describe('issue 3145 - date validations use the workbook date system', () => {
  const sheetPath = 'xl/worksheets/sheet1.xml';
  const dates = [new Date('2025-01-01T00:00:00Z'), new Date('2025-01-02T12:00:00Z')];

  [
    {date1904: false, start: 45658, end: 45659.5},
    {date1904: true, start: 44196, end: 44197.5},
  ].forEach(({date1904, start, end}) => {
    it(`writes both date bounds with date1904=${date1904}`, async () => {
      const wb = new ExcelJS.Workbook();
      wb.properties.date1904 = date1904;
      const ws = wb.addWorksheet('Dates');
      ws.getCell('A1').dataValidation = {type: 'date', operator: 'between', formulae: dates};

      const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
      const xml = await zip.file(sheetPath).async('string');
      expect(xml).to.include(`<formula1>${start}</formula1>`);
      expect(xml).to.include(`<formula2>${end}</formula2>`);
    });

    it(`reads shared date bounds with date1904=${date1904}`, async () => {
      const wb = new ExcelJS.Workbook();
      wb.properties.date1904 = date1904;
      wb.addWorksheet('Dates');
      const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
      // Supply the serials directly so a matching writer error cannot mask a reader error.
      zip.file(
        sheetPath,
        `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
          <sheetData/>
          <dataValidations count="1">
            <dataValidation type="date" operator="between" sqref="A1 C1">
              <formula1>${start}</formula1><formula2>${end}</formula2>
            </dataValidation>
          </dataValidations>
        </worksheet>`
      );

      const result = new ExcelJS.Workbook();
      await result.xlsx.load(await zip.generateAsync({type: 'nodebuffer'}));
      const ws = result.getWorksheet('Dates');
      expect(ws.getCell('A1').dataValidation.formulae).to.deep.equal(dates);
      expect(ws.getCell('C1').dataValidation.formulae).to.deep.equal(dates);
    });
  });
});
