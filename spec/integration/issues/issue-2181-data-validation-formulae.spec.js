const assert = require('assert');

const ExcelJS = verquire('exceljs');

describe('issue 2181', () => {
  it('preserves expressions and numeric bounds in data validations', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Limits');
    sheet.getCell('B2').value = 4;
    sheet.getCell('A2').dataValidation = {
      type: 'whole',
      operator: 'between',
      formulae: [0, 'B2'],
    };
    sheet.getCell('A3').dataValidation = {
      type: 'decimal',
      operator: 'between',
      formulae: [-0.5, '2*B2'],
    };
    sheet.getCell('A4').dataValidation = {
      type: 'textLength',
      operator: 'lessThanOrEqual',
      formulae: ['LEN(B2)'],
    };

    sheet.getCell('A5').dataValidation = {
      type: 'decimal',
      operator: 'between',
      formulae: ['0xFF', '0b11'],
    };
    sheet.getCell('A6').dataValidation = {
      type: 'whole',
      operator: 'between',
      formulae: ['1e2', '2E+3'],
    };

    const copy = new ExcelJS.Workbook();
    await copy.xlsx.load(await workbook.xlsx.writeBuffer());
    const loaded = copy.getWorksheet('Limits');
    ['A2', 'A3', 'A4', 'A5'].forEach(address => {
      assert.deepStrictEqual(
        loaded.getCell(address).dataValidation.formulae,
        sheet.getCell(address).dataValidation.formulae
      );
    });
    assert.deepStrictEqual(loaded.getCell('A6').dataValidation.formulae, [100, 2000]);
  });
});
