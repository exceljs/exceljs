const ExcelJS = verquire('exceljs');

describe('github issues', () => {
  it('issue 2944 - keeps duplicate table headers unique after an XLSX round trip', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Data');
    ws.addTable({
      name: 'Sales',
      ref: 'A1',
      columns: ['Cost', 'Cost', 'Cost1', 'COST'].map(name => ({name})),
      rows: [[1, 2, 3, 4]],
    });

    const copy = new ExcelJS.Workbook();
    await copy.xlsx.load(await wb.xlsx.writeBuffer());
    const sheet = copy.getWorksheet('Data');
    const table = sheet.getTable('Sales');
    const names = ['Cost', 'Cost2', 'Cost1', 'COST3'];
    expect(sheet.getRow(1).values.slice(1)).to.deep.equal(names);
    expect(table.model.columns.map(column => column.name)).to.deep.equal(names);
  });
});
