const ExcelJS = verquire('exceljs');

describe('github issues', () => {
  it('issue 2640 - frees the inserted row for a new merge and moves the footer', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Report');
    ws.getCell('D1').value = 'Item';
    ws.getCell('B2').value = 'Footer';
    ws.mergeCells('B2:F2');

    ws.duplicateRow(1, 1, true);
    ws.unMergeCells('D2:F2');
    expect(ws.getCell('D2').isMerged).to.be.false();
    ws.mergeCells('D2:F2');
    expect(ws.getCell('F3').master.address).to.equal('B3');

    const copy = new ExcelJS.Workbook();
    await copy.xlsx.load(await wb.xlsx.writeBuffer());
    const report = copy.getWorksheet('Report');
    expect(report.getCell('F2').master.address).to.equal('D2');
    expect(report.getCell('F3').value).to.equal('Footer');
    report.unMergeCells('F3');
    expect(report.getCell('B3').isMerged).to.be.false();
  });

  it('issue 2640 - keeps adjacent and multi-row merges attached to their new masters', () => {
    const ws = new ExcelJS.Workbook().addWorksheet();
    ws.mergeCells('A1:B1');
    ws.mergeCells('A2:B2');
    ws.mergeCells('A3:B4');
    ws.getCell('A3').value = 'Total';
    ws.getCell('B5').value = 'Next row';
    ws.getCell('B4').style = {font: {bold: true}};

    ws.insertRow(2, ['New']);
    expect(ws.model.merges).to.have.members(['A1:B1', 'A3:B3', 'A4:B5']);
    expect(ws.getCell('B5').master).to.equal(ws.getCell('A4'));
    expect(ws.getCell('B5').font.bold).to.be.true();
    expect(ws.getCell('B6').value).to.equal('Next row');
    ws.getCell('A4').value = 'Updated';
    expect(ws.getCell('B5').value).to.equal('Updated');
    ws.unMergeCells('B5');
    expect(ws.getCell('A4').isMerged).to.be.false();
    expect(ws.getCell('B3').master.address).to.equal('A3');
  });
});
