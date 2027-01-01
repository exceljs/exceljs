const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

describe('issue 2929 - large validation ranges', () => {
  const whole = {type: 'whole', operator: 'between', formulae: [1, 30]};
  const list = {type: 'list', formulae: ['"a,b"']};

  async function load() {
    const source = new ExcelJS.Workbook();
    const sheet = source.addWorksheet('Data');
    sheet.dataValidations.add('T9:U10000', whole);
    sheet.getCell('A1').dataValidation = list;
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(await source.xlsx.writeBuffer());
    return wb;
  }

  it('round trips the original rectangle once after an unrelated edit', async () => {
    const wb = await load();
    const sheet = wb.getWorksheet('Data');
    expect(sheet.getCell('T8').dataValidation).to.be.undefined();
    expect(sheet.getCell('T9').dataValidation).to.deep.equal(whole);
    expect(sheet.getCell('U10000').dataValidation).to.equal(sheet.getCell('T9').dataValidation);
    expect(sheet.getCell('V10').dataValidation).to.be.undefined();
    expect(sheet.getCell('A1').dataValidation).to.deep.equal(list);
    sheet.getCell('B1').value = 'edit';

    const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
    const xml = await zip.file('xl/worksheets/sheet1.xml').async('string');
    expect(xml.match(/sqref="[^"]+"/g)).to.deep.equal(['sqref="A1"', 'sqref="T9:U10000"']);
  });

  it('keeps the public model mutable and keyed by cell address', async () => {
    const wb = await load();
    const sheet = wb.getWorksheet('Data');
    const model = wb.model.worksheets[0].dataValidations;
    expect(model).to.equal(sheet.dataValidations.model);
    expect(Object.keys(model)).to.have.length(19985);
    expect(model.T9).to.equal(model.U10000);
    model.U10 = list;
    delete model.T10;
    expect(sheet.getCell('U10').dataValidation).to.equal(list);
    expect(sheet.getCell('T10').dataValidation).to.be.undefined();
    expect(sheet.getCell('T11').dataValidation).to.deep.equal(whole);
  });

  it('allows reusing a loaded validation on a wider range', async () => {
    const wb = await load();
    const sheet = wb.getWorksheet('Data');
    sheet.dataValidations.add('T9:V10000', sheet.getCell('T9').dataValidation);
    const copy = new ExcelJS.Workbook();
    await copy.xlsx.load(await wb.xlsx.writeBuffer());
    expect(copy.getWorksheet('Data').getCell('V10000').dataValidation).to.deep.equal(whole);
  });

  it('applies individual edits without changing the other cells', async () => {
    const wb = await load();
    const sheet = wb.getWorksheet('Data');
    sheet.getCell('T15').dataValidation = list;
    sheet.dataValidations.remove('U20');
    expect(sheet.getCell('U20').dataValidation).to.be.undefined();
    expect(sheet.getCell('T15').dataValidation).to.equal(list);
    expect(sheet.getCell('T16').dataValidation).to.deep.equal(whole);

    const copy = new ExcelJS.Workbook();
    await copy.xlsx.load(await wb.xlsx.writeBuffer());
    const result = copy.getWorksheet('Data');
    expect(result.getCell('U20').dataValidation).to.be.undefined();
    expect(result.getCell('T15').dataValidation).to.deep.equal(list);
    expect(result.getCell('U15').dataValidation).to.deep.equal(whole);
    expect(result.getCell('U21').dataValidation).to.deep.equal(whole);
  });

  it('respects document order across single addresses and overlapping ranges', async () => {
    const source = new ExcelJS.Workbook();
    const sheet = source.addWorksheet('Data');
    sheet.getCell('A1').dataValidation = list;
    const zip = await JSZip.loadAsync(await source.xlsx.writeBuffer());
    const path = 'xl/worksheets/sheet1.xml';
    const xml = await zip.file(path).async('string');
    const rules = `<dataValidations count="3">
      <dataValidation type="list" sqref="B12 A1:D2000"><formula1>"a,b"</formula1></dataValidation>
      <dataValidation type="whole" sqref="B10:C1500 XFD9:XFD2000"><formula1>1</formula1><formula2>30</formula2></dataValidation>
      <dataValidation type="list" sqref="C12 XFD10"><formula1>"a,b"</formula1></dataValidation>
    </dataValidations>`;
    zip.file(path, xml.replace(/<dataValidations[\s\S]*?<\/dataValidations>/, rules));

    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(await zip.generateAsync({type: 'nodebuffer'}));
    const copy = new ExcelJS.Workbook();
    await copy.xlsx.load(await wb.xlsx.writeBuffer());
    [wb, copy].forEach(book => {
      const data = book.getWorksheet('Data');
      ['A1', 'B9', 'C12', 'D12', 'B1501', 'XFD10'].forEach(address => {
        expect(data.getCell(address).dataValidation).to.deep.equal(list);
      });
      ['B12', 'C11', 'B1500', 'XFD9', 'XFD11'].forEach(address => {
        expect(data.getCell(address).dataValidation).to.deep.equal(whole);
      });
    });
  });
});
