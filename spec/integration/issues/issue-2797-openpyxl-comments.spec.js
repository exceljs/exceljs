const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

describe('github issues', () => {
  it('issue 2797 - reads plain text notes stored in the openpyxl comments directory', async () => {
    const workbook = new ExcelJS.Workbook();
    const cell = workbook.addWorksheet('Sheet1').getCell('A1');
    cell.value = 'value';
    cell.note = 'note';
    const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());

    const rels = 'xl/worksheets/_rels/sheet1.xml.rels';
    const relationships = await zip.file(rels).async('string');
    zip.file(
      rels,
      relationships
        .replace('../comments1.xml', '/xl/comments/comment1.xml')
        .replace('../drawings/vmlDrawing1.vml', '/xl/drawings/commentsDrawing1.vml')
    );
    const types = await zip.file('[Content_Types].xml').async('string');
    zip.file('[Content_Types].xml', types.replace('/xl/comments1.xml', '/xl/comments/comment1.xml'));
    const comments = await zip.file('xl/comments1.xml').async('string');
    zip.file('xl/comments/comment1.xml', comments.replace('<r><t>note</t></r>', '<t>A &amp; B</t>'));
    zip.remove('xl/comments1.xml');
    zip.file('xl/drawings/commentsDrawing1.vml', await zip.file('xl/drawings/vmlDrawing1.vml').async('string'));
    zip.remove('xl/drawings/vmlDrawing1.vml');

    const copy = new ExcelJS.Workbook();
    await copy.xlsx.load(await zip.generateAsync({type: 'nodebuffer'}));
    expect(copy.getWorksheet('Sheet1').getCell('A1').note).to.equal('A & B');
  });
});
