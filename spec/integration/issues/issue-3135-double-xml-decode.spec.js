const JSZip = require('jszip');
const {PassThrough} = require('readable-stream');

const ExcelJS = verquire('exceljs');

// based on the test of https://github.com/exceljs/exceljs/pull/3136
describe('github issues', () => {
  describe('issue 3135 - xml entities are decoded twice', () => {
    // literal texts, which look like XML entities, and their plain counterparts
    const TEXTS = ['R&amp;D', 'R&D', '&lt;b&gt;', '&quot;&apos;'];
    const SHEET_NAME = 'R&amp;D';

    async function createWorkbook(useSharedStrings) {
      const stream = new PassThrough();
      const chunks = [];
      stream.on('data', chunk => chunks.push(chunk));
      const finished = new Promise((resolve, reject) => {
        stream.on('end', resolve);
        stream.on('error', reject);
      });

      const wb = new ExcelJS.stream.xlsx.WorkbookWriter({
        stream,
        useSharedStrings,
      });
      const ws = wb.addWorksheet(SHEET_NAME);
      ws.addRow(TEXTS).commit();
      ws.addRow(TEXTS.map(result => ({formula: 'A1', result}))).commit();
      ws.commit();
      await wb.commit();
      await finished;

      return Buffer.concat(chunks);
    }

    async function load(buffer) {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(buffer);
      return wb;
    }

    function check(ws) {
      expect(ws.name).to.equal(SHEET_NAME);
      TEXTS.forEach((text, index) => {
        expect(ws.getCell(1, index + 1).value).to.equal(text);
        expect(ws.getCell(2, index + 1).result).to.equal(text);
      });
    }

    async function readStream(buffer) {
      const stream = new PassThrough();
      stream.end(buffer);
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(stream, {
        worksheets: 'emit',
        sharedStrings: 'cache',
      });

      const sheets = [];
      for await (const ws of reader) {
        const sheet = {name: ws.name, values: [], results: []};
        for await (const row of ws) {
          TEXTS.forEach((text, index) => {
            const cell = row.getCell(index + 1);
            if (row.number === 1) {
              sheet.values.push(cell.value);
            } else {
              sheet.results.push(cell.result);
            }
          });
        }
        sheets.push(sheet);
      }
      return sheets;
    }

    [true, false].forEach(useSharedStrings => {
      describe(`useSharedStrings: ${useSharedStrings}`, () => {
        let buffer;

        before(async () => {
          buffer = await createWorkbook(useSharedStrings);
        });

        it('keeps the texts when loading', async () => {
          const wb = await load(buffer);
          check(wb.worksheets[0]);
        });

        it('keeps the texts when loading, saving and loading again', async () => {
          const wb = await load(buffer);
          const copy = await load(await wb.xlsx.writeBuffer());
          check(copy.worksheets[0]);
        });

        it('keeps the texts when streaming', async () => {
          const sheets = await readStream(buffer);
          expect(sheets).to.deep.equal([
            {name: SHEET_NAME, values: TEXTS, results: TEXTS},
          ]);
        });
      });
    });

    // ExcelJS itself writes inline strings only for rich texts
    it('keeps the texts of inline strings when streaming', async () => {
      const zip = await JSZip.loadAsync(await createWorkbook(false));
      const path = 'xl/worksheets/sheet1.xml';
      const xml = await zip.file(path).async('string');
      const inlineXml = xml.replace(
        /t="str"><v>([^<]*)<\/v>/g,
        't="inlineStr"><is><t>$1</t></is>'
      );
      expect(inlineXml.split('t="inlineStr"')).to.have.length(TEXTS.length + 1);
      zip.file(path, inlineXml);

      const buffer = await zip.generateAsync({type: 'nodebuffer'});
      const [sheet] = await readStream(buffer);
      expect(sheet.values).to.deep.equal(TEXTS);
    });
  });
});
