const fs = require('fs');
const os = require('os');
const JSZip = require('jszip');
const {PassThrough} = require('readable-stream');

const ExcelJS = verquire('exceljs');

const SHEET = 'xl/worksheets/sheet1.xml';
const SHARED_STRINGS = 'xl/sharedStrings.xml';

describe('WorkbookReader with a truncated file', () => {
  let parts;

  // writes the parts in the given order and cuts the file inside of the last one
  async function createTruncated(...lastParts) {
    const zip = new JSZip();
    Object.keys(parts)
      .filter(path => !lastParts.includes(path))
      .concat(lastParts)
      .forEach(path => zip.file(path, parts[path], {createFolders: false}));
    const buffer = await zip.generateAsync({
      type: 'nodebuffer',
      compression: 'DEFLATE',
    });
    const start = buffer.indexOf(lastParts[lastParts.length - 1]);
    return buffer.slice(0, start + 5000);
  }

  function createReader(buffer, options) {
    const stream = new PassThrough();
    stream.end(buffer);
    return new ExcelJS.stream.xlsx.WorkbookReader(stream, options);
  }

  async function iterate(buffer, options, beforeRows) {
    for await (const worksheet of createReader(buffer, options)) {
      if (beforeRows) await beforeRows();
      // eslint-disable-next-line no-unused-vars
      for await (const row of worksheet);
    }
  }

  async function getError(promise) {
    try {
      await promise;
    } catch (error) {
      return error;
    }
    return undefined;
  }

  before(async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Test');
    for (let i = 0; i < 5000; i++) {
      ws.addRow([i, `text ${i}`, Math.random()]);
    }
    const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
    parts = {};
    const paths = Object.keys(zip.files).filter(path => !zip.files[path].dir);
    const contents = await Promise.all(
      paths.map(path => zip.file(path).async('nodebuffer'))
    );
    paths.forEach((path, index) => {
      parts[path] = contents[index];
    });
  });

  it('rejects when the file ends in a worksheet', async () => {
    const buffer = await createTruncated(SHARED_STRINGS, SHEET);
    const error = await getError(iterate(buffer));
    expect(error).to.have.property('message', 'FILE_ENDED');
  });

  it('rejects when the rows are read some time after the worksheet was emitted', async () => {
    const buffer = await createTruncated(SHARED_STRINGS, SHEET);
    const wait = () => new Promise(resolve => setTimeout(resolve, 50));
    const error = await getError(iterate(buffer, {}, wait));
    expect(error).to.have.property('message', 'FILE_ENDED');
  });

  it('rejects when the file ends in the shared strings', async () => {
    const buffer = await createTruncated(SHARED_STRINGS);
    const error = await getError(iterate(buffer));
    expect(error).to.have.property('message', 'FILE_ENDED');
  });

  it('rejects when the file ends in a worksheet that is stored for later', async () => {
    const withoutStrings = parts[SHARED_STRINGS];
    delete parts[SHARED_STRINGS];
    try {
      const buffer = await createTruncated(SHEET);
      const error = await getError(iterate(buffer));
      expect(error).to.have.property('message', 'FILE_ENDED');
    } finally {
      parts[SHARED_STRINGS] = withoutStrings;
    }
  });

  describe('temp files of worksheets that are stored for later', () => {
    const getTempFiles = () =>
      fs
        .readdirSync(os.tmpdir())
        .filter(name => name.startsWith(`tmp-${process.pid}-`));
    let tempFiles;

    beforeEach(() => {
      tempFiles = getTempFiles();
    });

    it('are removed when the file is truncated', async () => {
      const buffer = await createTruncated(SHEET, SHARED_STRINGS);
      const error = await getError(iterate(buffer));
      expect(error).to.have.property('message', 'FILE_ENDED');
      expect(getTempFiles()).to.deep.equal(tempFiles);
    });

    it('are removed when the caller stops early, and the worksheet stays readable', async () => {
      const zip = new JSZip();
      [
        ...Object.keys(parts).filter(path => path !== SHARED_STRINGS),
        SHARED_STRINGS,
      ].forEach(path => zip.file(path, parts[path], {createFolders: false}));
      const buffer = await zip.generateAsync({type: 'nodebuffer'});
      let first;
      for await (const worksheet of createReader(buffer)) {
        first = worksheet;
        break;
      }
      expect(getTempFiles()).to.deep.equal(tempFiles);

      let count = 0;
      // eslint-disable-next-line no-unused-vars
      for await (const row of first) count++;
      expect(count).to.equal(5000);
    });
  });

  it('rejects when the file ends in an ignored part', async () => {
    const buffer = await createTruncated(SHARED_STRINGS);
    const error = await getError(
      iterate(buffer, {sharedStrings: 'ignore', worksheets: 'ignore'})
    );
    expect(error).to.have.property('message', 'FILE_ENDED');
  });

  it('emits an error when reading with events', async () => {
    const buffer = await createTruncated(SHARED_STRINGS, SHEET);
    const reader = createReader(buffer);
    const error = await new Promise((resolve, reject) => {
      reader.on('worksheet', worksheet => worksheet.on('row', () => {}));
      reader.on('error', resolve);
      reader.on('end', () => reject(new Error('unexpected end')));
      reader.read();
    });
    expect(error).to.have.property('message', 'FILE_ENDED');
  });
});
