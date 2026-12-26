// Checks the installed package on Node.js versions that the test tools no longer support.
// Run it in the folder of a project that has the package installed.
const assert = require('assert');
const {createRequire} = require('module');
const path = require('path');
const {PassThrough} = require('stream');

const {name} = require('../../package.json');

const ExcelJS = createRequire(path.join(process.cwd(), 'index.js'))(name);

const ROWS = 2000;

async function createFile() {
  const stream = new PassThrough();
  const chunks = [];
  stream.on('data', chunk => chunks.push(chunk));
  const workbook = new ExcelJS.stream.xlsx.WorkbookWriter({stream, useSharedStrings: true});
  const worksheet = workbook.addWorksheet('Test');
  for (let i = 1; i <= ROWS; i++) {
    worksheet.addRow([i, `text ${i}`, Math.random()]).commit();
  }
  await workbook.commit();
  return Buffer.concat(chunks);
}

async function countRows(buffer) {
  const stream = new PassThrough();
  stream.end(buffer);
  let count = 0;
  for await (const worksheet of new ExcelJS.stream.xlsx.WorkbookReader(stream)) {
    // eslint-disable-next-line no-unused-vars
    for await (const row of worksheet) count++;
  }
  return count;
}

async function main() {
  const file = await createFile();

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(file);
  assert.strictEqual(workbook.getWorksheet('Test').getCell('B2').value, 'text 2');

  const copy = await workbook.xlsx.writeBuffer();
  assert.strictEqual(await countRows(file), ROWS);
  assert.strictEqual(await countRows(copy), ROWS);

  for (const buffer of [file, copy]) {
    for (const part of [0.2, 0.4, 0.6, 0.8]) {
      const truncated = buffer.slice(0, buffer.length * part);
      // eslint-disable-next-line no-await-in-loop
      await assert.rejects(countRows(truncated), {message: 'FILE_ENDED'});
    }
  }
}

// Node.js exits with 0 when a promise never settles, so success has to be set explicitly.
process.exitCode = 1;
main().then(
  () => {
    process.exitCode = 0;
    console.log(`${name} works on Node.js ${process.version}`); // eslint-disable-line no-console
  },
  error => console.error(error) // eslint-disable-line no-console
);
