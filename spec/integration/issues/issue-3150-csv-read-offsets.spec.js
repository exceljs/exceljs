const {PassThrough} = require('stream');

const ExcelJS = verquire('exceljs');

describe('issue 3150 - CSV timestamps with time zone offsets', () => {
  function read(data, options) {
    const stream = new PassThrough();
    stream.end(data);
    return new ExcelJS.Workbook().csv.read(stream, options);
  }

  it('round-trips dates written with dateUTC', async () => {
    const book = new ExcelJS.Workbook();
    const date = new Date('2025-01-01T01:00:00Z');
    book.addWorksheet('Dates').addRow([date]);
    const sheet = await read(await book.csv.writeBuffer({dateUTC: true}));
    expect(sheet.getCell('A1').value).to.deep.equal(date);
  });

  it('reads the same instant from different numeric offsets', async () => {
    const sheet = await read(
      '2025-01-01T01:00:00+00:00,2025-01-01T06:30:00+05:30,2024-12-31T19:00:00-06:00'
    );
    const date = new Date('2025-01-01T01:00:00Z');
    expect(sheet.getRow(1).values.slice(1)).to.deep.equal([date, date, date]);
  });

  it('keeps invalid dates, times and offsets as text', async () => {
    const values = ['2025-02-29T01:00:00Z', '2025-01-01T24:00:00Z', '2025-01-01T01:00:00+01:60'];
    const sheet = await read(values.join(','));
    expect(sheet.getRow(1).values.slice(1)).to.deep.equal(values);
  });

  it('honors an explicit dateFormats list without the timestamp format', async () => {
    const value = '2025-01-01T01:00:00Z';
    const sheet = await read(value, {dateFormats: ['YYYY-MM-DD']});
    expect(sheet.getCell('A1').value).to.equal(value);
  });
});
