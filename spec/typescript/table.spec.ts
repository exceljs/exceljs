import { expect } from 'chai';
import * as JSZip from 'jszip';
import { Workbook } from '../..';

describe('tables', () => {
  it('can write a table without a theme', async () => {
    const wb = new Workbook();
    wb.addWorksheet().addTable({
      name: 'Stock',
      ref: 'A1',
      columns: [{ name: 'Quantity' }],
      rows: [[5]],
      style: { theme: null },
    });

    const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
    const xml = await zip.file('xl/tables/table1.xml')!.async('string');
    expect(xml).not.to.match(/<tableStyleInfo[^>]*\bname=/);
  });
});
