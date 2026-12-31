const utils = verquire('utils/utils');

describe('utils', () => {
  describe('xmlEncode', () => {
    it('encodes xml text', () => {
      expect(utils.xmlEncode('<')).to.equal('&lt;');
      expect(utils.xmlEncode('>')).to.equal('&gt;');
      expect(utils.xmlEncode('&')).to.equal('&amp;');
      expect(utils.xmlEncode('"')).to.equal('&quot;');
      expect(utils.xmlEncode('\'')).to.equal('&apos;');

      expect(
        utils.xmlEncode(
          'abc\x00\x01\x02\x03\x04\x05\x06\x07\x08\x0b\x0e\x0f\x10\x11\x12\x13\x14\x15\x16\x17\x18\x19\x1a\x1b\x1c\x1d\x1e\x1f\x20abc\x7f'
        )
      ).to.equal('abc abc');

      expect(
        utils.xmlEncode('<a href="www.whatever.com">Talk to the H&</a>')
      ).to.equal(
        '&lt;a href=&quot;www.whatever.com&quot;&gt;Talk to the H&amp;&lt;/a&gt;'
      );

      expect(utils.xmlEncode('new\x0aline')).to.equal('new\x0aline');
    });
  });
  describe('isDateFmt', () => {
    ['yyyy-mm-dd'].forEach(fmt => {
      it(`'${fmt}' a date`, () => {
        expect(utils.isDateFmt(fmt)).to.be.true();
      });
    });

    ['', '[Green]#,##0 ;[Red](#,##0)'].forEach(fmt => {
      it(`'${fmt}' is not a date`, () => {
        expect(utils.isDateFmt(fmt)).to.be.false();
      });
    });
  });

  describe('dateToExcel', () => {
    it('accounts for the fictitious leap day in the 1900 date system', () => {
      expect(utils.dateToExcel(new Date(Date.UTC(1900, 0, 1)))).to.equal(1);
      expect(utils.dateToExcel(new Date(Date.UTC(1900, 1, 28, 12)))).to.equal(59.5);
      expect(utils.dateToExcel(new Date(Date.UTC(1900, 2, 1)))).to.equal(61);
      expect(utils.dateToExcel(new Date(Date.UTC(1904, 0, 2)), true)).to.equal(1);
    });

    it('should convert date to excel properly', () => {
      const myDate = new Date(Date.UTC(2017, 11, 15, 17, 0, 0, 0));

      const excelDate = utils.dateToExcel(myDate, false);

      expect(excelDate).to.equal(43084.70833333333);
    });
  });

  describe('excelToDate', () => {
    it('reads dates before March 1900 without shifting time-only values', () => {
      expect(utils.excelToDate(0.5)).to.deep.equal(new Date(Date.UTC(1899, 11, 30, 12)));
      expect(utils.excelToDate(1)).to.deep.equal(new Date(Date.UTC(1900, 0, 1)));
      expect(utils.excelToDate(59.5)).to.deep.equal(new Date(Date.UTC(1900, 1, 28, 12)));
      expect(utils.excelToDate(61)).to.deep.equal(new Date(Date.UTC(1900, 2, 1)));
      expect(utils.excelToDate(1, true)).to.deep.equal(new Date(Date.UTC(1904, 0, 2)));
    });

    it('still maps the fictitious February 29 to February 28', () => {
      expect(utils.excelToDate(60)).to.deep.equal(new Date(Date.UTC(1900, 1, 28)));
      expect(utils.excelToDate(60.5)).to.deep.equal(new Date(Date.UTC(1900, 1, 28, 12)));
    });

    it('should round to the nearest millisecond when parsing excel date', () => {
      const myDate = new Date(Date.UTC(2017, 11, 15, 17, 0, 0, 0));
      const excelDate = utils.dateToExcel(myDate, false);

      const dateConverted = utils.excelToDate(excelDate, false);

      expect(dateConverted).to.deep.equal(myDate);
    });
    it('should not lost millisecond precision when parsing excel date', () => {
      const myDate = new Date(Date.UTC(2017, 11, 15, 17, 0, 0, 0));
      const excelDate = utils.dateToExcel(myDate, false);

      const dateConverted = utils.excelToDate(excelDate, false);

      expect(dateConverted).to.deep.equal(myDate);
    });
  });
});
