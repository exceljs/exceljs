const fs = require('fs');
const path = require('path');
const manifest = require('../../package.json');

describe('package manifest', () => {
  it('is published publicly under the hardcodevibes scope', () => {
    expect(manifest.name).to.equal('@hardcodevibes/exceljs');
    expect(manifest.publishConfig).to.deep.equal({access: 'public'});
  });
  it('points to the fork, as npm trusted publishing requires', () => {
    expect(manifest.repository.url).to.equal(
      'git+https://github.com/HardCodeVibes/exceljs.git'
    );
  });
  it('is imported by its scoped name in the READMEs', () => {
    ['README.md', 'README_zh.md'].forEach(file => {
      const text = fs.readFileSync(path.join(__dirname, '../..', file), 'utf8');
      expect(text, file).to.include('require(\'@hardcodevibes/exceljs\')');
      expect(text, file).to.not.match(/require\('exceljs/);
    });
  });
});
