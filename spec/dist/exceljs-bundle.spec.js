const fs = require('fs');

describe('browser bundles', () => {
  ['exceljs.js', 'exceljs.min.js', 'exceljs.bare.js', 'exceljs.bare.min.js'].forEach(name => {
    it(`${name} has no direct eval`, () => {
      expect(fs.readFileSync(`./dist/${name}`, 'utf8')).not.to.match(/\beval\(/);
    });
  });
});
