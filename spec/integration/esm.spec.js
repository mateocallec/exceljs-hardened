const {execFileSync} = require('child_process');

// runs in a child process: the package imports itself by name, through "exports"
const run = code =>
  JSON.parse(execFileSync(process.execPath, ['--input-type=module', '-e', code], {encoding: 'utf8'}));

describe('ES module entry point', () => {
  it('exports every CommonJS member by name', () => {
    const result = run(`
      import {createRequire} from 'module';
      import ExcelJS, * as named from 'exceljs-hardened';
      const cjs = createRequire(process.cwd() + '/')('exceljs-hardened');
      console.log(JSON.stringify({
        expected: Object.keys(cjs).sort(),
        actual: Object.keys(named).filter(key => key !== 'default').sort(),
        same: ExcelJS === cjs && named.Workbook === cjs.Workbook,
      }));
    `);
    expect(result.actual).to.deep.equal(result.expected);
    expect(result.same).to.equal(true);
  });
});
