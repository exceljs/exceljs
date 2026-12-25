/* eslint-env browser */
// Runs the browserified specs against dist/exceljs.js in headless Chrome.
const path = require('path');
const {files: jasmineFiles} = require('jasmine-core');
const puppeteer = require('puppeteer');

const root = path.join(__dirname, '../..');
const scripts = [
  path.join(jasmineFiles.path, 'jasmine.js'),
  path.join(root, 'dist/exceljs.js'),
  path.join(root, 'build/web/exceljs.spec.js'),
];

async function run() {
  const browser = await puppeteer.launch({
    headless: 'shell',
    args: ['--no-sandbox'],
  });
  try {
    const page = await browser.newPage();
    const pageErrors = [];
    page.on('pageerror', error => pageErrors.push(error));
    page.on('console', message => console.warn(`[browser] ${message.text()}`));

    for (const script of scripts) {
      // eslint-disable-next-line no-await-in-loop
      await page.addScriptTag({path: script});
    }

    const {specs, overallStatus} = await page.evaluate(async () => {
      const results = [];
      const env = window.jasmine.getEnv();
      env.addReporter({
        specDone: ({fullName, status, failedExpectations}) =>
          results.push({
            fullName,
            status,
            errors: failedExpectations.map(e => e.message),
          }),
      });
      const done = await env.execute();
      return {specs: results, overallStatus: done.overallStatus};
    });

    console.warn(`Browser specs in ${await browser.version()}`);
    specs.forEach(({fullName, status, errors}) => {
      console.warn([`  ${status}: ${fullName}`, ...errors].join('\n    '));
    });
    pageErrors.forEach(error => console.warn(error));

    // jasmine reports "incomplete" when no specs were found
    if (overallStatus !== 'passed' || pageErrors.length) {
      throw new Error(
        `Browser specs ${overallStatus}, ${pageErrors.length} page errors`
      );
    }
  } finally {
    await browser.close();
  }
}

run().catch(error => {
  console.error(error); // eslint-disable-line no-console
  process.exitCode = 1;
});
