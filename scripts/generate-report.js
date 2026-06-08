// Generates a rich HTML report from the cucumber JSON output.
// Run automatically via `npm run report` (or `npm run test:report`).

const fs = require('fs');
const path = require('path');
const report = require('multiple-cucumber-html-reporter');

const jsonDir = path.resolve(__dirname, '..', 'reports');
const jsonFile = path.join(jsonDir, 'cucumber-report.json');

if (!fs.existsSync(jsonFile)) {
  console.error(`No cucumber JSON found at ${jsonFile}. Run the tests first.`);
  process.exit(1);
}

report.generate({
  jsonDir,
  reportPath: path.join(jsonDir, 'html'),
  reportName: 'Playwright + Cucumber BDD Report',
  pageTitle: 'Test Report',
  displayDuration: true,
  metadata: {
    browser: { name: process.env.BROWSER || 'chromium', version: 'latest' },
    device: 'Local test machine',
    platform: { name: process.platform, version: process.version },
  },
});

console.log(`HTML report generated at ${path.join(jsonDir, 'html', 'index.html')}`);
