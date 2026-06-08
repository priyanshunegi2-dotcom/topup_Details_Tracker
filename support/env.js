// Centralized environment configuration.
// Override any value from the command line, e.g.:
//   cross-env HEADLESS=false BROWSER=firefox BASE_URL=https://example.com npm test

const config = {
  // Which browser engine to launch: chromium | firefox | webkit
  browser: process.env.BROWSER || 'chromium',

  // Run with a visible browser window when HEADLESS=false
  headless: process.env.HEADLESS !== 'false',

  // Slow down each Playwright operation by N ms (useful for debugging)
  slowMo: parseInt(process.env.SLOW_MO || '0', 10),

  // Base URL used by page.goto('/path')
  baseURL: process.env.BASE_URL || 'https://playwright.dev',

  // Default timeout (ms) for Cucumber steps
  defaultTimeout: parseInt(process.env.DEFAULT_TIMEOUT || '30000', 10),

  // Capture a screenshot on failure
  screenshotOnFailure: process.env.SCREENSHOT_ON_FAILURE !== 'false',
};

module.exports = { config };
