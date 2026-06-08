// Cucumber lifecycle hooks.
// Launch a fresh browser context + page before each scenario and tear it
// down afterwards. Screenshots are attached to the report on failure.

const {
  Before,
  After,
  BeforeAll,
  AfterAll,
  Status,
} = require('@cucumber/cucumber');
const { chromium, firefox, webkit } = require('@playwright/test');
const { config } = require('./env');

const engines = { chromium, firefox, webkit };

let browser;

BeforeAll(async function () {
  const engine = engines[config.browser] || chromium;
  browser = await engine.launch({
    headless: config.headless,
    slowMo: config.slowMo,
  });
});

Before(async function () {
  this.browser = browser;
  this.context = await browser.newContext({
    baseURL: config.baseURL,
    viewport: { width: 1280, height: 720 },
  });
  this.page = await this.context.newPage();
});

After(async function (scenario) {
  if (config.screenshotOnFailure && scenario.result.status === Status.FAILED && this.page) {
    const image = await this.page.screenshot({ fullPage: true });
    await this.attach(image, 'image/png');
  }
  if (this.page) await this.page.close();
  if (this.context) await this.context.close();
});

AfterAll(async function () {
  if (browser) await browser.close();
});
