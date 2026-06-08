// Custom Cucumber World.
// One instance is created per scenario, so each scenario gets an isolated
// browser context and page. Step definitions access these via `this`.

const { setWorldConstructor, setDefaultTimeout, World } = require('@cucumber/cucumber');
const { config } = require('./env');

setDefaultTimeout(config.defaultTimeout);

class CustomWorld extends World {
  constructor(options) {
    super(options);
    // Populated in hooks.js (Before/After)
    this.browser = null;
    this.context = null;
    this.page = null;
    this.config = config;
  }
}

setWorldConstructor(CustomWorld);
