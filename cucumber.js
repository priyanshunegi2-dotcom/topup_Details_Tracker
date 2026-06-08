// Cucumber configuration file
// Docs: https://github.com/cucumber/cucumber-js/blob/main/docs/configuration.md

const common = [
  '--require support/**/*.js',          // hooks + world
  '--require step-definitions/**/*.js', // step definitions
  '--format progress-bar',
  '--format json:reports/cucumber-report.json',
  '--format-options \'{"snippetInterface": "async-await"}\'',
].join(' ');

module.exports = {
  default: common,
};
