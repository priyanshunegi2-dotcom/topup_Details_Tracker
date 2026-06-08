// Step definitions for features/search.feature
// Steps are thin: they delegate to the page object and assertions.

const { Given, When, Then } = require('@cucumber/cucumber');
const { expect } = require('@playwright/test');
const { HomePage } = require('../pages/HomePage');

Given('I am on the Playwright home page', async function () {
  this.homePage = new HomePage(this.page);
  await this.homePage.open();
});

When('I search for {string}', async function (term) {
  await this.homePage.search(term);
});

When('I click the {string} link', async function (linkText) {
  await this.homePage.clickNavLink(linkText);
});

Then('I should see search results containing {string}', async function (text) {
  await this.homePage.expectSearchResult(text);
});

Then('the page title should contain {string}', async function (expected) {
  await expect(this.page).toHaveTitle(new RegExp(expected, 'i'));
});
