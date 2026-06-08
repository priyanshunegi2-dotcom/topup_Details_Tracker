// Page Object for the Playwright home page.
// Page objects keep selectors and page-specific actions out of step
// definitions, making tests easier to maintain.

const { expect } = require('@playwright/test');

class HomePage {
  constructor(page) {
    this.page = page;
    // Locators
    this.searchTrigger = page.getByRole('button', { name: 'Search' });
    this.searchInput = page.getByPlaceholder('Search docs');
  }

  async open() {
    await this.page.goto('/');
  }

  async search(term) {
    await this.searchTrigger.click();
    await this.searchInput.fill(term);
    // Wait for the search results list to populate
    await this.page.waitForTimeout(1000);
  }

  async clickNavLink(linkText) {
    await this.page.getByRole('link', { name: linkText, exact: true }).first().click();
  }

  async expectSearchResult(text) {
    await expect(this.page.getByRole('link', { name: new RegExp(text, 'i') }).first()).toBeVisible();
  }
}

module.exports = { HomePage };
