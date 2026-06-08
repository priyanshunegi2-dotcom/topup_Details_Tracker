@smoke
Feature: Playwright documentation search
  As a developer
  I want to search the Playwright documentation
  So that I can quickly find information

  Background:
    Given I am on the Playwright home page

  @search
  Scenario: Search for a known topic
    When I search for "locators"
    Then I should see search results containing "Locators"

  @navigation
  Scenario Outline: Navigate to top-level documentation
    When I click the "<linkText>" link
    Then the page title should contain "<expectedTitle>"

    Examples:
      | linkText | expectedTitle |
      | Docs     | Installation  |
      | API      | Library       |
