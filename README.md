# Playwright + Cucumber BDD Framework (JavaScript)

End-to-end test automation using [Playwright](https://playwright.dev) for browser
control and [Cucumber](https://github.com/cucumber/cucumber-js) for BDD-style
Gherkin scenarios.

## Project structure

```
.
├── features/                # Gherkin .feature files (the specs)
│   └── search.feature
├── step-definitions/        # Glue code that implements each Gherkin step
│   └── search.steps.js
├── pages/                   # Page Object Models (selectors + page actions)
│   └── HomePage.js
├── support/                 # Framework wiring
│   ├── env.js               # Centralized configuration (browser, urls, timeouts)
│   ├── world.js             # Custom Cucumber World (per-scenario state)
│   └── hooks.js             # Before/After hooks: launch + tear down browser
├── scripts/
│   └── generate-report.js   # Builds an HTML report from the JSON output
├── reports/                 # Generated reports (gitignored)
├── cucumber.js              # Cucumber runner configuration
└── package.json
```

## Setup

```bash
npm install
npx playwright install            # download browser binaries
```

## Running tests

| Command                  | Description                                  |
| ------------------------ | -------------------------------------------- |
| `npm test`               | Run all scenarios (headless)                 |
| `npm run test:headed`    | Run with a visible browser window            |
| `npm run test:smoke`     | Run only scenarios tagged `@smoke`           |
| `npm run test:parallel`  | Run scenarios across 3 workers               |
| `npm run report`         | Generate the HTML report from last run       |
| `npm run test:report`    | Run tests then always generate the report    |

### Configuration via environment variables

All settings live in `support/env.js` and can be overridden at the command line:

```bash
# Run Firefox, visible, against a different site, slowed down
cross-env BROWSER=firefox HEADLESS=false BASE_URL=https://example.com SLOW_MO=200 npm test
```

| Variable               | Default                  | Description                          |
| ---------------------- | ------------------------ | ------------------------------------ |
| `BROWSER`              | `chromium`               | `chromium` \| `firefox` \| `webkit`  |
| `HEADLESS`             | `true`                   | Set `false` to see the browser       |
| `SLOW_MO`              | `0`                      | Delay (ms) between actions           |
| `BASE_URL`             | `https://playwright.dev` | Base URL for `page.goto('/path')`    |
| `DEFAULT_TIMEOUT`      | `30000`                  | Step timeout (ms)                    |
| `SCREENSHOT_ON_FAILURE`| `true`                   | Attach screenshot to report on fail  |

## Tags

Scenarios are tagged (e.g. `@smoke`, `@search`). Filter with:

```bash
npx cucumber-js --tags "@smoke and not @navigation"
```

## Adding a new test

1. Write a `.feature` file in `features/` using Gherkin (`Given/When/Then`).
2. Add a Page Object in `pages/` for any new page.
3. Implement the steps in `step-definitions/`. Run `npm test` — Cucumber prints
   snippets for any undefined steps you can paste in.
