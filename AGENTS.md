# AGENTS.md — Coding, Security & Architecture Guidelines

All AI coding agents and contributors MUST adhere strictly to the rules below.

## 0. Current Repository Layout (read first)

This repository is a `pnpm` **workspace** (`pnpm-workspace.yaml`, `packages/*`).

```text
package.json                  # Workspace root: shared devDeps + scripts that delegate to every package
pnpm-workspace.yaml           # packages: ["packages/*"]
eslint.config.js, .prettierrc.json, .prettierignore   # root level, cover all packages
.github/workflows/ci.yml      # CI: format:check, lint, typecheck, test:coverage, build (root scripts)
web-plan.md                   # Plan for the PWA frontend + GAS JSON API

packages/budget-scripts-gas/  # @budget/scripts-gas: container-bound GAS project (TypeScript)
  src/index.ts                #   GAS entry point: triggers, menu actions, custom sheet formulas, doGet/doPost (all exported)
  src/api/                    #   Web App JSON API: router (doGet/doPost), auth (API_KEY), site (BUDGET_SITE guard: wrong_site), handlers, serialize (DTOs)
  src/api/google-auth.ts, sessions.ts, access.ts  # Google sign-in (oauthCallback/oauthClaim, token exchange), sessions, sharing roles
  src/api/auth-menu.ts        #   Sheet menu "Get app link" and "Sign out all devices"
  src/api/sign-in-check.ts    #   checkGoogleSignIn (menu / editor): permissions, Script Properties, token endpoint probe
  src/api/deployment.ts       #   the /exec URL: WEB_APP_URL, else the built-in deployment ID; never ScriptApp getUrl()
  src/util/budgeting.util.ts  #   Receipt import (recordReceiptsCore), transaction sheet creation, splitTransaction (N children)
  src/util/receipt-rules.util.ts, global-variables-setup.util.ts  # load/validate ReceiptRules; setupAddOptionalGlobalVariables
  src/api/receipt-rules-handlers.ts  #   fetchReceiptEmails (read-only), getReceiptRules, saveReceiptRules
  src/util/lock.util.ts       #   Script-lock helpers shared by the API and existing entry points
  src/util/gmail.util.ts      #   Gmail batch helpers: chunking (<=100) and getMessagesForThreads with per-thread fallback
  src/util/variables.util.ts  #   Variables!A1:B30 + per-sheet SheetVariables readers (memoized)
  src/util/a1.util.ts         #   A1 notation helpers shared by the Variables setup utilities
  src/util/util.ts, spreadsheet-util.util.ts
  src/models/                 #   receipt-info, thread-info, thread-list (Gmail parsing)
  scripts/build.ts            #   esbuild bundler -> dist/index.js (+ top-level GAS function footer); BUDGET_SITE / --site bakes the site, GAS_DEPLOYMENT_ID (optional, never printed) the deployment (build-site.ts)
  scripts/deploy-version.ts   #   deploy-only: new Apps Script version only when dist/ changed (logic and tests: deploy-version-plan.ts, test/deploy-version.test.ts)
  test/*.test.ts              #   Vitest characterization tests
  test/gas-mocks/             #   In-memory SpreadsheetApp / GmailApp / Logger / PropertiesService / LockService / ContentService / Utilities / CacheService / UrlFetchApp / Session / ScriptApp / HtmlService mocks; google-oauth.ts = fake Google token endpoint (tests and demo only)
  test/fixtures/              #   Shared pure-data fixtures: receipts.ts (sample emails + expected parse results), sheets.ts (demo/sample sheet data)
  dev/, scripts/dev-server.ts #   Local demo backend: real doPost/doGet on the mocks + HTTP server (`pnpm run demo`), bundled to .demo/ (gitignored)
  appsscript.json             #   GAS manifest (copied to dist/ by the build)
  .claspignore                #   clasp whitelist; the gitignored .clasp.json also lives in this package
  tsconfig.json, tsconfig.test.json, vitest.config.ts

packages/budget-shared/       # @budget/shared: source-only pure TS (no build step, no DOM/GAS globals)
  src/receipt-rules*.ts       #   receipt rule types, validation, engine (applyReceiptRules), DEFAULT_RECEIPT_RULES
  src/receipt-query.ts        #   Gmail search query builder
  src/types.ts                #   API DTOs and request/response types
  src/math.ts                 #   evaluateMathExpression (parser), formatSplitCostFormula, parseAmountInput (plain number vs math), split parent total parse/build
  src/formula-compare.ts      #   compareFormulas (cost formula text, A1 vs R1C1) for conflict auto-accept
  src/fingerprint.ts          #   computeRowFingerprint (FNV-1a), shared by client and server
  src/names.ts                #   split-name helpers, isUnsafeFreeText
  src/deployment-id.ts        #   short deployment ID (…abc123) and the app link warning, shown by "Get app link" and the web app
  test/*.test.ts

packages/budget-web/          # @budget/web: React 19 + Vite + Tailwind v4 PWA (GitHub Pages, base path /gas-budget-scripts/)
  src/crypto/                 #   credential-vault.ts (non-extractable AES-GCM CryptoKey in IndexedDB), kv-store.ts
  src/api/client.ts           #   callApi: POST text/plain, redirect follow, key or session in body, typed errors
  src/auth/                   #   Google sign-in: PKCE/state/nonce, redirect + app-link parsing (google-sign-in.ts), flow (sign-in.ts)
  src/sync/                   #   engine.ts (cache, FIFO queue, conflicts, receipts), optimistic.ts
  src/components/variables/   #   Customize variables dialog (rules editor, email fetcher, live preview)
  src/lib/, src/components/   #   pure row/split helpers; React UI
  src/**/*.test.ts(x)         #   Vitest (jsdom, @testing-library/react, fake-indexeddb)
  e2e/, playwright.config.ts  #   Playwright (Chromium) end-to-end tests against the demo backend + Vite dev server
  scripts/generate-licenses.ts, license-checker.config.json, additional-licenses/   # postinstall/build: public/licenses.html (gitignored)
  scripts/generate-icons.ts   #   one-off helper that wrote public/icon-*.png
  src/lib/site.ts             #   SITE (prod|test, from VITE_SITE) and storageName(): every localStorage key / IndexedDB name goes through it (test site: "budget-test" prefix; prod names unchanged)
  src/lib/site-build.ts       #   per-site build settings for vite.config.ts: base path, manifest (separate PWA), Workbox cacheId, prod's /test/ navigation denylist, index.html labels
  scripts/publish-pages.sh    #   deploy-only: publishes one site's build to gh-pages, touching only its own subtree (tested by scripts/publish-pages.test.ts)
.github/workflows/deploy.yml   # Deploy on push: deploy-budget-sheet -> environment "production" (real sheet's GAS + Pages root); main -> "test" (test sheet's GAS + /test/). Order: checks, clasp push (+ deploy -i only if the script changed), web build, publish to gh-pages
gh-pages (branch)             # Pages source "Deploy from a branch": prod at the root, test site under test/, .nojekyll. Written only by deploy.yml
```

Paths such as `src/`, `test/`, `scripts/` in the rules below are relative to `packages/budget-scripts-gas/` unless stated otherwise.

**Status:** the GAS API (`web-plan.md` Step 2) and `packages/budget-web` (`@budget/web`, Steps 3-4) are implemented. Run the web app with `pnpm --filter @budget/web run dev`; `vite preview` serves the production build under `/gas-budget-scripts/` (`VITE_SITE=test` builds the test site for `/gas-budget-scripts/test/`). CI deploys test from `main` and production from `deploy-budget-sheet` (`.github/workflows/deploy.yml`, README "Release process"). Package-scoped commands: `pnpm --filter @budget/scripts-gas run <script>`. Root `push`/`start`/`login`/`open`/`pull`/`connect` delegate to the GAS package. Update this section as packages land.

---

## 1. CRITICAL SECURITY RULES (ZERO TOLERANCE)

1. **NEVER Hardcode Secrets, URLs, or Personal Identifiers:**
   - **NEVER** commit, hardcode, or place real Google Apps Script Web App Deployment URLs (`https://script.google.com/macros/s/<id>/exec`), Script IDs, API keys, tokens, Spreadsheet IDs, or personal email addresses in any source file, test file, configuration file, `.env` file committed to git, or documentation. Use placeholders such as `SCRIPT_PROJECT_ID`, `<deployment-id>`, and `@example.com` addresses in tests (see `packages/budget-scripts-gas/test/gas-mocks/index.ts`). Public vendor sender addresses already in `src/` (Chase/PayPal/Venmo) are not personal identifiers.
   - In the GAS code, all secrets (such as `API_KEY`, `OAUTH_CLIENT_SECRET`) MUST be read at runtime from `PropertiesService.getScriptProperties()`. Store only hashes of session tokens. Never log codes, verifiers, tokens or secrets.
   - In the web app, the GAS Deployment URL and `API_KEY` MUST be provided by the user at runtime via the UI Settings dialog (or the URL via an app link's `#gas=` fragment). The OAuth client ID comes from the server (`getAuthConfig`), never from the bundle.
   - `.clasp*.json` files are gitignored (they contain the Script ID). Never commit them.
2. **NEVER Store Plaintext Credentials in `localStorage`:**
   - In the web app, connection credentials (`gasWebAppUrl` and `apiKey` or the Google `session`, and a pending sign-in's PKCE verifier) MUST be encrypted using the Web Crypto API (`crypto.subtle`) with a non-extractable (`extractable: false`) `AES-GCM` 256-bit `CryptoKey` stored in `IndexedDB`.
   - Only encrypted ciphertext (`iv` + `ciphertext`) may be persisted. Decrypt only in-memory, inside the request execution scope.
   - This protects against copying stored data off the device; it does NOT protect against script running in the page (XSS). Never add third-party scripts loaded at runtime, `eval`, `new Function`, or `dangerouslySetInnerHTML` with sheet data.
3. **Never authenticate via URL query strings.** The API key and the session token travel only in the JSON body of `POST` requests (GAS `doPost` cannot read request headers). The only exception is Google's one-time `code` and `state` on the redirect back to the app, which the app removes from the address bar at once. No Google JavaScript runs in the page: sign-in is a full-page redirect.
4. **Never write unvalidated user text that GAS will interpret as a formula.** `Range.setValues()` treats any string beginning with `=` as a formula. Cost formulas must be produced only by the shared formula builder from an expression validated by the shared math parser. Free-text fields (e.g. `Name`) beginning with `=`, `+`, `-`, or `@` must be rejected or prefixed with `'` server-side.

---

## 2. AGENT SAFETY: THINGS YOU MUST NOT RUN

The scripts below change the user's **live** Google Apps Script project and spreadsheet. Do not run them unless the user explicitly asks you to in this session:

- `pnpm run push`, `pnpm start` (runs `clasp push --watch`), `pnpm run login`, `pnpm run connect`, `pnpm exec clasp ...` (`push`, `deploy`, `undeploy`, `run`, ...).
- Anything that calls a deployed `/exec` URL.
- **Deploys (CI):** never push, merge into (including merging a pull request), or force-push `main`, `deploy-budget-sheet`, or `gh-pages`; never trigger, re-run, or cancel the deploy workflow (`gh workflow run`, `gh run rerun`, `gh run cancel`, the Actions UI or API); never read, set, or delete repository or environment secrets/variables (`gh secret`, `gh variable`, the API). A push to `main` (test) or `deploy-budget-sheet` (production) immediately pushes and redeploys that sheet's Apps Script project and publishes its site. Never run `scripts/publish-pages.sh` against the real remote (its tests use throwaway local repos).

Never edit `dist/` by hand (it is generated and gitignored). Do not commit unless asked.

Branches: `main` is development and deploys the **test** budget sheet and the `/test/` site. `deploy-budget-sheet` is production (real sheet, site root). Pushing or merging to either deploys automatically (see the rule above). `gh-pages` holds the published sites. Only the owner pushes these branches.

Test site isolation (keep it when changing the web app): new localStorage keys / IndexedDB names must go through `storageName()` in `packages/budget-web/src/lib/site.ts` (`src/lib/site.test.ts` fails otherwise); prod names never change. The API refuses requests whose `site` does not match the sheet's `BUDGET_SITE` Script Property (`src/api/site.ts`, error `wrong_site`).

---

## 3. DATA INTEGRITY & SPREADSHEET COMPATIBILITY RULES

1. **Preserve existing spreadsheet behavior.** The tests in `test/` are characterization tests that pin current cell values, formulas, labels, and error messages. A change that makes a test fail is a behavior change. Only update the test when the behavior change is intended and stated in the task or plan, and call out each updated expectation in your report. Never weaken an assertion just to make it pass.
2. **Prevent Silent Data Overwrites (web app):**
   - Never overwrite a sheet row from the web app without verifying, **on the server inside `LockService.getScriptLock()`**, that the row still matches the client's `baseFingerprint` (the row's state at the client's last pull). The fingerprint algorithm lives in the shared package and must be identical on client and server.
   - If the row changed, reject the write and return the current row. The client surfaces a 3-way conflict (`Original Value`, `Discarded Local Change`, `Current Remote Value`) and requires an explicit choice (`Accept Remote` or `Overwrite with Mine`).
3. **Spreadsheet formula and split conventions.** These match `splitTransaction` in `src/util/budgeting.util.ts`, which is pinned by `test/budgeting.test.ts`:
   - **Parent cost cell:** a plain number cost `C` becomes `=C-R[n]C[0]`, where `n` is the new child's row offset from the parent. An existing formula cost keeps its text, and `-R[n]C[0]` is appended. A web-initiated N-way split of an unsplit row writes `=C-R[1]C[0]-R[2]C[0]...-R[N]C[0]`.
   - Note: real Sheets returns A1 notation from `getFormulas()` (e.g. `=45-C12`). Use `getFormulasR1C1()` when you need relative references. The test mocks store formula text verbatim and do not convert notation.
   - **Child cost cell (Pre-Tax ON):** `=${TaxMultiplier}*(${expression})`. The native split writes `=${TaxMultiplier}*(0)`.
   - **Child cost cell (Pre-Tax OFF):** `=${expression}` with no outer parentheses (e.g. `=1+3.23*2`), or a raw number when the input is a single numeric literal.
   - **Split names:** the parent name gets `" | "` appended only if it does not already contain `"|"`. A child name is `"<parent name before ' | '> | <item note>"`. `doTransactionRowInfosSeemEqual` groups rows by equal date AND (equal prefix before `"|"` OR equal first third of the name). Keep this so native split/grouping keeps working.
   - **Native split columns:** a new child row copies `Paid with` (type) and leaves `Envelope` (category) blank. A new child's `Tax Deductible` (col 6) is blank too. Shifting rows down moves Date/Name/Cost (cols 0–2) and Envelope/Paid with/Tax Deductible (cols 4–6), so each value stays with its transaction; col 3 (Current Balance formula) is never moved. The web split uses the same code, so it matches native.
4. **Gmail processing (current behavior, `web-plan.md` §4.2):** Receipt parsing is driven by the `ReceiptRules` global variable (Variables!A1:B30), whose defaults live in `@budget/shared` (`receipt-rules*.ts`); the senders in the Gmail query come from the rules too. `recordReceiptsCore` (in `budgeting.util.ts`) records receipts and, when marking, labels threads with the Gmail batch APIs in chunks of ≤100: `Receipts/Scripted` on every thread; valid threads also get `Receipts` and are archived; errored threads (written to the sheet with a red name cell) get `Receipts/Error`; non-receipt-only threads (`ThreadList.ignoredThreads`) get `Receipts/Ignored`. Errored and ignored threads stay in the inbox. `recordReceipts` wraps the core and keeps the `getUi().alert`/throw on errors for menu and trigger callers; the web API calls the core directly. Labels are created only when a non-empty batch needs them. Thread messages are read with one `GmailApp.getMessagesForThreads` per 100 threads (`gmail.util.ts`), falling back to per-thread `getMessages()` if the batch fails. A thread with any receipt whose date fits no transaction sheet is skipped whole (nothing written, not labeled, stays in the inbox) and reported (`skippedReceipts`; API `receiptsWithoutSheet`); the other threads import exactly as without it. `recordReceiptsOnSheet` writes notes with one `setNotes` per run of consecutive noted rows and backgrounds with one `RangeList.setBackground` per color, touching only the cells it used to touch. `test/receipt-import-golden.test.ts` pins the full end state; keep its snapshots unchanged.

---

## 4. BUILD, TOOLING & GAS CONVENTIONS

1. **Tooling & Package Manager:**
   - Always use `pnpm` (Volta-pinned: Node `24.16.0`, `pnpm 10.34.5`). Never use `npm` or `yarn`.
   - TypeScript: `typescript` is aliased to `@typescript/typescript6` (typescript-eslint needs the TS 6 API), while `@typescript/native` (TypeScript 7) provides `tsc` for `typecheck`. Keep both aliases. New packages must use the root-installed versions; do not add a separate `typescript` version.
   - ESLint (flat config `eslint.config.js`, typescript-eslint + `eslint-config-prettier`) and Prettier (`.prettierrc.json`) are enforced in pre-commit and CI.
   - Keep shared DTOs, the fingerprint function, the inline math parser, and the formula builder in `@budget/shared`. Never duplicate them in frontend or backend.
2. **GAS build pipeline (`scripts/build.ts`):**
   - The entry point is `src/index.ts`. Any function that GAS must call (triggers, menu actions, custom formulas, `doGet`/`doPost`, editor-run helpers) MUST be exported from `src/index.ts` as `export function name(...)` or `export { name } from "..."`. The build discovers exports by regex and emits top-level `function name(...args)` wrappers.
   - Menu actions are dispatched by name via the `menuActions` map in `src/index.ts`. Add new menu items to both `menu` and `menuActions`.
   - Keep `minify: false` so deployed code stays readable in the Apps Script editor.
   - In code reachable from `doGet`/`doPost` or time-driven triggers, use `SpreadsheetApp.getActiveSpreadsheet()`, never `getActiveSheet()`/`getActiveRange()`/`setActiveRange()`, and never call `SpreadsheetApp.getUi()` without a try/catch. `getUi()` throws outside an interactive editor session. `variables.util.ts` already uses `getActiveSpreadsheet()`.
   - `src/` keeps module-level caches (`Variables`, Gmail labels). Each GAS execution starts fresh, so do not rely on caches persisting across requests.
3. **GAS & Gmail performance:**
   - In **new or modified** code, never call `getValues()`/`getFormulas()`/`setValues()`/`setNote()`/`setBackground()` inside a row-by-row loop. Read and write contiguous ranges in one batch (`getValues`, `getFormulas`, `getNotes`, `getBackgrounds`, `setValues`, `setNotes`, `setBackgrounds`). Existing code (`splitTransaction`'s row scan, `recordReceiptsOnSheet`'s per-row note/background writes) still does per-row I/O. Do not refactor it opportunistically. Change it only with tests that prove identical output.
   - Gmail batch APIs (`GmailLabel.addToThreads`, `GmailApp.moveThreadsToArchive`) accept at most 100 threads per call. Chunk larger arrays.
4. **Web app → GAS requests:** send `POST` with `Content-Type: text/plain;charset=utf-8`, body `JSON.stringify(payload)`, and `redirect: "follow"`. This avoids a CORS preflight, which `script.google.com` does not answer. `doPost` must always return `ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON)` and report errors in the JSON body. GAS cannot set HTTP status codes.

---

## 5. TESTING & VERIFICATION

1. Tests use Vitest with in-memory GAS mocks (`test/gas-mocks/`). `test/setup.ts` calls `vi.resetModules()` and reinstalls fresh globals before every test, so import `src/` modules dynamically inside each test (`const load = () => import("../src/...")`). `vitest.config.ts` pins `TZ=America/Chicago`, which matches `appsscript.json`.
2. Mocks implement only what `src/` calls today. They do not evaluate formulas or adjust relative references on `copyTo`. When new code uses another GAS API (e.g. `PropertiesService`, `LockService`, `ContentService`, `Utilities`, `GmailLabel.addToThreads`, `GmailApp.moveThreadsToArchive`, `Range.getFormulasR1C1`), extend the mocks minimally and add tests.
3. Every behavior change or new feature needs tests. Backend API handlers are tested by calling the exported `doPost`/`doGet` with mock event objects.
4. **Fixtures:** sample receipt emails and their expected parse results live only in `test/fixtures/receipts.ts`; sample sheet data lives in `test/fixtures/sheets.ts`. Unit tests, the demo backend, and e2e import them. Do not inline email text in tests (single-use error cases excepted) and do not copy fixture data elsewhere. Keep them pure data (no mocks/globals) so e2e can import them.
5. **Demo backend and e2e:** `pnpm run demo` starts the demo backend (`packages/budget-scripts-gas/dev`: the real `doPost`/`doGet` on the mocks, `MockSpreadsheet.evaluateFormulas = true`) and Vite. It is test/dev tooling only: never point it at real data, and the mocks must not leak into `src/`. The dev-only `http://localhost` URL allowance in `validateGasUrl` is gated by `import.meta.env.DEV`; the production bundle must contain no dev URL or key (check `dist`). The server's `/__debug/*` endpoints (`GET health|sheets|sheet?name=|threads`, `POST reset|mutate|receipts|variable|property|lock`, `GET variables`) exist for tests only and do not exist on real GAS. E2E tests (`pnpm run test:e2e`, `packages/budget-web/e2e/`) run with one worker against one shared in-memory backend and call `/__debug/reset` before every test. Add an e2e test for a new user-visible flow, and keep `pnpm test` unit-only.
6. **Screenshots for web UI changes:** take screenshots of the changed screens (about 390px and 1280px wide; light and dark when relevant), check them, and send the most useful ones to the user (with `SendUserFile` when available). Use demo data only, and never commit them.
7. **Before completing any task, run and pass all of:** `pnpm run format:check`, `pnpm run lint`, `pnpm run typecheck`, `pnpm test`, `pnpm run build`, and `pnpm run test:e2e` (CI runs e2e as a separate job). This is the same set as Husky pre-commit plus CI. The root scripts cover every package.
