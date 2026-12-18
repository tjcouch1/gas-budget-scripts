# gas-budget-scripts

Google Apps Scripts for budgeting.

---

## Summary

This repository contains a Google Apps Script TypeScript project for managing and recording transaction receipts into Google Sheets with a [container-bound Apps Script project](https://developers.google.com/apps-script/guides/bound).

This is a `pnpm` workspace. The GAS project lives in `packages/budget-scripts-gas` (`@budget/scripts-gas`) and shared pure TypeScript utilities (DTOs, math parser, cost-formula builder, row fingerprint) live in `packages/budget-shared` (`@budget/shared`). The PWA frontend lives in `packages/budget-web` (`@budget/web`, React + Vite) and is deployed to GitHub Pages (prod at the root, a test site under `/test/`) by `.github/workflows/deploy.yml`; see [`web-plan.md`](web-plan.md).

GAS code is written using standard modern TypeScript (`import` / `export`) in `packages/budget-scripts-gas/src/`, bundled using `esbuild` into human-readable, unminified JavaScript in `dist/`, and synchronized to Google Apps Script via `@google/clasp`.

---

## Prerequisites & Tooling

We use **[Volta](https://volta.sh)** to pin and manage compatible Node and `pnpm` versions.

1. **Install Volta** (if not already installed): follow instructions at [volta.sh](https://volta.sh).
2. **Install pnpm with Volta**:
   ```bash
   volta install pnpm@10
   ```
   Volta will automatically detect the pinned versions in `package.json` (`node 24.16.0` and `pnpm 10.34.5`).

---

## Setup

1. **Install dependencies**:

   ```bash
   pnpm install
   ```

   > **Note on esbuild**: In `pnpm` v10+, dependency build scripts are restricted by default. If `pnpm` prompts you about `esbuild`, run:
   >
   > ```bash
   > pnpm rebuild esbuild
   > ```

2. **Log into Google via clasp**:

   ```bash
   pnpm run login
   ```

3. **Configure clasp connection**:
   Clone or connect your Apps Script project:

   ```bash
   pnpm run connect   # runs `clasp clone SCRIPT_PROJECT_ID --rootDir ./dist` inside packages/budget-scripts-gas
   ```

   > **IMPORTANT**: Your `.clasp.json` lives in `packages/budget-scripts-gas/` (it is gitignored; if you had one in the repo root before the workspace move, move it there along with any variants). It (as well as any environment variants like `.clasp - prod.json` and `.clasp - test.json`) **must** set:
   >
   > ```json
   > "rootDir": "./dist"
   > ```
   >
   > Clasp pushes the bundled files from `dist/` rather than the raw TypeScript files in `src/`.

4. **Web app setup (optional)**: see `web-plan.md` §0. After pushing, run `setupGenerateApiKey` and `setupAddOptionalSheetVariables` once from the Apps Script editor's **Run** dropdown. The second adds the optional `EnvelopesStart`/`EnvelopesMax`/`PaidWithStart`/`PaidWithMax` keys (empty) to the Template tab and logs which cells to fill in.

---

## Development Workflow

### Building

```bash
pnpm run build
```

This runs every package's `build` script. For the GAS package that is `packages/budget-scripts-gas/scripts/build.ts` (output in `packages/budget-scripts-gas/dist/`), which:

- Dynamically discovers all exported functions in `src/index.ts` (triggers, menu handlers, and custom spreadsheet formulas like `=sheetNameOffset()`).
- Bundles everything into an unminified, human-readable `dist/index.js` with top-level function declarations for the Apps Script runtime.
- Copies `appsscript.json` into `dist/`.

### Watching & Live Sync

```bash
pnpm start
```

Starts `esbuild` in watch mode on `src/` and spawns `clasp push --watch` on `dist/`. Any change to source files is immediately rebuilt and uploaded to Google Apps Script.

### Manual Push

```bash
pnpm run push
```

Builds the latest bundles and runs `clasp push`.

### Web app (PWA)

```bash
pnpm --filter @budget/web run dev       # dev server (served under /gas-budget-scripts/)
pnpm --filter @budget/web run build     # tsc + vite build -> packages/budget-web/dist (VITE_SITE=test builds the /test/ site; PAGES_BASE overrides the base path)
pnpm --filter @budget/web run preview   # serve the production build
```

The web app asks for the Apps Script web app URL in its Settings dialog, then signs in with Google (see [Google sign-in](#google-sign-in)) or takes the API key, and stores the session or key encrypted on the device; nothing secret is in the bundle. `pnpm install` (and `build`) generate `packages/budget-web/public/licenses.html` (open source licenses, gitignored). Publishing is done by CI from the deploy branches; see [Release process](#release-process).

### Google sign-in

Each person signs in to the web app with their own Google account instead of sharing the API key. The app sends the whole window to Google (OAuth 2.0 authorization code with PKCE S256, `state` and `nonce`, scopes `openid email`; no Google script runs in the page). Google sends the browser back to the app's root with a one-time code. The app hands the code to the sheet's Apps Script (`oauthCallback`), which keeps it for about 5 minutes, and the app then claims it with its PKCE verifier (`oauthClaim`). Only the claim exchanges the code at Google (from Apps Script, with the client secret), checks the ID token (`aud`, `iss`, `exp`, `email_verified`, `nonce`) and the sheet's sharing, and returns a session token. The app stores the session only in its encrypted vault. If an installed iPhone app's redirect opens in Safari instead of the app, Safari asks before handing the code over and says "Sign-in finished — return to the Budget app"; the app then finishes by itself (or with **Finish sign-in**). A stolen code is useless without the verifier, which never leaves the app.

- **Who may sign in:** the spreadsheet's owner and everyone it is shared with individually as an editor. Viewers and commenters may sign in read-only only when `AUTH_ALLOW_VIEWERS` is `true`. "Anyone with the link" and Google Groups do not count. The sharing lists are cached about 10 minutes, so removing someone cuts them off within that time; sign-in always checks the current sharing.
- **Roles:** the owner (the Google account the script runs as, whose Gmail is read) can do everything and is the only one who sees email bodies in Customize variables. Editors can do everything else, including importing receipts; their email preview shows senders and subjects only. Viewers can only read.
- **Sessions** last until unused for `AUTH_SESSION_IDLE_DAYS` (default 180) days, sliding on every use. Settings → **Sign out this device** ends one session. The sheet menu **Budgeting → Sign out all devices** ends every session (it bumps `AUTH_EPOCH`). The session store keeps at most 100 sessions in Script Properties (only hashes of the tokens).
- **App link:** the sheet menu **Budgeting → Get app link** shows (and writes next to the in-sheet menu item) a link to the app with this sheet's `/exec` URL in the `#gas=` fragment. Open it on a phone and the URL is filled in for you; the app removes it from the address bar.

**Google Cloud setup (once, for both sites):**

1. <https://console.cloud.google.com/> → create a project (e.g. "budget-web-auth"). The Apps Script projects don't need to move into it.
2. **Google Auth Platform → Branding:** app name, support email, authorized domain `tjcouch1.github.io`.
3. **Audience:** External. "Testing" with each family member added as a test user works, or publish it ("In production"; `openid email` needs no verification).
4. **Data access:** only `openid` and `.../auth/userinfo.email`.
5. **Clients → Create client → Web application.** Authorized redirect URIs, exactly (with the trailing `/`): `https://tjcouch1.github.io/gas-budget-scripts/` (prod) and `https://tjcouch1.github.io/gas-budget-scripts/test/` (test site). Add `http://localhost:5173/` only if you sign in against a real sheet from the dev server. No JavaScript origins are needed. Copy the client ID and secret.

**Script Properties per sheet** (Extensions → Apps Script → Project Settings → Script Properties; never commit them):

| Property                 | Value                                                                                                                                                                                                                                   |
| ------------------------ | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `OAUTH_CLIENT_ID`        | the client ID from step 5                                                                                                                                                                                                               |
| `OAUTH_CLIENT_SECRET`    | the client secret from step 5                                                                                                                                                                                                           |
| `APP_URL`                | this sheet's site: `https://tjcouch1.github.io/gas-budget-scripts/` on the real sheet, `https://tjcouch1.github.io/gas-budget-scripts/test/` on the test sheet. It is the redirect URI the sheet accepts and the base of "Get app link" |
| `AUTH_MODE`              | `apikey`, `both` or `google` (see rollout). Unset: `apikey` while `API_KEY` exists, else `google`                                                                                                                                       |
| `AUTH_ALLOW_VIEWERS`     | optional, `true` lets viewers/commenters sign in read-only                                                                                                                                                                              |
| `AUTH_SESSION_IDLE_DAYS` | optional, default `180`                                                                                                                                                                                                                 |
| `AUTH_SESSION_MAX_DAYS`  | optional absolute cap from sign-in, default `0` (none)                                                                                                                                                                                  |
| `AUTH_ACL_CACHE_SECONDS` | optional, default `600`                                                                                                                                                                                                                 |
| `OAUTH_REDIRECT_URIS`    | optional extra redirect URIs, comma-separated (e.g. `http://localhost:5173/`)                                                                                                                                                           |
| `WEB_APP_URL`            | optional `/exec` URL for "Get app link" if it can't find the deployment URL itself                                                                                                                                                      |

`AUTH_EPOCH` and the `auth.session.*` entries are written by the script; leave them alone (delete `auth.session.*` entries only to revoke).

**Rollout (per sheet, test sheet first):**

1. Deploy this version (CI or `pnpm run push` + a new deployment version) with `AUTH_MODE` unset: the API key keeps working exactly as before.
2. In the Apps Script editor run any function once (e.g. `logVariables`) to approve the new permissions (calling Google's token endpoint, showing dialogs).
3. Set `OAUTH_CLIENT_ID`, `OAUTH_CLIENT_SECRET` and `APP_URL`. Share the sheet individually (Editor) with each person who uses the app.
4. Set `AUTH_MODE` = `both`. On each device open Settings → **Sign in with Google** (or use **Get app link**).
5. When every device is signed in, set `AUTH_MODE` = `google` and delete `API_KEY`. Rollback at any time: set `AUTH_MODE` back to `both` or `apikey`.
6. Reopen the sheet so the in-sheet menu picks up the new entries (it updates itself; **Budgeting → Rebuild in-sheet menu** does it on demand and says what is in the way if cells below the menu are used).

### Receipt rules and "Customize variables"

Receipt parsing is data-driven: the `ReceiptRules` global variable (Variables!A1:B30, pretty-printed JSON; defaults in `@budget/shared`) lists the Gmail senders and the regex rules that turn an email into a receipt. In the web app, **Settings -> Customize variables** edits the rules with a live preview against real (read-only) fetched emails and saves them to the Variables sheet. Owner steps after pulling this change: (1) `pnpm run push`; (2) in the Apps Script editor run `setupAddOptionalGlobalVariables` (adds `ReceiptRules` with the default JSON) and `setupAddOptionalSheetVariables`; (3) **Deploy -> Manage deployments -> edit -> New version** so the Web App serves the new API. An invalid `ReceiptRules` cell makes imports fail with a message and the app offers "Open Customize variables". Keep column A of the Variables sheet below the variables empty: the setup helper and the first save add `ReceiptRules` in the first free row below the last variable, so a stray entry in A30 can cause "No empty row left".

**After upgrading:** a saved `ReceiptRules` cell keeps the rules it was saved with, so it does not get new built-in rules (such as `paypal-sent-you` for "<Payer> sent you $X USD"). If you saved the old defaults (for example by running `setupAddOptionalGlobalVariables`), open **Customize variables -> "Reset to built-in defaults" -> "Save"**, or clear the cell. Import behavior that does not depend on the cell applies right away: messages from unknown senders, and messages from `ForwardEmailAddress` whose subject does not start with a forward prefix (`forwarding.subjectPrefixes`, default `Fwd: `), are "not a receipt" (a note, no error), and the Gmail query only matches `ForwardEmailAddress` with a forward-prefix word in the subject: `(from:(<senders> ) OR (from:<forward address> subject:Fwd)) in:inbox ...`. A forward whose original sender cannot be found is still an error.

### Local demo (fake backend)

```bash
pnpm run demo
```

Starts the **demo backend** and the Vite dev server together. The backend is the real `doPost`/`doGet` from `packages/budget-scripts-gas/src` running on the in-memory GAS mocks, seeded with obviously fake data: a Variables sheet, a Template, three pay-period tabs (the oldest has no optional `EnvelopesStart`/`PaidWithStart` keys), ~27 transactions including uncategorized ones, an existing split group, envelope balances, Paid With options, and fake Gmail receipts (Chase/Venmo/PayPal) that "Import receipts" adds. Nothing touches Google. Then:

1. Open <http://127.0.0.1:5173/>.
2. In Settings paste the web app URL `http://127.0.0.1:8787/macros/s/demo/exec` and the API key `dev-key` (both are printed when the backend starts). Local `http://localhost`/`127.0.0.1` URLs are accepted **only in dev builds** (`import.meta.env.DEV`); production builds accept only `script.google.com` deployment URLs.

State lives in memory; restart the demo to reset it. Limits: the mock evaluates arithmetic and relative (`R[1]C[0]`) cell formulas on read, so costs and Current Balance stay live, but the envelope table (Spent/Remain/...) holds plain numbers and does **not** update when transactions change. Run the backend alone with `pnpm --filter @budget/scripts-gas run dev:server` (`DEMO_PORT` changes the port, default 8787). The server also exposes test-only `/__debug/*` endpoints (see AGENTS.md section 5).

The demo sheet accepts both the API key and Google sign-in (`AUTH_MODE=both`) against a fake Google that exists only in the demo server (`/__debug/oauth/authorize`, an account picker for `owner@example.com`, `editor@example.com`, `viewer@example.com` and an unshared account, plus a fake token endpoint). The production bundle always uses `accounts.google.com`.

### End-to-end tests

```bash
pnpm exec playwright install chromium   # once (from packages/budget-web, or add --with-deps on Linux)
pnpm run test:e2e
```

Playwright (Chromium) starts the demo backend (port 8788) and the Vite dev server (port 5174), resets the backend before every test, and drives the real UI: settings, loading, categorizing, cost math, splitting (add tax on/off), all pay periods, details, conflicts, offline queue, receipt import, and tabs without optional keys. Assertions on the sheet read the mock sheet through `/__debug/sheet`. The report is written to `packages/budget-web/playwright-report/`. `pnpm test` stays unit-only and fast.

### Open Apps Script Project

```bash
pnpm run open
```

Opens the connected project in your browser at `script.google.com`.

### Type Checking, Linting, Formatting & Testing

```bash
pnpm run typecheck      # tsc (TypeScript 7) in every package (src, then src + test + configs)
pnpm run lint           # ESLint (typescript-eslint); `pnpm run lint:fix` to auto-fix
pnpm run format         # Prettier --write; `pnpm run format:check` to verify only
pnpm test               # Vitest unit tests in every package (packages/*/test/**/*.test.ts)
pnpm run test:watch     # Vitest in watch mode
pnpm run test:coverage  # Vitest with v8 coverage (HTML report in packages/*/coverage/)
```

Tests run against in-memory mocks of the Apps Script globals (`SpreadsheetApp`, `GmailApp`, `Logger`) in `packages/budget-scripts-gas/test/gas-mocks/`. They are characterization tests: they pin the current spreadsheet behavior (cell values, formulas, labels) so refactors can be verified. Mocks do not evaluate formulas (unless the demo server opts in) or adjust relative references on `copyTo`. Sample emails with their expected parse results (`test/fixtures/receipts.ts`) and sample sheet data (`test/fixtures/sheets.ts`) are shared by the unit tests and the demo backend: change an email format in one place.

> **TypeScript versions**: `typescript` is aliased to `@typescript/typescript6` because typescript-eslint needs the TS 6 API, while `@typescript/native` (TypeScript 7) provides the `tsc` used by `typecheck`. Revisit once typescript-eslint supports TS 7.

> **Git Hook**: Husky runs `format:check`, `lint`, `typecheck` and `test` as a pre-commit hook.

> **CI**: `.github/workflows/ci.yml` runs format check, lint, typecheck, tests with coverage and build on pushes to `main` and on pull requests, plus a separate `e2e` job (Playwright, Chromium) that uploads the Playwright report as an artifact when it fails.

---

## Release process

Releases are deployed by CI (`.github/workflows/deploy.yml`). Each push to a deploy branch deploys one environment, end to end:

| Push to                    | GitHub environment | Apps Script project     | Site                                                  |
| -------------------------- | ------------------ | ----------------------- | ----------------------------------------------------- |
| `deploy-budget-sheet`      | `production`       | the real sheet's script | `https://tjcouch1.github.io/gas-budget-scripts/`      |
| `deploy-budget-sheet-test` | `test`             | the test sheet's script | `https://tjcouch1.github.io/gas-budget-scripts/test/` |

A run does, in order: format/lint/typecheck/test/build → `clasp push --force` (the script's HEAD code: menu, triggers, custom formulas) → `clasp deploy --deploymentId <id>` (a new version, same `/exec` URL) → builds the web app for that site (`VITE_SITE=prod|test`) → publishes it to the `gh-pages` branch. If the GAS part fails, nothing is published and the site keeps its previous build. There is no approval step: the branch rules of the two environments are the gate, and only the owner pushes these branches (agents never do, see `AGENTS.md` §2). e2e tests run in `ci.yml`, so merge only a green `main`.

**To release:** try the change on `main` (locally against the test sheet, or `pnpm run demo`), then

```bash
git push origin main:deploy-budget-sheet-test   # test sheet + /test/ (fast-forward; or merge main into it)
# check https://tjcouch1.github.io/gas-budget-scripts/test/ on the phone
git push origin main:deploy-budget-sheet        # real sheet + site root
```

After a release that changes variables, run the setup helpers in that sheet's Apps Script editor as before: `setupAddOptionalSheetVariables` (per-sheet `EnvelopesStart`, `EnvelopesMax`, `PaidWithStart`, `PaidWithMax`; see [`web-plan.md`](web-plan.md) §0.A) and `setupAddOptionalGlobalVariables` (for example `ReceiptRules`; see [Receipt rules](#receipt-rules-and-customize-variables)).

### How the two sites stay apart

- **Pages:** the `gh-pages` branch holds prod at the root, the test site under `test/`, and `.nojekyll`. `packages/budget-web/scripts/publish-pages.sh` writes only its own site's files: prod replaces the root but never `test/` or `.nojekyll`, refuses a build that contains `test/`, and checks the staged diff before committing; test replaces only `test/`. It never force-pushes. If the other site published at the same moment, the push is rejected and it redoes its copy on the new tip. Each run publishes only the build it made.
- **Two PWAs:** different manifest `id`, name and icons (`Fast Budget (Test)`, an amber icon with a dark band), the service-worker scope `/gas-budget-scripts/test/` and its own Workbox caches. Prod's service worker does not answer navigations under `/test/`.
- **Storage:** both sites share one origin, so the test site prefixes every localStorage key and IndexedDB database with `budget-test` (credentials vault, cache including the receipts notice, preferences, Testing mode). Prod keeps its old names, so installed phones keep their data. Testing mode (import without marking Gmail) is **on by default** on the test site.
- **Sheets:** the Script Property `BUDGET_SITE` says which sheet a script belongs to (`test` on the test sheet; unset or `prod` on the real one). The API refuses requests from the other site (`wrong_site`), so the test site can never read or write the real sheet even with the wrong URL in Settings.
- **Credentials:** each environment has its own `CLASPRC_JSON`, `GAS_SCRIPT_ID` and `GAS_DEPLOYMENT_ID` secrets, released only to its own branch's runs.

### One-time setup (owner), in this order

1. **Merge this workflow to `main`** (nothing deploys from `main`).
2. **Apps Script API:** turn it on for your Google account at <https://script.google.com/home/usersettings>.
3. **Script and deployment IDs.** In each sheet: Extensions → Apps Script → Project Settings → **Script ID**. Deployment ID: Deploy → Manage deployments → the web app deployment's **Deployment ID** (the `<deployment-id>` in `https://script.google.com/macros/s/<deployment-id>/exec`).
   - Test sheet: if it has no web app deployment yet, Deploy → New deployment → Web app (Execute as **Me**, access **Anyone**) and note its ID. Run `setupGenerateApiKey` once if it has no `API_KEY` yet.
   - Test sheet: Project Settings → Script Properties → add `BUDGET_SITE` = `test`. Real sheet: leave it unset (or `prod`). Never set `test` on the real sheet.
4. **clasp credentials, one token per environment** (the same Google account owns both scripts). Use auth files outside the repository so your own `~/.clasprc.json` is untouched:

   ```bash
   pnpm --filter @budget/scripts-gas exec clasp -A ~/clasp-ci-production.json login
   pnpm --filter @budget/scripts-gas exec clasp -A ~/clasp-ci-test.json login
   ```

   Each login opens the browser and writes a separate refresh token. The whole content of each file is that environment's `CLASPRC_JSON` secret. Delete both files after saving the secrets. Do not remove "clasp" from your Google account's third-party access: that revokes every clasp token (both CI secrets and your local login).

5. **Environments** (Settings → Environments → New environment), no required reviewers on either:
   - `production`: Deployment branches and tags → **Selected branches** → `deploy-budget-sheet`. Environment secrets `CLASPRC_JSON`, `GAS_SCRIPT_ID`, `GAS_DEPLOYMENT_ID` (real sheet).
   - `test`: Selected branches → `deploy-budget-sheet-test`. The same three secrets with the test sheet's values.
   - The IDs are secrets, not variables, so they are masked in the public run logs. Do not create repository-level secrets with these names.
   - `github-pages` (exists already): Deployment branches → add `gh-pages` (the branch-source Pages build runs on it). `deploy-budget-sheet` is no longer needed there after the cutover.
6. **Bootstrap `gh-pages`** (in a scratch clone so your working tree is untouched):

   ```bash
   git clone --no-checkout https://github.com/tjcouch1/gas-budget-scripts.git pages-bootstrap
   cd pages-bootstrap
   git switch --orphan gh-pages
   touch .nojekyll && git add .nojekyll && git commit -m "Pages root"
   git push -u origin gh-pages
   ```

7. **Ruleset** (Settings → Rules → Rulesets → New branch ruleset): target `gh-pages`, enforcement Active, enable **Restrict deletions** and **Block force pushes**, no bypass list. Do not require pull requests there (the workflow pushes to it). Optionally add the same two rules for `deploy-budget-sheet` and `deploy-budget-sheet-test`.
8. **Cut over without downtime:** merge `main` into `deploy-budget-sheet` and push. The run deploys the real sheet's script and publishes the root of `gh-pages`; the old Actions-published site stays live meanwhile. Check the `gh-pages` branch (root files, `.nojekyll`). Then Settings → Pages → Build and deployment → Source: **Deploy from a branch**, branch `gh-pages`, folder `/ (root)`.
9. **Create the test branch:** `git push origin main:deploy-budget-sheet-test`. This first push deploys the test sheet's script and `/test/`.
10. **Phones:** open the prod site once (it picks up the service worker that leaves `/test/` alone; tap Update if offered), then open `/test/`, Add to Home Screen, and enter the **test** sheet's `/exec` URL and API key there.

### Maintenance

- **Apps Script versions (max 200 per script).** Every deploy creates a version. The workflow warns above 180 and stops at 199. To prune: open that sheet's Apps Script editor → **Project history** (clock icon) → select old versions → **Bulk delete versions**. A version that a deployment uses cannot be deleted; keep the last few for rollback.
- **Rollback.** `/exec`: Deploy → Manage deployments → Edit → pick the previous version. HEAD code and site: revert the commit on the deploy branch and push. One site's files on `gh-pages` can also be rolled back with `git revert` of its publish commit (it touches only that site).
- **CI fails with `invalid_grant` or 401:** the token was revoked or unused for 6 months. Repeat step 4 for that environment and replace its `CLASPRC_JSON`.
- **Before 2027-03-01:** Google turns off clasp's built-in OAuth client then, and the tokens above stop working. Migrate each environment to its own OAuth client (not done yet): one Google Cloud project per sheet, Google Auth Platform → Audience External and **In production** (a "Testing" app's tokens expire after 7 days) → Clients → Desktop app → download the JSON, then `clasp -A ~/clasp-ci-<env>.json login --creds <client>.json` and replace that environment's `CLASPRC_JSON`.
- **Manual push still works** for development against the test sheet (`pnpm run push`, then Deploy → Manage deployments → Edit → New version); see [Development Workflow](#development-workflow).

### Testing the web app before a release

- **No Google needed:** `pnpm run demo` runs the real API on in-memory mocks plus the dev server ([Local demo](#local-demo-fake-backend)).
- **Against your test sheet:** `pnpm --filter @budget/web run dev`, open the printed URL, click the gear (Settings) and enter the `/exec` URL and API key. Over plain `http://` on a LAN IP the browser has no Web Crypto, so Settings warns that credentials are kept in memory for the session only; use `localhost` or the HTTPS Pages site to save them. The dev server is the prod site, so it is refused by a sheet with `BUDGET_SITE=test`; run it with `VITE_SITE=test` for that sheet.
- **Production build:** `pnpm --filter @budget/web run build` then `pnpm --filter @budget/web run preview` (served under `/gas-budget-scripts/`). `VITE_SITE=test` builds the test site.
- Before releasing run the full check set from [Type Checking, Linting, Formatting & Testing](#type-checking-linting-formatting--testing) and `pnpm run test:e2e`.

---

## Branches

- `main` - Active development. Use with a test budget sheet. Never deploys.
- `deploy-budget-sheet` - Production. A push deploys the real sheet's script and the site root.
- `deploy-budget-sheet-test` - Test. A push deploys the test sheet's script and `/test/`.
- `gh-pages` - Published sites, written only by the deploy workflow.
