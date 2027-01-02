# tradebooks — project notes for Claude

## The one rule (Caleb, said many times, last on 2026-12-15)

**Make Andrea's life easier.** Caleb's words: "Making my wife's life easier is the only thing that matters."
She is the person who uses this every day. Before building or changing anything, ask: does this take a step away
from her, or add one? Take your time and do it properly (Caleb: "take your time for the credits"). What that means
in practice:

- She should never have to type something the system can already see (a deposit, a name, an amount, a date).
- She should never have to ask Caleb what a number is: the answer belongs in the books, with a note saying why.
- She should never have to keep a second copy (her spreadsheet, a deleted PDF, a note on paper) for the books to be right.
- Read `ask_log` first. Every question she asks the Ask box is a place the books fell short: fix the cause, not just the answer.
- Plain words, big buttons, one obvious next step. Nothing she saves may be lost or renumbered.

## What this is

A free, personalized bookkeeping web app for **Caleb Postma**, a Chatham-Kent
contractor running multiple businesses (Postma Contracting Inc, an HVAC arm,
and PCTires). His wife handles day-to-day books. They use MNP as their
accountant — fiscal year ends **March 31** (incorporated FY).

**The whole project exists for one reason:** make year-end and quarterly
prep so clean that MNP only needs to *review* the books, not prepare them.
Target: drop accountant fees from $3-5k/yr (full prep) to ~$500-1.5k/yr
(review-only engagement). Year-End Package builder + CRA payments log are
the load-bearing features.

## Stack

- **Front-end:** single-page app at `app/index.html` — vanilla JS, no build step. Hosted on Cloudflare Pages at https://aibookkeeper.ca
- **Back-end:** Cloudflare Pages Functions in `functions/api/...`. Each file is one route.
- **Auth:** Google sign-in (OAuth) → JWT in sessionStorage. Database = Cloudflare D1 (SQLite). Profile + Google tokens live in `profiles` table.
- **Books storage:** Google Sheets. Each user's books live in their own Google Sheet. Tradebooks acts on the sheet via Sheets API + Drive API using their OAuth refresh token.
- **Receipts / statements / CRA receipts:** uploaded to Google Drive folders (`AI Bookkeeper Receipts/`, `AI Bookkeeper CRA Remittances/`, `AI Bookkeeper Year-End/`).

## Account model — IMPORTANT

**Single-user. One Google account = one set of books.** No multi-user / team
support. Caleb and his wife share `postmacontracting@gmail.com` as the
single TradeBooks login. Don't ever suggest creating separate user accounts
for spouse/family — it creates two disconnected sets of books.

The OAuth flow uses **the same Google account** for both sign-in and Sheet
access. Mixing accounts (e.g. signing in with one email, granting Sheets
access from another) creates broken state.

## Sheet structure

A fully-built sheet has these tabs (modern emoji prefixes — older sheets may
have variants, see "Tab name compatibility" below):

- `📊 Dashboard` — top-line summary
- `🗂 Categories` — category list (default + user-custom)
- `📒 Transactions` — main ledger (cash basis), 14 cols B-N, last col is Total formula
- `🧾 Invoices` — invoice log, 17 cols B-Q, deposit columns O/P/Q
- `📋 HST Returns` — quarterly HST return workbook (C3 is FY Start, auto-detected from latest transaction)
- `📅 Year-End` — year-end summary + corp tax estimator + per-category breakdown
- `💼 Payroll` — pay runs, T4 source of truth
- `📝 Work Log` — contemporaneous work entries (CRA audit defence)
- `📑 CRA Remittances` — every payment to CRA (HST, payroll, corp tax)
- `🏦 Account Balances` — bank reconciliation. Per row: account + period + opening + closing. Sheet computes expected closing from Transactions and flags discrepancies.
- `📓 Adjusting Entries` — year-end accruals (AR, AP, prepaids). Bridges cash-basis to accrual-basis for the T2.
- `🛠 Fixed Assets` — CCA tracker. Per asset: class + cost + UCC. Computes annual CCA for Schedule 8.
- `📊 T2 Worksheet` — consolidated T2-prep view. Pulls from every other tab to produce the data MNP reviews.

Every sheet creation goes through `functions/api/google-setup.js`. Schema
upgrades for existing sheets go through `functions/api/setup/migrate.js`
(idempotent).

## Cash-basis convention

Books are CASH BASIS:
- Revenue posts when money hits the bank (not when invoice issued)
- Expenses post when money leaves the bank (not when bill received)
- HST follows the cash: deposit incl HST → HST collected at deposit time

The category `Internal Transfer` is excluded from P&L AND HST math
(formulas use `<>"Internal Transfer"` filters). Use this category for:
- Bank ↔ AMEX bill payments
- Payments to CRA (HST remittance, payroll source deductions, corp tax)
- Owner draws

## Recent feature areas (chronological)

1. **Deposit invoices** — invoice wizard supports a deposit field with
   optional date received. Sheet schema cols O/P/Q track Deposit Amount /
   Deposit Date / Balance Due. Bank-match logic is deposit-aware (status
   transitions Unpaid → Deposit Received → Paid).

2. **CRA Remittance Log** — `📑 CRA Remittances` tab + `/api/remittance/log`
   endpoint. UI under CRA Tax Filing → Payments Log. Each payment writes
   both a Remittances row AND a matching Internal Transfer transaction so
   bank reconciles cleanly. Supports PDF receipt upload to Drive.

3. **Year-End Package** (`📦 Year-End` tab):
   - Live checklist: transactions categorized, statements uploaded, CRA receipts logged, payroll, etc.
   - Statement archive: monthly bank/AMEX PDF drop zone
   - "Build Package" button: creates `Postma_YearEnd_FY{YYYY}_{date}/` folder in Drive with cover letter, books snapshot XLSX, statement shortcuts, CRA receipt copies, expense receipt shortcuts. One shareable link to email MNP.

4. **Sheet migration system** — `functions/api/setup/migrate.js` is
   idempotent. Each migration checks state then applies only what's missing.
   Triggered from Settings ("🔄 Update sheet to latest schema") and
   auto-detected via banner on app load (`?dryRun=1` mode).

5. **Diagnostic endpoint** — `/api/debug/whoami` returns the server-side
   state for the current JWT user (user_id, google_sub linked, refresh_token
   present, sheet_id, plain-language diagnosis). Hit from browser console:
   ```javascript
   fetch('/api/debug/whoami', {headers: {'Authorization': 'Bearer ' + sessionStorage.getItem('tradebooks_session')}}).then(r => r.json()).then(d => console.log(JSON.stringify(d, null, 2)))
   ```

## Review-only roadmap — STATUS

To unlock MNP review-only engagement (the north-star goal), three pieces were
needed. As of 2026-04-25, all three shipped:

1. ✅ **Year-end accrual entries module** — `📓 Adjusting Entries` tab + `/api/accrual/log` endpoint + UI on Year-End Package tab. AR / AP / Prepaids / Accruals.
2. ✅ **CCA tracker** — `🛠 Fixed Assets` tab with pre-loaded CCA classes (8/10/12/50/etc.). Computes UCC + annual CCA via formulas. Half-year rule applied to Additions.
3. ✅ **T2 worksheet** — `📊 T2 Worksheet` tab pulls everything together: Schedule 125 (Income Statement w/ GIFI codes), Schedule 1 (book-to-tax adjustments), Schedule 8 (CCA summary), Schedule 100 (rough Balance Sheet), tax estimate. THIS is the document MNP reviews.

Foundation also shipped:
- ✅ **Bank reconciliation** — `🏦 Account Balances` tab. Catches missed/duplicate/wrong-sign rows by comparing expected vs actual closing balance.
- ✅ **Per-category breakdown** on Year-End tab via dynamic QUERY pivot.

Importer intelligence (shipped end of Day 1):
- ✅ **AI auto-detect bank** — PDF parser asks Claude to identify the issuing institution + account type from the statement header. Auto-sets the Account column for every row. Means Mastercard / Visa / TD / RBC users Just Work — no hardcoded list. Buttons remain as manual override.
- ✅ **Pre-pick required for CSVs only** — CSV upload still needs Credit Card / Bank Account button click before upload (no AI to detect). PDFs skip this since AI handles it.
- ✅ **Vendor learning** — `/api/category/vendor-history` scans Transactions tab and builds vendor → most-frequent-category map. Front-end checks this map BEFORE calling the AI for each row. Matched rows get 🧠 "Learned" confidence. AI only runs on truly new vendors. Cache invalidated after each Send-to-Sheet so the system gets steadily smarter.
- ✅ **AMEX 'Payment Received' = Internal Transfer** (NOT skip). Both halves of the credit-card-payment pair are kept (BMO outgoing + AMEX incoming) so each account reconciles independently in 🏦 Account Balances. Earlier we tried SKIP to dedupe visually; that broke per-account reconciliation. Internal Transfer cancels in P&L by formula, so no double-counting.

## Conventions + gotchas

### CRLF line endings
Repo is on Windows. Some files have CRLF. Don't fight it — git handles it.

### Tab name compatibility
Older sheets created during the legacy Apps Script era have different emoji
prefixes (e.g. `🧾 Transactions` instead of `📒 Transactions`). Use
`resolveTabName(sheets, 'Transactions')` from `_sheets.js` to match by
suffix regardless of prefix. Don't hard-code emoji-prefixed tab names in
read paths — only in write paths where the schema is fully known.

### OAuth state prefixes
`tradebooks_setup_` = onboarding's "create my sheet" flow.
`tradebooks_login_` = plain "Sign in with Google" from landing page.
**Both** must be checked in `initAuth` callback handler — there was a
real bug where only setup_ was handled and plain sign-in fell through to
the login screen silently. (See `app/index.html` around line 8985.)

### Profile saves and `sheet_id`
The profile UPSERT in `functions/api/profile.js` defensively does NOT
overwrite `sheet_id` or `script_url` when the payload is empty. This
prevents a save-with-stale-form from disconnecting a user's sheet.

### OAuth scopes
`GOOGLE_SCOPES` includes `auth/spreadsheets` (sheet read/write) AND
`auth/drive.file` (file uploads to folders the app created). The latter
is needed for receipt scanner, CRA receipts, statement archive, year-end
package builder. Adding a new scope requires users to re-sign-in to grant.

### Browser compatibility
- iPad / iOS Safari: works fine after the OAuth callback fix. We thought
  Safari ITP was the cause early on; it wasn't.
- Chrome on iOS uses WebKit (Apple policy) — same engine as Safari.
- Desktop browsers: all fine.

## Where Caleb's actual books live

- **Real account:** postmacontracting@gmail.com
- **Real Google Sheet:** lives in postmacontracting's Drive (created via
  manualCreateSheet in tradebooks)
- **calebpostma@gmail.com** is Caleb's personal test account — disposable
  cruft, can be deleted/ignored
- **andreamariepostma@gmail.com** is his wife's personal email — NOT used
  for tradebooks (any prior account under this email is orphaned)

## Deploy

`git push` to main → Cloudflare Pages auto-deploys → live in 1-2 min.
No build step. Static files + Functions deployed together.

The order-intake Worker (`workers/order-intake`, Worker name
`aibookkeeper-order-intake`) is connected to this repo through Workers
Builds since 2026-12-04: a push to main runs `npx wrangler deploy` in that
folder. Its cron runs the health check; `wrangler.toml` is the source of
truth for its vars, cron and bindings.

## Private app — sign-in and health (2026-12-04)

- **Sign-in is locked** to `isAllowedEmail()` in `_shared.js`
  (postmacontracting@ and calebpostma@; override with the `ALLOWED_EMAILS`
  env var). `/api/auth/register` always refuses; the login screen shows the
  Google button only. All test and outside accounts were deleted from D1
  (list + restore bookmark kept by Caleb).
- **Google OAuth app is "In production"** (was "Testing", which expires
  refresh tokens every 7 days — that caused "Google access revoked" on 22
  orders, Oct 31 – Dec 2). Unverified: users see a one-time warning screen.
  Privacy page at `/privacy` (required for publishing).
- **Health check** (`functions/_health.js`, table `health_checks`,
  migration 0006): 11:30 and 23:30 UTC from the order-intake Worker. Forces a
  Google token refresh, opens the books sheet, looks for failed or missing
  order emails. Emails postmacontracting@gmail.com on failure and on recovery.
- **Build plan:** the full plan for automating Andrea's quarterly workbook
  (Bank / Amex / Sales Invoices / HST / Home Office tabs in the accountant's
  template) is the doc "PC Tires Books: Full Build Plan". Phase 0 = this
  section. Phase 1 = Stripe payouts.

## Phase 1 — Stripe payouts (2026-12-05)

- **Key:** restricted key `STRIPE_READ_KEY` (secret on the order-intake
  Worker only). Read on Balance, Charges and Refunds, PaymentIntents,
  Payouts. It does NOT have "Balance Transaction Sources", so never use
  `expand[]=data.source` on balance_transactions — `_stripe.js` lists
  charges/refunds by time window and joins on the source id instead.
- **Code:** `functions/_stripe.js` (sync → D1 `stripe_payouts` /
  `stripe_lines`, migration 0007; `bankRowsForPayout` builds Andrea's Bank-tab
  rows; `writeStripeTabs` writes `💳 Stripe Q# Mon to Mon YYYY` tabs in the
  books sheet, columns A–M aligned with her Bank tab, notes in AK).
- **Runs:** Worker cron `15 */4 * * *` (STRIPE_CRON) and
  `GET /stripe-sync[?quarter=YYYY-MM-DD]` on the Worker (counts only,
  1/minute). Workers **Free** plan: 50 subrequests and 10 ms CPU per run, so
  5 payouts per run and one Google token per run. Health check has its own cron.
- **HST:** 13/113 of each charge for now. Wrong for status-card (5%) sales —
  phase 2 takes tax from the website invoice (pctires-invoices D1).
- **Test results:** Q3 Oct–Nov 59/65 rows identical to Andrea's tab; Q2
  38/46. Every difference is her typing slip, the $100 minimum balance, her
  Q2 deposits booked without HST, or the Aug 20 status-card sale.

## Phase 2 — job records and Sales tab (2026-12-05)

- **Sources:** `web_orders` (D1, migration 0008; filled by the order-intake
  Worker and /api/intake/paste via `saveWebOrder`; Sept 23 – Dec 4 backfilled
  from Caleb's copies of the order emails, `source = 'backfill'`),
  `WEBSITE_DB` = the website's `pctires-invoices` D1 bound read-only on the
  Worker (invoices from #5000 on Nov 10, payments incl. cash / e-transfer /
  debit with `stripe_pi`), and `stripe_lines`.
- **Code:** `functions/_jobs.js` builds job records (a view, never stored);
  `functions/_books_tabs.js` writes `💳 Stripe Q…` and `🧾 Sales Q…` tabs per
  quarter. Stripe-row HST now comes from the sale (5% status-card handled).
- **Not possible from this session:** writing to the pctires repo (push was
  refused). The website keeping full orders itself is a later, small change.
- **Gmail connector** here can read but not send, so forwarding order emails
  to the intake address doesn't work from Claude.
- **Test vs Andrea's Sales rows Sept 24 – Oct 10:** 15/16 match on total,
  tires, TDG SO, TDG price, Stripe fee and deposit. PCT-PWR9K1 differs (sale
  changed at the counter: $250 vs $383.97). Payment status differs where the
  balance was paid by e-transfer or cash before Nov 10; that needs the bank
  statement (phase 4).

## Phase 3 — TDG invoices (2026-12-05)

- TDG emails every invoice / credit memo from no_reply@tirediscountergroup.ca
  to postmacontracting@ only; subject + body carry number, SO (from ~Nov 20),
  RMA and amount. HST = 13/113 of the total (same as Andrea's formula).
- `functions/_tdg.js` parses and matches (SO → amount+date → two invoices for
  one order → credit against returned invoice; order with TDG cost and no
  invoice after 7 days = probably cancelled, refund owed). Table `tdg_docs`
  (migration 0009); Sept 23 – Dec 4 backfilled from the Gmail list view.
- Tab `🛞 TDG Q…` in the Amex layout (J = HST paid, T = Materials COGS).
- **Ongoing feed needs a Gmail filter** in postmacontracting forwarding
  from:no_reply@tirediscountergroup.ca to orders-<token>@aibookkeeper.ca.
- Test: 58/68 of Andrea's Oct–Nov TDG Amex rows identical; the rest are
  card-only cancellations/refunds (phase 4) plus one 1-cent slip of hers.
  INV700471 ($931.12, PCT-0ISQ3U) is not on her Amex tab.

## Phase 4a — BMO Interac e-Transfers (2026-12-05)

- BMO emails no statements; Amex only sends "statement ready" notices. But
  every Interac e-Transfer on the BMO account notifies postmacontracting@:
  notify@payments.interac.ca (money in) and catch@payments.interac.ca (money
  out / accepted). Gmail filter forwards both to the intake address.
- `functions/_etransfer.js`: parse (deposited, accepted, "sent you $X. Claim
  your deposit!" = counted, flagged ✋ — Autodeposit only since Nov 11), table
  `etransfers` (migration 0010, key = Interac reference), `matchEtransfers`
  (memo PCT/#5xxx → full balance + last name, ≤$5 round-up → part payment on
  first + last name, one candidate only; website-recorded e-transfers are
  linked, not double-counted). Prema memo = Prema invoice number (AC0…).
- Tab `🔁 E-transfers Q…`; matched payments also change Sales-tab status.
- Backfill Jul 1 – Dec 4: 86 transfers (in $29,384.65 / out $20,968.32).
  Q3: 14 of 53 matched to sales; the rest are walk-ins, contracting work,
  family, or sales from before the website order emails.
- Postma Contracting money (Rene Blain, Odessa, Multi-Construction, school
  donations, Andrea's pay) runs through the same account — labelled, not
  matched.

## Reports + CRA sales log (2026-12-06)

- `functions/_reports.js` (jobType, salesLog, groupRows) + `GET /api/reports/sales?from&to`
  → sales log and breakdowns by job type / weekday / month from the job records.
  Job type: website order = Tire sale; walk-in invoice description → Tire swap /
  Flat repair / Balance & rotation / Install / TPMS / Other; no sale record = Unsorted.
  Profit = before-HST − TDG cost (before HST) − Stripe fee (no Prema/overhead).
- App tab "📈 Reports" (`panel-reports`, `reportsInit/reportsLoad`): fiscal
  quarter/year pickers, CSV download, print-to-PDF (body.print-reports hides
  other panels). Caleb wants it for Saturday revenue, tires vs swaps, and as the
  sales log CRA asked Andrea for.
- Pages project now has D1 binding `WEBSITE_DB` → pctires-invoices (added in the
  dashboard; Pages has no wrangler.toml).
- Next for reports: "household benefit" add-backs (home office 20% per Andrea's
  tab, phones) once BMO/Amex statements are imported; walk-in pick list on the
  website so job types are exact (needs pctires repo access).

## Phase 4b — BMO / Amex statement import (2026-12-07)

- App tab "🏦 Statements" (`panel-statements`, `stmInit/stmFiles/stmLoad/stmSave`).
  Andrea drops the monthly PDFs; the browser reads them with pdf.js (cdnjs
  4.10.38) + `app/js/statements.js` (`readBmo` / `readAmex`) and refuses any
  statement that doesn't add up to its own totals. Nothing is typed by hand.
- Routes: `POST /api/statements/upload` (checks again, replaces that statement's
  lines — id `ACCT|period_end`, line id `ACCT|date|amount|n`),
  `GET /api/statements/review?from&to` (lines as the tabs show them, ❓ = pick),
  `POST /api/statements/choose` (one line, or `remember` → `vendor:<vendorKey>`).
  Tables `statements`, `statement_lines`, `line_choices` (migration 0012, run).
- `functions/_bank.js` fills Andrea's Bank / Amex column layouts: Stripe payout
  → per-sale rows; e-transfers via `matchEtransfers`; ATM deposits matched to an
  open sale balance (≤$5 over = Keep the Change); TDG charges → tire COGS by
  amount/date against `tdg_docs`; vendor rules (Amazon, Canadian Tire, Dollarama
  … ask each time unless Andrea picks "always for this vendor").
  `_statements.js` → shared by the routes (`statementRowsFrom` is pure, testable).
- Tabs `🏦 Bank Q…` / `🟦 Amex Q…` written by the Worker sync, notes in AN.
- November test (both statements reconcile to the cent): BMO 40 lines, 16 to
  pick; Amex 82 lines, 23 to pick. Andrea's own Nov had: Nov 2 TDG −631.72 refund
  entered as a cost; Nov 14 $29.93 is Amazon, not TDG; ~20 lines uncategorized.

## Ask box (2026-12-07)

- "💬 Ask" button bottom-right on every page (`#askFab`, `#askPanel`,
  `askOpen/askSend`; history in localStorage `tradebooks_ask_history`).
- `POST /api/ask {question, history}` → `functions/_ask.js`: `ASK_GUIDE` (how
  the books work, answer only from data, no guessing) + `booksContext()` = TSV
  tables of the sales journal, e-transfers, TDG docs, Stripe payouts, statements
  and statement lines from Apr 1 of the fiscal year (as of 120 days ago) to today.
  The data block is prompt-cached. Model claude-opus-5-5, falls back to
  claude-sonnet-5-5. Read-only. Every Q/A logged in D1 `ask_log` (migration 0013)
  — read it to see what Andrea needs and where the data falls short.
- `/claude-proxy` now refuses calls without a sign-in token (was open).

## Andrea's Dec 7 requests

- **Stripe off the Bank tab:** each Stripe payout is now ONE row on 🏦 Bank
  (HST / sales / fee summed so the columns still equal the deposit; any
  non-sale remainder, e.g. minimum balance, is in the note). Per-sale detail
  stays on 💳 Stripe.
- **Payables journal:** `functions/_payables.js` → tab `📕 Payables Q…`: every
  purchase from the statements (card payments, CRA, owner money left out) +
  TDG invoices not yet on an uploaded Amex statement, then totals by the
  accountant's headings (`HEADING`: her columns → cost of sales, advertising,
  amortization, … vehicle expenses). Statements picker groups by heading.
- #5001 = Lionel Hartsom PCT-ODP70A (Nov 11, $780.42, $50 recorded as cash; no
  balance payment found). The Nov 10 $90.40 is a Stripe walk-in tire swap with
  no website invoice number (walk-ins got numbers from #5004, Nov 12).

- **Current AR & AP** (Caleb, Dec 7): `functions/_arap.js` (`arapFrom`) →
  tab `📌 AR & AP` (one tab, rewritten every sync; the sync now loads from the
  fiscal-year start), card at the top of Reports (`GET /api/reports/arap`,
  `arapLoad`), and the Ask context. AR = sales with a balance owing (flags likely
  duplicate orders and balances >30 days the app can't see paid) + Stripe
  payouts not yet in BMO + TDG orders with no invoice (to check). AP = Amex
  balance on the last uploaded statement − BMO payments since + TDG docs since.
  Not yet: HST owing, unpaid Prema, cash.

- **Corrections to sales** (migration 0014): `job_adjustments` (key PCT-…/#5xxx;
  `cancel` + `kept` → sale becomes the kept amount, HST 13/113 of it, nothing owed,
  no TDG invoice expected; `ok` → "checked", clears the duplicate warning) via
  `POST /api/jobs/adjust`; `tdg_links` (TDG invoice → order by hand, wins in
  `matchTdg` step 0) via `POST /api/jobs/tdg-link`. Buttons on the Reports AR card.
  Lionel Hartsom PCT-ODP70A: cancelled, tires returned, $50 kept (Caleb). Marcie
  Tuach PCT-PWR9K1 + PCT-DNQNU6: two real orders (same 2 tires twice). Max
  Broadbent PCT-EUSRZH: tires swapped at TDG (original out of stock).

- **Price changed at the counter** (`job_adjustments` action `price`, kept = agreed
  price): sale = that price, HST 13/113, TDG cost stays (tires went out). Marcie
  Tuach PCT-PWR9K1 + PCT-DNQNU6: $250 each, cash Oct 22 / Oct 29 (Caleb: price cut
  for a customer who couldn't afford it). Oct payments from Andrea's Q3 Bank tab
  recorded as manual_payments (Oct BMO not uploaded): Kramer cheque $1,611.47,
  Caron cheque $658.54 (+$0.10), Nissen cash $808.35 (+$1.65).
- **E-transfer refunds** (`matchEtransfers`): money out to a customer named on a
  sale paid in the last 60 days (memo return/refund/cancel, or the exact amount
  paid) = refund: negative payment on the sale + auto-cancel (kept = what's left).
  Bank tab books it as a negative sale with its HST. Found: Chandler Wilson $50
  (Oct 22), Lisa Libby $458.92 (Dec 2).
- **Health check** now also flags orders saved without date / customer / total
  (PCT-TVWTNA Hank Renders was saved empty by the Dec 5 backfill; fixed by hand).
- **Split payments at the counter** (Caleb, Dec 7): pctires.ca/reader order page →
  "Paid another way (e-transfer / cash)" first (owner password), then "Send $X to
  reader" sends only what's left. Both land in the website DB → books.
- **TDG Statement of Account** (monthly PDF, same sender as invoices, so the
  existing Gmail filter already forwards it): `functions/_tdg_statement.js` reads
  the PDF without a library (Identity-H fonts via ToUnicode maps, DecompressionStream)
  → table `tdg_statements` (migration 0015) → AR & AP shows the TDG account.
  "Customer Deposit" = TDG charged the Amex for an order it hasn't invoiced; >7 days
  old = TDG holding our money (counted in AR), else order in progress. Old deposits
  do come back as Amex refunds (Sep 22 CD74227 $631.72 = the Nov 2 Amex refund).
  Dec 1 statement: −$1,894.97 = CD83735 $887.55 (chris bond PCT-UIY4MG, Oct 28) +
  CD96410 $1,007.42 (Greg Mcelroy PCT-B4KZHQ, Nov 29).

- **TDG links made Dec 7:** INV717584 ($1,886.65, SO726749) → Max Broadbent
  PCT-EUSRZH (website #5026 corrected Nov 28: tires changed at pickup to Falken
  AT4W 285/70R18, sale $2,049.69, paid). INV612518 ($266.66) → Matt Babcock
  PCT-NQPUMF (his 2nd order for the same 2 Toyos; PCT-NMAELV was the 1st).
  Broadbent's original Nov 24 Amex charge $1,501.27 was refunded to the Amex on
  Nov 27 (Caleb's Amex app screenshots), i.e. on the December statement.
- **Amex app balance** (migration 0016 `card_balances`, `POST /api/reports/card-balance`,
  box on the Reports AR card): AP uses the typed-in Current Balance when it's newer
  than the last Amex statement (+ TDG docs after it). Dec 7: $8,239.58, $0 due.
- SP Akribis Leather = tools (Caleb): vendor rule → Small Tools.
- **Stripe receipts:** Worker `GET /stripe-receipt?line=txn_…` → 302 to Stripe's
  receipt page for that card payment (only lines already in stripe_lines). Used for
  Andrea's Nov 10 $90.40 walk-in (txn_3UaMHTRufNpmOxQP00JX9UDf, receipt #1506-2642).
- **Ask box billing:** uses ANTHROPIC_API_KEY on the Pages project = Anthropic API
  (Console) billing, NOT Caleb's Claude subscription. Token counts per question in ask_log.
- Amex Nov 28 statement balance $33,487.23 was paid Dec 3 (Amex app). AP keeps
  counting it until the December BMO or Amex statement is uploaded.
- The website itself has a correction workflow (#5026 / void #5034, Nov 28): if
  Tikesha's #5056 ever gets moved into #5053 there and the $450 cash recorded on
  the website, DELETE the manual_payments row for PCT-QKX7WV (else cash counts twice).

- **Merge + manual payments** (Dec 7, Tikesha Brown PCT-QKX7WV): she paid $450
  cash + $211.69 Visa, and Caleb charged the card part as walk-in **#5056** "Tire
  install" (3% card fee added, HST charged again). `job_adjustments` action
  `merge` (job_key #5056, note = PCT-QKX7WV) folds a walk-in into its order; any
  overpayment becomes a card-fee surcharge inside the sale (HST 13/113 of it, so
  HST isn't double-counted). `manual_payments` (migration 0014) = money the website
  didn't record; "Paid…" button on the AR list. Recorded cash later deposited at
  the ATM is matched by `matchDeposits` (cashOf) so it isn't counted twice.
  Website-side fix to ask for: a way to take part of an order's balance on the
  reader (the order page only sends the full balance).

## HST report (2026-12-07)

- `functions/_hst.js` → tab `🧮 HST Q…`: Andrea's own "HST Report" formulas
  (Sales = Bank F+G+H+I; HST collected = Bank E + Amex E; HST paid = Bank K +
  Amex J; net = collected − paid) from the app's Bank/Amex tabs, with GST34 lines
  101/105/108/109, a loud "NOT COMPLETE" until every month's BMO + Amex statement
  is in, ❓ count, sales-journal HST cross-check, rough quarter profit.
- Postma Heating deposits (POSTMA MSP/DIV): ≥ $2,500 = consulting revenue + HST
  (monthly "PCI-OCT2026" $34,465.09), smaller = tire sale + HST (Andrea's Nov 6).
- E-transfers in from Andrea/Caleb Postma → Andrea Loan (pick), never a sale.
- Nov check vs Andrea: HST paid within ~$40; our HST collected/sales are higher
  only because 5 of her Nov customer e-transfers are still uncategorized.

- **💬 Questions tab** (Caleb: "see what questions she asks so we can build to
  fix"): every sync writes the last 200 Ask box questions + answers, newest first,
  flagged "Books were missing something" when the answer says the data isn't there.

## Receipt matching (2026-12-07)

- Receipt Scanner → after a successful send, `POST /api/receipts/log` (table
  `receipts`, migration 0017: date, vendor, total, HST, category, account, Drive link).
- `attachReceipts()` (end of `bankRows` / `amexRows`, `ctx.receipts`): same amount,
  charged −2…+7 days from the receipt date → Receipt column D = HYPERLINK to the
  Drive photo, HST from the receipt replaces 13/113, and a ❓ line takes the
  receipt's category (`receiptCatKey`). Andrea enters Amex charges from the app
  during the month and adds receipts later; this does that step for her.

## Home office (2026-12-07)

- Andrea's "Home Office" sheet: household bills paid from the personal chequing
  account, company claims 20% (`app_settings.home_office_rate`). Table
  `home_bills` (migration 0018). `functions/_home.js` (homeSummary, her layout) →
  tab `🏠 Home Office Q…`; `GET/POST /api/home` (add / delete / rate / copy last
  quarter forward). Card on Reports under HST, follows the HST quarter picker.
- Q2 (Jul–Sep) loaded from her file: 22 bills, $12,536.05, due to shareholder
  $2,434.20, HST share $73.01 — same as her totals. Her Q3 tab was empty.

## Sheet tidy (2026-12-07)

- Andrea found the books sheet overwhelming. `functions/_tidy.js` runs at the end
  of every sync that built the current quarter: writes `📖 Start here` (first
  tab: links to this + last quarter's Bank / Amex / Sales / Payables / HST /
  Home Office, the to-do counts, where the hidden tabs are) and HIDES the
  workings (Stripe, TDG, E-transfers, AR & AP, Questions, older quarters) and the
  original setup tabs (Dashboard … T2 Worksheet). Hidden, never deleted; tabs it
  doesn't know are left alone. The app is where she works; the sheet is output.
- 💳 Stripe stays VISIBLE (Andrea books card sales from it). Each sale row now
  carries the website invoice # and the customer name (from the job record via
  `hstByLine` inv/name) — she used to look up the #5xxx by hand.
- Ask box context now starts with WHERE THINGS ARE (sheet link, tab names, app
  tabs). Her first question (Dec 7) was "where is the sales journal?".

## Statements Mar–Nov loaded (2026-12-07)

- Andrea emailed BMO (Mar–Nov) and Amex (Mar–Nov) statement PDFs to calebpostma@.
  Read with `app/js/statements.js` locally, every one reconciles (opening + lines =
  closing, each month chains to the next), loaded into D1 via the dashboard console
  (gzip+base64 with a SHA-256 check, so nothing is mistyped).
- Amex reader fix: a credit listed under "New Payments" that isn't "PAYMENT RECEIVED"
  (Mar 26 American Express Travel −1,403.16; Sep 3 Pay Balance with Points −1,141.55)
  is card `Credits`, not a BMO payment. statements.js?v=2.
- HST gap check: back-to-back statements (opening = previous closing) cover the days
  between (BMO Sep statement ends Sep 29, Oct starts Oct 1).
- Q2 vs Andrea's filed Q2 ($2,426.59 payable, = the Oct 19 CRA payment): ours
  $4,191.63 — sales +1,931.72, collected +297.96, paid −1,467.08; 110 ❓ lines.
  Stripe payout PDFs she sent aren't needed (Stripe API has every payout).
- Andrea's own Q2/Q3 workbook categories copied into `line_choices` (144 lines that
  were ❓; note 'From Andrea''s own workbook'; INSERT OR IGNORE; her Nov 14 $29.93
  "TDG" slip left out). After: Q2 complete, Bank 0 / Amex 7 picks, HST $2,719.09 vs
  her $2,426.59 (paid within $35; rest = how a few Q2 deposits were booked).
- AR cleared Dec 7 (Caleb): Duquette PCT-YV0KOX = $2,070.66 + HST (no install),
  paid by card Nov 7 as walk-in pi_3UZGcORufNpmOxQP0nJMniIr → `merge` with job_key
  `stripe:<pi>` + `price` 2339.85. Friesen #5019 cash $1,052.88. Rudy Bressette
  PCT-VR1YVD $890 cash Oct 1 + price $940 (lowered for him). AR $21,762 → ~$13,140.
- **Pay-link charges** ("PC Tires order INV-XXXXXXX", no PCT number): `_jobs.js` step 5b
  matches each to the ONE unpaid sale (≤60 days before) whose balance, or balance −$50
  e-transfer deposit, equals the charge; else it stays its own line. Found by hand Dec 7:
  Derek Shaw $1,106.08 (Oct 20), Maximus Gryspeerdt $1,082.67 (Oct 24); Jonathan Cousins
  $391.73 (Oct 22) of $491.73 merged by hand, $100 open. Krystle Dillon: $1,085.66
  e-transfer = balance + $123.45 TPMS → price 1135.66. Randy Ives PCT-QJWOHZ cash $276.19.
  Cousins price 391.73 ($100 off), Jamais Chinnick PCT-WIFKLF price 357.76 ($32 written
  off), Noah Leschyna #5005 'ok' (invoice not sent). Greg Mcelroy: #5039 PCT-B4KZHQ was a
  duplicate order (paid by card) → merged into #5032 PCT-1XPD1C (TDG INV717586); TDG
  deposit CD96410 $1,007.42 on the duplicate SO728994 is owed back. AR end of Dec 7:
  $7,741.98 = Kerr, Leschyna, Parks, Sedlacek, Conner + TDG holding $887.55.

## Edit invoice from the order email (2026-12-07)

- pctires.ca `functions/order-core.js` buildInternalEmail (SHOP copy only) has a
  "✏️ Edit invoice #NNNN" button → `https://aibookkeeper.ca/app#invoice=NNNN&order=PCT-…`.
- App: the hash is kept in sessionStorage through sign-in; `showApp` → `invOpenFromLink()`
  opens the Invoice Wizard with the saved invoice of that number (Andrea's, e.g. #5005)
  or `invLoadDraft()` from `GET /api/invoice/from-order` (website invoice + web_orders;
  install from the pctires price ladder by rim: ≤16 $25, 17 $29, 18 $33, 19 $36, 20+ $40
  per tire; tires = pre-tax − install).
- Saving any invoice numbered 5000–9999 calls `invSyncWebsiteSale` → `POST /api/jobs/adjust`
  `price` (key #NNNN, kept = invoice total), so the Sales tab / AR / HST follow the edit.
  The website's own invoice record is NOT changed (reader page still shows its total).
- Noah Leschyna #5005: Andrea's invoice $2,511.94 (4 Falken AT4W at $555.74) vs website
  $1,303.16 → price 2511.94.

## Money not on a statement yet (2026-12-07)

- Andrea's Q3 was $9,966 higher: she enters December deposits from the BMO app as they
  come (Dec 7 Stripe payout $9,742.60, Dec e-transfers); the app stopped at the last
  statement (Nov 30). `withPendingBmo(sl, data)` (_bank.js) adds Stripe payouts and done
  e-transfers dated after the last BMO statement as `PENDING|…` lines (pick=false, note
  "Not on a BMO statement yet"); they drop out when the statement is uploaded. Used by
  every bankRows call. HST report says how much of the quarter is pending.
- Oct–Nov alone the app was $3,144 HIGHER than her: her uncategorized Nov customer
  e-transfers (Dillon, Gomez Tovar, Wecker, Khan, Alex).

## Local testing

Edit `app/index.html` directly in browser DevTools to iterate fast on
front-end changes without redeploying. Real changes must be committed
+ pushed to take effect for users.

## Status as of 2026-04-25 (end of Day 1)

**Shipped today:**
- Deposit invoice + CRA payments + year-end package features
- Sheet migration system (idempotent, auto-detected on app load via banner)
- Auth flow bug fixed (was silently dropping plain Google sign-in callback)
- OAuth scope expanded to include `drive.file`
- Diagnostic endpoint live for debugging account state (`/api/debug/whoami`)
- 4 importer bug fixes (bank tagging, income categorization, AMEX dedup, HST FY)
- Sign architecture refactor — bank statement direction = source of truth
- Per-row + bulk sign-flip UI for AI extraction errors
- Total (incl HST) column N on Transactions
- 🏦 Account Balances tab (bank reconciliation)
- Per-category breakdown on Year-End tab (dynamic QUERY)
- 📓 Adjusting Entries tab + /api/accrual/log + UI form
- 🛠 Fixed Assets tab (CCA tracker)
- 📊 T2 Worksheet tab (consolidated T2-prep view for MNP)
- AI auto-detects bank/account type from PDF (no more hardcoded BMO/AMEX assumption)
- Vendor learning — `/api/category/vendor-history`. Tradebooks gets smarter with use; matched vendors skip the AI entirely with 🧠 Learned confidence.
- Reverted AMEX 'Payment Received' from SKIP to Internal Transfer for proper per-account reconciliation.

**Migration count:** 9 idempotent migrations in `functions/api/setup/migrate.js`. Existing users hit "Update sheet to latest schema" once and get all of it.

**The review-only roadmap is done at the structural level.** Caleb's wife can now:
1. Import bank/AMEX statements (with sign-flip safety net)
2. Reconcile against statement balances
3. Log CRA payments
4. Log year-end accruals
5. Track fixed assets / CCA
6. Generate the T2 Worksheet that MNP reviews
7. Build a year-end package with everything bundled into a Drive folder

## Next session — start here

When Caleb comes back, the playbook is:

### Step 1 — paste any bug list from his wife
She's been the first real-world user. Whatever she found (UX confusion,
errors, missing fields, "I expected X here") trumps speculative new
features. Fix what hurts before building forward.

### Step 2 — depending on what's broken or what's next

The review-only roadmap is structurally complete. Future work splits into:

**Real-world testing fixes** — whatever Caleb's wife (or future users) finds when actually using these tabs. Bugs trump new features.

**Polish / nice-to-haves:**
- **Per-FY HST tabs** (deferred from Day 1) — currently single HST Returns tab with editable C3. Could split into per-FY tabs for permanent filed-return archive.
- **Receipt scanner → Transaction link** — scanned PDF goes to Drive but isn't tied to its Transaction row.
- **Mobile UX pass** on Invoice Wizard — kitchen-table flow on phone.
- **"What is this?" tooltips** on accruals UI for non-accountants.

**Integration / enhancement:**
- **Auto-detect AR at FYE** — when user opens accruals form, pre-populate from Invoices tab where Status != Paid and Date Issued is in the FY.
- **Pre-populate AP from common bills** (e.g. recent utility patterns).
- **Snapshot HST returns when filing** — preserve filed numbers.

**Productization (if going beyond Caleb's family):**
- **Google OAuth verification** — weeks-long process, lots of paperwork.
- **Multi-user / team support** — currently single-user; would need real architecture.
- **Stripe billing / subscription handling** — `subscription_status` field exists but no payment flow.

### Why the system is now "review-ready"

By March 31, 2027 (end of FY2027), Caleb's wife's workflow:
1. Throughout the year: import statements, log CRA payments, log invoices, scan receipts → all flowing to the books
2. Reconcile each statement period via 🏦 Account Balances → catches errors early
3. At FYE: log year-end accruals (AR/AP/prepaids) → 📓 Adjusting Entries
4. Update 🛠 Fixed Assets opening UCC + add new acquisitions → CCA computes
5. Open 📊 T2 Worksheet → all the numbers MNP needs are there
6. Build year-end package → Drive folder with cover letter + books snapshot + statements + receipts
7. Email link to MNP → they review (not prepare), verify, file

That should drop accountant fees from $3-5k (full prep) to $500-1.5k (review-only).

## Phone money page (2026-12-08)

- aibookkeeper.ca/money → `/app/?mode=money` (`_redirects`; flag in sessionStorage `tb_money_mode`, like scan
  mode). `moneyModeInit/moneyLoad`, panel `panel-money`, home-screen icon `app/money-icon-180.png`.
- `GET /api/reports/phone`: tire-shop net this quarter (sales log − TDG − Stripe fee = margin; minus payables
  except tires, advertising, management salary, fixed assets; ❓ lines counted as "Not sorted yet"), then minus
  the home office share (this quarter's bills, else last quarter's as an estimate). Bar vs Caleb's lines:
  10% minimum, 15% growth. Also AR (arapFrom), money in over the last 7 days (e-transfers in, Stripe payouts
  arrived), Stripe on the way, TDG holding, Amex owing.
- Caleb (Dec 7): advertising has stopped; Prema supplies are part of the install; weights go on every
  balanced wheel (new tires and off-rim swaps, not on-rim swaps). Shop-supplies pricing NOT changed yet (he said wait).

## Card orders: webhook only + missed-order alarm (2026-12-08)

- Caleb got every card/deposit order email twice (customers too): pctires.ca's browser path
  (`send-order-email.js`) and the Stripe webhook both ran `processOrder` within ms; the KV
  dedup marker hadn't propagated. Fixed in the pctires repo (4a1b980): card/Affirm orders are
  placed ONLY by the webhook (browser path checks the payment, makes sure `order:<pi>` is
  stashed in KV, returns `queued`); owner no-charge orders still use the browser path;
  `processOrder` takes an atomic D1 claim (`order_claims` in pctires-invoices) because Stripe
  can deliver the same webhook twice. TDG was never double-ordered (same TDG # in both copies).
- Alarm: `functions/_missed_orders.js` on the order-intake Worker, cron `*/15 * * * *`
  (MISSED_CRON) + `GET /missed-orders` (counts only). Succeeded `pctires-web` PaymentIntents
  from the last 6 h, older than 15 min, with no `invoices.ref = 'order:<n>'` and no payment
  with that `stripe_pi` in WEBSITE_DB → one email per PI (table `missed_order_alerts`).

## Household books (2026-12-08)

- Caleb: the family's personal accounts get the same treatment, kept 100% apart from the
  corporation. Tables `hh_accounts`, `hh_statements`, `hh_lines` (amount = household view:
  + in, − out; an Amex charge is −), `hh_choices` (migration 0019). Account key
  `<BANK>-<last4>`; full account numbers are never stored.
- `functions/_household.js`: `HH_CATS` (home office bills / company ↔ household / tax /
  living / income / moving own money), vendor `RULES` (ask-with-suggestions for Amazon,
  pharmacies, phone companies, insurers, investments, e-transfers), `hhRows`, `companyLinks`
  (company money out ↔ household money in within 4 days, from business BMO lines naming
  Postma/Andrea/Caleb + e-transfers to/from them; read only), `spendingSummary`,
  `taxSummary` (calendar year, by person: Amex card holder, else account owner),
  `homeBillsFrom` + `syncHomeBills` → `home_bills.source_line` (links Andrea's own entry
  when same kind/amount ±10 days; adds the rest; HST 13/113 estimated for Enbridge, Hydro
  One, Entegrus, Internet; mortgage payments listed but only interest counts).
- Routes `/api/household/upload | review (GET year, POST account label/owner) | choose`.
  Both uploads refuse a statement already in the other book (same bank, period end, opening,
  closing). App tab "🏡 Household" (`hhInit/hhLoad/hhRender/hhFiles/hhSave`).
- Separate Google Sheet "Postma Household Books" (`app_settings.household_sheet_id`, created
  on first write) by `functions/_household_sheet.js` via Worker `GET /household-sync`
  (pinged by `refreshHousehold` after every change): Start here, Lines, Spending, Tax,
  Company, Home office tabs for the year.
- Personal BMO statements are probably not the business layout `readBmo` knows: when the
  first PDF arrives, add a reader to `app/js/statements.js` (readStatement routes by text).
- Dec 8 load (Andrea emailed calebpostma@ from andreamariepostma@): BMO Everyday Banking joint
  chequing (BMO-5958, Dec 24 2025 – Nov 23 2026, 11 statements), Amex Platinum (AMEX-1006, Dec 17
  2025 – Nov 16 + activity CSV to Dec 7), PC World Elite Mastercard (PCMC-5680, Dec 12 2025 – Nov 11;
  her email had the May statement twice), Libro (LIBRO-0000, CSV Jan 31 – Dec 3). Every statement
  adds up and each month chains to the next. Readers added/fixed in statements.js (v=4):
  `readPcMastercard` (description sometimes on the line above the date/amount), BMO negative
  running balances, BMO periodStart = opening-balance date, Amex "Other Charges"/"Funds Advances".
  Loaded into D1 via the dashboard console (file input + chunks). Worker /household-sync now also
  runs syncHomeBills (all years) before writing the sheet.
- Dec 8, later: 2025 loaded too (Andrea's second email) — 36 statements, 1,613 lines; both years
  71 statements / 2,962 lines, every month chains. ABM deposits are no longer "Cash withdrawn"
  (money in → ask). Big 2026 items waiting on Andrea: $125k wire out / 150 Hughson LP $124k in,
  e-transfers received, Equitable Life, Pier 4 Holding, CSS Lankin, NAHF Real Estate, Factory
  Capital, Chatham Christian, Salus Mutual. Q3 home office now includes auto-added bills
  (insurance + mortgage interest still to pick), so the money page's house share moves.
- Caleb's answers (Dec 8): 150 Hughson LP $124,371 in = investment ended; the Mar 2 2026 $125k wire =
  the next investment (hh_choices investOut). Pier 4 / CSS Lankin / NAHF / Factory Capital / Hughson
  deposits = return of capital (rule → `capReturn`, group `invest`, kept out of Spending, listed on
  the Tax tab). E-transfers received (not from a Postma) = family/friends paying Andrea back for things
  she picked up (`paidBack`, 2026 ≈ $70.8k). Equitable Life INS/ASS = life insurance. Chatham Christian
  = school tuition (`schoolTuition`, tax note on IC75-23 receipt). Still open: Salus Mutual, CSS Lankin
  INT/INT (2025, $18,820, bank code says interest), Equitable ANN/REN +$36,553 (Sep 2025), 2025 wires.
- More answers (Dec 8): Salus Mutual = all our insurance → early-month payment = home, ~20th = car
  (23/23 split, matches Andrea's Q2 home office sheet). E-transfers SENT (not to a Postma) = Andrea
  buying for others, same `paidBack` category both ways. Podolinsky = tools & parts (`tools`). Gemeos
  Trading = investment (`investOut`). MNP LLP on household = personal tax prep (`taxPrep`). Chatham
  Christian is a registered charity and has issued the IC75-23 receipt before.
- **Wrong-size order moved to a new order** (Dec 8, Adam Bezaire): PCT-I416AN (Dec 3, 2× 265/60R18, $886.62
  paid by card, TDG INV730683 $717.64) was the wrong size; PCT-9N2RVC (Dec 8, 2× 265/60R20, $1,053.07,
  SO747261) is the real one. `merge` PCT-I416AN → PCT-9N2RVC: old sale disappears, its card payment
  counts on the new order, balance $166.45. `merge` now also drops a website "paid another way" entry
  on the new order equal (±$1) to the moved money or naming the old order, so it's never counted twice.
  The 18" TDG invoice is left unmatched until Caleb says return (credit memo) or keep as stock.
  Caleb (Dec 8): TDG takes the 18" back (credit memo expected against INV730683). Customer's mistake, so
  Caleb charges a return fee = the Stripe fee on the first charge, $26.01 + HST = $29.39 (to be added
  on the website order; NOT added as a `price` adjustment, so it isn't counted twice).

## Ask box review (2026-12-09)

- 15 questions so far (Dec 8–9). Two answered wrong because the Ask data had no hand corrections:
  "#5059 owes $166.45, why?" (guessed) and "what happened to #5047?" (said missing) — #5047 is
  Bezaire's 18" order PCT-I416AN merged into #5059. `booksContext` now has a CORRECTIONS MADE BY
  HAND table (job_adjustments with invoice numbers + manual payments) and payments show
  "(charged as …)"; ASK_GUIDE tells it to check corrections first.
- Andrea asked to move 3 Sept Stripe sales (paid out Oct 5, missed in her Q2) into Q3: the Sales
  journal dates by customer payment (Q2), but 🏦 Bank / 🧮 HST date by BMO deposit, so the Oct 5
  payout is already in Q3 there.
- Ask box now also gets the HOUSEHOLD BOOKS for the current year (`householdContext` in
  `_household.js`: statements, category meanings, spending by category, tax items, every line),
  in the same cached block, with a guide line to keep household and company apart. Before this it
  had no household data (Andrea's Dec 8 "Buying for family / friends" question). Works on phones:
  the 💬 Ask button is on /app and on /money (hidden only in scan mode).

## Caleb's picks (2026-12-10)

- line_choices set by hand (note starts "Caleb Dec 10"): Canadian Tire Sarnia Oct 27 $225.40 battery →
  vehicle (not a personal vehicle), $25.39 → smallTools; Ray-Mac Nov 2 $206.01 → smallTools (Oct 30
  BMO $375.95 stays shopSupply, Andrea's pick); Canadian Tire Oct 4 $109.56 + Nov 30 BMO $197.72 →
  smallTools ("Canadian Tire is tools"; gas bar lines are fuel, so no vendor rule); Capital Automotive
  Equipment $68.61 → repairs (tire machine parts); Nov Amazon ×7 → shopSupply.
- Chatham Christian e-transfers from the business BMO (Nov 5 $250, Nov 24 $200 OFSAA) = personal
  donations (Caleb: donate personally, not a sponsorship) → `shareholder`; receipts in their own names.
- Parks Blueberries (a billable greenhouse controls job; details live in another project): Amex Sep 14
  $639.82 mini PC + Sep 15 $162.48 memory → `parts`, named "Parks Blueberries job materials". No
  invoice to that customer in the books yet.
- APC: INV1012604 (Nov 30, $294.23, calipers for the 2010 Grand Caravan) was billed to Postma Heating's
  APC account; Caleb and Sheri agreed it comes off the monthly bill → when the monthly payment is
  short by that, book the difference as vehicle repair with $33.85 HST.
- Still ❓ in Q3: BMO Oct 29 ABM deposit $160, Costco $146.90, "PC Tires" −$1.13, Koomans −$32 /
  Andrea +$32, Broadbent +$50 deposit.
- Parks Blueberries job materials so far on the business Amex (all `parts`): Aug 31 PayPal $477.29,
  Sep 8 DHL $65.32 (shipping), Sep 14 mini PC $639.82, Sep 15 memory $162.48 = $1,344.91.
  HST on the PayPal / DHL lines is the 13/113 estimate: an imported item may have no HST on the
  purchase and HST only in the DHL duties bill — check the receipts before claiming.
- Later Dec 10: Costco BMO Nov 2 $146.90 → `dues` (membership renewal, $130 + HST). Koomans −$32 /
  Andrea +$32 (personal, sent from the business by mistake and repaid) → `andreaLoan` both ways.
  GOTCHA: `shareholder` has NO Bank-tab column (only Amex col 36), so a BMO line picked as
  shareholder shows with every column blank — use `andreaLoan` for owner/personal money through BMO.
  The two Chatham Christian donations were moved shareholder → andreaLoan for that reason.
- Parks Blueberries receipts found in calebpostma@ mail: DFRobot order 372110 (PayPal, US$335 = sensor
  SEN0657 US$249 + shipping US$86; no tax) → Amex $477.29 with hst_mode 'none'; DHL invoice
  E103231436300 $65.32 = import HST $44.98 + clearance fee $18.00 + HST on fee $2.34 → hst_mode 47.32.

## Weekly "what's unfinished" email (2026-12-10)

- Caleb asked for a weekly email of what's unfinished / unlabelled. `functions/_weekly.js`
  (`weeklyReport`, `weeklyEmail`): since the fiscal-year start — statement months not uploaded,
  ❓ lines by quarter, purchases over $100 with no receipt attached (statement row Receipt column
  empty; sales, payroll, CRA, Amex payments, owner money, bank fees, TDG tires, insurance and
  property tax left out), customers who owe, household ❓ count. Read-only.
- Worker cron `0 12 * * MON` (WEEKLY_CRON, Monday 7am Toronto) → `sendAlert` to ALERT_TO
  (postmacontracting@). `GET /weekly-report` = counts only; `?send=1` emails it now.
- `statementRowsFrom` lines now carry `receipt: true|false`.
- Dec 10 picks, continued: BMO Oct 29 $160 = second part of the $945 "PCT-Louis" cash sale
  (Andrea's workbook; HST for the whole $945 sits on the $785 row, so $160 is hst 'none');
  Broadbent Nov 24 $50 e-transfer = tire deposit → tireSales; Nov 9 −$1.13 = $1 + HST test of the
  card reader paid from the business debit card → `bank`. Q3 Bank and Amex: 0 ❓.

## Ask box can sort lines (2026-12-10)

- Caleb: Andrea "100% wants it to do things". `/api/ask` now gives the model one tool,
  `propose_changes` (business statement lines → `line_choices`; household lines → `hh_choices`;
  category, HST mode, name, person, note). The server checks every change (`checkChanges`: line
  exists, category key valid, category has a column on that account's tab), stores it in
  `ask_proposals` (migration 0020) and returns `proposal`; the panel shows a card with
  Confirm / Cancel (`askCard`, `askApply`). `POST /api/ask-apply { proposalId, cancel? }` saves it
  (own user, 24 h, once), then rebuilds the tabs / household sheet. Notes are prefixed "Ask box".
- The Ask data now carries line ids and the category keys. Not allowed: merges, price changes,
  payments, vendor-wide rules, deletes.
- Still to build (asked for): replying to the weekly email to sort lines.

## Sales journal never drops a number (Caleb, 2026-12-10)

- "The whole point is that it never goes away": a numbered order/invoice that was `merge`d into
  another stays in the journal as its own line at $0, status `MOVED to #NNNN PCT-…` (job.moved; its
  payments count on the target). Website `status = 'void'` invoices (#5034) show as `VOID`. Cancelled
  orders already stayed (`CANCELLED: $X kept`). Only un-numbered Stripe-only lines (`stripe:<pi>`
  merges) still disappear into their order. `salesLog` keeps any job with an invoice number.
- 🧾 Sales tab ends with a "Check" row listing any invoice number missing between the first and last
  of the quarter. Website numbers 5000–5061 are complete as of Dec 10 (62 invoices, 1 void).
- Statements view / Ask data: Postma Heating deposits now say consulting (rowFor returns `revCat`).

## Postma bill #5058 (2026-12-10)

- "The Postma bill" = PC Tires invoice #5058 PCT-YH37ON to Postma Heating (invoice@postma.ca), 2 Nexen
  Roadian ATX $453.32. Caleb added supplies at cost + 30%: 4 Autel MX-Sensors at $32.50 (Prema AC044448,
  Dec 8, $25.00 each, box of 20 = $500) and a 25 lb pail of Rema mounting compound $59.25 (Prema AC044369,
  Dec 3, $45.58). Saved through the Invoice Wizard (Invoices row 47): $642.57 + HST = $726.10, unpaid, not
  sent. The website's own record / reader page still says $512.25.

## One invoice number series (2026-12-10)

- Caleb: the website and the app share the 5000 numbers; a consulting invoice from the app takes the next one,
  the next tire order the one after, and all of it is in the sales journal.
- `functions/_invnum.js`: the website's `invoices` table (WEBSITE_DB) is the counter. A NEW invoice saved in the
  app inserts a row there with the website's own `MAX(seq)+1` statement (`ref 'books:<uuid>'`, kind
  `consulting` | `books`, note = company). Issued on SAVE only (no gaps); the number on the form is a preview
  (`/api/invoice/list` → `nextNumber`, `sharedSeries`). The website looks its rows up by ref, so it never sees these.
  Edits to an app invoice update that row (`updateBooksInvoice`, only `ref LIKE 'books:%'`). "Starting Invoice #"
  in Settings (342281) is no longer used while WEBSITE_DB is bound.
- `functions/_invoice_save.js` `saveInvoice()` = the one save path (Invoice Wizard `POST /api/invoice/create`
  and the Ask box). A saved row never changes its number. Saving a website sale as its invoice marks the order's
  own `PCT-…` row in 🧾 Invoices `Void` ("Now invoice #NNNN", payments carried over), so the sale is listed once;
  `/api/invoice/list` leaves Void rows out. `functions/_invoice_draft.js` `draftFromOrder()` (was in from-order.js).
- Sales journal: app invoices are jobs like any website invoice. `jobType`: kind consulting → `Consulting`,
  kind books → by description, else `Other invoice`. Money page leaves Consulting out of the tire-shop net.
  `matchDeposits`: a BMO credit naming POSTMA that equals an open invoice balance to a Postma customer pays that
  invoice (tires or consulting; Bank row keeps consulting revenue). Past consulting deposits have no invoice
  in the series; they stay Bank/HST-only.
- Ask box `propose_invoice` (new invoice, or lines added to an existing one, cost + markup worked out) →
  `ask_proposals.changes = { type:'invoice', invoice }` → Confirm card (`askInvoiceCard`) → `/api/ask-apply` →
  `saveInvoice` (+ `price` adjustment for a website sale) → "Open it to download the PDF" (`askOpenInvoice`).
  It cannot email. Tested live Dec 10 at the propose step (add a line to #5058; new consulting invoice previewed
  as #5062), both cancelled. NOT yet run live: Confirm on an invoice, and issuing a brand-new number (a test would
  burn a real number).
- Wizard: custom number box hidden; Download PDF asks to save first; `invNumberInit` no longer overwrites the
  number of an invoice that was just opened (that race renamed row 47 to 5062 for a minute; put back to 5058).
- #5058 emailed to invoice@postma.ca (Sheri) from postmacontracting@ Dec 10, $726.10, PDF with the normal
  "PC Tires, A Postma Contracting Company" header (Caleb: allowed for Sheri).

## April–June picks from Andrea's workbook (2026-12-11)

- The weekly email's 102 ❓ lines were 99 from Apr–Jun (the one quarter never copied from her workbook) + 3 small
  Amazon lines. Her file "Copy of Q1 April to June 2026.xlsx" is in calebpostma@'s Drive (owner andreamariepostma@;
  copy at /home/claude/work/q1/in). Bank 47 rows, Amex 160 rows, all categorized. Matched by account + amount +
  date ±6 days and saved through `/api/statements/choose` (note "From Andrea's own workbook"): 96 lines, incl.
  Metro Airport Parking $268.05 (she typed 268.00) → travel. Left ❓: Amex May 4 "PC Tires" $1,307.09, Jun 4 Planet
  Print $253.12, Jun 28 Canadian Tire $1,099.69 (none in her workbook), and the 3 Amazon lines (Aug 4 $12.96,
  Aug 17 −$0.01, Sep 8 $22.02).
- What her Q1 says that the app's rules don't know: Apr 24 Postma Heating deposit $13,568.41 = consulting $8,333.33
  + tires $3,674.12 + HST (invoices 342276/342277/…), so "every Postma deposit ≥ $2,500 is consulting" overstates
  consulting for that one; May 5 foreign wire $19,546 = consulting from JLT Consulting LLC, no HST; Apr 27 e-transfer
  $12,071.01 = shareholder loan repaid with 8% interest; May 29 transfers = payroll to the kids; K&H Distribut
  $2,260 = advertising; Capital Automot $2,823.87 (BMO) and "Alberta Ltd" $3,079.25 (Amex, Canadian Auto Equipment)
  = equipment (Caleb: tire machine / balancer); Windmill Cabinets $1,582 = tires (invoice 342282).
- Later Dec 11 (Caleb): Amex May 4 "PC Tires" $1,307.09 → vehicle (rims and tires for the work vehicle, like Apr 14);
  Canadian Tire Jun 28 $1,099.69 → smallTools (jacks, heavy torque wrench; no single item over $500); Planet Print
  Jun 4 $253.12 → advert (business cards / t-shirts; move to uniforms if it was shirts); the 3 Amazon lines →
  shopSupply. Business books Apr 1 – Dec 11: 715 statement lines, 0 ❓.

## Receipts going forward (2026-12-11)

- Caleb: make everything easy from here on first, then load the past in reverse. Andrea already keeps every
  receipt (her workbooks' Receipt column: "*" in Q1/Q2, "pdf" / "*" in Q3; Caleb: if she says she has it, she does).
- **Emailed receipts** (`functions/_receipt_email.js`, Worker `fileReceiptEmail`): anything that reaches the intake
  address and is not an order / TDG / e-transfer / website receipt copy is filed as a receipt: PDF or photo
  attachments (else the email itself as .html) → Drive `AI Bookkeeper Receipts/<year>/From email/` named
  `<date> <vendor> <total> <file>`; row in `receipts` (source `email` | `email-forward`, ref = message id so a
  repeat is filed once). Vendor / date come from the forwarded header block when a person forwards it. Amount and
  HST are read by pattern (no AI in the Worker); no amount → filed, intake status `needs_review`, won't self-link.
  `attachReceipts` links by exact amount; emailed receipts match a charge −5…+45 days from the receipt date
  (bills are paid later), scanner receipts stay −2…+7.
- **TDG PDFs**: the invoice / credit memo PDF on each TDG email → Drive `AI Bookkeeper Receipts/<year>/TDG/<number> <SO>.pdf`,
  `tdg_docs.drive_url`, linked from the Amex line's Receipt cell. Not yet seen live (first TDG email after Dec 11 will show it).
- **"I have the receipt"** (`line_receipts`, migration 0021, `POST /api/statements/receipt {lineId|lineIds, have}`):
  tick on each purchase in 🏦 Statements; new filter "Show purchases over $100 with no receipt yet" with one
  button to mark the whole list. Marked lines show `✓ on file` in the Receipt column and drop off the weekly email.
- Tested live Dec 11: Capital Automotive invoice 12416 forwarded from calebpostma@ → filed, read as $68.61 / HST
  $7.89 / Nov 19, linked to the BMO Nov 19 e-transfer line. Tick / untick round trip OK.
- `profiles` has TWO rows for postmacontracting@: user 2 (token g7…) and user 3 (token bw…). The live mail flow
  (TDG, e-transfers, orders) and the books are user 3. A test sent to user 2's address is logged and ignored.
- TDG credit memo CM5156447101 $717.64 arrived Dec 10 = the Bezaire 18" return (INV730683).
- Not done yet: Gmail filters that auto-forward vendor receipts (Amazon, Anthropic, Bell, Google, QuickBooks
  invoices, PayPal) to the intake address — standing rules, need Caleb's yes; loading Andrea's "*" / "pdf" marks
  for past quarters; her PDF folder → links.
- **Gmail receipt filters** (Caleb said yes, Dec 11): imported into postmacontracting@ (Settings → Filters → Import
  filters; file kept at `docs/gmail-receipt-filters.xml`). Nine filters, all "Forward to the intake address, never
  spam": Prema (noreply@accountedgeconnect.com, not quotes), QuickBooks invoices, Amazon order confirmations that
  say "Postma Contracting", Anthropic receipts, Bell bills, Google payments, PayPal receipts, APC invoices,
  Cloudflare invoices. That inbox now has 12 filters (orders, TDG, Interac + these).
  calebpostma@ is NOT done: it has no verified forwarding address, and its Forwarding page only offers "forward a
  copy of ALL incoming mail" — left on "Disable forwarding", nothing typed. Caleb has to add the intake address as
  a forwarding address himself (Google asks the account owner to confirm); the Worker logs the confirmation code /
  link in `intake_events` (kind gmail_verify). Then import the same file there.

## Night of Dec 11: receipt marks loaded, receipts from email, reply-by-email

- **Andrea's receipt marks loaded** (Caleb: "if she says she has it, she does"): the Receipt column of her Q1, Q2
  and Q3 workbooks ("*" → mark `on file`, "pdf" → mark `pdf`) matched to statement lines by account + amount +
  date ±6 days → `line_receipts`. Q2's September rows have TEXT dates ("Sept 4, 2026", "Spet 15, 2026"), so a
  datetime-only reader stops at Aug 31. Current files are in calebpostma@'s Drive ("Q2 July to Sept 2026.xlsx",
  "Q3 Oct to Dec 2026.xlsx"; copies in /home/claude/work/q1/in). Result: 495 lines marked; purchases over $100
  with no receipt 165 → 17 ($4,266). December lines not on a BMO statement yet (`PENDING|…`) can't be marked.
- **Receipts backfilled from calebpostma@ mail** by forwarding to the intake address: 16 September Amazon business
  orders, the DFRobot PayPal receipt, DHL duty invoice, Capital Automotive invoice (19 rows in `receipts`). Amazon
  order confirmations have no PDF, so the email is filed as .html. Multi-item "and N more items" orders read no
  total (filed, not linked). Worker now ignores payment NOTICES (declined / suspended / reminder …).
- Users: 2 = calebpostma@ (test account; its profile row also says postmacontracting@), 3 = postmacontracting@ =
  the books, the app login, the Ask log and the live intake address.
- **Reply by email** (`functions/_email_reply.js`, Worker `handleBooksReply`, `POST /api/ask-email`, table
  `email_asks`, migration 0022): the weekly email and every answer carry Reply-To = the books' intake address.
  A message from postmacontracting@ / calebpostma@ / andreamariepostma@ that is a reply to ours, or has "Books" /
  "Ask" at the start of the subject, is NOT a receipt: the text above the quote goes to the Ask box. The Worker
  has no AI key, so it writes a one-use ticket (5 min) to D1 and POSTs it to Pages, which runs `runAsk`
  (`api/ask.js`) and returns the answer; the Worker emails it to ALERT_TO (always the books inbox). A proposal is
  sent as a plain list with `[confirm <first 8 of id>]` in the subject; a reply whose first line is YES / NO
  → ticket `apply` / `cancel` → `applyProposal` (`api/ask-apply.js`). Forwards (Fwd:) stay receipts.
  Tested live: question answered; "save the Costco line as Dues, named …" → proposal email → YES → saved
  (first live run of the confirm step, by email). Invoices can be proposed and confirmed the same way (not run).
- Monday's email now says how to reply and points at the "I have the receipt" tick.
- Dec 11 morning: calebpostma@ now has the intake address as a VERIFIED forwarding address (Caleb clicked Next /
  Proceed himself: Chrome blocks that popup for a scripted click; the confirmation link came through
  `intake_events` kind gmail_verify). "Disable forwarding" is still selected (no blanket forwarding). The nine
  filters from `docs/gmail-receipt-filters.xml` are imported there too (14 filters in that inbox). The PayPal one
  was meant to be left out of the personal inbox (personal PayPal purchases) but got created; Caleb (Dec 11): he uses
  PayPal about once a year, so it stays. QuickBooks filter there also catches invoices from other senders' companies (e.g. numbercrunch Inc).

## Dec 11 morning: emails that read well, Bezaire fee, TDG PDFs in Drive

- **Emails** (`functions/_email_format.js` `emailHtml` / `emailPlain`): `sendAlert` sends multipart/alternative. The weekly
  email (`weeklyEmail`) and the proposal list (`proposalText`) are written as markdown; Ask-box answers already are. Tables
  become real HTML tables, the plain part is one line per row. Seen live in the books inbox (weekly email, 10:05).
- **Bezaire #5059** (Caleb: "add the 29"): saved through the Invoice Wizard as a PC Tires invoice (Invoices row 48) with a
  line "Return fee: 18\" tires ordered in the wrong size" $26.01 → $957.93 + HST = $1,082.46; `price` adjustment #5059 =
  1082.46. Journal: paid $886.62 (moved from #5047), owing $195.84. The website reader still knows $1,053.07 and no
  payment on 5059: at the counter enter "Paid another way" $857.23 so the reader sends $195.84 (the merge rule drops a
  paid-another-way entry within $100 of the moved money, so nothing counts twice).
- **TDG PDFs** ("save it all to Drive"): 196 of 198 invoice / credit memo PDFs (Feb 23 – Dec 10) are in Drive
  `AI Bookkeeper Receipts/2026/TDG/` with `tdg_docs.drive_url`. How: in postmacontracting@ Gmail, search by invoice
  numbers (15 at a time) → select all → ⋮ → "Forward as attachment" → the intake address. Worker `fileAttachedEmails`
  reads each attached .eml as the original email (own date), one Google token + one folder lookup per batch (15 fit in
  the Free plan's limits). Not filed: INV730684 and INV501458 (threads whose last message is a forward of ours).
- Invoices before Sep 23 (105, from Feb 23) are new rows with `source = 'archive'` (`TDG_BOOKS_FROM`, `tdgLive`): they
  name and link the Amex line, but are left out of order matching (`matchTdg`) and the payables journal, so finished
  quarters do not move. `loadBooksData` now selects `source, drive_url` (before this the link could never show).
- GOTCHA in the Gmail toolbar: with rows selected the icons shift; the third icon is "Report spam", ⋮ is at the far
  right. One mis-click opened the "Report spam or unsubscribe?" dialog on TDG mail; closed with Escape, nothing reported.
- Receipts by phone: aibookkeeper.ca/scan (photo → read → Drive → linked to the statement line by amount).
- Open question to Caleb: "I don't want the duplicate to show up" — which duplicate (McElroy's TDG deposit CD96410
  $1,007.42 in the TDG-holding figure, or the MOVED #5039 line)? Not changed.
- Dec 11: #5060 PCT-OCJTU2 "Dave Abaute" = Dave A Baute. Paid by RBC cheque #354, $2,218.82, dated Dec 11 (manual_payments,
  Cheque). When it is deposited at BMO, `matchDeposits` should link the deposit so it is not counted twice.
- McElroy duplicate: Caleb cancelled TDG order 728994 by email from calebpostma@ on Nov 29; TDG (Simone McCalla) replied
  Nov 30 "request to cancel has been sent off to the warehouse". The $1,007.42 deposit CD96410 was still on TDG's Dec 1
  statement: refund expected on the December Amex statement.

## Phone app for Andrea: aibookkeeper.ca/go (2026-12-11)

- Caleb: one icon on her phone, no sign-in each time, big buttons: scan a receipt (camera opens), money owed to us,
  money we owe. `/go` → `/app/?mode=go` (`_redirects`), flag `tb_go_mode` in sessionStorage; also on when the page runs
  as an installed home-screen app (`display-mode: standalone`). `GO_MODE`, `goModeInit`, panel `panel-go`, bar `#goBar`.
- Home: Scan a receipt (`goScan`: clicks the camera input inside the tap, then the normal scanner in scan-mode styling;
  after saving, "Scan another" / "Done"), Money owed to us and Money we owe (`goList`, from `/api/reports/arap`; totals
  shown on the buttons), Ask a question (`goAsk`), How the shop is doing (`goMoney` = the /money page).
- "They paid…" on a customer → Cash / Cheque / E-transfer / Debit → one green button to save the full balance, today
  (`/api/jobs/adjust` action `payment`, note "Recorded from the phone app").
- Staying signed in: `POST /api/auth/renew` gives a fresh 90-day token, called at most once a day when the phone app
  opens (`goRenew`). No Face ID inside the app: the phone's own lock is the protection. A 401 sends her to sign in.
- Home-screen install: `app/go.webmanifest` (name "PC Tires Books", start `/app/?mode=go`) and icons `go-icon-*.png`,
  linked by a small script in <head> only in go mode, so the desktop app is unchanged.
- Checked with a headless phone-size Chrome (`/home/claude/work/go/shot.py`, API stubbed). The scanner still asks for
  one tap to save after reading (so a misread total cannot go straight into the books).

## Card on file for pctires.ca (2026-12-11, built, NOT live)

- Drill It Utility Services wants to text tire orders and have his card charged. Caleb agreed to do it through
  Stripe. Built in the pctires repo on branch `card-on-file` (commit ba8c5d0), not merged: main = live site.
- Customer side: `/card?c=CODE` (`card.html`) shows the terms, a tick box, then Stripe's hosted setup page
  (Checkout `mode=setup`). Agreement recorded with terms version, time and IP. Or the card is tapped on the reader
  (SetupIntent `card_present` → `generated_card`; credit cards only).
- `functions/card-on-file.js` (POST /card-on-file): list / invite / invite_info / invite_start / invite_done / tap /
  tap_status / tap_cancel / remove. Index in ORDERS_KV `cof:<mode>:index` (Stripe ids, brand, last4 only).
- `terminal.js` `cof_charge` (owner token, idempotency key from the page): off-session PaymentIntent with
  `metadata.source = 'pctires-reader'`, so `finalizeSuccess` records it like a reader payment (invoice, D1 payment
  with `stripe_pi`, receipt, refunds). Label "Visa •••• 4242 (card on file)". Debit-only orders refuse it.
- `reader.html`: "Cards on file" section + "Charge a card on file" on the order and walk-in cards (owner login).
- Tested only against a mocked Stripe (`/home/claude/work/cof/t.mjs`) and by screenshots. First live test should be
  Caleb's own card: link → add → $1 + HST walk-in charge → refund.
- Caleb still holds Drill It's card number from this morning's order (#5062): it should be destroyed once the
  customer has added the card himself. The security code may never be kept.
- Dec 14: Caleb's Amex app screenshots, Nov 29 – Dec 14, show no refund of the McElroy $1,007.42 (CD96410). Amex
  balance set to $20,638.09 as of Dec 14 (card_balances). Follow-up sent from calebpostma@ to Simone McCalla
  (simone.mccalla@tirediscountergroup.ca), cc postmacontracting@, in the "Order 728994" thread.

## Receipt scanner fix (2026-12-14)

- Scans of a Petro-Canada and a Canadian Tire receipt failed with "the AI reply was not in the expected
  format". Cause: the model's reply now often starts with a `thinking` block (empty text) and
  `callClaude*` read only `content[0].text` → empty string → JSON.parse failed. Now `claudeText(d)` joins
  every text block; `parseJsonReply` strips fences / extra words; an empty reply is retried once; image
  calls get max_tokens 2000. Prompt: gas stations print HST as FHST + PHST → add them (Petro-Canada
  $7.03 + $11.25 = $18.28); with two receipts in one photo it reads the biggest one.
- Live test: Petro-Canada Dec 14 $158.91 / HST $18.28; Canadian Tire #021 Dec 14 $227.40 / HST $26.16.

## pctires.ca: owner phone orders get a plain card box (2026-12-14)

- Caleb couldn't take a $50 card deposit over the phone: the checkout's Payment Element showed Stripe Link logged in
  as HIM (his Amex •••• 2004) and pushed his own card. pctires main 82fd778 + 2f9537f: when signed in as owner or
  PHONE ORDER is on (`ownerCardOnly()`), the Element is `paymentMethodTypes: ['card']`, wallets applePay / googlePay /
  link 'never', no prefilled email; `/create-pi` gets `cardOnly` → `payment_method_types[]=card` (idempotency key
  `pi-<order>-card`). Customers' checkout unchanged. Checked live Dec 14 (one unpaid $0.50 TEST-CARDONLY PaymentIntent
  was created on Stripe to prove the server side; never charged).

## Tikesha Brown closed on the website too (2026-12-15)

- Caleb recorded her $450 cash on the website reader (#5053, Dec 15 11:00), so the reader asked for $205.53 more:
  the $211.69 Visa sat on walk-in #5056. pctires main: new owner action `link_payment` in `functions/terminal.js`
  ({action, ownerToken, order, pi}) adds a succeeded reader PaymentIntent to an order's KV balance (no charge, no
  email, website D1 invoices untouched). Run for PCT-QKX7WV + pi_3UkAtoRufNpmOxQP1KBj4zu3 → reader due $0.
- Books: manual_payments id 1 ($450 cash) re-keyed to `REPLACED:PCT-QKX7WV` (not deleted) because the website now
  has the cash. Journal: #5053 PAID $711.69 (incl. $6.16 card fee, charged as #5056); #5056 stays as MOVED.
- Website numbers 5000–5068: 69 invoices, none missing (Dec 15).

## Counter changes on the reader (2026-12-15)

- Caleb: customers pay part cash / part card, or drop the install ("their buddy is putting them on"). pctires main:
  reader order page, owner-only box "split the payment or change the order":
  - **Card for part of it**: `charge` with `amount` (owner only, $1 ≤ amount ≤ due). Cash / e-transfer part still
    via "Paid another way" (any amount), before or after.
  - **No install: tires only** / **Change the price** (new price before tax + required reason): action
    `change_order` → KV snapshot (`installRemoved`, `priceAdjust`, `priceReason`, `changes[]`), tax at the order's
    own rate, total / due; refuses if already paid more than the new total (refund first). Website D1 invoice keeps
    its number; `updateInvoiceAmounts` sets pre_tax / tax / total and appends "Changed at the counter …" to the note.
  - Books: the website invoice total already wins in `_jobs.js`; the Sales tab note now shows the counter change.
- Tested against a fake Stripe + KV + D1 (`/home/claude/work/counter/t.mjs`, test and live modes).
- Later Dec 15 (Caleb: "I just want to be able to adjust the price", no refunds): owner box is now **Card for part
  of it** / **Adjust the price (up or down)** / **No install**. Adjust = `change_order` `charge` | `discount`
  (amount before tax + required note) → its own invoice line ("Added — TPMS sensor", "Price adjusted down — only 2
  tires") in `snap.extraLines`; the note goes into the website invoice note → Sales journal notes. Never below what
  is already paid (no refunds). `price` (whole new price) is still in the API, no button.

## Invoices from before the 5000 numbers (2026-12-15)

- Andrea asked the Ask box why Postma Heating paid $3,817.50 (December BMO app); the books had nothing. It is her
  invoice **#342282**, Nov 23, emailed to Sheri: 4 Nexen N'blue 215/55R16 @ $162.14 + 8 Yokohama Geolandar AT4
  LT245/75R16 @ $341.22 = $3,378.32 + HST $439.18. She made it in the Invoice Wizard, downloaded the PDF and never
  saved it (before Dec 10 the PDF didn't need a save). Her words: "I just save them as a PDF and then delete it."
- Her sent mail holds many 3422xx invoices never saved in the app (only 342281 is in 🧾 Invoices): 342281 Onion Barn
  May 4, 342282 Windmill May 19 AND Nov 23 Postma (number used twice), 342287, 342289, 342292, 342296, 342300,
  342303, 342308, 342309, 342311, 342313, 342314, 342315, 342317 David Dease Oct 9 AND Oct 26 to Postma (twice).
- New table `old_invoices` (migration 0023, run): invoices sent before the shared series. `loadBooksData` adds them
  to `invoices` in the website-invoice shape (`old: true`, key `#<number>`, or `#<number> (<date>)` when a number
  was used twice), so they are sales in the journal / AR / Ask box. Gap check limited to 5000–9999.
- #342282 loaded; paid by manual_payments id 14 (Direct deposit, dated Dec 15 until the statement). `_bank.js`
  Postma-deposit matcher: when no open invoice matches, a BMO POSTMA credit equal to a hand-recorded direct-deposit
  payment (±14 days) links to it (`recorded: true`) → tire sale, not "PCI monthly consulting", not counted twice.
- Dec 15 (Caleb: yes): **41 old invoices loaded** (FY from Apr 1), from Sheri's "Postma EFT" remittance emails (every
  Postma invoice # / date / amount; print view `view=pt&th=<id>` read from the Gmail tab) and the invoice numbers in
  Andrea's Q1–Q3 Bank tabs (`/home/claude/work/q1/old_inv_rows.txt`, SQL in `/home/claude/work/oldinv/load.sql`).
  Each has a manual payment (method + date from her workbook / the EFT; note "Old invoice backfill Dec 15"). Card-paid
  ones merged: stripe:pi_3TvjsD… → #342299, stripe:pi_3TyHnY… → #342304, stripe:pi_3TyXa7… → #342305, PCT-74ITS4 →
  #342309. Used twice: 342281 (JLT/Onion Barn May 4 + Wesley Shuttleworth Nov 17), 342282 (Windmill May 19 + Postma
  Nov 23), 342317 (David Dease Oct 9 + Postma Oct 26); 342287 + 342287B. 342308 = Lennox Live expenses billed back
  (no HST; Andrea booked it against Conferences/Travel) — it is in the journal as "Other invoice". 342316 = Rudy
  Bressette's website order PCT-VR1YVD (not added). No record found anywhere: 342284, 342290, 342297, 342302, 342310,
  342312. Not loaded: before Apr 1 (342262–342274, last fiscal year).
- Sheri's EFT emails: $3,817.50 for #342282 was deposited **Dec 7**; $726.10 for #5058 on **Dec 15** (manual payment
  added; the December BMO statement links both).

## Notes on a sale, money in with no invoice, Ask box payments (2026-12-15)

Andrea's Ask box questions that day were one question three times: who is this deposit, is there an invoice, and
where do I write it down (Postma $3,817.50, Alex $55, Krystle Dillon's extra $123.45). Three pieces, all live:

- **Notes on a sale** (`job_notes`, migration 0024, run). `POST /api/jobs/note { key, note }` / `{ id, remove }`.
  Added with "＋ note" under what they bought in the Reports sales journal, "Note…" on the AR list, "Add a note"
  on /go, or the Ask box. Shown in the journal, the 🧾 Sales tab notes column, the CSV, the AR list and the Ask data.
  Keys go through `normJobKey` / `findJobIn` (`_jobs.js`): `5070`, `#5070`, `PCT-…`, `#342282 (2026-11-23)`, `#342287B`.
  Saving is light on purpose (`saleKeyLight`: a few indexed reads, no books build) and the page updates in place.
- **Money in with no invoice** (`functions/_noinvoice.js` `moneyNoInvoice(data, built, from, to)`): every Bank-tab
  line that is money in, booked as a sale, not Stripe, with no sale record holding it. Item `source` = `et:<etransfers.id>`
  when the Interac email is known, else `line:<statement_lines.id>`. Shown at the top of Reports (this quarter open,
  earlier quarters folded away), on /go ("Money with no invoice"), in Monday's email and in the Ask data.
  - "Make the invoice" → `POST /api/money/invoice { source, client, desc, total? }` → `invoiceForMoney`
    (`_sale_changes.js`): amount, date and e-transfer name come from the books; `saveInvoice` with `paidBy`; invoice
    dated the day the money came; `money_links` row ties the money to it; an automatic note says when it was made.
  - "It's already on an invoice…" → `POST /api/money/link { source, key }` (refused if that sale is already paid
    by other money). "No invoice needed" → `{ source, none: true }` (hidden, `undo: true` puts it back).
  - `money_links` are applied as step 0a in `matchEtransfers` and step 0 in `matchDeposits` (`byHand`). Her own
    category pick on the Bank line still wins on the Bank tab, so tying never moves a filed quarter.
  - Dec 15 list for Oct–Dec: UV Electric $158.20 e-transfer (Nov 25) and the "PCT-Louis" cash $785 + $160 (Oct 29).
    31 more from Apr–Sep (before order emails were loaded / walk-ins numbered): folded away, not a to-do.
  - NOT run live: making an invoice from the list (it uses a real invoice number) and tying to an existing invoice.
    Run live: the list, hide / undo, the refusals, notes add / remove.
- **Ask box** `propose_sale_updates` (payment and / or note on a sale) → `ask_proposals.changes = { type: 'sale', items }`
  → Confirm card (`askSaleCard`) or YES by email → `applyProposal` re-checks each payment against the books as they
  are (`checkPayment`: sale exists, not moved / void, amount ≤ owing + $5, not a duplicate within 3 days, method
  known) → `manual_payments` / `job_notes`. ASK_GUIDE: never send her to type in the Google Sheet (every tab is
  rebuilt); money with no invoice → the list, not `propose_invoice`. Run live: note confirm; payment proposal
  (cancelled). The payment confirm itself has not been run live.
- **E-transfer matching** (`_etransfer.js`): (0) a typed e-transfer payment is claimed by the same NAME first; another
  payer of the same amount only gets it in pass 2 (Emmanuel's $50 on Nov 23 used to take the $50 typed on Max
  Broadbent's order). (0c) a deposit typed as CASH on the sale + same name, same amount, ≤5 days → it is that
  e-transfer (Emmanuel #5022). (2b) an invoice made weeks after the money (#5069 Khan, #5070 Wecker, #5071 Alex,
  made Dec 15 for November e-transfers): same name, same money or ≤$5 more, up to 75 days → tied, counted once,
  payment dated the day the money came. Hand-recorded e-transfer payments (`manual_payments`) tie to their email
  the same way.
- Checked against a snapshot taken before the change: sales journal totals, AR / AP and all three quarters' HST
  are to the cent the same; the only differences are those four sales' payment dates and Emmanuel's Bank line.

### CPU limit — read before adding work to buildJobs

- Pages Functions on the Free plan get **10 ms of CPU per request** (Cloudflare's limits page); the books build takes
  far more and survives on Cloudflare's tolerance. On Dec 15, ~3:20–3:38 pm, scoring names for every e-transfer
  against every sale doubled the build and EVERY books endpoint returned 503 "Worker exceeded resource limits"
  (error 1102). Fixed: names are split once (`normName` cache), typed payments are indexed once, cheap amount / date
  filters run before any name scoring. `/home/claude/work/notes/bench2.mjs <tree>` times buildJobs / statement tabs /
  the list on a synthetic year: keep it at or under the tree before your change.
- A burst of ~10 heavy requests in a few seconds can still trip 1102 for a moment. The lasting fix is the Workers
  Paid plan (30 s CPU); that is a purchase, Caleb's call. Not bought.
- Cash typed on /go ("They paid…") goes to `manual_payments` only; the website reader still shows the balance.
  If the same cash is then also entered on the reader it counts twice (Tikesha Brown): one place, not both.
  Shawn Sedlacek #5052 PCT-W8M9MX: $1,803.79 cash recorded from /go Dec 14 (manual_payments id 13); the website
  does not have it.

## Andrea's Q3 workbook vs the app (2026-12-15, her file as saved 3:25 pm)

- Her live file: Drive "Q3 Oct to Dec 2026.xlsx" (id 1q1tm2qrdfevBoMEu2L5N98KSuidrhP1r, owner andreamariepostma@, read-only
  to us; never edited). Tabs: Bank, Amex template, Home Office, "Q3 Oct to Dec " (HST report), Sales (only to Oct 10).
  Her Stripe sales are undated rows under each "Stripe payout" row on the Bank tab.
- How to redo it: dump the D1 tables to files, rebuild with the repo's own functions in node
  (`/home/claude/work/q3dec15/s/app.mjs`, reproduces the live HST numbers to the cent), read her file with
  `s/her.py`, compare with `s/cmp_bank.py`, `s/cmp2.py` (Stripe + column totals), `s/stripe.mjs`, `s/cmp_amex.py`.
- Result: every one of the app's 82 Bank lines and 151 Amex lines is in her file, same amounts. Her HST report:
  sales $96,741.54, collected $12,656.44, paid $6,118.66. App after today's fixes: $92,037.41 / $11,964.51 / $6,275.34.
  The whole gap is accounted for:
  - December money she enters from the BMO app that is on no statement or email yet: Postma #342282 $3,817.50 (Dec 7),
    Baute cheque #5060 $2,218.82 (Dec 11), cash deposits Dec 15, debit purchases (Costco, Giant Tiger, Petro-Canada,
    Canadian Tire). The app only pre-counts Stripe payouts and e-transfers; the rest arrives with the December statement.
  - Her slips (hers to fix, rows as of Dec 15): row 73 Krystle Dillon $1,085.66 sales typed 109.25, should be 960.76;
    row 95 Jamal Khan sales 135.60 → 120.00; row 10 PCT-GF86FM sales 645.37 → 571.12; Dec 7 payout #5033 sales
    203.40 → 180.00; Oct 19 payout: the $100 Stripe minimum-balance release booked as a sale; Nov 16 payout Jeff
    Duquette HST 267.19 → 269.19; Oct 26 payout Joshua Maxwell fee 64.63 → 64.36.
  - 28 Amex rows and the Dec 15 cash rows have no columns filled in yet.
- App fixes that came out of it: (1) cancelled order with nothing kept: the deposit now carries 13/113 so the
  refund nets to zero (Chandler Wilson $50, Lisa Libby $458.92: app was $58.55 short on HST collected).
  (2) `priorQuarter` category (CATS, no column, not in the picker): BMO Oct 1 ABM deposit $890 (Rudy Bressette,
  invoice 342316) was reported in her filed Q2; set by hand so Q3 does not count it again. (3) Amex Oct 16
  Kaffee-Restaurant Mozart Vienna $51.33: no HST (line_choices, hst none), as in her file.
- Open: Alex #5071 $55: her split is right ($5.85 HST, $45, $4.15 keep the change); the app's Bank row uses 13/113
  of $55 ($0.48 more HST) because her pick on the line wins over the tied invoice.
- **Chatham Christian, corrected Dec 15** (Andrea, by email; Caleb: "I was wrong"): the Nov 5 $250 is an ad in the
  school's auction booklet and the Nov 24 $200 an ad on its OFSAA live feed (she has one receipt, the other is coming;
  no HST charged). Both are `advert`, hst none, in line_choices. This replaces the Dec 10 "personal donation" entries
  above. Lesson: when her sheet and an instruction from Caleb disagree about what something was, ask her before
  telling her to change it; she had the receipt. Her Dec 15 cash split
  (#5052 $1,850, #5019 $900, #5037 $20, #5053 $450) does not match what is recorded on those invoices
  (#5052 $1,803.79, #5019 $1,052.88).

## Dec 15, late afternoon: tips, Friesen, what Andrea asked next

- **Cash tips** (Caleb): he wanted cash overpayments to "disappear". Not built and not to be built: money that is
  received and deposited stays on the record. What is fine: change given back (nothing to record), or a tip to the
  person who did the work (never the shop's money; that person's own income). A voluntary tip carries no HST.
  Planned for the "They paid" step: ask the amount handed over and what the extra was (gave change / tip to whoever
  did the job / shop keeps it = Keep the Change).
- Shawn Sedlacek #5052: handed over $1,850 cash; $46.21 was a tip to Caleb personally, deposited with the rest →
  not a sale; under Andrea Loan in the deposit (MNP to confirm). Note saved on #5052.
- Abraham Friesen #5019 PCT-0ISQ3U: son's friend, install done free by Caleb's son, tires only, $950 all in:
  `price` 950 (job_adjustments), manual_payments id 9 corrected 1,052.88 → 900 (it had been entered Dec 7 with no
  amount given). Journal: $840.71 + $109.29 HST, paid $50 card + $900 cash, profit $14.96. Note saved. The website
  reader still shows $1,102.88 with a balance: do not also enter the cash there.
- Andrea keeps thinking a corrected sale needs a new invoice. It does not: one sale, one number, corrected in place.
- Her Ask box questions after 3:30 pm: why #5052 paid $1,850 (the app only had the exact balance), which receipt to
  ask the school for, how #5053 was paid. She did not tap Confirm on the two notes it put up.
- Next builds Caleb was offered (not yet approved): amount actually handed over on "They paid"; split one bank
  deposit across several invoices (her Dec 15 deposit of $3,220 = #5052 $1,850 + #5037 $20 + #5019 $900 + #5053 $450);
  count scanned receipts before the statement arrives; run January's Q3 HST from the app beside hers.

## Things Caleb has explained (2026-12-15 evening)

- Andrea's Ask box questions at 5:45 pm were all "do you see an expense for …" (APC $294.23, Dover Duds $220,
  Canadian Tire $225.40). Two had no record anywhere because only Caleb knew. New table `book_facts` (migration
  0025, run): free-text facts with an amount, loaded by `loadBooksData` (`bookFacts`) and shown to the Ask box as
  THINGS CALEB HAS EXPLAINED. Rows: APC INV1012604 calipers $294.23 (off the Postma bill, Vehicle Repairs, HST
  $33.85); Dover Duds $220 work clothes, Caleb's own cash → Uniforms, HST from the receipt, owed to Caleb.
  Both also emailed to her. When Caleb answers a "what is this?" that is not a sale or a statement line, add a row.
- No way yet to record a cash purchase in the app (it only knows statement lines). Andrea was asked by email
  (Dec 15) whether she wants (a) one deposit split across several invoices and (b) scanned receipts counted right
  away (which would cover cash purchases). Build what she picks.
- Reader: when a customer's money moved from another order (Bezaire #5059), "Paid another way → Cash" is fine;
  the merge rule drops it, and a note on the sale says so. Caleb: adding the note is easy; no new button wanted.

## Receipts: the bill's own HST wins (2026-12-16)

- Dec 16 I told Andrea her Bell Nov 20 HST ($23.54) should be $23.53 (13/113 of $204.54). The bill says $23.54:
  Bell, like many bills, works HST out line by line, so the total can be a cent or two off 13/113. She was right.
  RULE when checking her sheet: a row that doesn't add up is reported as "adds to X, should be Y"; before saying
  WHICH column to change, open the receipt (Drive `AI Bookkeeper Receipts`, her email, the vendor's email). Never
  "correct" an HST she typed from a receipt to the 13/113 estimate.
- Receipt intake now reads PDF bills (`receiptFromPdfLines` in `_receipt_email.js`, first 3 content streams via
  `pdfTextLines(bytes, { maxStreams })`): total = amount most often beside a total / amount-due label (tax labels
  excluded); HST = amount beside an HST / tax label closest to 13/113 of it, never more than 6¢ above. For a direct
  email the PDF must show the email's total; for a forward the PDF wins. Tested: Bell $204.54 / $23.54, TDG
  INV730684 $653 / $75.12. Google Ads statement PDFs give no text (13/113 fallback).
- Forwarded receipts: amounts are read only from below the forwarded header, so a note above it ("HST was charged:
  $53.11 … Total $461.63") is ignored. The Dec 16 Akribis forward had been filed as $53.11; receipts rows 26
  (Akribis $461.63 / $53.11) and 27 (Bell Nov 20 $204.54 / $23.54, was "Caleb Postma" $0) corrected by hand.
- Don't forward a reply chain as a receipt (vendor = whoever is in the header block, date = today); forward the
  vendor's own email, or rely on the Gmail filters.
- Bell never emails the bill PDF (MyBell only, "for security"). Its "Your e-bill is ready" notice (mobility.confirmation@bell.ca,
  forwarded by the postmacontracting@ filter) carries "Account balance: $204.54" + withdrawal date = the Amex charge, so
  the reader now takes "account balance" / "balance due" as the total: the notice links to the charge; HST stays 13/113
  (a cent off). For the exact HST, download the PDF from MyBell and email it to the intake address.
- Suds + TekSavvy (Andrea's personal Gmail): Dec 16 Caleb added the intake address as a verified forwarding address in
  andreamariepostma@ (confirmation link from intake_events, kind gmail_verify) and two "Filter messages like this" filters.
  "Disable forwarding" stays selected there.


## Receipts count right away; one deposit across several invoices (2026-12-16)

Caleb: "One and two are good. Go ahead" (the first two of the four things standing between Andrea and dropping her sheet).
- **Scanned receipts count before the statement** (`_bank.js` `receiptLines`, `receiptRow`, `withPendingAmex`): a receipt
  scanned with an account (`receipts.account` AMEX / BMO / Cash, from the scanner's account buttons) dated after that
  account's last statement (or in its last 3 days) and on no statement line yet is a `PENDING|RCPT|<id>` line on the Bank
  or Amex tab: the receipt's category (else the vendor rule), its own HST, its Drive link. The statement line takes over
  when it is uploaded (attachReceipts puts the receipt on it). Picks on the pending line (`line_choices` by its id) work.
  Cash: `CASH|RCPT|<id>` on the Bank tab, Total $0 (no money through BMO), the expense + HST in their columns and
  −total in Andrea Loan (owed back to whoever paid); Payables shows it as "Cash (owed back to whoever paid)".
  Emailed receipts (no account) don't make lines. EVERY caller of amexRows must pass `withPendingAmex(sl, data)`.
  First live effect: Caleb's two Dec 14 debit scans (Canadian Tire $227.40, Petro-Canada $158.91) → Q3 HST paid +$44.44.
- **Deposits** (migration 0026: `bank_deposits`, `deposit_parts`; `withTypedDeposits`, `depositPartsByLine`,
  `matchDeposits` step 0b, `splitDepositRow`): Andrea types a deposit from the BMO app (date, amount, cash/cheque) →
  `PENDING|DEP|<id>` line until the statement has a money-in line of the same amount within 4 days (that line gets
  `typedDep` and keeps the split). Parts: sales (`job_key`, amount), a tip (not the shop's money → Andrea Loan, −) and
  Keep the Change. Each sale part links the cash/cheque already typed on the sale (within $5; counted once) or becomes a
  new payment. One Bank row: "Deposit: #5052 …, #5019 … + tip", HST per sale at its own rate.
  `GET/POST /api/money/deposit` (`depositChoices`, `saveDeposit` in `_sale_changes.js`; parts + tip + keep must equal the
  deposit to the cent; `{source, remove}` undoes a split / removes a typed deposit). Reports → "Money in with no
  invoice": "＋ A deposit from the BMO app", "It paid several invoices…" on a cash/cheque deposit, "N deposits split
  across invoices" (undo). /go shows typed deposits but sends the split to Reports.
  Tested on the live data with Andrea's Dec 15 deposit ($3,220 = #5052 $1,803.79 + #5037 $20 + #5019 $900 + #5053 $450
  + $46.21 tip to Caleb): all four sales link their recorded cash, nothing counted twice, HST +$365.13. Not entered live.
- Live check Dec 16 2:05 pm: `/api/money/deposit` and the pending receipt lines answer on aibookkeeper.ca. It showed Dave
  Baute #5060 paid twice: manual_payments id 12 (RBC cheque, Dec 11) + the website reader "Cash" Dec 15 → id 12 re-keyed
  `REPLACED:PCT-OCJTU2` (not deleted) + note on #5060. Same trap as Tikesha: one place, not both. No other sale overpaid.

## BMO CSV before the statement; website orders keep their 5000 number (2026-12-16)

- Andrea sent BMO's transaction-history CSV (Dec 1–16) before the December statement. Loaded through
  `/api/statements/upload` as statement `BMO|2026-12-16`, filename `provisional: …`, descriptions mapped to the PDF
  reader's wording ([PR] Debit Card Purchase, [DS] Direct Deposit / Pre-Authorized Payment (AMEX), [CW] INTERAC
  e-Transfer Received/Sent, [SC] fees, [MB] Deposit at, [IB] ABM Deposit); opening 62,521.16 → 59,479.24, adds up.
  A real (non-provisional) statement upload now deletes any provisional statement it overlaps; lines with the same
  id move over first, so picks carry. Script: /home/claude/work/bmodec.
- Result: 27/30 lines placed as her sheet has them. Left ❓: Costco $244.54 (she splits supplies + uniforms: one
  statement line cannot be split across categories yet), the $1,850 ABM (Sedlacek #5052 $1,803.79 + $46.21; her
  sheet = Keep the Change; she was told to use "It paid these invoices…"). Costco $271.18 → smallTools HST 31.20.
- Cash/cheque typed on a sale up to 7 days AFTER it was banked ties to the deposit when the amount is exact
  (Baute #5060: banked Dec 11, entered on the reader Dec 15).
- Website orders sit in 🧾 Invoices under their PCT number (written from the order email). The Invoice Wizard
  list and /api/invoice/get now show the website invoice number (`websiteNumbersForOrders`, orderNo kept), and
  saving that row renumbers it to the 5000 number so the `price` adjustment reaches the journal (before this, an
  edit saved under PCT-… never reached the journal). Found via George Bultje #5061 PCT-KYRWYH (Andrea's dad, to be
  invoiced at TDG cost $1,158.76 + HST = $1,309.40; row 46 still $1,493.95 until she saves it).
- **Split purchases** (migration 0027, run: `line_choices.parts` JSON [{category, amount before HST}]): one statement
  line across several of her columns with one HST, as her sheet does (Costco = supplies + uniforms). `checkParts`
  (_bank.js) validates (purchase only, 2–8 parts, each category has a column on that tab, parts + HST = the line to the
  cent); `rowFor` opts.parts fills each column, the last part takes a cent of rounding. Payables: one line per business
  part, HST shared among them (a personal andreaLoan/shareholder part is left out and carries no HST). Statements
  page: "Split it…" under the category. Ask box: `parts` on propose_changes. Any single-category pick clears parts.
- GOTCHA (Dec 16): `node --check` passed a backtick inside a template literal that esbuild rejects, and that push
  never deployed. Before pushing functions, run
  `WRANGLER_SEND_METRICS=false npx wrangler pages functions build --outdir /tmp/pfb` (the same bundler Pages uses).
- **CSV before the statement** (Dec 16): the Statements drop zone takes BMO's transaction-history CSV and Amex's CSV
  download (`readCsvStatement` in app/js/statements.js?v=5 → `POST /api/statements/upload {provisional:true}`).
  Server: opening = last real statement's closing; lines already on it (same amount, ±3 days, each once) are dropped;
  the result replaces any earlier provisional statement of that account (same line ids, so picks carry); refused if
  most lines are in the household books. The Amex CSV reader is untested on a real file (header-based: Date, Date
  Processed, Description, Cardmember, Amount; DD/MM vs MM/DD guessed from the data): check her first one.
- **TDG deposits carry no HST** (Dec 16; Andrea's Bond question): a TDG card charge with no matching invoice that TDG's
  statements list as a "Customer Deposit" is a deposit, not a purchase (ETA s.168(9): not consideration until applied),
  so no ITC. `loadBooksData` → `tdgDeposits` (every CD on the last 24 TDG statements, `open` = on the latest, `age` at
  it). amexRows books HST 0 only when it is clearly not a live order: the refund itself, a charge whose refund is on the
  card, or a CD open 30+ days at the latest statement. Otherwise the usual 13/113 (a CD later applied to an invoice
  keeps its ITC). Bond's Oct 28 $887.55 (CD83735) set by hand: tiresCogs, HST none. Andrea keeps it under Tires
  purchased until the refund (her call), told to take the HST off. Chris Bond's real tires = INV659363 (Nov 4, 4
  Uniroyal Laredo A/T, $1,068.80), linked by hand; Chris works at Postma, done at cost, $135.99 loss accepted.
- Kerr PCT-34SGYM: Caleb's old friend, rest in a few weeks, don't chase (note). Books say $575.85 owing; Caleb said
  "the last 500": asked whether to write off $75.85, no answer yet.
- **Amex CSV, first real file** (Dec 16, Andrea's "activity.csv" Nov 16 – Dec 15): header `Date,Date Processed,
  Description,Card Member,Account #,Amount,Flexible`, dates "15 Dec 2026", charges +, credits −, payment "PAYMENT
  RECEIVED - THANK YOU". Reader worked as built. Dedupe fix: compare the closest of transaction / posting dates on
  both sides (a TDG credit dated Nov 23 posted Nov 27 was kept as new). Result: 30 lines already on the Nov 28
  statement dropped, 50 new, balance $22,561.54 (Dec 14 Amex app $20,638.09 = the same less the Dec 15 lines, before the
  Dec 14 $14.13 credit). Every TDG charge matched an invoice except the Nov 27 −$1,501.27 Broadbent refund (pairs with
  the Nov 24 charge) and the Nov 29 $1,007.42 McElroy duplicate deposit CD96410 (set by hand: no HST). Lug nut orders
  Nov 27 / Nov 30 $70.68 and the two −$14.13 import-fee refunds: shopSupply, no HST. Left for Andrea: Amazon Nov 28
  $28.23, Dec 14 $39.54 + $42.07, Canadian Tire Dec 5 $195.33 (her card).

## Andrea's finished Q3 sheet vs the app; CRA form filled (2026-12-16 afternoon)

- **CRA Tax Filing page** now fills itself: GST34 lines 101 / 103 / 106 from `GET /api/reports/hst` for the picked
  fiscal quarter (cards built by `craQuarters`, due = last day of the next month, weekend → next business day shown),
  "Ready to file" / "Not ready" line (`craFillHST`). T2 boxes from new `GET /api/reports/t2` (Apr 1 – today: sums her
  Bank / Amex columns onto the form's lines; new line 8518 cost of sales; meals 50%). `craTaxInit` on opening the tab.
- **Andrea said she is done with her spreadsheet** (Dec 16, file saved 3:03 pm). Compared line by line with the app's
  Bank / Amex Q3 tabs (read in the browser via gviz CSV, books sheet open in Chrome as postmacontracting@): every row of
  hers matched an app row; app-only = the Oct 1 $890 priorQuarter line. Adopted her picks (note "From Andrea's finished
  Q3 workbook"): Suds Oct 26 / Nov 26 HST 5.85; Canadian Tire Oct 29 $70.03 split shop 39.99 + waiting 21.98; Nov 5
  $80.21 split tools 49.99 + shop 20.99; Amazon Nov 22 $24.31 no HST; valve stems / lug nuts → parts; gloves → shop
  supplies; Canadian Tire Oct 27 $225.40 HST 25.13 (kept vehicle per Caleb); Alex #5071 HST 5.85.
- Result: sales 101,273.48 vs her 101,319.72 (tip $46.21 + 3¢), collected 13,164.65 vs 13,164.62, paid 8,826.04 vs
  9,024.55 (her TDG deposit HST 218.01 minus her blank Dec 1 Shell 19.49), net 4,338.61 vs 4,140.07.
- Her slips (emailed): Dec 1 Shell blank; Dec 15 Prema ×2 positive totals (closing balance +1,039.68); Amex Dec 15
  Amazon −14.13 in two columns; TDG Nov 28 $871.73 tires 771.40 (should be 771.44).
- Column-only disagreements left as Caleb said (asked him): Ray-Mac Nov 2 $206.01 (hers shop supplies, app tools);
  Canadian Tire Oct 27 battery (hers shop supplies, app vehicle); Amazon Nov 2 −9.80, Nov 15 47.45, Nov 22 26.26,
  Nov 24 32.10 (hers office / general, app shop supplies). No effect on HST or profit.

## HST on invoice date; books ↔ reader sync; fixed assets (2026-12-16, late afternoon)

- **HST on sales = earlier of invoice date and payment** (Andrea, from the CRA site; ETA s.168(1)). `_hst.js`
  `unbankedAt(jobs, D)` = per sale: whole sale if dated ≤ D (else payments made by D) − payments in the bank by D
  (Stripe payout day; cash / e-transfer recorded by hand only once tied: `depositLine` / `etRef`; money received before
  `INVOICE_BASIS_FROM` = in a filed return). `hstReport(..., { jobs })` adds atEnd − atStart to sales and HST collected
  (`invoiceBasis`). `INVOICE_BASIS_FROM = '2026-10-01'`: Q3 subtracts nothing (Q1/Q2 were filed cash basis, so their
  late money is reported once, in Q3). ITCs stay cash basis (claiming later is allowed). Q3 as of Dec 16: 101
  $111,713.99, 103 $14,521.92 (cash $13,164.65 + $1,357.27), 106 $8,826.04, 109 $5,695.88. HST tab rows list the sales.
  Line numbers fixed: collected = 103, ITCs = 106. ASK_GUIDE no longer says unpaid invoices are left out.
- **Books → pctires.ca reader** (`functions/_site_sync.js`; Caleb: "anything on one should happen on the other"):
  manual payments → website D1 `payments` id `books:<id>`; with jobs (tabs rebuild) also matched e-transfers
  `books:et:<ref>` and deposits `books:dep:<line>`; price / cancel adjustments → website invoice amounts with a note
  segment `[books] Changed in AI Bookkeeper …`. Website `terminal.js` `fromBooks` (pctires fd41fd1) counts `books:`
  payments on the order and takes a `[books]` total as a price adjustment, saved to KV once. Books skip `books:` rows
  when reading website payments. Counter change after the books' change wins in the books (`counterChangedLater`).
  Runs: `/api/jobs/adjust` (payment / price / cancel, sync awaited, result in `site`), Ask box payments, every tabs
  rebuild; `GET /api/site-sync[?dry=1]`. Switch: `app_settings.site_sync = 'on'` (on since Dec 16). First run: 6
  payments (Noah #5005, Friesen #5019, Hailey #5025, Mike #5042, Sedlacek #5052, Postma #5058) and 5 prices (#5001
  cancelled $50, #5005, #5058, #5019, #5061) copied. Only website orders (invoices.kind 'order').
- **/go "They paid…"** asks the amount handed over: less = part payment; more = change given back / tip for whoever
  did the job (note on the sale, not the shop's money) / shop keeps it (Keep the Change note). Payment = what was owed.
- **Fixed assets** (migration 0028 `fixed_assets`, run; `_cca.js` `ccaForYear`): tire machine + balancer (BMO Apr 2
  Capital Automotive $2,499 + Amex Apr 16 2388546 Alberta $2,725 before HST), class 8, first year 'rii' (Reaccelerated
  Investment Incentive: 1.5 × 20% = 30%, no half-year rule; Bill C-15). T2 estimate (`/api/reports/t2`) leaves their
  lines out of expenses and adds line 8670 CCA $1,567.20 (FY 2026-27; $731.36 next year). The proposed "productivity
  mega deduction" (100%, acquired on/after Sep 15 2026) is not assumed. Line 8200 now = equipment not on the asset list.
- Caleb: hold off on locking filed quarters ("give us a few days of leeway").

## Dec 16 night – Dec 17 morning: sheet rebuild fixes, Louis #5073

- **Rebuilds one at a time** (Dec 16, 3:17 pm: eight rebuilds in one second hit Google's writes-per-minute limit and left
  the Q3 Stripe tab empty for 4 hours). Worker `stripeJob` takes a D1 lock (`app_settings.sync_lock`, stale after 3 min);
  a rebuild asked for meanwhile sets `sync_again` and runs on the 15-minute cron. `openSheets` api retries twice on quota.
  `writeTab` writes the rows first (padded to full width), then clears only below / right of them.
- GOTCHA (my bug, Dec 16 9:20 pm → Dec 17 8:40 am): a clear whose range STARTS at the grid's edge is refused ("exceeds
  grid limits"), which failed every rebuild overnight on tabs exactly as wide as their rows (AR & AP, Home Office).
  `openSheets` now reads gridProperties and `writeTab` clears only inside the grid. After changing writeTab, check
  `stripe_sync_runs` for a clean run before calling it done.
- **#5073 Louis "PCT-Louis"** (Andrea made it Dec 17 from the Oct 29 $785 deposit, total $945: 4 Firestone Transforce HT3
  LT235/85R16): the Oct 29 $160 deposit tied by hand (money_links); her mistyped $100 cash payment re-keyed
  `REPLACED:#5073`. Paid in full. Louis Magee's $60 e-transfer (Oct 31, needed claiming, never on a BMO statement) had been
  guessed onto it as a part payment: `matchEtransfers` pass 2 now takes hand-tied bank deposits off the balance first
  (`handDep`). Caleb (Dec 17): the $60 was a tip to him, not shop money; #5073 stays $945. It never reached the business
  BMO (statements + CSV to Dec 16), so `etransfers` row `ref:CAqpHfGX` is set `done = 0` (notice only: not money in, never
  matched to a sale). He asked for it to be wiped; the row was kept, not deleted (see "Cash tips", Dec 15).
- Louis's tires = TDG INV636483 (Oct 23, PO "louis", 4 Firestone Transforce HT3, $940.57, Amex Oct 23): tied to #5073, see "Tire cost on every sale" below.
- Gap: Andrea cannot change or remove a payment she typed (she asked to "edit" it). Offered to build.
- Caleb's goal (Dec 16): no accountant. Company T2 self-filed for FY ending Mar 31 2027 (balance sheet, GIFI, schedules,
  T4s to build), then the family trust's T3. Sale of Postma Heating is finished. Andrea was asked for last year's T2,
  statements, T3 and trust deed: they only have paper; MNP can send PDFs (contact not given yet).

## Tire cost on every sale (2026-12-17; Caleb: "Yes. The costs should be accurate")

- Before: only sales with a website order (`web_orders.tdg_total`) had a tire cost. Invoices made in the app (#5073),
  the old 3422xx invoices and card sales from before the order emails were loaded ("Unsorted", Apr-Sep) showed none,
  so the journal's profit was too high.
- `tdg_links.job_key` may now be ANY sale key (`#5073`, `#342282 (2026-11-23)`, `PCT-...`); `matchTdg(..., links, findJob)`
  step 0 resolves it. `tdg_links.parts` (JSON `[{key, amount incl. HST}]`) = one TDG invoice whose tires went to several
  sales (INV534099 -> #342300 + #342301). Archive invoices (before Sep 23) join the matching only when tied by hand.
  A sale with no web order takes its cost from the tied invoices (`tdgActual`). Migration 0029 (run).
  GOTCHA: a hand link REPLACES the order's own SO / amount match (by design: tires swapped). To ADD an accessory invoice
  to an order, tie the order's own invoices too (Kerr, Duquette, Edmondstone were done that way).
- `tdg_docs.po` and new `tdg_docs.items` filled for the 115 invoices / credits that no sale claimed, read from the PDFs
  in Drive (`mcp read_file_content` by file id; list in /home/claude/work/tdgcost/po.tsv). TDG's PO field = the PCT
  number for website orders, a name typed by Caleb for his own orders ("louis", "All Postma", "PHC", "Carmen").
  NOT automatic for new invoices: the Worker still saves no PO / items (PDF reading there is untested for this layout).
- 66 links made: 44 "Unsorted" card sales by PCT PO; #5073 Louis; #342282 Nov 23 Postma (INV693214); Kerr + nut kit;
  Duquette + a 7th tire INV668100 (PO PCT-YV0KOX, $343.29: asked Caleb what it was); Edmondstone + nut kit / hub rings;
  #342309, #342280, #342277, #342285, #342289, #342291, #342288, #342299, #342300/#342301, #342307, #342313, #342311.
  Postma Heating pricing seen in the numbers: TDG cost + 10% until summer, + 30% in November.
- Live check (Apr 1 - Dec 17): tire cost in the journal $54,203.93 -> $93,202.19; sales, HST, paid, owing unchanged
  to the cent. Oct-Dec: $52,499.29 -> $56,327.47. 134 tire sales now carry a cost (77 before).
- Still without a cost / to ask Caleb: TDG invoices with a name and no sale in the journal: INV715964 "All Postma"
  Nov 27 $978.85 (4 trailer tires + 2 Kumho HT51: no invoice to Postma Heating found = maybe never billed),
  INV533542 "Todd" Jul 21 $1,508.78, INV558359 "Mike" Aug 20 $720.08, INV595160 "Chance Huff" Sep 29 $611.87,
  INV510759 "Wayne" Jun 22 $554.83, INV634028 "Noah" Oct 22 $100.02. 11 website orders (PO = PCT number, Apr-Sep,
  $8,347 of tires) have no sale in the journal at all (paid by cash / e-transfer, order email never loaded):
  PCT-0CYOXQ, KJK7RE, EJJMFM, R2BNHR, I6206M, VOSJ4C, 6BB5IM, AS71TR, 8VNCVF, U3AWLL, 3FXJRP. Three more show only
  their $50 card deposit as the sale (PCT-KSY7GV, U93WES, AY9CKV). Fix = load the Apr-Sep order emails into
  `web_orders` (adds sales to filed quarters' journal and to AR until their payments are matched: ask first).
  #342276 / #342278 (Apr 21 Postma) and 4 of #342311's 20 tires: no TDG invoice found. ~25 invoices have no PO (stock).
- PCT-BN676Y (Apr 14) and PCT-T0KRSD (May 4) are the company's own purchases through its own website (work-vehicle
  tires on the business Amex): "sale" and cost cancel.

## Receipts tab (2026-12-17)

- Caleb: at quarter end, BMO and Amex purchases against the receipts on file, and the list of the missing ones.
  `functions/_receipts_report.js` (`receiptReport`, `receiptsTabValues`) -> tab `📎 Receipts Q...` on every rebuild,
  linked from Start here: counts per account at the top right, purchases with no receipt (biggest first), then the ones
  that have one (link or "✓ on file"). A purchase has a receipt when its Receipt column is filled. Left out: card
  payments, payroll, CRA, owner money, sales, bank fees, insurance, property tax. ❓ lines count as purchases.
- `_books_tabs.js` now passes the "I have the receipt" ticks (`marks`) to bankRows / amexRows, so the sheet's Bank and
  Amex tabs show "✓ on file" too (before, only the app did).
- Oct-Dec on Dec 17: BMO 27 purchases / 14 missing ($2,822.40); Amex 186 / 40 missing ($7,283.21).

## Bills scanned now, paid by e-transfer later (2026-12-18)

- Caleb scanned a Prema invoice on /go (receipt 31, Dec 16, $290.35, HST $33.40, account BMO); Prema is paid by
  e-transfer, often more than a week after the bill. Before: the scanner match looked only 2 days back / 7 days ahead, and
  the pending receipt line and the pending e-transfer line could both count the bill until the statement came.
- Now (`_bank.js`): `paidLaterTo` in `attachReceipts` = an "E-transfer to <vendor>" row whose name holds the first word of
  the receipt's vendor may take a scanned receipt up to 45 days older (same amount); `receiptLines` drops the pending
  receipt line once a done e-transfer OUT of that amount to that vendor exists (`withPendingBmo` passes `data.etransfers`).
  Emailed receipts already had 45 days. Tested on a synthetic Prema case (/tmp/t_prema.mjs), not yet seen live:
  check after the $290.35 e-transfer goes out.

## Direction (Caleb, 2026-12-17): "We aren't making QuickBooks. We are making a kickass spreadsheet."

- Said right after approving a "Fix…" link for typed payments. I first read it as "no more app screens, make the
  Google Sheet editable". WRONG. Caleb, same morning: "No no. That's not what I meant. I meant, we are allowed to edit
  and fix because we aren't accountants. We aren't building something that has to have journal edits and is locked in."
- What it means: a wrong number gets fixed directly, in place, by Andrea or Caleb. No adjusting-entry ceremony, no
  reversing entries, no locked periods, no "you can't change that". Fix… buttons like the payment one are exactly right.
  Do NOT build two-way editing of the Google Sheet on the strength of this (he never asked for it).
- Unchanged by this: the sales journal never drops a number (his own rule), and nothing she saves is lost.
  Locking filed quarters stays off.
- **Fix… on a typed payment** (shipped just before, 31fbd14): Reports sales journal, beside any payment typed in the app
  (`payments[].mid`): amount / method / day, or "Take it off this sale". `POST /api/jobs/payment { id, amount?, date?,
  method? } | { id, remove }`; a removal re-keys `REPLACED:<sale>`, a change keeps the old values in the note; then
  `mirrorPayments` and a tabs rebuild. Checked live: refusals, a no-change save, the form opening on #5052. A real
  change has not been run live (there was nothing to change).

## 2026 payroll as the books have it (pulled 2026-12-18, for T4s and Caleb's pay question)

- Source: business BMO lines Mar 1 – Dec 16 (Jan–Feb 2026 statements are NOT loaded), the 💼 Payroll tab, household
  accounts to Nov 23. Nothing was changed in the books for this.
- Andrea: $12,000 gross (400 h at $30: Oct 4 300 h, Nov 16 50 h, Dec 3 50 h), CPP withheld $575.18, no income tax, no EI,
  net $11,424.82. Remittance owing $1,150.36 (both halves), due Jan 15 2027.
- Kids, paid as round lump sums and NOT in the 💼 Payroll tab: Akiya $5,000 (May 29 + Jul 6), Avienda $5,000 (May 29 +
  Jun 8), Ada $3,000 (May 29), Eve $3,000 (May 29) = $16,000. Caleb (Dec 18): nothing was withheld, so gross = what they
  were paid. All four are under 18 (only Jonah is 18; no pay to Jonah found). Under 18 = no CPP (CRA); the reason is age,
  not being family. Each still needs a T4 (over $500), box 14 only. Kids keep timesheets, minimum wage (Caleb, Dec 16).
- Caleb: no pay from the company found in 2026, and he says he has no other 2026 income.
- CRA lines on the business BMO: payroll deductions Jul 14 $1,059.92 (the only payroll remittance seen; what it covered
  is NOT known: the kids had nothing withheld and Andrea's pay starts in October. Ask before building the T4 summary,
  which must tie to remittances), HST May 4 $2,355.09 and Oct 19 $2,426.59, corp tax refund Jul 13 +$387.15.
- Andrea's 400 h is under 8 h a week (dividends to an adult through the trust need an average of 20 h a week in the
  business; wages don't).
- What Caleb was shown (my arithmetic from looked-up 2026 rates, not advice): a $26,000 salary / bonus to him paid by
  Dec 31 keeps family net income about $560 under the child benefit's $38,237 line (above it the benefit drops 23¢ per
  dollar with four or more children under 18); CPP $1,338.75 each side; personal tax ≈ $300 federal + $300 Ontario Health
  Premium (spouse amount for Andrea's unused room; Ontario Tax Reduction for the children brings Ontario tax to $0);
  company saves about $3,100. He has NOT said to do it. If he does: a pay run in 💼 Payroll, paid from BMO by Dec 31,
  remitted with Andrea's by Jan 15.
- Still to build for self-filed T4s: kids' rows in the payroll ledger (dates, gross, hours from their timesheets).
- CORRECTED the same day (the $26,000 figure above is too high). Caleb: Andrea also worked at the hospital in 2026.
  Household Libro account: 10 "CHATHAM-KENT" payroll deposits Feb 12 – Dec 3, net $3,590.21 (gross not known: her pay
  stub's year-to-date has it). The "CANADA" deposits there are benefits, all income-tested on Caleb's + Andrea's net
  income of the year before: $3,601.24 a month (= the maximum Canada Child Benefit + Ontario Child Benefit for five
  children 6–17), $252 a month Ontario Trillium, $573.50 a quarter groceries benefit (was the GST credit).
  I had missed the Ontario Child Benefit line ($26,865 family net income for Jul 2026 – Jun 2027, then 8¢ per dollar).
  Reworked for Caleb (my arithmetic, Andrea taken as about $16,400): salary to him up to about $10,500 = no tax and no
  benefit lost; up to about $19,000 = still no income tax or health premium (CPP about $920 each side), but 8¢ per
  dollar of Ontario Child Benefit above the first line; from about $22,000 the Canada Child Benefit drops 23¢ per
  dollar as well. A dividend counts at 115% for these benefits. He has not said what he will pay.
- Jonah is 19 at the end of 2026 (Caleb, Dec 18), so he is NOT one of the five children in the benefit deposits and
  does not count for the 2026 Ontario Tax Reduction; the five are all younger. Any pay to Jonah carries CPP.
- Andrea's hospital pay stub (photo from Caleb, Dec 18; pay date Nov 19): year-to-date gross $4,443.10, income tax $78.50,
  CPP $192.26, hospital pension $270.07, EI $72.44, union dues $970.83, net $2,859.00 (= the nine Libro deposits to
  Nov 19, to the cent). Pension and union dues come off before net income, so the hospital adds only about $3,170 to
  her net income at that date. Still to come in 2026: the Dec 3 pay (net $731.21, gross not seen) and the Dec 17 and
  Dec 31 paydays. Her 2026 net income lands near $16,000 – $16,500, so the $10,500 / $19,000 figures above hold.
- Andrea asked (Dec 18) what household income keeps the child benefit, CPP and Healthy Smiles at the maximum. The
  lines, on family net income (ontario.ca / CRA, rules in force from Jul 2026; next July's will be a little higher):
  Ontario Child Benefit full to $26,865; Healthy Smiles Ontario for five children $37,865 (all or nothing: $29,065
  for one child + $2,200 each); Canada Child Benefit full to $38,237. CPP has no income line and goes the other way
  (built from pay; a full year needs $74,600 of pay). Fallback for teeth above the line: the federal dental plan
  (family income under $90,000, no co-pay under $70,000, only without other dental insurance).
- Dec 18, 2:08 pm: the $10,000 salary to Caleb for 2026 is agreed ("a no-brainer ... just do that"). NOT yet paid and
  NOT yet in 💼 Payroll: enter the pay run on the day the money leaves BMO (must be by Dec 31). As one annual pay:
  gross $10,000, CPP $386.75, income tax $0, no EI (same as Andrea's pay), net $9,613.25; remittance $773.50 on top of
  Andrea's $1,150.36 = $1,923.86 due Jan 15 2027. Whether to go above $10,000 is still open (they were told: a new
  free amount opens Jan 1, so go over only if they need more than about $10,000 a year at home; never past ~$21,900).
- 2:31 pm: Caleb confirmed the $10,000 ("the other little bit" to be decided in a few days). Andrea was emailed the
  plan from calebpostma@ (pay $10,000, hold back CPP $386.75, move $9,613.25 by Dec 31, CRA $1,923.86 by Jan 15) and
  told Claude will enter the pay run once the transfer date is known.
  HOW TO ENTER IT (`functions/_payroll.js` `calculatePayRun`): the engine prorates the CPP exemption per pay period
  ($3,500 ÷ pays per year × periods covered) and annualises the tax the same way, so the run MUST carry
  periodStart 2026-01-01 and periodEnd 2026-12-31 (12 monthly periods → exemption $3,500 → CPP $386.75, tax $0).
  As one monthly pay it would take CPP $577.65 and a large income tax. Payroll is not in D1 (no payroll tables):
  it lives in the books sheet through `functions/api/payroll/*` (employees, calculate, run, remit, t4).
  Not checked yet: whether Caleb is in the employee roster (a run needs his date of birth for the CPP age test).
- 2:35 pm: the roster is `profiles.employees` (JSON, user 3; mirrored to the ⚙️ Config tab), written through
  `POST /api/payroll/employees`. It held only Andrea (plus two inactive duplicates of her). Added through the live app:
  **Caleb Postma** (relationship other, EI exempt, monthly, TD1 codes 1) and **Jonah Postma** (child, monthly; over 18 so
  CPP applies). No SINs entered (never type them; Caleb or Andrea add them before T4s).
  Preview of Caleb's run on the live engine (`POST /api/payroll/calculate` with employeeId, periodStart 2026-01-01,
  periodEnd 2026-12-31, `adjustment: 10000`; nothing saved): gross 10,000, CPP 386.75, tax 0, net 9,613.25,
  remittance 773.50, 12 periods, exemption 3,500. The response has a `needsBonusConfirm` flag: read run.js before the
  real run. Gross on these routes = work-log hours × rate + `adjustment`, so a salary with no hours goes in as adjustment.
- Caleb (Dec 18): every one of the kids should be on the roster even if not paid. The six are Jonah, Ezra, Avienda,
  Akiya, Ada and Eve (Ezra was the name missing from the bank lines; he has not been paid). Added 2:37 pm: **Ezra
  Postma** and **Avienda Postma** (child, monthly, EI exempt; Avienda's birth year was worked out from "13 months
  younger than Ezra" and told to Caleb to confirm). Still to add: Akiya, Ada, Eve (dates of birth asked for).
- 2:40 pm: Caleb sent photos of the kids' passports for the birth dates (only the dates were used; passport numbers
  are never typed, stored or repeated). Avienda's date confirmed. Added **Akiya**, **Eve** and **Ada Postma**. Roster
  is complete: Andrea, Caleb, Jonah, Ezra, Avienda, Akiya, Eve, Ada. No SINs.
- Ages when the May 29 2026 lump sums were paid: Avienda 15, Akiya 13, Eve 8, Ada 7 ($5,000 / $5,000 / $3,000 /
  $3,000). Flagged to Caleb the same day: CRA allows a child's wage only for real, necessary work at what a stranger
  of that age would be paid; ontario.ca lists automotive service garages among workplaces with a minimum working age
  (15 per the other sources read; 14 for offices and stores). Whether a family business at home is treated
  differently was NOT confirmed. The $6,000 to Eve and Ada is the part a reviewer would question first; the
  timesheets (hours, dates, what was done) are what back it up. Nothing changed in the books for this; his call.
- Caleb's answer (2:41 pm): the kids do not work on vehicles. They are in the PC Tires videos and help make them,
  clean the shop and showroom after customers leave, put out the snacks, empty the garbage. They have timesheets.
  Saved as `book_facts` id 5 so the Ask box can answer Andrea. Looked up the same day (ontario.ca): the 14 / 15
  minimum ages do not apply to performers in the entertainment and advertising industry (video work); offices and
  stores are 14 and the page shows no family-business exemption (not confirmed either way in the regulation), so the
  cleaning by the two youngest is the weaker part. Student minimum wage (under 18, 28 h a week or less): $16.60 to
  Sep 30 2026, $16.90 from Oct 1 → $3,000 ≈ 181 h, $5,000 ≈ 301 h at the May rate. Asked Caleb for photos of the
  timesheets so the kids' pay can be entered in 💼 Payroll with hours and checked against what was paid.
- Caleb's decision (2:44 pm): "I don't care if they do match. The CRA can come fight me about it. So let's just leave
  it where it is." The kids' 2026 pay stays as wages at the amounts paid; no hours check, no reclassifying. Do not
  raise it again. T4s = amounts paid, box 14. Still open: the four payments are not rows in 💼 Payroll yet (asked
  whether to enter them as paid, from the bank lines).
- 2:50 pm (Caleb: "Yes"): the kids' six payments are in 💼 Payroll rows 15–20, entered through `/api/payroll/run`
  from the BMO lines: Ada $3,000 and Eve $3,000 (May 29), Akiya $2,000 (May 29) + $3,000 (Jul 6), Avienda $2,000
  (May 29) + $3,000 (Jun 8). No CPP (under 18), no EI, no tax, net = gross. `/api/payroll/t4?year=2026` now gives
  5 slips, box 14 total $28,000 (Andrea $12,000, box 16 $575.18).
  - run.js takes `workNote` (d3de897): pay for hours kept on paper timesheets, with no Work Log entries, is saved
    with that text as the Work Description instead of "Bonus / extra pay — no hours". No screen for it yet.
  - The four kids have `td1IncomeBelowClaim: true` (TD1 box "income for the year below the claim amount" → no tax
    held back). True only while each one's 2026 pay stays under the basic amount ($16,452 federal). Without it a
    $3,000 lump sum is taxed as if it were a month's pay.
  - Each run also wrote a 📒 Transactions row (−net, Wages, ref PAY-…), as Andrea's runs do. The Bank tab already
    had these lines as wages (her picks), so the statements side did not change.
  - One run failed on a Google read (six in a row) before writing anything; retried after 20 s, wrote once.
- Caleb (2:45 pm): he may raise the pay of the older two girls (Avienda, Akiya) for the cleaning / organizing they
  have done. Not decided, no amount yet. Paid by Dec 31 = 2026 income on the T4.

## Kids' hours page (2026-12-18; Caleb: "I actually need to make a system that is a little easier to use")

- The kids have Chromebooks, no phones (and won't while they live at home). Asked Caleb three things: a simple page
  (not email), hours count only after a parent's OK, the 2026 timesheets are on paper.
- **aibookkeeper.ca/hours?k=<private key>** (`hours.html` at the repo root; `functions/_hours.js`,
  `functions/api/hours/index.js`, no sign-in: the key in the link says whose books). A kid taps their name (remembered
  on that Chromebook; "I am someone else" switches), the day (today, yesterday, or up to 14 days back), how long
  (15 min steps, 8 h an entry, 10 h a day), what they did (shop, showroom, garbage, snacks, organizing, video, or
  their own words) and Save. Their own list shows Waiting / Checked ✓ / Not counted (with the reason); a waiting entry
  can be taken back. The page can only add hours for roster people with relationship `child`.
- Table `kid_hours` (migration 0030, run): pending | approved | refused | removed; nothing is deleted.
  The key is `app_settings.hours_link:<userId>` (made on first use; `POST /api/hours/review {newLink:true}` replaces it
  and the old link stops working). NEVER print the link or the key in chat or notes: Caleb copies it from the app.
- **The OK** (`functions/api/hours/review.js`, signed in): Payroll → Work Log has a card "Hours the kids wrote down"
  (per kid: entries, total, $ an hour, "✓ OK these hours", "Not right…") with the link and a Copy button; the phone app
  (/go) has a "Kids' hours" button with the count. An OK writes one 📝 Work Log row per entry (business PCTires, audit
  `entered:<when the kid saved it>|by:hours-page|approved:<when>|by:<user>`), so pay runs pick the hours up as usual.
  A rate typed on the card becomes that kid's `defaultRate`. Rates are all 0 today, so the first OK asks for one
  (student minimum wage is $16.90, general $17.95: Caleb picks).
- Checked live: the page loads and lists the six kids; refusals (bad link, future day, no task, over 8 h, not a kid,
  approving nothing); one add → shown as waiting → approve refused for want of a rate → taken back (my test row was
  then deleted from D1). NOT run live: a real OK (it writes to the Work Log) and "Not right…".
- Not done: the paper timesheets for 2026 (Caleb sends photos; they go into the Work Log dated as worked; those dates
  sit inside pay periods already run, so log-work will ask `allowPaidPeriod`); a line in Monday's email when hours are
  waiting; a hint on the kids' page when school/family web filters block it (aibookkeeper.ca must be allowed).

## Dec 18, 2:50 pm: Sara Carrington's 10 cents, Ethan Grimmer's tip

- Caleb's screenshot of /go "Money with no invoice": Sara Carrington $491.00 e-transfer (Dec 17) with her two orders
  #5063 (Dec 12) and #5076 (Dec 17), both $491.10 and both "paid". The website records "E-transfer (received)" for the
  full invoice when the order is placed; she sent $491.10 for the first and $491.00 for the second. The exact-amount
  rule tied the first and left the second e-transfer with no home, while #5076 showed paid by money that never came.
- `matchEtransfers` rule 0b (`_etransfer.js`): a website- or app-recorded e-transfer payment, same name, within 5 days,
  where up to $1 LESS came → that payment, at what really came (`p.shortBy`). `finishJob` (`_jobs.js`): when the
  balance left is exactly that shortfall (≤ $1, no price change by hand) the sale becomes what was paid (`roundedDown`,
  HST scaled), nothing owing, status says "$0.10 less than the invoice came: rounded down by the customer". Caleb:
  he is not chasing a dime. Over $1 short stays on the list for a person to decide.
- **"It was a tip"** on an e-transfer in the list (Reports and /go): `POST /api/money/link {source, none:true,
  reason:'tip'}` → `money_links` reason `tip` → e-transfer row kind `tip` (never matched to a sale) → Bank row
  "Tip from … : not the shop's money" under Andrea Loan, no HST, off the sales. The money stays on record (see "Cash
  tips", Dec 15). Ethan G P Grimmer $20 "thank you for trying!" (Dec 18) saved that way on Caleb's word.
- Live after the push: the no-invoice list is empty; #5076 = $491.00 paid, HST $56.49; #5063 unchanged. bench2: no slower.
- Caleb (2:58 pm): "Minimum wage is the way to do it. Less arguing then." All six kids' `defaultRate` set to $17.95
  (Ontario general minimum wage since Oct 1 2026), one rate for everyone, so the OK no longer asks for a rate.
  Told him the student rate ($16.90, under 18) exists if he would rather use it. When the rate changes on Oct 1 each
  year, update the six records.
- Andrea asked (3:16 pm, through Caleb) whether the $10,000 is income or a dividend, and whether income means an
  hourly wage. Answer given: salary, a set amount for the year, no hours (CRA's general policy is not to challenge pay
  to an active shareholder-manager); not a dividend (counts at 115% for the benefit lines, so about $720 over the
  $26,865 line, and the company gets no deduction). Offered to email it to her.
- CORRECTION from Caleb (3:16 pm): **"This business isn't in the trust."** Postma Contracting Inc (which PC Tires
  operates under) is NOT held by the family trust. Earlier notes here that talk about dividends "through the trust"
  for this company are wrong; the trust is a separate matter (its T3 is still on the self-filing list). Who holds the
  PCI shares was not asked.
- Caleb (3:17 pm), the structure in his words: "The trust owns the shares of the company that owns Postma heating and
  cooling. Postma contracting has nothing to do with that." So: family trust → a holding company → Postma Heating and
  Cooling. Postma Contracting Inc (and PC Tires under it) is separate from all of it. Nothing about PCI's payroll,
  dividends or T2 involves the trust. The trust's T3 belongs to the other side.

## Expenses page and customer file (2026-12-18, late afternoon; Caleb: "continually make it better and better")

- Caleb asked what would make the two sites run smoother as their own ServiceTitan + QuickBooks, then which parts could
  be built without him. Built and live the same hour: the Expenses page and the customer file. NOT done, his call:
  the Workers Paid plan ($5 USD a month; the Free plan's 10 ms CPU limit is what took the app down on Dec 15).
- **💸 Expenses** (app tab `panel-expenses`, `xpInit/xpLoad/xpDraw/xpLines/xpHave/xpCsv/xpPrint`; `GET /api/reports/expenses?from&to`;
  `functions/_expenses.js` `expensesReport`). Andrea's Ask box question Dec 16: "Where do i look at all the expenses?".
  Every purchase in a period under the accountant's headings (`HEADING_ORDER`), her own columns under each, click a
  heading for its lines, search (name, amount, invoice), receipt on each line (Drive link / ✓ on file / "none yet" +
  "I have it" → `/api/statements/receipt`), CSV, print. Built from `payablesRows` (which now carries `lineId`, `receipt`,
  `account`, `cat`) + one "Stripe card fees" line per payout (Bank tab column 12; payables never had these).
  - Ties, checked live Dec 18 for Oct 1 – Dec 18: before HST $88,748.50 = the HST report's `expensesBefore` $87,698.85 +
    Stripe fees $1,049.65. HST $9,341.04 = HST report line 106 $8,859.44 + $481.60 on 5 TDG invoices not on a card
    statement yet (`hstCheck`; the page says so in the HST box, so the two numbers are never a mystery).
  - Fixed on the way: a `priorQuarter` line (money in, already reported) was listed by `payablesRows` as a negative
    purchase (Oct 1 −$890) → skipped. Pending lines said "scanned receipt" when they came from an e-transfer email.
    `VENDOR_RULES` has Prema → `shopSupply`, so a scanned Prema bill needs no pick (receipt 31, $290.35, sorted itself).
- **Menu tabs wrap** on a computer (`@media (min-width:760px){.tabs{flex-wrap:wrap}}`). Before this the bar scrolled
  sideways with the scrollbar hidden, so Reports and Household were off the right edge of a normal laptop screen.
- **👤 Customers** (app tab `panel-customers`, `cuInit/cuLoad/cuDraw/cuHistory/cuBooked`; phone app button `goCustomers` /
  `goCuDraw`; `GET /api/customers`; `functions/_customers.js` `customersFrom`). A view over the sale records, never
  stored. Sales are one customer when they share an email, a phone or the same name (union-find); an email / phone
  under 3+ different names, and the shop's own addresses, never join people. "Walk-in — …" and "(order email not
  loaded)" are labels, not customers (counted as "no customer name"). Per customer: tire sizes (`tireSizes` parses the
  item text), sales, spent, owing, first / last visit, history with notes; top of the page: installs booked from today
  on (`installBooking` reads `web_orders.install`). `loadBooksData` now also selects `email` from the website invoices.
  History window: two years back, never before Apr 1 2026 (`BOOKS_FROM`).
  - Live Dec 18: 110 customers, 7 came back more than once, 45 with an email or phone, owing $5,009.95 (= the AR list),
    spent + no-name sales = the sales journal total to the cent ($282,729.24, Apr 1 – Dec 18). 83 sales ($43,462) have
    no customer name: walk-ins and the Apr–Sep card sales whose order emails were never loaded.
  - What I told Caleb that was too rosy: "every sale already carries a name, phone, vehicle and tire size". Only 20 of
    85 `web_orders` rows have phone / email (the Sept 23 – Dec 4 backfill had none) and ONE has a vehicle. The website
    order form is where vehicle and phone have to be asked for (pctires repo).
  - No reminders, review requests or any message to a customer: Caleb has to say yes first. Offered, not built.
- Still open from the list given to Caleb: year-end pieces (need MNP's PDFs, SINs, the Jul 14 remittance answer);
  TDG PO / items read automatically when the invoice email arrives.

## TDG invoices read themselves (2026-12-18, evening)

- Until now a person (Claude, Dec 17) read each TDG PDF for its PO and tires so a sale could carry its cost.
  `functions/_tdg_pdf.js`: `parseTdgPdfLines(lines)` (lines from `pdfTextLines`, the TDG-statement reader) →
  PO, SO / RMA, date, units, item rows (qty, code, description, net, ext), subtotal, HST, total; `itemsText` leaves out
  the tire-fee lines (code SOTS1). Header rule: after "Total Units" come [PO] [due date] rep units, so the rep and
  the units come off the end and what is left (not a date) is the PO: "louis 2266266352", "All Postma", "PCT-…", or blank.
- Saved only when the PDF's own number and total equal the email's (`tdgPdfMatches`); `saveTdgPdfFields` never
  overwrites a PO / items already there. `tdg_docs.pdf_read` (migration 0031, run): NULL = not read yet, 'ok',
  'hand' (the 115 filled in by hand on Dec 17), or 'no: <why>' (read once, never retried).
- Worker: the live TDG email path calls `readTdgPdf` on the attached PDF right after filing it (intake detail says
  "PO and tires read"). Catch-up for PDFs already in Drive: `fillTdgPdfFields` (Drive `files/<id>?alt=media`), two per
  run on the 15-minute cron, or `GET /tdg-pdf-fill` (three per call, counts only). 93 were waiting on Dec 18.
  The Dec 11 note "TDG PDFs … Not yet seen live" is settled: every invoice since Dec 12 has its `drive_url`.
- `matchTdg` last step before credits: an invoice nothing else claimed whose PO holds a PCT number of an order in the
  books is put on that order (`d.byPo`): tires changed at TDG, or a second invoice (nut kit, extra tire). It only
  adds; it never takes an invoice from the SO / amount match. Checked on the Dec 15 copy with the live POs and links:
  no sale's TDG invoices or profit changed. A name PO ("louis") still needs a hand link (`tdg_links`).
- Tested on 7 real PDFs (invoices from July to December, a credit memo, two-tire-line and accessory invoices):
  all read, item lines add up to the subtotal on every one. Scripts: /tmp/tdgpdf/t.mjs, f.mjs (stand-in D1).
- Live the same evening: catch-up run through `/tdg-pdf-fill` until none were left: 92 PDFs read 'ok' (81 with a PCT
  PO, 7 with no PO = stock), every doc now has its items. INV730684's Drive link answers 404 to the app (the file was
  put there through the Drive connector, not by the app), so its PO / items were set by hand from the local copy.
  No existing sale's TDG invoices changed: the only invoices the PO rule could have added (INV612518 and the three
  Duquette ones) were already tied by hand. A description can end "(final sale)": TDG's "cannot be returned" line.
- Next time a TDG invoice email arrives, check `intake_events` for "PO and tires read" (the live path has only been
  run through the catch-up so far, which shares `readTdgPdf`).

## Vehicles from the bay's VIN photos (2026-12-19, 1 am; Caleb: "when the tires go on and I take a pic of the VIN … that would be a slick way to put those pieces together")

- Caleb photographs the VIN of every car in the bay (pctires.ca/tech). He does NOT want customers typing their
  vehicle on the order form yet. The tech page already kept a permanent log in KV (`vinlog:<day>:<VIN>`: year, make,
  model, trim, the size the vehicle takes; since Aug 11). pctires 6ea0116: every scan is also written to the website's
  D1 (`pctires-invoices`, table `vin_scans`, key day + VIN), which the books already read as `WEBSITE_DB`. One-time copy
  of the old log: `POST /tech-sync {action:'vinLogToDb'}` (no sign-in, answers with a count, does nothing after the
  first full copy). Run Dec 19: 234 scans, 197 vehicles, 95 days.
- `functions/_vehicles.js` (`loadVinScans`, `loadVehicleLinks`, `matchVehicles`) → `customersFrom(jobs, today, veh)`:
  each visit in a customer's history carries `cars` (stated) and `maybe` (asked); the customer carries `cars`
  (VIN, label, last seen). Only `/api/customers` loads the scans, so no other endpoint got slower.
  Order of trust: (1) tapped in the bay (`vin_scans.invoice_seq` / `pick`); (2) said on the card (`vehicle_links`,
  migration 0032, run; `POST /api/customers/vehicle` yes / no / none / undo); (3) the only scan that day of the size
  sold ('size'); (4) one car and one sale left that day ('only'; unsure when the sizes differ). A vehicle surely a
  customer's settles their other visits ('known'). Questions show only as a short same-day list (≤ 3).
- **Automatic matching alone was not good enough** on the real data: 24 scans placed, 17 by size. Of 44 past booked
  installs only 11 matched on day + size. Why: the size a VIN decodes to is the size the vehicle came with
  (`size_source` 'oe' on 227 of 228), often not what was sold; and customers come on other days than they booked.
  So, at Caleb's suggestion ("bring up the tires that are still in the AR and match that way"):
- **"Whose car is this?" on the tech page** (pctires 49aaf19; `tech.html` `loadWhoseCar` / `renderWhoseCar` /
  `whosePick`; `tech-sync` actions `scanOrders`, `scanPick`, tech token needed). After a scan, under the torque
  specs (nothing above it moved): the website's own invoices of kind `order` from the last 45 days that no other
  vehicle is on, plus today's counter invoices, the order whose size matches first (yellow border), five shown,
  "Show N more…", and "Walk-in / not on the list". One tap → `vin_scans.invoice_seq` + `pick` ('order' | 'walkin').
  Shown as "✓ name · #NNNN  change" after. Not shown for a manual entry (no real VIN). Orders with no vehicle, not
  only ones still owing: many are paid in full online before the tires go on.
  A 'walkin' tap keeps that scan off website orders in the books; it can still land on that day's counter invoice.
- Tested: tech-sync against an in-memory SQLite (/tmp/xp/ts2.mjs), the strip in a headless phone (/tmp/xp/shott.py),
  the matcher on made-up sales (/tmp/xp/v.mjs). Live: the copy, `/api/customers` with 234 scans (about 1.2 s).
  NOT run live: `scanOrders` / `scanPick` (they need the tech password, which is Caleb's to type). His next scan
  is the first real one: check `vin_scans` for a row with `invoice_seq`.
- Not done: a tapped order that was later merged into another in the books (the tap stays on the moved number);
  showing the vehicle on the reader page or the invoice; a list of scans with no sale.
- The old memory note "doesn't want anything else messed with on /tech" still holds: this added one section and
  moved nothing.

## Guide for Dan (Fit and Trim), 2026-12-19

- Caleb's buddy Dan sells and installs cabinets and countertops; his wife does the books. Caleb wants them to build
  their own version, with their own Claude, and does NOT want to be their support line. Written and emailed from
  calebpostma@ to Dan (address given by Caleb): "Fit and Trim books build - start here" (.md for her Claude, PDF to
  read). It has Claude ask the setup questions, builds the books first, and treats the website as the owner's page
  (he types a price, the customer gets the quote by email with e-transfer details, deposits tracked). The quote tool
  Caleb already built for Dan is his to keep and is named in the guide. No figures or names from these books are in it.

## Who owns Postma Contracting: corrected again (2026-12-19, evening)

- Caleb found the accountant's set-up email (screenshot): the share capital the company was to start with is
  Caleb $77 for 76 common shares and 1 special share, and the "Caleb Family trust" $24 for 24 common shares. The
  business number in that email is the one on the PC Tires / Postma Contracting invoices, so it IS this company.
  His words: "Turns out I might be wrong. Postma contracting might be owned a bit by the trust."
- So the Dec 18 notes above saying the trust has "nothing to do with" Postma Contracting are NOT safe to rely on.
  Treat it as: the family trust probably holds 24 of the 100 common shares. The email is the plan at set-up ("to
  deposit"); what was actually issued is in the minute book / share register and on Schedule 50 of last year's T2
  (CRA: every shareholder with 10% or more of the common or preferred shares is listed there). Not seen yet.
- What it does not change: the $10,000 salary to Caleb for 2026 (salary has nothing to do with who holds shares).
- What it does change: (1) a dividend on the common shares would send about a quarter to the trust, and dividends
  reaching family through a trust fall under the split-income rules (salary does not), so "pay a dividend instead"
  is not a simple option; (2) the self-filed T2 needs Schedule 50 with the trust on it, and the question of whether
  this company is associated with the other companies the trust is behind needs last year's T2 to answer;
  (3) the trust's T3 may have to show these shares. All three wait on MNP's PDFs of last year's T2 and the minute book.
- Caleb, same evening, asked whether this company is tied to other companies: "Yes. My brother and his companies and
  my dad and his trust and companies etc etc". So assume Postma Contracting may be ASSOCIATED with a family group
  for tax (ITA s.256: control, 25% cross-holdings between related people, and shares held by a trust counted as
  owned by its beneficiaries). If it is, the group shares one small-business limit, split by an agreement every
  company files (T2 Schedule 23; related and associated companies are listed on Schedule 9). A self-filed T2 must
  carry the same allocation the rest of the family's returns do. Do NOT work association out from scratch: last
  year's T2 (Schedules 9, 23, 50) shows what was filed. Told Caleb this is the one piece to keep a professional on.
- Caleb (Dec 19, 6:45 pm): "Adom is an accountant. That's his problem. If I mess it up he has to fix it." Adom = the
  accountant he expects to sort out the family-group question (not confirmed which returns Adom prepares). Agreed:
  the split of the small-business limit is Adom's to set. Before the first self-filed T2, ask Adom for the list of
  associated companies and this company's percentage; do not guess it and do not raise the worry again.
- CORRECTION, 6:46 pm (Caleb): Adom does NOT do year-end returns. He is a tax accountant for trusts, long-term
  planning and company sales, and is involved with the trust and its overall plan. So: Adom is the person who knows
  the structure (which companies are tied together and how the small-business limit is meant to be shared); the
  return itself is still Caleb and Andrea's to prepare. Who prepares the other family companies' returns is not known.

## "Is this the e-transfer? Send the receipt." (2026-12-19, evening)

- Caleb asked whether Darren Hogan got a receipt for his e-transfer. He had not: #5067 PCT-Y90CT8 ($2,096.15) was
  paid by an e-transfer from DIANA HOGAN (memo "Tires", 12:24 pm) that the books matched on their own (name + amount).
  The website only emails a receipt when a payment is recorded on its reader page, and an order the books already
  show paid can't be recorded there. Offered automatic receipts; Caleb: "I would rather an email show up or
  something pops up in the /go site to say, is this the e transfer? Send an invoice". Nothing goes to a customer
  on a name-and-amount guess: a person taps first.
- `functions/_receipt_asks.js`, table `receipt_asks` (migration 0033, run), `GET/POST /api/money/receipt`.
  Every tabs rebuild (`_books_tabs.js`, after the site sync) turns each e-transfer the matcher ATTACHED to a website
  order (payment source 'etransfer' = the same set mirrored to the website as `books:et:<ref>`) into a question,
  for e-transfers dated on or after `RECEIPT_ASKS_FROM` (2026-12-19) and within 21 days. Shown as a yellow card at
  the top of /go and of Reports (`rcAskLoad / rcAskCard / rcAskAnswer / rcAskNo`), and the Worker emails the books
  inbox once per question (`receiptAskEmail`, after the rebuild; never to a customer).
  - **Yes, email the receipt** → the books write `receipt_requests` in the website's D1 (only the books can write
    there, so the row is the permission) and POST `pctires.ca/terminal { action: 'books_receipt', id }` (no sign-in;
    pctires `actBooksReceipt`): the order's normal receipt, to the address on the order (or one typed in the card,
    which is saved onto the order), copy to the shop inbox, once per payment. A note is saved on the sale.
  - **Yes, no receipt** → closed, nothing sent.
  - **Not this one** (asks once more) → status 'no'; `loadBooksData` → `receiptNos` → `matchEtransfers` never puts
    that e-transfer on that sale again (`notThis`), a hand tie to it is removed, and the money shows under "Money
    with no invoice" to be put on the right one. The website payment comes off at the next rebuild.
  - A match that disappears closes its question ('gone'); it reopens if the match returns.
- E-transfer emails now queue a rebuild (`sync_again`) so it runs at the next 15-minute check. Before this the
  rebuild ran every 4 hours, so the reader could show an e-transfer-paid order as owing for hours (Hogan: money
  12:24 pm, reader updated 3:16 pm). I had told Caleb "about 15 minutes" before checking; that was wrong then.
- The customer's receipt no longer says "(recorded in the books)" beside a payment (pctires `orderReceipt`).
- Tested on stand-in databases end to end (`/home/claude/work/receipt/t.mjs`: ask → send → website → fake Resend,
  refusals, typed email, "not this one", gone / back) and in a headless phone (`shot.py`). NOT sent live by me:
  the first real receipt is Caleb's or Andrea's tap (Darren Hogan #5067).
- Not built: the same question for cash / cheques typed in the phone app, and for app invoices (no website receipt).
- Dec 19, 7:45 pm: Amex app balance $25,062.26 ($0 due) typed into the app by Caleb / Andrea (card_balances), then
  the screenshot sent here. AP went $26,747.78 → $25,062.26: the app's own estimate (Dec 15 CSV balance $22,561.54 +
  five TDG invoices since, $4,186.24) was $1,685.52 above the card. Not explained yet (a credit on the card, or a
  TDG invoice not charged yet); the next Amex CSV settles it. Pending on Andrea's card: The Links of Kent $95.53 (Dec 18).
- The live TDG email path reads the PDF: INV752477 / INV752482 (Dec 18) arrived with PO and tires filled in.
- Dec 19, 7:47 pm, second Amex app screenshot: two TDG credits dated Dec 14 that posted after Andrea's Dec 16 CSV
  download, so the books do not have them yet: **−$1,007.42 = the McElroy duplicate deposit CD96410 refunded**
  (no more chasing Simone McCalla) and **−$717.64 = credit memo CM5156447101** (Bezaire's 18" return, INV730683).
  Together $1,725.06 of the $1,685.52 gap above; the other $39.54 is a charge since Dec 15 not seen yet. Every other
  Dec 14 line on the screen is already in the books. Not typed in by hand: the next Amex CSV brings both lines.
  Chris Bond's deposit CD83735 $887.55 (Oct 28) has NOT been seen refunded.

## Salary pay runs; Darren Hogan's receipt sent (2026-12-19, 8 pm)

- **First live "Yes, email the receipt"**: tapped on the phone at 7:42 pm. #5067's receipt went to the address on
  Darren Hogan's order; the shop copy came back through the intake ("Website receipt copy"), `receipt_asks` = sent.
- Andrea (through Caleb): "not sure how to add a salary number in the wages section of the app". It was not
  straightforward: a salary had to go in as an "Adjustment" ticked "only a bonus", and the period had to be set to
  the whole year by hand or CPP / tax came out as if it were one month's pay ($577.65 CPP and a large tax on $10,000).
- Payroll → Pay Runs now starts with **What kind of pay? Hours worked / Salary (a set amount)** (`prKind`,
  `prSalaryYear`, `_prKind`). Salary: the period is set to Jan 1 – Dec 31 of the pay date's year, the amount box
  reads "Salary amount", the bonus tick is hidden, the run carries `workNote` "Salary for 2026: a set amount, no
  hours" (run.js already saves that as the Work Description), and the no-hours warning is replaced by a green note.
  Hours mode is unchanged.
- Caleb's $10,000 run is still NOT entered (no transfer date yet). Either Andrea does it this way or Claude does
  when told the date: Caleb Postma, Salary, pay date = the day the money leaves BMO (by Dec 31), 10000 →
  CPP $386.75, tax $0, take-home $9,613.25, remittance $773.50.
- The Links of Kent $95.53 (Amex, Dec 18, Andrea's card) = a business lunch (Caleb) → Meals; `book_facts` id 6.
  The restaurant emailed the receipt to postmacontracting@; no Gmail filter forwards it, so it is not filed yet.
- 8:00 pm: the Links of Kent receipt (a Clover card-terminal email: one bare "$95.53", no "Total" label) forwarded
  from postmacontracting@ to the intake address through Gmail in Chrome → filed in Drive (receipts id 32), amount not
  read. Set by hand: $95.53, Meals & Entertainment; it links to the Amex line when that arrives. HST left empty: the
  email has none (it is behind Clover's "full transaction receipt" link, and a tip carries no HST).
  `parseReceiptEmail` now takes a single lone dollar amount as the total when no label is found (two amounts = no
  guess). Vendor rule: "LINKS OF KENT - REST" → meals.
- Live preview of the Salary form on aibookkeeper.ca (nothing saved): Caleb Postma, pay date Dec 31, $10,000 →
  CPP $386.75, tax $0, take-home $9,613.25.

## Caleb's $10,000 salary is entered; a second piece; what Andrea asked (2026-12-19, 8:20 pm)

- **Committed by Andrea** through the new Salary form: 💼 Payroll row 21, Caleb Postma, period 2026-01-01 → 2026-12-31,
  pay date **2026-12-20**, gross $10,000, CPP $386.75, tax $0, take-home $9,613.25. Remittance group due Jan 15 2027 =
  $1,923.86 (Andrea $758.63 + $215.70 + $176.03, Caleb $773.50). The money has to leave BMO for the pay date to be
  true (not checked: no December statement yet). `book_facts` id 7 tells the Ask box.
- Caleb: "If we do the 10k and then decide in a week to do the other 7k is that a big deal?" Not for tax, but the
  ENGINE had a bug for it: every run got its own CPP exemption for the periods it covers, so a second run for the
  same Jan 1 – Dec 31 got the $3,500 again → CPP $208.25 instead of $416.50, each side.
  Fixed (`_payroll.js` `periodsAlreadyCovered`, `calculateCpp(..., periodsUsed)`; `loadYtdState` → `ytd.periods`;
  `cpp-review.js` tracks the same): pay periods an earlier run this year already covered carry no second exemption.
  Whole periods only; a new month after other months is unchanged (Andrea's runs: no change). Test /tmp/t_sal2.mjs:
  $10,000 + $7,000 in two runs = $17,000 in one (CPP $803.25, take-home $16,196.75). The Preview line says why.
  NOT changed: income tax on a top-up is still worked out on that run alone (no tax either way at $17,000).
- Andrea's five Ask box questions (7:52 – 8:09 pm) were all "how do I pay Caleb a salary / what do I deduct". The
  Ask box knew nothing of the Payroll screens or rates and sent her to CRA's calculator and MNP, twice. Fixed:
  ASK_GUIDE has a PAYROLL paragraph (Pay Runs steps, Salary, Preview does the deductions, never an outside
  calculator or MNP for that), WHERE THINGS ARE lists 💼 Payroll and its tabs, and the Work Log page (where she
  looked for the option) has a line "Paying a salary? Go to Pay Runs → Salary". Pay runs are still not in the Ask data.

## Household income so far; hospital pay was filed as property tax (2026-12-19, 8:35 pm)

- Caleb asked "what is our household income right now?" (the number the benefit lines are measured against = his + Andrea's
  net income; kids' pay and the benefits themselves are not in it). From the records: Caleb $10,000 salary + Andrea $12,000
  company pay + hospital to the Nov 19 stub $3,202.20 (gross $4,443.10 less pension $270.07 and union dues $970.83) =
  $25,202.20. Her December hospital pays (Dec 3 net $731.21, Dec 17, Dec 31) are not on a stub we have: year-end estimate
  about $26,400 against the $26,865 line. The $222,861 of private-investment money that came back in 2026 is counted as
  return of capital on Caleb's word; a T3 / T5013 slip showing income or a gain would add to the number (told him).
- Found while checking: the household rule `CHATHAM[- ]?KENT` → Property tax caught Andrea's hospital pay (Libro
  "Pre-Authorized Credit; CHATHAM-KENT", 10 deposits, $3,590.21 shown as negative property tax in Spending) and three
  Amex purchases (Chatham Kent Home Hardware ×2, the Cultural Centre $293, a $16 municipal card payment), which
  `syncHomeBills` had added to `home_bills` as Property Tax (ids 48, 51, 81, 107: $362.28, the $293 in Apr–Jun 2026).
  Fixed in `_household.js`: new category `jobPay` ("Pay from a job outside our company (take-home)", group income) for
  the Libro credit; property tax needs "CHATHAM KENT TAX" / municipality / CK taxes; "HOME HARDW" → household.
  The Cultural Centre and the $16 payment are ❓ for Andrea. The next household sync drops the four wrong bills.
  jobPay is TAKE-HOME (bank deposits), not the T4 figure: for income questions use the pay stub's gross.

## What the company owes Andrea and Caleb (2026-12-19, 9 pm; Caleb: "when should we pay that back?" → "Ok" to building it)

- Caleb asked when the home share has to be paid to them, and whether they should have moved 2025's. Answer given: never
  has to be; it sits as "Due to shareholder", carries forward, and is not income when taken. The only rule runs the other
  way (taking more than is owed: back within a year of the company's year-end, ITA 15(2) / 15(2.6)).
- `functions/_owner.js` `ownerAccount({ bank, amex, homeBills, rate, from, to, opening })`: one running account for the
  fiscal year from what is already in the books. + = company owes them more: home office share (rate × each bill before
  HST, her sheet's "Due to Shareholder"; the HST share is NOT added, as on her sheet), cash receipts they paid
  (`CASH|RCPT`), money put in, tips banked with shop money; − = Bank "Andrea Loan" money out and Amex "Shareholder"
  charges. Groups `home / paidForCo / putIn / tip / tookOut`, home share by quarter with what is "not in yet" (mortgage
  interest, home insurance), every line, running balance.
- The April 1 balance is NOT known (last year's financial statements, MNP, paper only). `app_settings.owner_opening:<fy start>`
  is typed once on the card (`POST /api/reports/owner { opening }`, null clears). Until then the card says "Safe to take
  today" = what has built up since the lowest point of the year (`since`), and says it is not the full total. With it:
  "The company owes you today" / "You owe the company today" (red, with the one-year rule), and a note if the account
  dipped below zero during the year (`lowest`).
- `GET /api/reports/owner` builds the year's Bank / Amex rows (as heavy as /api/reports/t2), so Reports loads the card
  3.5 s after the others (`ownerLoad`), and the phone app loads it only on a tap: Money we owe → "What the company owes
  us two…" (`goOwner`). Ask box: `data.owner` (loadOwnerInputs) → `ownerText` block + a guide paragraph (no deadline, not
  income, never more than the balance, Andrea Loan vs Wages).
- How to pay it: transfer BMO → personal, pick Andrea Loan on that line. A transfer of take-home pay is Wages.
- Apr 27 2026: business BMO −$12,071.01 "Paying back Shareholder Loan with 8% interest" (her workbook; all of it under
  Andrea Loan) landed in the household joint BMO the same day. The INTEREST part is interest income to whoever lent it
  (2026 personal return; the company deducts it and owes a T5 if over $50) and is not split out anywhere in the books.
  If it was one year at 8%: principal $11,176.86 + interest $894.15 (my arithmetic; not confirmed). It was missing from
  the household-income figure given to Caleb at 8:30 pm; told him. Ask Andrea for the principal / interest split, then
  split the line (Andrea Loan + Interest & Bank charges) so the T2 gets the interest expense.
- Tested: /tmp/t_owner.mjs (groups, quarter rounding, low point, opening known / dipping), headless phone + desktop
  (/home/claude/work/owner/shot.py). bench2 unchanged.

## Restaurant tips on receipts (2026-12-21)

- Andrea scanned Central Tavern's bill ($72.32, HST $8.32, Nov 26) without the card slip ($10.85 tip, $83.17 charged on the
  Amex), so it linked to nothing. Receipt 34 corrected by hand to $83.17. Business dinner (Caleb).
- `billPlusTip` (`_bank.js`): a Meals receipt also links to a charge from the same place, −1…+4 days, up to 30% above the
  bill; exact amounts are matched first; HST stays the bill's (none on a tip) and the note says how much was tip. A
  pending receipt line drops out the same way. Scanner prompt: bill + card slip in one photo = one purchase, total after tip.

## Returns, and "Load failed" on the scanner (2026-12-23)

- Caleb scanned an APC credit memo (CM220478, brake pads + rotors, $277.83 incl. $31.96 HST, back on the Amex Dec 23; original
  INV1105865). The scanner said "Load failed" = the phone's connection dropped, not the return. It would have saved a return
  as a purchase, though. Now: network drop → one automatic retry, then "The connection dropped" + Try again (photo kept).
- Returns: the prompt reads `refund`; the screen says "This is a return" (tap to flip either way); `/api/receipts/log {refund}`
  stores total and HST below zero (same slip twice refused). NOT sent to `/api/import/statement` (money in there can match a
  customer invoice). `_bank.js`: a negative receipt is a pending "… refund" line (negative expense + negative HST), then goes
  on the card's credit line; on the BMO side only on a line naming the same place, never on a sale. Cash back: off Andrea Loan.

## Old stock sold to Jonah (2026-12-24)

- Misordered tires with no buyer: 4 Kumho HT51 255/65R17 (TDG INV558359, Aug 20, PO "Mike", $720.08) → invoice **#5082** to Jonah
  Postma, $50 each + HST = $226, unpaid when made. Low price backed by about four months listed with no buyer (Caleb).
  Family pays a real market price (ITA 69(1)(b), ETA 155): do not price family sales below what the thing would fetch.
- Bezaire #5059: the 265/60R20 Michelins (INV738200, $863.32) were the wrong size again and are spare stock; the right
  265/50R20s are INV750678 ($737.64), tied by hand to PCT-9N2RVC. Both bills show on #5059 (the 60s attach by their PO).
  WHEN THE 60s SELL: tie INV738200 to that sale (`/api/jobs/tdg-link`), which takes it off #5059.

## Andrea's sheet, Dec 28; Ask box went blank; receipt read as last year (2026-12-28)

- Her Q3 file (saved 11:26 am): 19 new Bank rows (Dec 16–29) and 27 new Amex rows (Dec 14–26), amounts only, no columns filled in.
  Balances: BMO $60,383.56, Amex $28,261.49. Bank rows add up exactly from the Dec 16 CSV balance. She types them from the bank apps;
  the app already had every e-transfer, payout and scanned receipt, sorted. Missing until the next CSVs: BMO Grand East Home −10.08 and the
  $1,839.73 cheque's bank line (#5079; the payment is on the sale); Amex TDG charges and the two Dec 14 credits (−1,007.42, −717.64), a second
  Amazon $39.54 (explains the Dec 19 gap to the cent), Best Buy $28.24, TSI $107.29, "Ontario Ltd" $100.35, Bell $176.28, Suds $52.44, Anthropic.
- Fixed by hand: receipt 40 Best Buy $67.78 was scanned as Amex, it is on BMO; receipt 49 Prema $565 read as 2025-12-26; order #5084 PCT-SBJVQ8
  came in named "Customer" = Robert Kulik (his $50 e-transfer, same email name). Dover Duds $220: Ezra paid, repaid Dec 28 by BMO e-transfer →
  Uniforms; `book_facts` id 2 rewritten (was "owed to Caleb"). HST is 13/113 until the receipt is seen.
- Ask box: "How many tires have I sold this year" used all 3,000 output tokens thinking and answered nothing. max_tokens 10,000; a plain message
  if it still runs out; tires bought per month from the TDG invoices (`tiresByMonth`) added to its data. 2026: 706 bought, 19 returned.
- Scanner: a date a year too old whose same day this year was in the last six weeks is moved to this year.
- Dec 28, 12:17 pm (Caleb): Ezra paid Dover Duds with his own cash (Caleb had forgotten his wallet); the Dec 15 "my cash" was a slip.
  `book_facts` id 2 says so. Andrea wants to close Q3. State then: 0 ❓, no money without an invoice; missing BMO Dec 17–31 and Amex
  Dec 16–31 (CSV after Dec 31); home office Q3 has 11 bills, no mortgage interest / internet, household statements end late Nov / Dec 7.
  HST so far: sales $117,765.70, 103 $15,308.64, 106 $9,041.34, owing $6,267.30 (106 rises once the late-December TDG charges are in).
- Dec 28 (Caleb): plans to buy by Dec 31, on the business card: a replacement air compressor (the old one died), a backup impact gun,
  socket sets, maybe Meta glasses for shop videos. Told him: $130 HST back per $1,000; tools under $500 each = class 12 (100%); $500 or more =
  class 8 → add to `fixed_assets` when the charge shows. The Productivity Mega Deduction (100% first year, acquired on/after Sep 15 2026) was
  still draft legislation on Dec 28: `_cca.js` keeps 30% first year until it is law; check before the T2. He never pays cash (only Ezra's Dover Duds).
- Dec 28, 12:30 pm: status email sent to Andrea (calebpostma@ → postmacontracting@, "Closing Oct–Dec: where things stand and what's left").
  Her sheet's HST tab still stops at Dec 16 ($4,120.58) and still claims $102.11 HST on Bond's TDG deposit; she was told to file from the app.
- Chris Bond's TDG order SO656229 (deposit CD83735 $887.55) was NEVER cancelled at TDG: Simone McCalla said Dec 16 it is on backorder,
  ETA Jan 17 2027; Caleb's "that was cancelled I thought" got no answer. Dec 28: asked Simone (cc tdgcsr@, postmacontracting@, Andrea's Gmail)
  in that thread to cancel it, not ship, and refund the $887.55 to the Amex. Watch for her reply and the credit.
- Dec 28, 1:18 pm save of her sheet (copy in /home/claude/work/q3dec15/d28b): she is still filling in categories. 12 Bank rows and
  14 Amex rows filled since the morning, all add up except Amex row 155 Central Tavern (HST changed to the bill's 8.32, meals left at
  73.60: adds to 81.92, should be 74.85 + 8.32 = 83.17). Still blank: 3 Bank rows (Grand East Home, Dec 21 Stripe payout $2,934.90,
  Best Buy) and 14 late-December Amex rows incl. the −$1,007.42 McElroy refund. Her HST tab: sales 109,302.87, collected 14,199.84,
  paid 9,736.46, payable 4,463.38. App cash basis the same minute: sales 110,292.29, collected 14,337.09. The difference is exactly:
  the Dec 21 Stripe payout she has not filled in (sales 2,683.73, HST 348.88), the #5079 cheque whose BMO line the app does not have
  yet (1,628.08 / 211.65), Ethan Grimmer's $20 tip (hers: Keep the Change; app: not shop money), the $46.21 Sedlacek tip, 2 cents.
- Dover Duds: she typed HST $25.32 from the receipt she has → line_choices hst_mode 25.32 (was the 13/113 estimate 25.31).
- APC Dec 22 $360.31 and the Dec 23 return −$277.83: the app has both as Vehicle Repairs (as scanned); her sheet has the purchase under
  Supplies for Tire Shop and the return under Parts. Asked Caleb which. No HST effect.
- Dec 28, 1:25 pm (Caleb): Ethan Grimmer's $20 "was definitely a tip"; he thinks Andrea treats a tip and Keep the Change as the same
  thing. Emailed her the difference (Keep the Change = shop's money, revenue; tip = his personally, under Andrea Loan), Ethan's $20 and
  Sedlacek's $46.21 to move on her sheet, and the Central Tavern fix (Meals 74.85). The app already had both tips right.

## Splits on scanned receipts; picks follow the line onto its statement (2026-12-28)

- APC Dec 22 $360.31 (Amex, receipt 37) = brake pads + rotors $245.87 (returned Dec 23, receipt 42, −$277.83) + a tool Caleb kept
  $72.99, HST $41.45. Caleb: "The APC return was for a vehicle repair that I didnt need to do. I kept the tool."
  → split vehicle 245.87 + smallTools 72.99 on `PENDING|RCPT|37`; the return stays Vehicle Repairs, so vehicle nets to $0.
- Gaps this showed, fixed:
  - A scanned receipt's own line (`PENDING|RCPT|<id>`) could not be split (`receiptRow` ignored `parts`; `/api/statements/choose`
    refused anything not in `statement_lines`). Both take it now (purchases only).
  - A pick made on a pending line (receipt, e-transfer, Stripe payout) was LOST when the statement came: the statement line has a
    different id. `carryPicks` (_bank.js, pure) + `carriedPicks` (upload.js, both the PDF and the CSV path): same amount, receipt
    −2…+7 days / e-transfer or payout −3…+5 days, each new line once → the pick is COPIED onto the statement line
    (`ON CONFLICT DO NOTHING`: never over a pick already there). Typed deposits (`PENDING|DEP`) have their own carry.
  - `attachReceipts` wrote "HST from the receipt" into the first column of a split row (the whole amount in one column, parts
    double-counted) and over an HST typed by hand. Rows now carry `hstByHand`; a split or a hand HST is linked, not rewritten.
- Test: /tmp/t_split/t.mjs (before the statement, the carry, after the statement with and without the pick).

## Household income for the benefit lines, Dec 30 (2026-12-30)

- Andrea (through Caleb): "year to date net income is 14,424, your net income is 9613 which equals $24,037 ... we have two days to
  move money". Those are take-home figures. The benefit lines use net income (line 23600): Caleb $10,000 + Andrea PCI $12,000 (T4 box
  14, `/api/payroll/t4`) + hospital to the Nov 19 stub $3,202 (gross less pension and union dues) − CPP enhanced deduction about $194
  = $25,008; December hospital pays guessed at $1,200 → about $26,200 against the $26,865 Ontario Child Benefit line. The Apr 27 loan
  interest (maybe $894) would put them about $250 over (about $20 of benefit). Emailed to her 12:52 pm (calebpostma@ →
  postmacontracting@, "Our 2026 income for the benefits, and what (if anything) to move by Dec 31") with three choices: stop; another
  $7,000 to Caleb by Dec 31 (take-home $6,583.50, CPP $416.50 each side, live preview); or pay in January. Asked her for the latest
  hospital stub and the interest part of the $12,071.01. Caleb's $9,613.25 left BMO Dec 20 (e-transfer "Caleb payroll").
- Caleb asked for an hour's watch on her replies with NO alerts to him. GOTCHA: a `send_later` check-in ends a turn in this chat and
  pings his phone every time. For a silent watch, stay in ONE turn: `sleep 285` in the shell between checks, one reply at the end.
  12:53 – 1:53 pm: no email from her and no Ask box question.
- Dec 30, 2:44 pm, Andrea replied: "What is the maximum amount of net income we can have in order to have max amount of child tax
  benefit dollars?" Answered by email 2:47 pm (same thread): $26,865 combined net income (line 23600 ×2) keeps the whole deposit;
  Ontario part drops 8¢ per dollar above it; the federal part is full to $39,231 (the first threshold for the Jul 2027 – Jun 2028
  year, which is the year 2026 income sets; it was $38,237 for 2026–27). Ontario's 2027–28 line was not found published, so $26,865
  is the safe number. Earlier notes that compare 2026 income to $38,237 should read $39,231.
- Dec 30, 2:47 pm, Andrea: "At what age does the Ontario child benefit stop?" Answered: under 18; last payment is the month of the
  18th birthday (CRA's example is for the federal benefit; Ontario's rides in the same deposit). For them: Ezra's last month is
  Dec 2027, Avienda's Feb 2029; Jonah is already off.
- Dec 30, 2:50 pm, Caleb: "You know how many kids I have etc. Don't give generic advice please." RULE: answers about benefits,
  tax or payroll are worked out for THIS family (the roster in `profiles.employees` has every birth date), not stated as the
  general rule. Sent Andrea the family version (same thread, 2:52 pm). Five under 18: Ezra (18 in Dec 2027), Avienda
  (Feb 2029), Akiya (Aug 2030), Eve (Oct 2035), Ada (Nov 2036); last payment = the birthday month. All five are 6-17:
  $573.58 federal + $146.66 Ontario = $720 a month each (Jul 2026 - Jun 2027 rates), $3,601 now, $2,881 from Jan 2028,
  $2,161 from Mar 2029, $1,440 from Sep 2030, $720 from Nov 2035, ends after Nov 2036. 2026 income sets Jul 2027 - Jun 2028
  (five kids for six months, four for six): about $39,700 at the maximum (federal $588.50 a child from Jul 2027; Ontario's
  2027-28 rate not published, this year's used). Federal reduction is 23% with four or more children, 19% with three.

## Andrea's statement upload failed and nothing said why (2027-01-01)

- Caleb, Jan 1 evening: "Andrea is trying load the BMO and AMex stuff. It is failing." and "I want to make sure she can do
  it" (loading her files for her from here is only OK as a way to find the fault; it has to work for HER next time).
- What was checked: no new row in `statements` since Dec 16, so it failed before the save. Live from Caleb's Chrome: the
  review route, the upload route and both libraries answer; the app's CSV reader reads the Dec 16 BMO and Amex files.
  Her files were not in calebpostma@ mail or on Caleb's laptop, so the real cause was NOT found that evening.
- GOTCHA found on the way: every statement Andrea "uploaded" before this was loaded by Claude (script / dashboard
  console). The drop zone on 🏦 Statements had never been run in HER browser on a real file.
- Fixed (7f4169c): a CSV no longer waits on pdf.js (`stmLibs(false)`; before, a pdf.js load failure blocked CSVs too);
  pdf.js falls back to the legacy build on jsDelivr when the browser has no `Promise.withResolvers` or cdnjs can't be
  reached (cdnjs has no legacy build of 4.10.38); a file that is neither PDF nor CSV says so in plain words.
- **`upload_problems`** (migration 0034, run; `POST /api/statements/problem`; `stmReport` in app/index.html): every
  upload on Statements or Household that ends in a red message is saved with the message she saw, the file name and
  size, the browser, and for a CSV its heading rows (long numbers masked, no transactions). READ THIS TABLE FIRST when
  she says an upload did not work. Checked live with two made-up files (rows deleted after).
- CAUSE FOUND (7:08 pm, her screenshot + the PDF by email): she was on the OLD tab "📥 Statement Importer" (second in
  the menu; AI reads the file through /claude-proxy and sends rows to the old 📒 Transactions tab), not 🏦 Statements.
  It said "PDF read failed: Claude returned an empty response". The in-app guides still told her to "Open Statement
  Importer". Her file (Amex Nov 29 - Dec 28, "2026-12-28 $28,304.23.pdf") reads fine with the real reader: 78 lines,
  adds up, new balance $28,304.23; the server's checks pass on it (rehearsed in /home/claude/work/jan1/s, nothing
  saved) and the APC split pick carries onto AMEX|2026-12-22|360.31|1.
- Fixed (7576645): the old importer is retired. Its menu button is gone, 🏦 Statements sits in its place (second),
  `showTab('importer')` opens Statements, and the three guides + two step trackers that sent her there now say
  Statements. The old panel's code is still in the file (`panel-importer`, `imp*`), unreachable; `/api/import/statement`
  is still used by the Receipt Scanner. Nothing in the books was loaded by Claude: the upload is Andrea's to do.
  First thing to check after she does: `statements` has AMEX|2026-12-28, the provisional AMEX|2026-12-15 is gone,
  `upload_problems` is empty.
- 7:16 pm: SHE DID IT. Amex PDF dropped on 🏦 Statements → `AMEX|2026-12-28` (78 lines, $28,304.23), provisional Amex gone,
  the APC split carried onto `AMEX|2026-12-22|360.31|1` and Dover Duds' pick onto `BMO|2026-12-29|-220.00|1` (first live
  run of `carriedPicks`). 7:22 pm: BMO CSV "statement (2).csv" (Dec 16-30, 26 lines). `upload_problems` empty. She then
  sorted six lines herself (Grand East Home, Central Ontario fuel, "Ontario Ltd" $100.35 = fuel, Amazon ×2 parts).
- MY BUG, found checking her upload: a provisional CSV REPLACED the account's earlier provisional statement, so her
  Dec 16-30 file threw away the Dec 1-15 BMO lines loaded on Dec 16 (books showed a BMO balance of $41,676.30 and a
  quarter missing half of December for about 25 minutes). Fixed (58edb6e): a new CSV only ADDS what the loaded lines
  don't have (same day + amount, each once); the statement is rebuilt from old + new, ids unchanged. Response: `lines` =
  new ones, `total` = all. Test /home/claude/work/jan1/s/merge.mjs (her two files in every order → 55 lines, $38,134.38).
  Repair: the Dec 1-16 lines (from /home/claude/work/bmodec/body.json) sent again through the live route → 29 added.
  Picks on those lines were never lost (`line_choices` is keyed by line id).
- State after: `BMO|2026-12-30` provisional, 55 lines, balance $38,134.38 (for her to check against the BMO app);
  Q3 has 0 ❓; HST so far: sales $120,880.42, line 103 $15,713.55, line 106 $9,769.08, owing $5,944.47. Not complete:
  BMO Dec 31 and Amex Dec 29-31 are still missing (a fresh CSV of each, or the December BMO statement PDF).
- 7:52 pm: Andrea emailed Caleb "please send Anthropic invoice $158.20 paid Dec 25" (second ask; the first was Dec 28 and
  went unanswered). It was in the books all along: receipt 46, filed from Anthropic's own email on Dec 25 ($140 + HST
  $18.20), attached to `AMEX|2026-12-25|158.20|1`. Cause: on 🏦 Statements a line only said "Receipt filed", with no
  way to open it. Fixed (7c29026): review lines carry `receiptUrl`; the line shows "📎 Open the receipt" (125 lines in
  Oct-Dec have one). PDF emailed to her in her own thread, with where to find it next time.
  The Gmail connector hides Anthropic's receipt emails as "automated account e-mails": take the PDF from Drive instead.
- Caleb's Amex app screenshots, Jan 1 7:53 pm: current balance $1,779.66, $0 due. Dec 29: payment −$28,304.23, TDG
  $728.35 and $948.34, and **−$887.55 from TDG, pending = Chris Bond's deposit CD83735 coming back** (asked for Dec 28).
  Dec 31: TDG $940.43 pending (Srokosz PCT-MZ5S2N). Dec 28: Circle K $20, Shell $82.97. Not typed into the app by Claude
  (the card-balance box is theirs; a write there from Claude was blocked). The next Amex CSV brings Dec 29-31.
- Jan 1, 8:02 pm: Andrea saved her own Q3 workbook again (copy in /home/claude/work/q3dec15/j01) and loaded an Amex CSV
  "activity (2).csv" herself at 7:56 pm (`AMEX|2026-12-30`, Dec 28-30, 5 lines, $1,779.66 = the card). Both closing balances
  on her sheet now equal the app to the cent: BMO $38,134.38, Amex $1,779.66. Only Dec 31 is missing on each account.
  Her HST tab: sales 119,756.94, collected 15,558.86, paid 10,082.61, owing 5,476.25. App: 120,880.42 / 15,713.55 /
  9,980.50 / 5,733.05. The whole gap:
  - Collected +$154.67 in the app = three sales invoiced in the quarter and not in the bank (she does count the three
    waiting in Stripe): Mike St Pierre #5085 balance (HST 114.17), Randy Ives PCT-QJWOHZ cash typed Dec 7, never
    banked (31.77), John Kerr's last $75.85 (8.73).
  - Paid: she still claims $102.11 HST on Chris Bond's TDG deposit (Oct 28, $887.55; refund pending on the card Dec 29).
  - Adopted from her sheet (she has the receipts): Links of Kent Dec 18 HST 9.16 (app had 0), Suds Dec 26 HST 5.85
    (app had 13/113 = 6.03; same pick needed every month: the Suds receipt email is NOT arriving through her Gmail
    filter, and TekSavvy's arrives with no amount read, receipt 44).
  - Her slips: Bell Dec 24 $176.28 has Telephone 158.00 (should be 156.00); about a dozen late-December rows on both
    tabs are dated 2027 instead of 2026; the two tips (Grimmer $20, Sedlacek $46.21) are still under Keep the Change.
- Jan 1, 8:20-8:35 pm: Andrea's Ask box questions (ids 73-76) were all about closing Q3 HST: Bond's deposit, why her
  sheet ($5,701.26) and the app ($5,733.05) differ by $31.79, "show me the invoice for Randy Ives", "any cash paid that
  hasn't hit the bank?". All answered right: the whole difference was Randy Ives PCT-QJWOHZ (Oct 31, $276.19, cash
  typed Dec 7 on Caleb's word with no amount given, never deposited). Every BMO cash / cheque deposit Oct 1 - Dec 30
  is tied to a sale; none has more than the $46.21 Sedlacek tip left over; no e-transfer from him.
- Caleb (8:43 pm): he charged Randy (an older customer) the TDG cost on that FIRST order and was handed cash; the
  second order (PCT-JP5QZL, $159.80, the $160 deposit of Nov 18) was full price. Done through the live routes:
  `price` 173.43 on PCT-QJWOHZ (= INV652951 with HST; sale $153.48 + HST $19.95), manual_payments id 11 276.19 ->
  173.43, note on the sale. Not a website-numbered order, so nothing to mirror to the reader. Q3 now: sales
  120,789.48, line 103 15,701.73, line 106 9,980.50, owing 5,721.23. Emailed Andrea (add that one sale to her sheet).
  Caleb said "I think" about the amount, and where the $173.43 cash is was not answered: if he kept it, it is money
  taken out of the company (Andrea Loan), not a missing deposit.
- 8:47 pm: Andrea forwarded Randy's order email to Caleb: "How do we modify this to say he paid $175 cash?" So the
  number is **$175** (not $173.43): `price` 175 on PCT-QJWOHZ ($154.87 + HST $20.13), manual_payments id 11 = 175, note
  id 23 (22 removed). Q3 owing $5,721.41. Answered in her thread. Caleb asked "Am I supposed to make a new one?" No:
  the order email is only how it came in; one sale, one number, corrected in place.
- GAP that question showed: she had NO way to change a sale's price herself unless it still owed money (AR card) or had
  a 5000 number (Invoice Wizard). **"Change the price…"** under every Total in the Reports sales list (`salePriceForm`,
  655c56c): the whole amount HST included + a required reason → `/api/jobs/adjust` `price` + a note "Price changed from
  $X to $Y: reason"; shows the HST split and whether the recorded payment is now too much ("Fix… beside it"). Rows
  carry `canPrice` (not moved / cancelled / void, not an invoice made in the app: those are edited in the Invoice
  Wizard) and `orderTotal` (shown as "was $276.19"). Checked live on Randy's row (form, refusals, cancel); a real save
  from the button has not been run. Reports opens on "this quarter", which on Jan 1 holds one sale: she has to pick
  "last quarter" to see October-December.
- Caleb: now and then he charges an older customer in a hard spot his cost. That is his call; the books take it as a
  price change with the reason noted.

## Where the receipts are; statement PDFs kept; a statement no longer wipes a download (2027-01-01, 9 pm)

- Andrea asked the Ask box (id 77) "how do i look at the amex statements you have saved"; it listed the statement LINES.
  Caleb: "She is asking for the receipts. What Google Drive are they in?" Answer: the Google Drive of
  postmacontracting@gmail.com (the app's own account) > My Drive > `AI Bookkeeper Receipts` > `<year>`: scanned photos
  right in the year folder (named `Receipt_<number>.jpg`, hard to browse), `From email`, `TDG`. The folder of the same
  name in calebpostma@'s Drive (Sept 18) is the old test account's: not the books. Fastest way to one receipt is the
  app ("Open the receipt" on the line).
- GAP: the app never kept a statement PDF, only the lines read from it, so her own file was the only copy. Now
  (dd6ec20): `POST /api/statements/file { id, pdf: { base64 } }` (`functions/api/statements/file.js`, migration 0035
  `statements.drive_url`, run) files the PDF at `AI Bookkeeper Year-End / FY2027 / Statements / AMEX_2026-12.pdf`
  (the Year-End page's own folder and name, so its checklist sees the month). NOT link-shared (a bank statement).
  The Statements page calls it after a PDF saves (`stmKeepPdf`, never blocks, never shows red), shows "📄 PDF kept in
  Drive" on the card, and the statements named in the status line become links. Same file dropped twice is filed once
  (looked up by name; `INSERT OR REPLACE` on re-upload clears `drive_url`, the route puts it back).
  Tested on a stand-in Drive with her real Amex PDF (/home/claude/work/jan1/s/file.mjs) and live for the refusals.
  NOT run live for real: her next PDF drop is the first. Nothing on file yet: Mar-Nov (loaded by Claude from her
  emails) and the Amex to Dec 28 have no PDF in Drive until she drops them again (which changes nothing else).
- Ask box WHERE THINGS ARE now has RECEIPTS (the Drive account, folders, a Drive search link, and "Open the receipt")
  and STATEMENT PDFs (which are kept, which are not, links to the ones on file).
- LATENT BUG fixed on the way (upload.js, real-statement path): a real statement deleted EVERY bank-download
  (provisional) statement it overlapped, so a CSV that ran past the statement's end (Dec 1 - Jan 5, then the December
  PDF) would have lost the January lines. Now only the download lines the statement covers go: same id = moved (as
  before); a leftover line goes when the statement has an unclaimed line of the same amount within 3 days (its pick is
  copied over); everything else stays, and the download's row is deleted if empty or restarted from the statement's
  closing balance. Test /home/claude/work/jan1/s/real.mjs (past-the-end download, re-dropped Amex statement, fully
  covered download).

## Receipts she already has as files: the folder drop box (2027-01-01, 9:10 – 10 pm)

- Andrea worries about a CRA audit and wants the receipts findable, not only ticked "I have it" (495 ticks, none with a
  file). Caleb: "If it's a once off, then she has them on a jump drive". Built so SHE does it: 🏦 Statements, second box,
  "📂 Receipts you already have as files": Choose the folder… (or drag the folder, or single files).
- In the page (`rf*` functions in app/index.html, `app/js/receipt-match.js`, pure and tested in node): every PDF / photo on
  the drive → SHA-256 → already kept? skip → read (PDF words with pdf.js; a photo, a scanned page, or a PDF whose words
  settle nothing → ONE AI read through /claude-proxy, never repeated for a kept file) → `matchDoc` against the purchases
  with no receipt FILE (from `/api/statements/review`, two years back; a tick alone does not count) → sent one at a time.
  - Sure = the total on it equals the purchase AND (the name agrees and the charge is 5 days before to 45 days after the
    receipt's date, or no name but charged within −3…+10 days, or no date and it is the only purchase of that amount).
    Anything less is NOT tied: it goes on "To look at" with "It goes with…" (search by amount / name / month).
  - A bank or card statement on the drive (`readStatement` ok) is left out and named. A receipt whose purchase already
    has a file (scanned, emailed, TDG) = "spare copy". Every date on it before the first statement = "older than the
    books". Over 12 MB, or not a PDF / photo: left on the drive and counted.
- `POST /api/receipts/file` (`functions/api/receipts/file.js`): the file itself is the request body (no base64: the Free
  plan's CPU), details in the `X-Receipt` header. Kept in Drive at `AI Bookkeeper Receipts / <year> / From your files /
  <purchase date> <amount> <her file name>` (folder id remembered in `app_settings.receipt_folder:<user>:<year>`), NOT
  link-shared. Tables `receipt_files` (hash unique; status open | tied | have | old | skip | removed) and `receipt_ties`
  (line → file; a file may cover several lines), migration 0036 (run). JSON actions: `{id, lineId}` tie by hand,
  `{id, untie}`, `{id, skip}`, `{skipAll}`, `{id, remove}` (Drive TRASH, 30 days, never a hard delete), `{done}` (one
  tabs rebuild per batch). `GET` lists.
- A tie changes NO amounts (unlike a scanned receipt, whose HST replaces the estimate): it only sets
  `line_receipts.drive_url`, which the Bank / Amex tabs, 📎 Receipts tab, Statements, Expenses and the weekly email
  already read. Her own tick stays hers (`had_tick`); "not right" takes the file off and removes a tick the file made.
- `upload.js`: when a statement takes over a date-shifted download line, her tick and a file tie now move with it
  (before, only the category pick moved; a tick on such a line was silently lost).
- Tests (`/home/claude/work/rfiles`): `match.mjs` 25 rule checks; `real.mjs` real TDG / Google Ads PDFs against the
  Dec 15 statement lines (4 of 4 TDG invoices with a charge tied right, the rest asked or left); `route.mjs` 30 checks on
  a stand-in database and Drive; `shot.py` the whole box in headless Chrome (folder picker, a failed upload retried by
  dropping again, no second AI read, the picker); `drop.py` a drop. Live, in Caleb's Chrome: a made-up one-page PDF went
  through the real path in 5 s (pdf.js from cdnjs, AI read, Drive upload, list), search worked, then "take it out" put it
  in Drive's trash (row 1 = removed). Live numbers: 442 purchases with no receipt file, 236 with one.
- NOT run on a real thing: a real folder DRAG (the folder-entry walk; "Choose the folder…" was run), a HEIC photo
  (kept, but the browser may not open it to read: it lands on "To look at"), and a real tie on live data.
  First thing to check after her drop: `receipt_files` by status, `upload_problems` (page `receipt-files`), and a few
  ties by eye (`receipt_ties` join `statement_lines`).
- Ask box knows the box exists (WHERE THINGS ARE → RECEIPTS). The Receipt Scanner page links to it.
