// ════════════════════════════════════════════════════════════════════
// HEALTH CHECK — is the bookkeeping pipeline actually working?
//
// Run twice a day by the order-intake Worker (cron). Each run:
//   1. Google: trades the books account's saved refresh token for a fresh
//      access token. This is the check that would have caught the
//      "Google access revoked" outage (Oct 31 – Dec 2, 22 orders lost):
//      the app's cached access token can look fine for up to an hour
//      after the refresh token itself has died.
//   2. Sheet: reads the top of the books sheet with that token.
//   3. Intake errors: any order email that failed in the last 24 hours.
//   4. Intake quiet: no order email at all for QUIET_DAYS days.
//
// Every run is written to D1 (health_checks). An email goes out when a run
// fails, and once more when it recovers. Never throws.
// ════════════════════════════════════════════════════════════════════

const SHEETS_API = 'https://sheets.googleapis.com/v4/spreadsheets';
const QUIET_DAYS = 4;
export const BOOKS_EMAIL_DEFAULT = 'postmacontracting@gmail.com';

/** The user id that owns the real books. */
export async function booksUserId(env) {
  const email = (env.BOOKS_EMAIL || BOOKS_EMAIL_DEFAULT).toLowerCase();
  const row = await env.DB.prepare('SELECT id FROM users WHERE email = ? LIMIT 1').bind(email).first();
  return row ? row.id : null;
}

export async function runHealthCheck(env) {
  const checks = [];
  const add = (name, ok, detail, fix = '') => checks.push({ name, ok, detail, fix });

  let userId = null;
  try { userId = await booksUserId(env); } catch (e) { /* reported below */ }
  if (!userId) {
    add('Books account', false, 'No account found for ' + (env.BOOKS_EMAIL || BOOKS_EMAIL_DEFAULT), 'Check the users table in tradebooks-db.');
    return finish(env, checks);
  }

  // 1 + 2. Google connection and sheet
  let profile = null;
  try {
    profile = await env.DB.prepare('SELECT sheet_id, google_refresh_token FROM profiles WHERE user_id = ?').bind(userId).first();
  } catch (e) { add('Database', false, 'Could not read the profile: ' + e.message); return finish(env, checks); }

  let accessToken = null;
  if (!profile || !profile.google_refresh_token) {
    add('Google connection', false, 'No Google connection saved for the books account.', 'Andrea signs in to aibookkeeper.ca once with the Postma Contracting Google account.');
  } else {
    try {
      const r = await fetch('https://oauth2.googleapis.com/token', {
        method: 'POST',
        headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
        body: new URLSearchParams({
          client_id: env.GOOGLE_CLIENT_ID,
          client_secret: env.GOOGLE_CLIENT_SECRET,
          refresh_token: profile.google_refresh_token,
          grant_type: 'refresh_token',
        }),
      });
      const d = await r.json();
      if (d.access_token) {
        accessToken = d.access_token;
        const expiresAt = Math.floor(Date.now() / 1000) + (d.expires_in || 3600);
        await env.DB.prepare('UPDATE profiles SET google_access_token = ?, google_token_expires_at = ? WHERE user_id = ?')
          .bind(d.access_token, expiresAt, userId).run();
        add('Google connection', true, 'Refresh token works.');
      } else {
        const revoked = d.error === 'invalid_grant';
        add('Google connection', false,
          revoked ? 'Google has revoked the app\'s access. Website orders will fail until it is reconnected.' : ('Google said: ' + (d.error_description || d.error || r.status)),
          'Sign out of aibookkeeper.ca, then sign in again with the Postma Contracting Google account and allow access.');
      }
    } catch (e) {
      add('Google connection', false, 'Could not reach Google: ' + e.message);
    }
  }

  if (accessToken) {
    if (!profile.sheet_id) {
      add('Books sheet', false, 'No sheet is connected to the books account.');
    } else {
      try {
        const r = await fetch(`${SHEETS_API}/${profile.sheet_id}?fields=properties.title`, { headers: { Authorization: 'Bearer ' + accessToken } });
        const d = await r.json();
        if (d.properties) add('Books sheet', true, 'Opened "' + d.properties.title + '".');
        else add('Books sheet', false, 'Could not open the sheet: ' + (d.error?.message || r.status));
      } catch (e) {
        add('Books sheet', false, 'Could not reach Google Sheets: ' + e.message);
      }
    }
  }

  // 3 + 4. Order intake
  try {
    const errs = await env.DB.prepare(
      `SELECT COUNT(*) n, GROUP_CONCAT(DISTINCT order_no) orders, MAX(detail) detail FROM intake_events
       WHERE user_id = ? AND status = 'error' AND received_at >= datetime('now','-1 day')`
    ).bind(userId).first();
    if (errs && errs.n > 0) {
      add('Order intake', false, `${errs.n} order email(s) failed in the last 24 hours${errs.orders ? ' (' + errs.orders + ')' : ''}: ${errs.detail || ''}`,
        'Fix the cause above, then book the listed orders from Settings → Order intake → Book an order by pasting the email.');
    } else {
      add('Order intake', true, 'No failed order emails in the last 24 hours.');
    }
    // Orders saved without the details the books need (date, customer, TDG cost): they drop out of reports
    try {
      const bad = await env.DB.prepare("SELECT group_concat(order_no, ', ') nos, COUNT(*) n FROM web_orders WHERE order_date IS NULL OR customer IS NULL OR total IS NULL").first();
      if (bad && bad.n) add('Order details', false, `${bad.n} order(s) saved without a date, customer or total: ${bad.nos}.`, 'Ask Claude to re-read those order emails, or paste them into the app (Order intake).');
      else add('Order details', true, 'Every saved order has its date, customer and total.');
    } catch (e) { /* web_orders not migrated */ }
    const last = await env.DB.prepare('SELECT MAX(received_at) last FROM intake_events WHERE user_id = ?').bind(userId).first();
    const lastAt = last && last.last ? Date.parse(last.last.replace(' ', 'T') + 'Z') : 0;
    const days = lastAt ? (Date.now() - lastAt) / 864e5 : Infinity;
    if (days > QUIET_DAYS) {
      add('Order emails arriving', false,
        lastAt ? `No order email has reached the app for ${Math.floor(days)} days (last ${last.last} UTC).` : 'No order email has ever reached the app.',
        'If pctires.ca has had orders since then, check the Gmail forwarding filter in the Postma Contracting inbox.');
    } else {
      add('Order emails arriving', true, 'Last order email ' + (last.last || '') + ' UTC.');
    }
  } catch (e) {
    add('Order intake', false, 'Could not read the intake log: ' + e.message);
  }

  // 5. Stripe read-only key (Phase 1: payouts into the Bank tab)
  await checkStripe(env, add);

  return finish(env, checks);
}

// Uses STRIPE_READ_KEY (a restricted key with Read on Balance, Charges and
// Refunds, PaymentIntents, Payouts). Never logs or returns the key itself.
async function checkStripe(env, add) {
  const key = env.STRIPE_READ_KEY;
  const fix = 'In Stripe, Developers → API keys, make a restricted key with Read on Balance, Charges and Refunds, PaymentIntents and Payouts. Save it in Cloudflare as the secret STRIPE_READ_KEY on the aibookkeeper-order-intake Worker.';
  if (!key) { add('Stripe connection', false, 'No Stripe key is saved, so payouts cannot be read.', fix); return; }
  if (/^sk_/.test(key)) {
    add('Stripe connection', false, 'The saved Stripe key is a full-access secret key. The bookkeeper only needs a read-only key.', 'Delete STRIPE_READ_KEY in Cloudflare and save a restricted (rk_) key instead. ' + fix);
    return;
  }
  const get = (path) => fetch('https://api.stripe.com/v1/' + path, { headers: { Authorization: 'Bearer ' + key } })
    .then(async r => ({ status: r.status, body: await r.json().catch(() => ({})) }));
  try {
    const [payouts, txns] = await Promise.all([get('payouts?limit=1'), get('balance_transactions?limit=1')]);
    const bad = [payouts, txns].find(x => x.status !== 200);
    if (bad) {
      const msg = bad.body && bad.body.error ? bad.body.error.message : ('HTTP ' + bad.status);
      add('Stripe connection', false, (bad.status === 401 ? 'Stripe rejected the key: ' : 'Stripe refused a read: ') + msg, fix);
      return;
    }
    const p = payouts.body.data && payouts.body.data[0];
    const detail = p
      ? `Read-only key works. Latest payout $${(p.amount / 100).toFixed(2)} arriving ${new Date(p.arrival_date * 1000).toISOString().slice(0, 10)} (${p.status}).`
      : 'Read-only key works. No payouts yet.';
    add('Stripe connection', true, detail);
  } catch (e) {
    add('Stripe connection', false, 'Could not reach Stripe: ' + e.message);
  }
}

async function finish(env, checks) {
  const ok = checks.every(c => c.ok);
  const result = { ok, at: new Date().toISOString(), checks };
  let previousOk = true;
  try {
    const prev = await env.DB.prepare('SELECT ok FROM health_checks ORDER BY id DESC LIMIT 1').first();
    if (prev) previousOk = !!prev.ok;
    await env.DB.prepare('INSERT INTO health_checks (ok, detail) VALUES (?, ?)').bind(ok ? 1 : 0, JSON.stringify(checks)).run();
  } catch (e) {
    console.warn('health_checks write failed (run migration 0006?)', e.message);
  }
  result.previousOk = previousOk;
  result.shouldEmail = !ok || !previousOk;   // every failing run, plus the first good run after a failure
  return result;
}

/** Plain-text email body for a health result. */
export function healthEmail(result) {
  const failing = result.checks.filter(c => !c.ok);
  const subject = result.ok
    ? 'AI Bookkeeper: working again'
    : `AI Bookkeeper problem: ${failing.map(c => c.name).join(', ')}`;
  const lines = [];
  if (result.ok) {
    lines.push('Everything the daily check looks at is working again.', '');
  } else {
    lines.push('The daily check found a problem with the bookkeeping app.', '');
    for (const c of failing) {
      lines.push('PROBLEM: ' + c.name, '  ' + c.detail);
      if (c.fix) lines.push('  What to do: ' + c.fix);
      lines.push('');
    }
  }
  lines.push('All checks:');
  for (const c of result.checks) lines.push(`  ${c.ok ? 'OK     ' : 'PROBLEM'}  ${c.name}: ${c.detail}`);
  lines.push('', 'Checked ' + result.at + ' (UTC). This email comes from the order-intake Worker on aibookkeeper.ca.');
  return { subject, text: lines.join('\n') };
}
