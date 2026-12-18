// ════════════════════════════════════════════════════════════════════
// The kids' hours page (aibookkeeper.ca/hours?k=<private link>).
//
// The kids have Chromebooks and no phones. They open one private link,
// tap their name, the day, how long and what they did. The entry waits in
// D1 `kid_hours` until Caleb or Andrea OK it (Payroll → Work Log, or the
// phone app); an OK copies it into the 📝 Work Log tab, which pay runs read.
// The page has no sign-in: the link itself is the key, it can only add
// hours for the children on the payroll roster, and nothing it adds counts
// for pay until a parent says so.
// ════════════════════════════════════════════════════════════════════

export const HOUR_TASKS = [
  ['shop', 'Cleaned the shop'],
  ['showroom', 'Cleaned the showroom'],
  ['garbage', 'Emptied the garbage'],
  ['snacks', 'Put out the snacks'],
  ['organize', 'Organized / put things away'],
  ['video', 'Was in a video or helped make one'],
];
const TASK_LABEL = Object.fromEntries(HOUR_TASKS);

export const HOURS_BACK_DAYS = 14;     // how far back a kid may enter a day
export const HOURS_MAX_ENTRY = 8;      // hours in one entry
export const HOURS_MAX_DAY = 10;       // hours in one day, all entries

/** Today's date in Toronto, YYYY-MM-DD (the server runs on UTC). */
export function torontoToday(now = new Date()) {
  return new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Toronto', year: 'numeric', month: '2-digit', day: '2-digit' }).format(now);
}

export function addDays(ymd, n) {
  const d = new Date(ymd + 'T00:00:00Z');
  d.setUTCDate(d.getUTCDate() + n);
  return d.toISOString().slice(0, 10);
}

function randomToken() {
  const a = new Uint8Array(21);
  crypto.getRandomValues(a);
  const abc = 'abcdefghijkmnpqrstuvwxyzABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  return Array.from(a, b => abc[b % abc.length]).join('');
}

/** The private link's key for these books; made on first use. `fresh` replaces it (the old link stops working). */
export async function hoursToken(env, userId, fresh = false) {
  const key = 'hours_link:' + userId;
  if (!fresh) {
    const row = await env.DB.prepare('SELECT value FROM app_settings WHERE key = ?1').bind(key).first();
    if (row && row.value) return row.value;
  }
  const t = randomToken();
  await env.DB.prepare('INSERT OR REPLACE INTO app_settings (key, value) VALUES (?1, ?2)').bind(key, t).run();
  return t;
}

/** Whose books a link key opens, or null. */
export async function userForHoursToken(env, k) {
  const t = String(k || '').trim();
  if (!/^[A-Za-z0-9]{16,40}$/.test(t)) return null;
  const row = await env.DB.prepare("SELECT key FROM app_settings WHERE value = ?1 AND key LIKE 'hours_link:%'").bind(t).first();
  if (!row) return null;
  const id = parseInt(String(row.key).split(':')[1], 10);
  return Number.isFinite(id) ? id : null;
}

export async function rosterFor(env, userId) {
  try {
    const row = await env.DB.prepare('SELECT employees FROM profiles WHERE user_id = ?1').bind(userId).first();
    const list = row && row.employees ? JSON.parse(row.employees) : [];
    return Array.isArray(list) ? list : [];
  } catch (e) { return []; }
}

/** The children on the roster: the only people the hours page can log for. */
export function kidsOf(roster) {
  return roster.filter(e => e && e.active !== false && e.relationship === 'child');
}

export const firstName = name => String(name || '').trim().split(/\s+/)[0] || '';

/**
 * Check one entry from the page. Returns { ok, error } or { ok, date, hours, tasks, note }.
 * `tasks` comes back as the plain words that go in the Work Log.
 */
export function checkHoursEntry(body, today) {
  const date = String(body.date || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || new Date(date + 'T00:00:00Z').toISOString().slice(0, 10) !== date) {
    return { ok: false, error: 'Pick the day you worked.' };
  }
  if (date > today) return { ok: false, error: 'That day has not happened yet.' };
  if (date < addDays(today, -HOURS_BACK_DAYS)) {
    return { ok: false, error: `That is more than ${HOURS_BACK_DAYS} days ago. Ask Dad or Mom to add it.` };
  }
  const minutes = Math.round(Number(body.minutes));
  if (!Number.isFinite(minutes) || minutes < 15 || minutes % 15 !== 0) return { ok: false, error: 'Pick how long you worked.' };
  if (minutes > HOURS_MAX_ENTRY * 60) return { ok: false, error: `More than ${HOURS_MAX_ENTRY} hours at once? Ask Dad or Mom to add it.` };
  const picked = (Array.isArray(body.tasks) ? body.tasks : []).map(String).filter(t => TASK_LABEL[t]);
  const other = String(body.other || '').replace(/\s+/g, ' ').trim().slice(0, 120);
  if (!picked.length && !other) return { ok: false, error: 'Pick what you did.' };
  const words = [...new Set(picked)].map(t => TASK_LABEL[t]);
  if (other) words.push(other);
  return { ok: true, date, hours: Math.round(minutes / 60 * 100) / 100, tasks: words.join('; '), note: '' };
}

export function hoursWords(h) {
  const m = Math.round(h * 60);
  const hh = Math.floor(m / 60), mm = m % 60;
  if (!hh) return mm + ' min';
  return hh + (hh === 1 ? ' hour' : ' hours') + (mm ? ' ' + mm + ' min' : '');
}
