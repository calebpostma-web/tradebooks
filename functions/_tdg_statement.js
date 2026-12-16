// ════════════════════════════════════════════════════════════════════
// TDG STATEMENT OF ACCOUNT (monthly PDF from no_reply@tirediscountergroup.ca)
//
// TDG charges the Amex when an order is placed. When an order can't ship,
// TDG keeps the money as a "Customer Deposit" (a credit on the account)
// instead of refunding the card. The monthly statement is where that shows:
// a negative balance = TDG owes PC Tires.
//
// The PDF's text is drawn with embedded fonts (Identity-H), so it is read
// through each font's ToUnicode map. No PDF library: works in the Worker.
// ════════════════════════════════════════════════════════════════════

const latin1 = bytes => { let s = ''; for (let i = 0; i < bytes.length; i += 8192) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 8192)); return s; };

async function inflate(bytes) {
  const ds = new DecompressionStream('deflate');
  const w = ds.writable.getWriter(); w.write(bytes); w.close();
  return new Uint8Array(await new Response(ds.readable).arrayBuffer());
}

/** Text lines of a simple PDF (one string per text run), using the fonts' ToUnicode maps. */
export async function pdfTextLines(bytes, { maxStreams = Infinity } = {}) {
  const s = latin1(bytes);
  const objs = {};
  for (const m of s.matchAll(/(\d+) 0 obj\s*<<((?:(?!endobj)[^])*?)>>\s*stream\r?\n/g)) {
    const start = m.index + m[0].length;
    const len = +((m[2].match(/\/Length (\d+)/) || [])[1] || 0);
    objs[m[1]] = { dict: m[2], start, len };
  }
  const read = async id => latin1(/FlateDecode/.test(objs[id].dict) ? await inflate(bytes.subarray(objs[id].start, objs[id].start + objs[id].len)) : bytes.subarray(objs[id].start, objs[id].start + objs[id].len));
  // font object → ToUnicode map
  const fontMap = {};
  for (const m of s.matchAll(/(\d+) 0 obj\s*<<\/Type\/Font((?:(?!endobj)[^])*?)ToUnicode (\d+) 0 R/g)) {
    if (!objs[m[3]]) continue;
    const cm = await read(m[3]);
    const map = {};
    for (const sec of cm.matchAll(/beginbfchar([^]*?)endbfchar/g))
      for (const b of sec[1].matchAll(/<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>/g)) map[b[1].toUpperCase()] = String.fromCharCode(parseInt(b[2], 16));
    for (const sec of cm.matchAll(/beginbfrange([^]*?)endbfrange/g))
      for (const r of sec[1].matchAll(/<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>/g)) {
        const a = parseInt(r[1], 16), z = parseInt(r[2], 16), u = parseInt(r[3], 16);
        for (let k = a; k <= z; k++) map[k.toString(16).toUpperCase().padStart(r[1].length, '0')] = String.fromCharCode(u + k - a);
      }
    fontMap[m[1]] = map;
  }
  // resource name (/R3) → font object
  const res = {};
  for (const m of s.matchAll(/\/Font\s*<<([^>]*)>>/g)) for (const f of m[1].matchAll(/\/(\w+)\s+(\d+) 0 R/g)) res[f[1]] = fontMap[f[2]] || {};
  // page content streams
  const contents = [];
  for (const m of s.matchAll(/\/Contents\s*(?:\[([^\]]*)\]|(\d+) 0 R)/g)) {
    const ids = m[2] ? [m[2]] : [...m[1].matchAll(/(\d+) 0 R/g)].map(x => x[1]);
    for (const id of ids) if (objs[id] && contents.length < maxStreams) contents.push(id);
  }
  const lines = [];
  for (const id of contents) {
    const c = await read(id);
    let font = {}, cur = '';
    for (const t of c.matchAll(/\/(\w+)\s+[\d.]+\s+Tf|<([0-9A-Fa-f]+)>\s*Tj|\[((?:[^\]])*)\]\s*TJ|\(((?:\\.|[^)])*)\)\s*Tj|\b(T\*|Td|TD|Tm|ET)\b/g)) {
      if (t[1]) font = res[t[1]] || {};
      else if (t[2] || t[3]) {
        const hexes = t[2] ? [t[2]] : [...t[3].matchAll(/<([0-9A-Fa-f]+)>/g)].map(x => x[1]);
        for (const h of hexes) { const w = h.length % 4 === 0 && Object.keys(font)[0]?.length === 4 ? 4 : 2; for (let i = 0; i < h.length; i += w) cur += font[h.slice(i, i + w).toUpperCase()] || ''; }
        if (t[3]) for (const lit of t[3].matchAll(/\(((?:\\.|[^)])*)\)/g)) cur += lit[1];
      } else if (t[4] != null) cur += t[4];
      else if (t[5]) { if (cur.trim()) lines.push(cur.trim()); cur = ''; }
    }
    if (cur.trim()) lines.push(cur.trim());
  }
  return lines;
}

const MON = { Jan: '01', Feb: '02', Mar: '03', Apr: '04', May: '05', Jun: '06', Jul: '07', Aug: '08', Sep: '09', Oct: '10', Nov: '11', Dec: '12' };
const num = x => parseFloat(String(x).replace(/,/g, ''));
const isAmt = x => /^-?[\d,]+\.\d{2}$/.test(x);
const usDate = x => { const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(x); return m ? `${m[3]}-${m[1].padStart(2, '0')}-${m[2].padStart(2, '0')}` : null; };

/** { ok, date, account, balance, aging, docs: [{ type, date, number, description, amount, owing }] } */
export function parseTdgStatementLines(lines) {
  const at = label => { const i = lines.findIndex(l => l.replace(/\s+/g, ' ').toUpperCase() === label); return i >= 0 ? lines[i + 1] : null; };
  const dm = lines.map(l => /^(\d{4}) ([A-Z][a-z]{2}) (\d{1,2})$/.exec(l)).find(Boolean);
  const date = dm ? `${dm[1]}-${MON[dm[2]]}-${dm[3].padStart(2, '0')}` : null;
  // Aging row: Over 90 | Over 60 | Over 30 | Current | Future | Account Balance (the six amounts after the headings)
  const ai = lines.indexOf('Account Balance');
  const ag = ai >= 0 ? lines.slice(ai + 1, ai + 7) : [];
  const aging = ag.length === 6 && ag.every(isAmt) ? { over90: num(ag[0]), over60: num(ag[1]), over30: num(ag[2]), current: num(ag[3]), future: num(ag[4]) } : null;
  const total = aging ? ag[5] : [at('TOTAL OWING:'), at('AMOUNT OWING:')].find(x => x && isAmt(x));
  if (!date || total == null) return { ok: false, error: 'Not a TDG statement the app can read' };
  const docs = [];
  const start = lines.indexOf('Outstanding');
  for (let i = start + 1; i < lines.length - 2; i++) {
    const d = usDate(lines[i + 1]);
    if (!d || !/^[A-Z]{2,4}\d{3,}$/.test(lines[i + 2])) continue;
    const row = { type: lines[i], date: d, number: lines[i + 2], description: '', amount: null, owing: null };
    let j = i + 3; const amts = [];
    while (j < lines.length && !(usDate(lines[j + 1] || '') && /^[A-Z]{2,4}\d{3,}$/.test(lines[j + 2] || '')) && !/^Total\b/.test(lines[j])) {
      if (isAmt(lines[j])) amts.push(num(lines[j])); else if (!usDate(lines[j]) && !row.description) row.description = lines[j] === '- None -' ? '' : lines[j];
      j++;
    }
    row.amount = amts[0] ?? null; row.owing = amts[1] ?? amts[0] ?? null;
    docs.push(row); i = j - 1;
  }
  return { ok: true, date, account: (lines.find(l => /^\d{5,7}$/.test(l)) || null), balance: num(total), aging, docs };
}

export async function parseTdgStatementPdf(bytes) {
  try { return parseTdgStatementLines(await pdfTextLines(bytes)); }
  catch (e) { return { ok: false, error: 'Could not read the PDF: ' + e.message }; }
}

export function isTdgStatementEmail(subject, from) {
  return /tirediscountergroup\.ca/i.test(from || '') && /statement of account/i.test(subject || '') ||
    /Tire Discounter Group\s*-\s*Statement of Account/i.test(subject || '');
}

export async function saveTdgStatement(env, st, filename) {
  await env.DB.prepare(`INSERT INTO tdg_statements (stmt_date, balance, aging, docs, filename) VALUES (?1,?2,?3,?4,?5)
    ON CONFLICT(stmt_date) DO UPDATE SET balance = excluded.balance, aging = excluded.aging, docs = excluded.docs, filename = excluded.filename, received_at = datetime('now')`)
    .bind(st.date, st.balance, st.aging ? JSON.stringify(st.aging) : null, JSON.stringify(st.docs), filename || null).run();
}
