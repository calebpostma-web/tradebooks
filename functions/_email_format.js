// How our emails read (Caleb, Dec 11: "make the emails read nice").
// The Ask box answers in markdown (tables, **bold**, lists); the weekly email is plain text with padded columns.
// emailHtml() turns either into simple HTML that Gmail shows well on a phone; emailPlain() is the text fallback.

const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const inline = s => esc(s)
  .replace(/\*\*([^*\n]+)\*\*/g, '<b>$1</b>')
  .replace(/`([^`\n]+)`/g, '$1')
  .replace(/\[([^\]\n]+)\]\((https?:\/\/[^\s)]+)\)/g, '<a href="$2">$1</a>')
  .replace(/(^|[\s(])(https?:\/\/[^\s<)]+)/g, '$1<a href="$2">$2</a>');

const isRow = l => /^\s*\|.*\|\s*$/.test(l);
const isRule = l => /^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?\s*$/.test(l) && l.includes('-');
const cells = l => l.trim().replace(/^\||\|$/g, '').split('|').map(c => c.trim());
const numeric = c => /^[-−(]?\$?[\d,]+(\.\d+)?%?\)?$/.test(c.replace(/\*\*/g, ''));

/** Split text into blocks: { type: 'table', head, rows } | { type: 'lines', lines } */
function blocks(text) {
  const lines = String(text || '').replace(/\r/g, '').split('\n');
  const out = [];
  let cur = null;
  for (let i = 0; i < lines.length; i++) {
    if (isRow(lines[i]) && isRule(lines[i + 1] || '')) {
      const head = cells(lines[i]); const rows = [];
      i += 2;
      while (i < lines.length && isRow(lines[i])) { rows.push(cells(lines[i])); i++; }
      i--;
      out.push({ type: 'table', head, rows }); cur = null;
      continue;
    }
    if (!cur) { cur = { type: 'lines', lines: [] }; out.push(cur); }
    cur.lines.push(lines[i]);
  }
  return out;
}

export function emailHtml(text) {
  const parts = [];
  for (const b of blocks(text)) {
    if (b.type === 'table') {
      const right = b.head.map((_, c) => b.rows.length > 0 && b.rows.every(r => !r[c] || numeric(r[c])));
      const td = (v, c, head) => `<t${head ? 'h' : 'd'} style="padding:5px 10px;border-bottom:1px solid #ddd;text-align:${right[c] ? 'right' : 'left'};${head ? 'background:#f3f3f3;' : ''}vertical-align:top">${inline(v || '')}</t${head ? 'h' : 'd'}>`;
      parts.push(`<table cellspacing="0" cellpadding="0" style="border-collapse:collapse;font-size:14px;margin:8px 0">`
        + `<tr>${b.head.map((v, c) => td(v, c, true)).join('')}</tr>`
        + b.rows.map(r => `<tr>${b.head.map((_, c) => td(r[c], c, false)).join('')}</tr>`).join('') + '</table>');
      continue;
    }
    const L = b.lines; const html = [];
    for (let i = 0; i < L.length; i++) {
      const l = L[i];
      if (!l.trim()) { html.push('<div style="height:10px"></div>'); continue; }
      const h = /^\s{0,3}#{1,4}\s+(.*)$/.exec(l);
      if (h) { html.push(`<div style="font-weight:bold;font-size:15px;margin:10px 0 4px">${inline(h[1])}</div>`); continue; }
      if (/^\s*([-=_*])\1{2,}\s*$/.test(l)) { html.push('<hr style="border:0;border-top:1px solid #ccc;margin:8px 0">'); continue; }
      if (/^\s*>/.test(l)) { html.push(`<div style="color:#777;border-left:3px solid #ccc;padding-left:8px">${inline(l.replace(/^\s*>\s?/, '')) || '&nbsp;'}</div>`); continue; }
      const li = /^(\s*)([-*•]|\d+[.)])\s+(.*)$/.exec(l);
      if (li) { html.push(`<div style="margin:2px 0 2px ${12 + Math.min(li[1].length, 8) * 6}px;text-indent:-12px;padding-left:12px">${/\d/.test(li[2]) ? esc(li[2]) : '•'} ${inline(li[3])}</div>`); continue; }
      // a padded column line (our own plain-text lists): keep the columns lined up
      if (/^\s{2,}\S/.test(l) && /\S\s{2,}\S/.test(l)) { html.push(`<div style="font-family:Consolas,Menlo,monospace;font-size:12px;white-space:pre">${esc(l)}</div>`); continue; }
      html.push(`<div style="margin:2px 0;${/^\s+/.test(l) ? 'padding-left:' + Math.min(/^\s+/.exec(l)[0].length, 8) * 6 + 'px' : ''}">${inline(l.trim())}</div>`);
    }
    parts.push(html.join(''));
  }
  return `<div style="font-family:Arial,Helvetica,sans-serif;font-size:15px;line-height:1.45;color:#222;max-width:680px">${parts.join('')}</div>`;
}

/** Plain-text fallback: no asterisks or pipes, a table becomes one line per row. */
export function emailPlain(text) {
  const out = [];
  const clean = s => String(s).replace(/\*\*([^*\n]+)\*\*/g, '$1').replace(/`([^`\n]+)`/g, '$1').replace(/\[([^\]\n]+)\]\((https?:\/\/[^\s)]+)\)/g, '$1 ($2)');
  for (const b of blocks(text)) {
    if (b.type === 'table') {
      for (const r of b.rows) out.push('  ' + r.map((v, c) => (c === 0 || !b.head[c] ? '' : b.head[c] + ': ') + clean(v || '')).filter(Boolean).join(' · '));
      continue;
    }
    for (const l of b.lines) out.push(clean(l).replace(/^\s{0,3}#{1,4}\s+/, ''));
  }
  return out.join('\n');
}
