// ════════════════════════════════════════════════════════════════════
// HOUSEHOLD BOOKS (Caleb, Dec 8 2026)
//
// The family's personal accounts (chequing, savings, cards, loans), kept
// 100% apart from the corporation: own tables (hh_*), own sheet, own page.
// Nothing here writes to the business tables, with one deliberate bridge:
// household bills the company claims for home office go into home_bills
// (Andrea's Home Office sheet), linked to the statement line they came from.
//
// What it gives:
//   1. Home office bills found automatically (Enbridge, Hydro One, …)
//   2. Money between the company and the household, matched both sides
//   3. Personal tax items by calendar year and person (donations, medical …)
//   4. Where the household money goes, by month and category
// ════════════════════════════════════════════════════════════════════

const r2 = n => Math.round(n * 100) / 100;

// key: [label, group, home-office kind (home_bills.kind) or null]
// groups: home (home office bills, also living costs), company, tax, living, income, move
export const HH_CATS = {
  enbridge:    ['Enbridge Gas', 'home', 'Enbridge Gas'],
  hydro:       ['Hydro One', 'home', 'Hydro One'],
  entegrus:    ['Entegrus', 'home', 'Entegrus'],
  propTax:     ['Property tax', 'home', 'Property Tax'],
  homeIns:     ['Home insurance', 'home', 'Home insurance'],
  carIns:      ['Car insurance', 'home', 'Car insurance'],
  internet:    ['Internet', 'home', 'Internet'],
  mortgage:    ['Mortgage payment', 'home', null],          // interest part comes from the mortgage statement

  payFromCo:   ['Pay from the company', 'company', null],
  coRepaid:    ['Company paid us back (loan / expenses)', 'company', null],
  toCo:        ['Money put into the company', 'company', null],
  coExpense:   ['Company cost paid personally (company owes us)', 'company', null],
  dividend:    ['Dividend', 'company', null],
  investIncome:['Income from holding companies / investments', 'income', null],

  donation:    ['Donation (needs official receipt)', 'tax', null],
  medical:     ['Medical / dental / glasses', 'tax', null],
  rrsp:        ['RRSP contribution', 'tax', null],
  fhsa:        ['FHSA contribution', 'tax', null],
  childcare:   ['Childcare', 'tax', null],
  tuition:     ['Tuition (college / university)', 'tax', null],
  schoolTuition:['Private school tuition (Chatham Christian)', 'tax', null],
  craPersonal: ['CRA personal tax (paid or refund)', 'tax', null],

  groceries:   ['Groceries', 'living', null],
  dining:      ['Restaurants / takeout', 'living', null],
  fuel:        ['Fuel', 'living', null],
  vehicle:     ['Vehicle (repairs, licence, parts)', 'living', null],
  household:   ['Household & home repair', 'living', null],
  kids:        ['Kids & school', 'living', null],
  clothing:    ['Clothing', 'living', null],
  personal:    ['Health & personal care', 'living', null],
  phone:       ['Cell phones', 'living', null],
  subs:        ['Subscriptions & apps', 'living', null],
  fun:         ['Entertainment & hobbies', 'living', null],
  travel:      ['Travel', 'living', null],
  gifts:       ['Gifts', 'living', null],
  lifeIns:     ['Life / other insurance', 'living', null],
  bankFees:    ['Bank fees & card interest', 'living', null],
  investFees:  ['RRSP / investment account fees', 'living', null],
  cash:        ['Cash withdrawn', 'living', null],
  tfsa:        ['TFSA / savings / investing', 'living', null],
  otherOut:    ['Other spending', 'living', null],
  paidBack:    ['Buying for family / friends (paid out and paid back)', 'living', null],
  tools:       ['Tools & equipment parts', 'living', null],
  taxPrep:     ['Personal tax prep (MNP)', 'living', null],

  benefits:    ['Government benefits (CCB, GST credit …)', 'income', null],
  jobPay:      ['Pay from a job outside our company (take-home)', 'income', null],
  otherIn:     ['Other money in', 'income', null],

  transfer:    ['Between our own accounts / card payment', 'move', null],

  investOut:   ['Money invested (private investments)', 'invest', null],
  capReturn:   ['Investment payout: return of capital', 'invest', null],
};
export const HH_GROUPS = { home: 'Home office bills', company: 'Company ↔ household', tax: 'Tax items', living: 'Living costs', income: 'Money in', invest: 'Investments', move: 'Moving our own money' };
// Bills that charge HST: estimate 13/113 until the bill is checked (Andrea's sheet: "Need invoices to confirm HST")
const HST_HOME = new Set(['Enbridge Gas', 'Hydro One', 'Entegrus', 'Internet']);

// [pattern, category] or [pattern, null, [choices]] = ask, with these suggestions first
const RULES = [
  [/PAYMENT RECEIVED|PAYMENT - THANK YOU|^PAYMENT BMO|BILL PAYMENT, PC MC|PC MC\b|AUTOMATIC OVERDRAFT|STANDING ORDER, \d{4}#|^TRANSFER, \d{4}-|USD TFR|E-TRANSFER - OUT ANDREA|AMEX\s*(BILL|PMT|PAYMENT)|AMERICAN EXPRESS|MASTERCARD (PAYMENT|PMT)|VISA (PAYMENT|PMT)|TRANSFER (TO|FROM) (DEPOSIT |SAVINGS |CHEQUING )?ACC|ONLINE TRANSFER|TF\s+\d{4}|BMO MC|CREDIT CARD PAYMENT/i, 'transfer'],
  [/PAY(PAL)?\s*(BALANCE\s*)?WITH POINTS/i, 'otherIn'],
  // Caleb, Dec 8: Pier 4, CSS Lankin, NAHF, Factory Capital, 150 Hughson = private investments paying back capital
  [/AMEX BILL PYMT/i, 'transfer'],
  [/LANKIN APAR INT/i, null, ['investIncome', 'capReturn']],
  [/PIER 4|CSS LANKIN|NAHF REAL|FACTORY CAPITAL|HUGHSON/i, 'capReturn'],
  [/DIV\/DIV|HOLDING|\bLP\b|REAL ESTAT|APAR\b|MSP\/DIV/i, null, ['capReturn', 'investIncome', 'dividend', 'payFromCo', 'otherIn']],
  [/WIRE (PYMT|PYM|PAYMENT)/i, null, ['investOut', 'capReturn', 'transfer', 'toCo', 'otherOut']],
  [/WIRE (COMM|HANDLING)|HANDLING CHG/i, 'bankFees'],
  [/CHATHAM CHR/i, 'schoolTuition'],
  [/DON\/DON/i, null, ['donation', 'kids']],
  [/TSI INTERNET/i, 'internet'],
  [/EQUITABLE LIFE INS/i, 'lifeIns'],
  [/SALUS|\bINS\/ASS\b|MUTUAL INS/i, null, ['homeIns', 'carIns', 'lifeIns']],
  [/MNP LLP/i, 'taxPrep'],                 // Caleb, Dec 8: personal tax prep
  [/ACCOUNTING|CHARTERED/i, null, ['taxPrep', 'coExpense', 'otherOut']],
  [/PODOLINSKY/i, 'tools'],
  [/GEMEOS/i, 'investOut'],
  [/PAIN COURT MARKET|MERCATO|PC EXPRESS|RCSS|NO FRI|BAYVIEW MARKET|MEAT PACK|BUTCHER|BAKERY|FARM MARKET/i, 'groceries'],
  [/\bDR\.?\s|ORAL AND|DENT\b|DENTI|EXTRAORDINARY LIFE|FELIX HEALTH|OPTICAL|PHYSIOTHER/i, 'medical'],
  [/VALUE VILLAGE|REITMANS|ATHLETA|MANMADE|OLD NAVY/i, 'clothing'],
  [/AIRLINES|NOVOTEL|ONTPARK|ONTARIO PARKS/i, 'travel'],
  [/KEBAP|HEALTHY HABIT|INDUSTRY \d/i, 'dining'],
  [/BELL MEDIA|GRAMMARLY|ROKU/i, 'subs'],
  [/CHICK-FIL-A|POPEYES|KFC|TACO|BURRITO|SMOKE'S|MARY BROWN/i, 'dining'],
  [/SEPHORA|NAILS|BEAUTY|ESTHE|SALON|BARBER|HAIR/i, 'personal'],
  [/BIOPED|SPINE|ORTHOTIC/i, 'medical'],
  [/DUTY FREE/i, 'travel'],
  [/SERVICE FEE/i, 'bankFees'],
  [/\bMTO\b/i, 'vehicle'],
  [/SUPPLEMENTARY CARD FEE|CARD FEE/i, 'bankFees'],
  [/LAWN & GARDEN|GLASS LTD/i, 'household'],
  [/OLYMPIA TRUST/i, 'investFees'],           // Caleb, Dec 8: fees for running the RRSP account, not contributions
  [/MATTS? PAPER/i, 'groceries'],             // bulk / Kirkland store
  [/SHOPPERS DRUG/i, 'personal'],             // both; prescriptions are claimed from the pharmacy's yearly printout
  [/SOCC\b|SOCCER/i, 'kids'],
  [/CANADA-ESSENTIAL|INCOMING; CANADA\b/i, 'benefits'],
  [/ENBRIDGE/i, 'enbridge'], [/HYDRO ONE/i, 'hydro'], [/ENTEGRUS/i, 'entegrus'],
  // Andrea's hospital pay lands at Libro as "Pre-Authorized Credit; CHATHAM-KENT" (matched her pay stub to the cent, Dec 18)
  [/PRE-?AUTHORIZED CREDIT; CHATHAM-KENT/i, 'jobPay'],
  // Property tax only: "Chatham Kent Home Hardware" and the Cultural Centre are not the tax bill
  [/CHATHAM[- ]?KENT TAX|MUNICIPALITY OF CHAT|CK TAXES|PROPERTY TAX/i, 'propTax'],
  [/COGECO|STARLINK|XPLORNET|EASTLINK|NEXICOM|EXECULINK|TBAYTEL|WIGHTMAN/i, 'internet'],
  [/MORTGAGE|\bMTG\b/i, 'mortgage'],
  [/POSTMA CONTRACTING|\bPCI\b|POSTMA HEATING/i, null, ['payFromCo', 'coRepaid', 'toCo', 'coExpense', 'dividend']],
  [/PAYROLL|PAY DEPOSIT|DIRECT DEP/i, null, ['payFromCo', 'otherIn']],
  [/CANADA (CHILD|CCB)|\bCCB\b|GST ?CREDIT|GSTC|CAN(ADA)? RIT|FED(ERAL)? GOV|ONTARIO TRILLIUM|\bOTB\b|CLIMATE ACTION|CANADA CARBON/i, 'benefits'],
  [/CANADA REVENUE|\bCRA\b|RECEIVER GENERAL/i, 'craPersonal'],
  [/ZEHRS|FOOD BASICS|NO ?FRILLS|SOBEYS|FRESHCO|\bMETRO\b|FORTINOS|LOBLAWS|REAL CANADIAN|SUPERSTORE|WAL-?MART|COSTCO WHOLESALE|COSTCO #?\d|BULK BARN|FARM BOY|GIANT TIGER|FOODLAND|VALU-?MART/i, 'groceries'],
  [/ESSO|PETRO[- ]?CAN|\bSHELL\b|PIONEER|ULTRAMAR|HUSKY|CIRCLE K|MACEWEN|COSTCO GAS|CANADIAN TIRE GAS|CDN TIRE GAS|SUNOCO|MOBIL|FUEL/i, 'fuel'],
  [/TIM HORTONS|MCDONALD|STARBUCKS|SUBWAY|A\s?&\s?W\b|WENDY|BURGER KING|DAIRY QUEEN|PIZZA|DOMINO|HARVEY|SWISS CHALET|BOSTON PIZZA|EAST SIDE MARIO|MONTANA|KELSEY|DOORDASH|UBER\s?EATS|SKIP ?THE|SKIPTHEDISHES|RESTAURANT|GRILL|DINER|CAFE|COFFEE|SHAWARMA|SUSHI|WINGS/i, 'dining'],
  [/NETFLIX|SPOTIFY|DISNEY|CRAVE|APPLE\.COM|ITUNES|GOOGLE \*|YOUTUBE|PRIME VIDEO|AMAZON PRIME|AUDIBLE|PATREON|MICROSOFT\*|ADOBE|OPENAI|ANTHROPIC|CLAUDE\.AI/i, 'subs'],
  [/DENTAL|DENTIST|OPTOM|PHYSIO|CHIRO|MASSAGE THERAP|CLINIC|HOSPITAL|ORTHODONT|EYE ?CARE|LENSCRAFTERS|SPECSAVERS|AUDIOLOG|LAB(ORATORY)?\b|LIFELABS|DYNACARE/i, 'medical'],
  [/CHURCH|PARISH|DIOCESE|CATHOLIC|SHRINE|CANADAHELPS|UNITED WAY|SALVATION ARMY|RED CROSS|FOUNDATION|CHARIT/i, 'donation'],
  [/SERVICEONTARIO|SERVICE ONTARIO|MR\.? ?LUBE|JIFFY LUBE|MIDAS|CAR WASH|NAPA|PARTSOURCE|LORDCO|AUTO PARTS/i, 'vehicle'],
  [/HOME DEPOT|LOWE'?S|HOME HARDW|\bRONA\b|CANADIAN TIRE|CDN TIRE|IKEA|WAYFAIR|STRUCTUBE|\bLEON'?S\b|THE BRICK|PRINCESS AUTO|PEAVEY|\bTSC\b|KENT BUILDING|DOLLARAMA|DOLLAR TREE|BED BATH/i, 'household'],
  [/OLD NAVY|WINNERS|MARSHALLS|\bH\s?&\s?M\b|\bGAP\b|MARK'?S|SPORT ?CHEK|WALK-?ON|PAYLESS|SKECHERS|BOOTLEGGER|AMERICAN EAGLE|\bROOTS\b|LULULEMON|ARDENE|CHILDREN'?S PLACE|CARTER'?S|SHOE/i, 'clothing'],
  [/SCHOOL|SCHOLASTIC|DANCE|HOCKEY|SOCCER|SWIM|YMCA|\bARENA\b|REGISTRATION|CADETS|MINOR/i, 'kids'],
  [/CINEPLEX|LANDMARK|THEATRE|STEAM|PLAYSTATION|NINTENDO|XBOX|BOWL|GOLF|TICKETMASTER/i, 'fun'],
  [/AIR CANADA|WESTJET|PORTER|FLAIR|SUNWING|EXPEDIA|BOOKING\.COM|AIRBNB|HOTEL|MARRIOTT|HILTON|BEST WESTERN|HOLIDAY INN|VIA RAIL/i, 'travel'],
  [/ROGERS|BELL CANADA|BELL MOBILITY|\bBELL\b|TELUS|\bFIDO\b|KOODO|VIRGIN|FREEDOM MOBILE|CHATR|PUBLIC MOBILE/i, null, ['phone', 'internet']],
  [/SHOPPERS DRUG|REXALL|PHARMA|GUARDIAN|\bIDA\b|DRUG MART|PHARMACY/i, null, ['medical', 'personal']],
  [/CO-?OPERATORS|INTACT|AVIVA|ECONOMICAL|WAWANESA|DESJARDINS|TD INSURANCE|BELAIR|SONNET|GORE MUTUAL|MCDOUGALL INS|INSURANCE/i, null, ['homeIns', 'carIns', 'lifeIns']],
  [/SUN LIFE|MANULIFE|CANADA LIFE|EQUITABLE|RBC INSURANCE/i, null, ['lifeIns', 'medical', 'rrsp']],
  [/RRSP|WEALTHSIMPLE|QUESTRADE|INVESTORLINE|MUTUAL FUND|EDWARD JONES|\bTFSA\b|\bFHSA\b/i, null, ['rrsp', 'tfsa', 'fhsa']],
  [/DAYCARE|DAY CARE|CHILD ?CARE|BEFORE AND AFTER|EARLY LEARNING/i, 'childcare'],
  [/COLLEGE|UNIVERSITY|ST\.? CLAIR COLLEGE|FANSHAWE|WESTERN U|U OF W/i, null, ['tuition', 'kids']],
  [/SERVICE CHARGE|MONTHLY FEE|PLAN FEE|OVERDRAFT|\bNSF\b|ANNUAL FEE|INTEREST CHARGE|PURCHASE INTEREST|MEMBERSHIP FEE/i, 'bankFees'],
  [/\bATM\b|\bABM\b|CASH WITHDRAWAL|^WITHDRAWAL\b/i, 'cash'],
  [/AMAZON|AMZN/i, null, ['household', 'kids', 'clothing', 'personal', 'gifts', 'coExpense']],
  [/E-?TRANSFER|INTERAC/i, null, []],
];

/** Same vendor key the business side uses: the description without numbers, card noise and dates. */
export function hhVendorKey(desc) {
  return String(desc).toUpperCase().replace(/E-?TRANSFER\s+(SENT|RECEIVED|FROM|TO)?/g, 'ETRANSFER ')
    .replace(/[#*]?\d[\d\-/.]*/g, ' ').replace(/\b(ON|ONT|CA|CAN|CANADA|INC|LTD|THE)\b/g, ' ')
    .replace(/[^A-Z&' ]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 40);
}

const lastName = s => String(s || '').trim().split(/\s+/).slice(-1)[0];

/**
 * Every household line with its category.
 *   lines: hh_lines rows; choices: Map(line_id → hh_choices row) incl. 'vendor:<key>';
 *   accounts: Map(account → hh_accounts row); company: matches from companyLinks (Map line_id → pair)
 * Returns rows { id, date, account, accountLabel, desc, amount, cat, catLabel, group, person, how, pick, suggest, vendorKey, note }
 */
export function hhRows(lines, choices, accounts, company) {
  const out = [];
  for (const l of lines) {
    const acct = accounts.get(l.account) || {};
    const vk = hhVendorKey(l.description);
    const own = choices.get(l.id), vend = vk ? choices.get('vendor:' + vk) : null;
    let cat = null, how = '', suggest = [], note = '';
    if (own) { cat = own.category; how = 'picked'; note = own.note || ''; }
    else if (vend) { cat = vend.category; how = 'vendor'; }
    else {
      const co = company && company.get(l.id);
      if (co) { cat = co.cat; how = 'company'; note = co.note; }
      else {
        for (const [re, c, opts] of RULES) {
          if (!re.test(l.description)) continue;
          if (c) { cat = c; how = 'rule'; }
          else suggest = opts;
          break;
        }
      }
    }
    // Money in can't be cash withdrawn (an ABM deposit): let Andrea say what it was
    if (how === 'rule' && cat === 'cash' && l.amount > 0) { cat = null; how = ''; suggest = ['otherIn', 'transfer']; }
    // E-transfers (not to/from ourselves) = Andrea buying and picking things up for family / friends, and them paying her back (Caleb, Dec 8)
    if (!cat && /E-?TRANSFER|INTERAC/i.test(l.description) && !/POSTMA/i.test(l.description)) { cat = 'paidBack'; how = 'rule'; }
    // Salus Mutual has all our insurance: early-month payment = home, ~20th = car (as on Andrea's Q2 home office sheet)
    if (!cat && l.amount < 0 && /SALUS/i.test(l.description)) { cat = +String(l.line_date).slice(8, 10) <= 14 ? 'homeIns' : 'carIns'; how = 'rule'; }
    // A money-in line can't be a purchase category (refunds aside): keep it, but a rule-placed one is a guess
    const def = cat && HH_CATS[cat];
    const person = (own && own.person) || (l.card && /CALEB/i.test(l.card) ? 'Caleb' : l.card && /ANDREA/i.test(l.card) ? 'Andrea' : acct.owner || 'Joint');
    out.push({
      id: l.id, date: l.line_date, account: l.account, accountLabel: acct.label || l.account, desc: l.description, amount: r2(l.amount),
      cat, catLabel: def ? def[0] : '', group: def ? def[1] : '', homeKind: def ? def[2] : null,
      person, how, pick: !cat, suggest, vendorKey: vk, note,
    });
  }
  return out.sort((a, b) => a.date.localeCompare(b.date) || a.account.localeCompare(b.account));
}

/**
 * Match household lines with the company's: the same money seen from both sides
 * (company pays Andrea $1,000 → household gets $1,000 within a few days).
 *   bizLines: business statement_lines (BMO) whose description names Postma/Andrea/Caleb, plus
 *             e-transfers to/from Andrea or Caleb (from the etransfers table), as { id, date, amount (+in to company), desc, payroll }
 * Returns { byHousehold: Map(hh line id → { cat, note, biz }), pairs, onlyCompany, onlyHousehold }
 */
export function companyLinks(hhLines, bizLines) {
  const used = new Set(), byHousehold = new Map(), pairs = [];
  const days = (a, b) => Math.abs(Date.parse(a) - Date.parse(b)) / 864e5;
  const cands = hhLines.filter(l => Math.abs(l.amount) >= 1).map(l => ({ ...l, date: l.line_date }));
  for (const b of [...bizLines].sort((x, y) => x.date.localeCompare(y.date))) {
    // company money out (−) = household money in (+), and the reverse
    const want = r2(-b.amount);
    let best = null;
    for (const h of cands) {
      if (used.has(h.id) || r2(h.amount) !== want || days(h.date, b.date) > 4) continue;
      if (!best || days(h.date, b.date) < days(best.date, b.date)) best = h;
    }
    if (!best) continue;
    used.add(best.id);
    const cat = b.amount < 0 ? (b.payroll ? 'payFromCo' : 'coRepaid') : 'toCo';
    const note = `${b.amount < 0 ? 'Paid by' : 'Put into'} the company ${b.date} (${b.desc})`;
    byHousehold.set(best.id, { cat, note, biz: b });
    pairs.push({ biz: b, hh: best, cat });
  }
  const matchedBiz = new Set(pairs.map(p => p.biz.id));
  return {
    byHousehold, pairs,
    onlyCompany: bizLines.filter(b => !matchedBiz.has(b.id)),
    onlyHousehold: hhLines.filter(h => !used.has(h.id) && /POSTMA CONTRACTING|\bPCI\b/i.test(h.description)).map(h => ({ id: h.id, date: h.line_date, amount: h.amount, desc: h.description })),
  };
}

/** The business side of company ↔ household money, read from the business tables (read only). */
export async function loadCompanySide(env, from, to) {
  const out = [];
  try {
    const sl = (await env.DB.prepare(`SELECT id, line_date, description, amount FROM statement_lines
      WHERE account = 'BMO' AND line_date BETWEEN ?1 AND ?2 AND (description LIKE '%POSTMA%' OR description LIKE '%ANDREA%' OR description LIKE '%CALEB%')`).bind(from, to).all()).results || [];
    for (const l of sl) out.push({ id: 'stmt:' + l.id, date: l.line_date, amount: l.amount, desc: l.description, payroll: /PAYROLL|PAY PERIOD|WAGE/i.test(l.description) });
  } catch (e) { /* business statements not loaded */ }
  try {
    const et = (await env.DB.prepare(`SELECT ref, et_date, direction, name, amount, memo, done FROM etransfers
      WHERE et_date BETWEEN ?1 AND ?2 AND (name LIKE '%ANDREA%POSTMA%' OR name LIKE '%CALEB%POSTMA%')`).bind(from, to).all()).results || [];
    for (const e of et) {
      if (e.done === 0) continue;
      const amt = e.direction === 'in' ? e.amount : -e.amount;
      // the same e-transfer may already be a statement line: keep one
      if (out.some(o => o.id.startsWith('stmt:') && r2(o.amount) === r2(amt) && Math.abs(Date.parse(o.date) - Date.parse(e.et_date)) <= 3 * 864e5 && /E-?TRANSFER|INTERAC/i.test(o.desc))) continue;
      out.push({ id: 'et:' + e.ref, date: e.et_date, amount: amt, desc: `E-transfer ${e.direction === 'in' ? 'from' : 'to'} ${e.name}${e.memo ? ' (' + e.memo + ')' : ''}`, payroll: /PAYROLL|PAY ?PERIOD|WAGE|BOOK ?KEEPING|PAY\b/i.test(e.memo || '') });
    }
  } catch (e) { /* etransfers missing */ }
  return out;
}

/** Load everything the household views need. */
export async function loadHousehold(env, from, to) {
  const q = async (sql, ...b) => { try { return (await env.DB.prepare(sql).bind(...b).all()).results || []; } catch (e) { return []; } };
  const [lines, choices, accounts, statements] = await Promise.all([
    q('SELECT * FROM hh_lines WHERE line_date BETWEEN ?1 AND ?2 ORDER BY line_date, seq', from, to),
    q('SELECT * FROM hh_choices'),
    q('SELECT * FROM hh_accounts'),
    q('SELECT * FROM hh_statements ORDER BY account, period_end'),
  ]);
  const biz = await loadCompanySide(env, from, to);
  const links = companyLinks(lines, biz);
  const rows = hhRows(lines, new Map(choices.map(c => [c.line_id, c])), new Map(accounts.map(a => [a.account, a])), links.byHousehold);
  return { rows, links, accounts, statements };
}

/** Spending by month and category (living + home + tax groups; moving money left out). */
export function spendingSummary(rows, year) {
  const months = Array.from({ length: 12 }, (_, i) => `${year}-${String(i + 1).padStart(2, '0')}`);
  const cats = new Map();
  let inTotal = 0, outTotal = 0;
  for (const r of rows) {
    if (!r.date.startsWith(String(year)) || r.group === 'move' || r.group === 'invest') continue;
    const key = r.cat || '?';
    if (!cats.has(key)) cats.set(key, { cat: key, label: r.cat ? r.catLabel : 'Not sorted yet', group: r.group || '?', months: new Array(12).fill(0), total: 0 });
    const c = cats.get(key), m = +r.date.slice(5, 7) - 1;
    c.months[m] = r2(c.months[m] + r.amount); c.total = r2(c.total + r.amount);
    if (r.amount > 0) inTotal = r2(inTotal + r.amount); else outTotal = r2(outTotal - r.amount);
  }
  const list = [...cats.values()].sort((a, b) => a.total - b.total);
  return { year, months, cats: list, inTotal, outTotal };
}

/** Personal tax items for a calendar year, by person. */
export function taxSummary(rows, year) {
  const items = rows.filter(r => r.date.startsWith(String(year)) && (r.group === 'tax' || r.group === 'invest'));
  const by = new Map();
  for (const r of items) {
    const k = r.cat + '|' + r.person;
    if (!by.has(k)) by.set(k, { cat: r.cat, label: r.catLabel, person: r.person, total: 0, lines: [] });
    const g = by.get(k);
    g.total = r2(g.total + (r.cat === 'capReturn' ? r.amount : -r.amount));  // money out = positive claim; capital returned = amount received
    g.lines.push(r);
  }
  // Everything is joint (Caleb, Dec 8): "Joint" items still need a name before filing
  const JOINT = 'Joint = not on anyone\'s return yet: pick whose (Caleb, Andrea or a child) on the line.';
  const NOTES = {
    donation: 'Needs the official receipts (church, charities). Either spouse can claim; usually one claims all.',
    medical: 'Family medical can be pooled on one return; keep receipts. Insurance repayments reduce it. Prescriptions: ask Shoppers for the yearly prescription printout (their bank lines are under Health & personal care).',
    rrsp: 'The RRSP slip from the institution is what counts; Jan–Feb contributions can go to last year.',
    fhsa: 'Slip from the institution.', childcare: 'Receipts with the provider name; usually claimed by the lower-income spouse.',
    tuition: 'T2202 from the school.',
    schoolTuition: 'Chatham Christian is a registered charity and has issued a donation receipt for part of the tuition before (CRA IC75-23): get this year\'s receipt. Only the receipted part is claimed, as a donation.',
    investOut: 'Money put into private investments: keep the subscription papers; this is the starting cost (ACB).',
    capReturn: 'Return of capital is not taxed when received, but lowers the cost (ACB) of the investment; a gain shows up when it ends. The T3 / T5013 slip from each fund is what counts on the return.', craPersonal: 'Payments (−) and refunds (+) on personal returns.',
  };
  return [...by.values()].sort((a, b) => a.label.localeCompare(b.label) || a.person.localeCompare(b.person)).map(g => ({ ...g, note: [NOTES[g.cat] || '', g.person === 'Joint' && g.cat !== 'craPersonal' ? JOINT : ''].filter(Boolean).join(' ') }));
}

/** Home office bills seen on household statements, as home_bills rows. */
export function homeBillsFrom(rows) {
  return rows.filter(r => r.homeKind && r.amount < 0).map(r => {
    const total = r2(-r.amount);
    const hst = HST_HOME.has(r.homeKind) ? r2(total * 13 / 113) : 0;
    return { source_line: r.id, bill_date: r.date, kind: r.homeKind, total, hst, note: `From the ${r.accountLabel} statement${hst ? '; HST estimated, check the bill' : ''}` };
  });
}

/**
 * Keep home_bills in step with the household statements: link Andrea's own entry when it's the
 * same bill (kind, amount, within 10 days), add the rest, and drop auto-added ones whose line
 * is no longer a home office bill. Never deletes a bill Andrea typed in.
 */
export async function syncHomeBills(env, rows) {
  const want = homeBillsFrom(rows);
  const wantIds = new Set(want.map(w => w.source_line));
  let existing = [];
  try { existing = (await env.DB.prepare('SELECT id, bill_date, kind, total, note, source_line FROM home_bills').all()).results || []; }
  catch (e) { return { ok: false, error: 'home_bills: ' + e.message }; }
  const ops = [];
  const linked = new Set(existing.filter(b => b.source_line).map(b => b.source_line));
  let added = 0, matched = 0, removed = 0;
  for (const w of want) {
    if (linked.has(w.source_line)) continue;
    const mine = existing.find(b => !b.source_line && b.kind === w.kind && Math.abs(b.total - w.total) < 0.01 && Math.abs(Date.parse(b.bill_date) - Date.parse(w.bill_date)) <= 10 * 864e5);
    if (mine) { ops.push(env.DB.prepare('UPDATE home_bills SET source_line = ?1 WHERE id = ?2').bind(w.source_line, mine.id)); mine.source_line = w.source_line; matched++; }
    else { ops.push(env.DB.prepare('INSERT INTO home_bills (bill_date, kind, total, hst, note, source_line) VALUES (?1,?2,?3,?4,?5,?6)').bind(w.bill_date, w.kind, w.total, w.hst, w.note, w.source_line)); added++; }
  }
  for (const b of existing) {
    if (!b.source_line || wantIds.has(b.source_line)) continue;
    // auto-added from a statement → remove; Andrea's own entry → just unlink
    if (/^From the .* statement/.test(b.note || '')) { ops.push(env.DB.prepare('DELETE FROM home_bills WHERE id = ?1').bind(b.id)); removed++; }
    else ops.push(env.DB.prepare('UPDATE home_bills SET source_line = NULL WHERE id = ?1').bind(b.id));
  }
  for (let i = 0; i < ops.length; i += 90) await env.DB.batch(ops.slice(i, i + 90));
  return { ok: true, added, matched, removed };
}

/** Household books as compact text for the Ask box: this year's spending, tax items and every line. Kept apart from the company data. */
export async function householdContext(env, today) {
  const y = +String(today).slice(0, 4);
  const h = await loadHousehold(env, `${y}-01-01`, today);
  if (!h.rows.length) return '';
  const m2 = n => (Math.round(n * 100) / 100).toFixed(2), cl = v => String(v == null ? '' : v).replace(/[\t\n]+/g, ' ');
  const out = [`HOUSEHOLD BOOKS ${y} (the family's PERSONAL accounts: a separate set of books from the company, on the 🏡 Household page of the app and in the "Postma Household Books" Google Sheet; amounts: + money in, − money out)`];
  out.push('Statements loaded: ' + h.accounts.map(a => { const st = h.statements.filter(s => s.account === a.account); return `${a.label || a.account} (${a.owner || 'Joint'}) ${st.length ? st[0].period_start + ' to ' + st[st.length - 1].period_end : ''}`; }).join('; '));
  out.push('HOUSEHOLD CATEGORY KEYS (for propose_changes; key = name [group]): ' + Object.entries(HH_CATS).map(([k, c]) => `${k} = ${c[0]} [${HH_GROUPS[c[1]]}]`).join('; '));
  out.push('What some mean: "Buying for family / friends (paid out and paid back)" = Andrea buys and picks things up for family and friends and they e-transfer her the money (and e-transfers she sends for the same reason); not income. "Investment payout: return of capital" = money back from private investments (Pier 4, CSS Lankin, NAHF, Factory Capital, 150 Hughson); not spending, listed on the Tax tab. "Moving our own money" = card payments and transfers between our own accounts; left out of spending. Home office bills feed the company\'s 🏠 Home Office claim (20%).');
  const s = spendingSummary(h.rows, y);
  out.push(`\nSPENDING BY CATEGORY ${y} (total; investments and own-money moves left out). Money in $${m2(s.inTotal)}, money out $${m2(s.outTotal)}`);
  out.push(s.cats.map(c => `${c.label}\t${m2(c.total)}`).join('\n'));
  const t = taxSummary(h.rows, y);
  if (t.length) out.push(`\nPERSONAL TAX ITEMS ${y}\n` + t.map(g => `${g.label}\t${g.person}\t${m2(g.total)}\t${g.note}`).join('\n'));
  const picks = h.rows.filter(r => r.pick).length;
  out.push(`\nHOUSEHOLD LINES ${y} (${h.rows.length}; ${picks} still to pick = "❓")\nline id\tdate\taccount\tdescription\tamount\tcategory\twhose`);
  out.push(h.rows.map(r => [r.id, r.date, cl(r.accountLabel), cl(r.desc).slice(0, 60), m2(r.amount), r.cat ? r.catLabel : '❓', r.person].join('\t')).join('\n'));
  return out.join('\n');
}
