// ============================================================
// src/utils/sheetTemplates.js
// The look of every bot SPREADSHEET (uploaded as .xlsx, converted by Google
// into a Google Sheet). Each builder returns a Buffer.
//
// Design rules (so a sheet can be understood at a glance):
//   - every workbook starts with an OVERVIEW tab: dark banner, big-number cards,
//     "how to read this" and a colour legend
//   - one question per tab: By Target (start here) · By Attacker · Attack Order · Gaps & Reasons
//   - the first row of every table is frozen and filterable
//   - colour carries meaning: class badges, threat badges, red = problem, amber = caution
//   - an enemy and its attackers sit on adjacent rows with the same unit columns,
//     so strength can be compared by eye
//   - every nation is a clickable link to its in-game page
// Pure functions: no Discord, no database, no network.
// ============================================================

const { Workbook } = require('./xlsxBuilder');

const P = {
  navy: '1F2A44', blue: '2C6FBB', soft: 'C9D1E3', card: 'EEF3FB', stripe: 'F6F8FA', border: 'D5DBE3', head: '2C3E50', band: 'DCE6F4',
  red: 'C0392B', orange: 'D35400', amber: 'B9770E', green: '1E8449', gray: '6B7280', white: 'FFFFFF', text: '222222',
};
const CLASS_STYLE = {
  EXCELLENT:    { bg: '1E8449', color: 'FFFFFF' },
  GOOD:         { bg: '82C98E', color: '0B3D1E' },
  ACCEPTABLE:   { bg: 'F7DC6F', color: '5D4B00' },
  WEAK:         { bg: 'F5B041', color: '5A3300' },
  UNFAVOURABLE: { bg: 'E74C3C', color: 'FFFFFF' },
};
const CLASS_MEANING = {
  EXCELLENT: 'clear military edge', GOOD: 'favourable', ACCEPTABLE: 'even or better',
  WEAK: 'disadvantaged', UNFAVOURABLE: 'generally unsuitable',
};
const threatStyle = t => (t >= 70 ? { label: 'CRITICAL', bg: P.red, color: P.white } : t >= 50 ? { label: 'HIGH', bg: P.orange, color: P.white }
  : t >= 30 ? { label: 'MEDIUM', bg: 'F7DC6F', color: '5D4B00' } : { label: 'LOW', bg: '82C98E', color: '0B3D1E' });

const num = v => Number(v) || 0;
const nationUrl = id => `https://politicsandwar.com/nation/id=${id}`;
const allianceUrl = id => `https://politicsandwar.com/alliance/id=${id}`;
const utcStamp = (d = new Date()) => `${d.toISOString().slice(0, 16).replace('T', ' ')} UTC`;
const cap = s => (s ? s[0] + s.slice(1).toLowerCase() : '');

const BORDER = { border: P.border };
const linkCell = (id, text) => ({ link: nationUrl(id), text: String(text ?? id) });

// ── Building blocks ──────────────────────────────────────────
function banner(ws, title, subtitle, lastCol) {
  ws.set(1, 1, title, { bold: true, size: 20, color: P.white, bg: P.navy, h: 'left', indent: 1 }).fill(1, 2, 1, lastCol, { bg: P.navy }).merge(1, 1, 1, lastCol).rowHeight(1, 42);
  ws.set(2, 1, subtitle, { size: 10, color: P.soft, bg: P.navy, h: 'left', indent: 1 }).fill(2, 2, 2, lastCol, { bg: P.navy }).merge(2, 1, 2, lastCol).rowHeight(2, 22);
  ws.rowHeight(3, 10);
}

// cards across the sheet, `span` columns each, starting at column 1
function cards(ws, row, items, span = 2) {
  items.forEach((it, i) => {
    const c = 1 + i * span, last = c + span - 1;
    const base = { bg: P.card, border: P.border, h: 'center' };
    ws.set(row, c, it.label.toUpperCase(), { ...base, size: 8, color: P.gray, bold: true }).fill(row, c + 1, row, last, base).merge(row, c, row, last);
    ws.set(row + 1, c, it.value, { ...base, size: 24, bold: true, color: it.color || P.blue, numFmt: typeof it.value === 'number' ? '#,##0' : undefined }).fill(row + 1, c + 1, row + 1, last, base).merge(row + 1, c, row + 1, last);
  });
  ws.rowHeight(row, 20).rowHeight(row + 1, 40).rowHeight(row + 2, 10);
}

function section(ws, row, text, lastCol, bg = P.head) {
  ws.set(row, 1, text.toUpperCase(), { bold: true, size: 10, color: P.white, bg, h: 'left', indent: 1 }).fill(row, 2, row, lastCol, { bg }).merge(row, 1, row, lastCol).rowHeight(row, 22);
}

function paragraph(ws, row, text, lastCol, { height = 30, color = P.text, italic = false, bold = false } = {}) {
  ws.set(row, 1, text, { wrap: true, v: 'top', color, italic, bold, h: 'left', indent: 1 }).fill(row, 2, row, lastCol, {}).merge(row, 1, row, lastCol).rowHeight(row, height);
}

function classLegend(ws, row, lastCol = 10) {
  const keys = ['EXCELLENT', 'GOOD', 'ACCEPTABLE', 'WEAK', 'UNFAVOURABLE'];
  const span = Math.floor(lastCol / keys.length);
  keys.forEach((k, i) => {
    const c = 1 + i * span, last = c + span - 1, st = CLASS_STYLE[k];
    ws.set(row, c, k, { bg: st.bg, color: st.color, bold: true, h: 'center', border: P.white }).fill(row, c + 1, row, last, { bg: st.bg, border: P.white }).merge(row, c, row, last);
    ws.set(row + 1, c, CLASS_MEANING[k], { size: 8, color: P.gray, h: 'center' }).fill(row + 1, c + 1, row + 1, last, {}).merge(row + 1, c, row + 1, last);
  });
  ws.rowHeight(row, 22);
}

function header(ws, row, labels, startCol = 1, aligns = []) {
  labels.forEach((l, i) => ws.set(row, startCol + i, l, { bold: true, color: P.white, bg: P.head, h: aligns[i] || 'left', ...BORDER, wrap: true }));
  ws.rowHeight(row, 24);
}

const classBadge = (ws, r, c, cls) => ws.set(r, c, cls || '', cls ? { bg: CLASS_STYLE[cls]?.bg, color: CLASS_STYLE[cls]?.color, bold: true, h: 'center', ...BORDER } : BORDER);
const indexCell = (ws, r, c, v) => {
  const n = Math.round(num(v) * 100);
  ws.set(r, c, v === null || v === undefined ? '' : n, { bold: true, h: 'center', color: n >= 65 ? P.green : n >= 50 ? P.amber : P.red, numFmt: '0', ...BORDER });
};
const discordStatus = (map, id) => ((map.get(id) || map.get(String(id))) ? { t: '✅ linked', c: P.green } : { t: '⚠️ not linked', c: P.amber });

// ============================================================
// 1. BLITZ PLAN — straight out of /blitzplan generate
// ============================================================
function blitzPlanSheet({ enemyName, enemyId, plan, discordMap = new Map(), planId = null }) {
  const wb = new Workbook();
  const asg = plan.assignments || [];
  const opts = plan.options || {};
  const attackers = new Map();
  for (const a of asg) for (const at of a.attackers) attackers.set(at.id, at);
  const assignments = asg.reduce((s, a) => s + a.attackers.length, 0);
  const short = asg.filter(a => a.attackers.length < (a.neededAttackers ?? a.attackers.length));

  // ── Overview ──
  const ov = wb.addSheet('Overview', { tabColor: P.navy, gridlines: false, cols: Array(10).fill(15.5) });
  banner(ov, `⚔️  BLITZ PLAN — vs ${enemyName}`, `${asg.length} targets · ${attackers.size} attackers · ${assignments} assignments${planId ? ` · Draft #${planId}` : ''} · ${utcStamp()}`, 10);
  cards(ov, 4, [
    { label: 'Targets', value: asg.length, color: P.red }, { label: 'Attackers', value: attackers.size, color: P.blue },
    { label: 'Assignments', value: assignments, color: P.navy }, { label: 'Fully staffed', value: asg.length - short.length, color: P.green },
    { label: 'Short-staffed', value: short.length, color: short.length ? P.orange : P.green },
  ]);
  section(ov, 7, 'How to read this workbook', 10);
  paragraph(ov, 8, 'Every pairing is rated from the documented Politics & War combat rules: aircraft first; air superiority halves the enemy\'s tanks; soldiers count at their documented worth; ships adjust slightly. Pairings below the quality floor are left out, so a target may have fewer attackers than requested — the "Gaps & Reasons" tab says why.', 10, { height: 44 });
  paragraph(ov, 9, 'The Index (0–100) is a RELATIVE military assessment of one attack — it is NOT the probability of winning the war. On the By Target tab, the shaded row is the ENEMY (its THREAT badge shows how dangerous it is); the rows beneath it are our attackers (their CLASS badge shows how good the matchup is).', 10, { height: 44, bold: true, color: P.red });
  classLegend(ov, 10);
  ov.rowHeight(12, 10);

  section(ov, 13, 'Plan settings', 10);
  const settings = [['Attackers per target', opts.attackersPerTarget ?? plan.attackersPerTarget ?? '—'], ['Max targets per member', opts.maxPerMember ?? '—'],
    ['Minimum quality', opts.minQuality ? cap(opts.minQuality) : '—'], ['War range', '75% – 250% of the attacker\'s score'], ['Beige targets', opts.includeBeige ? 'included' : 'skipped']];
  settings.forEach(([l, v], i) => {
    const c = 1 + i * 2;
    ov.set(14, c, l, { size: 8, color: P.gray, bold: true, h: 'center' }).fill(14, c + 1, 14, c + 1, {}).merge(14, c, 14, c + 1);
    ov.set(15, c, v, { bold: true, h: 'center', wrap: true }).fill(15, c + 1, 15, c + 1, {}).merge(15, c, 15, c + 1);
  });
  ov.rowHeight(15, 30).rowHeight(16, 10);

  section(ov, 17, 'Tabs in this workbook', 10);
  [['By Target', 'every enemy with its attackers right underneath — start here'], ['By Attacker', 'each of our members and which enemies they hit (use the filter to find yourself)'],
   ['Attack Order', 'attack-by-attack order and the MAP each one costs (one MAP pool per attacker)'], ['Gaps & Reasons', 'why some targets have fewer attackers, who was not deployed and why']]
    .forEach(([t, d], i) => { ov.set(18 + i, 1, t, { bold: true, color: P.blue, indent: 1 }).fill(18 + i, 2, 18 + i, 2, {}).merge(18 + i, 1, 18 + i, 2); ov.set(18 + i, 3, d, { color: P.gray }).fill(18 + i, 4, 18 + i, 10, {}).merge(18 + i, 3, 18 + i, 10); });

  let r = 23;
  const attention = [];
  for (const a of short.slice(0, 8)) attention.push([a.target.nation_name, `${a.attackers.length}/${a.neededAttackers}`, a.shortReason || '']);
  if (attention.length) {
    section(ov, r++, `Needs attention — ${short.length} target(s) without a full team`, 10, P.orange);
    header(ov, r++, ['Target', '', 'Staffed', '', 'Why'], 1);
    ov.merge(r - 1, 1, r - 1, 2); ov.merge(r - 1, 3, r - 1, 4); ov.merge(r - 1, 5, r - 1, 10); ov.fill(r - 1, 6, r - 1, 10, { bg: P.head });
    for (const [t, s, why] of attention) {
      ov.set(r, 1, t, { bold: true, ...BORDER }).fill(r, 2, r, 2, BORDER).merge(r, 1, r, 2);
      ov.set(r, 3, s, { h: 'center', color: P.orange, bold: true, ...BORDER }).fill(r, 4, r, 4, BORDER).merge(r, 3, r, 4);
      ov.set(r, 5, why, { wrap: true, v: 'top', ...BORDER }).fill(r, 6, r, 10, BORDER).merge(r, 5, r, 10).rowHeight(r, 34);
      r++;
    }
    if (short.length > 8) { paragraph(ov, r++, `…and ${short.length - 8} more — see "Gaps & Reasons".`, 10, { height: 18, italic: true, color: P.gray }); }
  }
  const unusedN = (plan.unusedMembers || []).length;
  if (unusedN) { r++; paragraph(ov, r++, `${unusedN} member(s) were not deployed — see "Gaps & Reasons" for each reason.`, 10, { height: 20, color: P.gray }); }

  // ── By Target ──
  const bt = wb.addSheet('By Target', { tabColor: P.red, freeze: { row: 1 }, cols: [6, 27, 10, 8, 12, 11, 11, 9, 18, 8, 14, 72, 56] });
  header(bt, 1, ['#', 'Nation', 'NS', 'Cities', 'Soldiers', 'Tanks', 'Aircraft', 'Ships', 'Class / Threat', 'Index', 'Discord', 'Why this attacker', 'Watch out for'],
    1, ['center', 'left', 'right', 'right', 'right', 'right', 'right', 'right', 'center', 'center', 'center', 'left', 'left']);
  let row = 2;
  const covered = asg.filter(a => a.attackers.length > 0), uncovered = asg.filter(a => a.attackers.length === 0);
  const ordered = [...covered, ...uncovered];
  let uncoveredHeaderDone = false;
  for (const a of ordered) {
    if (a.attackers.length === 0 && !uncoveredHeaderDone) {
      uncoveredHeaderDone = true;
      bt.set(row, 1, `TARGETS WITHOUT A SUITABLE ATTACKER (${uncovered.length})`, { bold: true, color: P.white, bg: P.orange, indent: 1 }).fill(row, 2, row, 13, { bg: P.orange }).merge(row, 1, row, 13).rowHeight(row, 22);
      row++;
    }
    const t = a.target, th = threatStyle(num(t.threat)), bandStyle = { bg: P.band, bold: true, ...BORDER };
    bt.set(row, 1, `#${num(t.priority)}`, { ...bandStyle, h: 'center' });
    bt.set(row, 2, linkCell(t.id, t.nation_name), { ...bandStyle, color: P.navy, underline: true, size: 11 });
    bt.set(row, 3, Math.round(num(t.score)), { ...bandStyle, numFmt: '#,##0', h: 'right' });
    bt.set(row, 4, num(t.num_cities), { ...bandStyle, h: 'right' });
    [t.soldiers, t.tanks, t.aircraft, t.ships].forEach((v, i) => bt.set(row, 5 + i, num(v), { ...bandStyle, numFmt: '#,##0', h: 'right' }));
    bt.set(row, 9, `${th.label} ${num(t.threat)}`, { bg: th.bg, color: th.color, bold: true, h: 'center', ...BORDER });
    bt.set(row, 10, '', bandStyle);
    bt.set(row, 11, t.profile || '', { ...bandStyle, size: 8, h: 'center', color: P.gray });
    bt.set(row, 12, `ENEMY · 🚀 ${num(t.missiles)} missiles · ☢️ ${num(t.nukes)} nukes · open defensive slots: ${num(t.openDefSlots)} · attackers: ${a.attackers.length}/${a.neededAttackers ?? a.attackers.length}`, { ...bandStyle, color: P.navy, wrap: true });
    bt.set(row, 13, a.attackers.length < (a.neededAttackers ?? a.attackers.length) ? `⚠ ${a.shortReason || 'short-staffed'}` : '', { ...bandStyle, color: P.orange, wrap: true });
    row++;
    if (a.attackers.length === 0) {
      bt.set(row, 2, `No suitable attacker — ${a.shortReason || ''}`, { color: P.red, bold: true, wrap: true, v: 'top' }).fill(row, 3, row, 13, {}).merge(row, 2, row, 13).rowHeight(row, 30);
      row++;
    }
    for (const at of a.attackers) {
      const mu = at.matchup || {}, d = discordStatus(discordMap, at.id);
      bt.set(row, 1, '', BORDER);
      bt.set(row, 2, linkCell(at.id, `↳ ${at.nation_name}`), { color: P.blue, underline: true, indent: 1, ...BORDER });
      bt.set(row, 3, Math.round(num(at.score)), { numFmt: '#,##0', h: 'right', ...BORDER });
      bt.set(row, 4, num(at.num_cities), { h: 'right', ...BORDER });
      [at.soldiers, at.tanks, at.aircraft, at.ships].forEach((v, i) => bt.set(row, 5 + i, num(v), { numFmt: '#,##0', h: 'right', ...BORDER }));
      classBadge(bt, row, 9, mu.class);
      indexCell(bt, row, 10, at.advantage);
      bt.set(row, 11, d.t, { color: d.c, h: 'center', size: 9, ...BORDER });
      bt.set(row, 12, (mu.why || []).join(' '), { wrap: true, v: 'top', size: 9, ...BORDER });
      bt.set(row, 13, (mu.concerns || []).join(' '), { wrap: true, v: 'top', size: 9, color: P.orange, ...BORDER });
      row++;
    }
    bt.rowHeight(row, 8); row++;
  }

  // ── By Attacker ──
  const ba = wb.addSheet('By Attacker', { tabColor: P.blue, freeze: { row: 1 }, cols: [27, 10, 8, 14, 9, 62, 56, 50] });
  header(ba, 1, ['Attacker', 'NS', 'Cities', 'Discord', 'Targets', 'Targets (matchup)', 'Why more than one target', 'Attack order (MAP)'], 1, ['left', 'right', 'right', 'center', 'center', 'left', 'left', 'left']);
  const roster = (plan.byMember || []).length ? plan.byMember : [...attackers.values()].map(at => ({ member: at, targets: asg.filter(a => a.attackers.some(x => x.id === at.id)).map(a => ({ target: a.target, class: a.attackers.find(x => x.id === at.id)?.matchup?.class })) }));
  roster.forEach((b, i) => {
    const m = b.member, d = discordStatus(discordMap, m.id), z = i % 2 ? { bg: P.stripe } : {};
    const seq = b.schedule?.sequence || [];
    ba.set(i + 2, 1, linkCell(m.id, m.nation_name), { color: P.blue, underline: true, bold: true, ...z, ...BORDER });
    ba.set(i + 2, 2, Math.round(num(m.score)), { numFmt: '#,##0', h: 'right', ...z, ...BORDER });
    ba.set(i + 2, 3, num(m.num_cities), { h: 'right', ...z, ...BORDER });
    ba.set(i + 2, 4, d.t, { color: d.c, h: 'center', size: 9, ...z, ...BORDER });
    ba.set(i + 2, 5, b.targets.length, { h: 'center', bold: true, ...(b.targets.length > 1 ? { bg: 'FDEBD0', color: P.orange } : z), ...BORDER });
    ba.set(i + 2, 6, b.targets.map(t => `${t.target.nation_name}${t.class ? ` [${t.class}]` : ''}`).join('  ·  '), { wrap: true, v: 'top', ...z, ...BORDER });
    ba.set(i + 2, 7, b.why || '', { wrap: true, v: 'top', size: 9, color: P.gray, ...z, ...BORDER });
    ba.set(i + 2, 8, seq.map(s => `+${s.hour}h ${s.type} → ${s.target.name}`).join('  ·  '), { wrap: true, v: 'top', size: 9, ...z, ...BORDER });
  });
  if (roster.length) ba.filter(1, 1, roster.length + 1, 8);

  // ── Attack Order (MAP) ──
  const sched = (plan.byMember || []).filter(b => b.schedule && b.schedule.sequence.length);
  if (sched.length) {
    const ao = wb.addSheet('Attack Order', { tabColor: P.amber, freeze: { row: 4 }, cols: [27, 11, 16, 12, 28, 10, 10, 56] });
    ao.set(1, 1, 'ATTACK ORDER AND MAP', { bold: true, size: 14, color: P.navy });
    paragraph(ao, 2, 'MAP starts at 6 when war is declared, gains +1 every 2-hour turn (maximum 12) and is ONE pool shared by all of an attacker\'s targets. Airstrike 4 · ground 3 · naval 4. Per target: win the air first (it halves enemy tanks), then attack on the ground. Missiles and nukes are not scheduled.', 8, { height: 34, color: P.gray });
    ao.rowHeight(3, 6);
    header(ao, 4, ['Attacker', 'MAP at start', 'Hours after declaring', 'Action', 'Target', 'MAP cost', 'MAP left', 'What to do'], 1, ['left', 'center', 'center', 'center', 'left', 'center', 'center', 'left']);
    ao.rowHeight(4, 32);
    const ACTION = { air: { bg: 'D6EAF8', color: '1B4F72' }, ground: { bg: 'F6E3C6', color: '6E4B14' }, naval: { bg: 'D1F2EB', color: '0E6251' } };
    let rr = 5, k = 0;
    for (const b of sched) {
      const z = k++ % 2 ? { bg: P.stripe } : {};
      b.schedule.sequence.forEach((s, i) => {
        ao.set(rr, 1, i === 0 ? b.member.nation_name : '', { bold: true, ...z, ...BORDER });
        ao.set(rr, 2, i === 0 ? b.schedule.startMap : '', { h: 'center', ...z, ...BORDER });
        ao.set(rr, 3, `+${s.hour}h`, { h: 'center', ...z, ...BORDER });
        ao.set(rr, 4, s.type.toUpperCase(), { ...(ACTION[s.type] || {}), bold: true, h: 'center', ...BORDER });
        ao.set(rr, 5, linkCell(s.target.id, s.target.name), { color: P.blue, underline: true, ...z, ...BORDER });
        ao.set(rr, 6, s.cost, { h: 'center', ...z, ...BORDER });
        ao.set(rr, 7, s.mapAfter, { h: 'center', ...z, ...BORDER });
        ao.set(rr, 8, s.note || '', { size: 9, color: P.gray, wrap: true, ...z, ...BORDER });
        rr++;
      });
      for (const u of b.schedule.unscheduled) {
        const opt = u.core === false;      // optional extras (naval) are not a problem; a missed CORE attack is
        ao.set(rr, 1, '', BORDER); ao.set(rr, 4, u.type.toUpperCase(), { bg: opt ? 'EEEEEE' : 'FADBD8', color: opt ? P.gray : P.red, bold: true, h: 'center', ...BORDER });
        ao.set(rr, 5, u.target.name, { color: opt ? P.gray : P.red, ...BORDER });
        ao.set(rr, 8, opt ? `Optional — would not fit within ${b.schedule.horizonHours}h, skipped` : `Does not fit within ${b.schedule.horizonHours}h — not scheduled`, { color: opt ? P.gray : P.red, italic: opt, size: 9, ...BORDER });
        rr++;
      }
    }
    ao.filter(4, 1, rr - 1, 8);
  }

  // ── Gaps & Reasons ──
  const gaps = wb.addSheet('Gaps & Reasons', { tabColor: P.gray, cols: [30, 20, 17, 9, 100] });
  gaps.set(1, 1, 'GAPS & REASONS', { bold: true, size: 14, color: P.navy });
  gaps.set(2, 1, 'Every choice the planner did NOT make, and why. An officer can still override deliberately with /blitzplan add.', { color: P.gray, italic: true });
  let g = 4;
  const block = (title, color, labels, rows) => {
    if (!rows.length) return;
    section(gaps, g++, `${title} (${rows.length})`, 5, color);
    header(gaps, g++, labels, 1);
    rows.forEach((cells, i) => {
      cells.forEach((v, j) => {
        const cls = CLASS_STYLE[v];
        gaps.set(g, 1 + j, v, cls ? { bg: cls.bg, color: cls.color, bold: true, h: 'center', v: 'top', ...BORDER }
          : { wrap: true, v: 'top', ...(i % 2 ? { bg: P.stripe } : {}), ...(j === 0 ? { bold: true } : {}), ...(typeof v === 'number' && j > 0 ? { h: 'center' } : {}), ...BORDER });
      });
      g++;
    });
    g++;
  };
  block('Targets without a full team', P.orange, ['Target', 'Staffed', 'Needed', '', 'Why'], (plan.unmatched || []).map(u => [u.target.nation_name, u.assigned, u.needed, '', u.reason]));
  block('Considered but not selected', P.gray, ['Target', 'Attacker', 'Class', '', 'Why not'],
    (plan.notSelected || []).flatMap(n => n.candidates.map(c => [n.target.nation_name, c.attacker.nation_name, c.class, '', c.summary])));
  block('Members not deployed', P.gray, ['Member', 'NS', '', '', 'Reason'], (plan.unusedMembers || []).map(u => [u.nation_name, Math.round(num(u.score)), '', '', u.reason]));
  block('Members excluded from the plan', P.gray, ['Member', 'NS', '', '', 'Reason'], (plan.excludedMembers || []).map(e => [e.member.nation_name, Math.round(num(e.member.score)), '', '', e.reason]));
  block('Enemies not planned', P.gray, ['Nation', 'NS', '', '', 'Reason'], (plan.skippedTargets || []).map(s => [s.target.nation_name, Math.round(num(s.target.score)), '', '', s.reason]));
  block('Assignments removed because the MAP could not cover them', P.orange, ['Attacker', 'Target', '', '', 'Note'], (plan.droppedForMap || []).map(d => [d.attacker, d.target, '', '', 'The attacker\'s shared MAP pool could not fit these attacks in 24 hours.']));
  if (g === 4) gaps.set(g, 1, '✅ Nothing to report — every target is fully staffed and every member is deployed.', { color: P.green, bold: true });

  return wb.toBuffer();
}

// ============================================================
// 2. THE EDITED DRAFT — /blitzplan export
// ============================================================
// groups: [{ target:{id,name,score,cities,order}, attackers:[{id,name,score,cities,source,matchClass,matchReason}] }]
function blitzDraftSheet({ plan, groups, discordMap = new Map() }) {
  const wb = new Workbook();
  const assignments = groups.reduce((s, g) => s + g.attackers.length, 0);
  const attackers = new Map(groups.flatMap(g => g.attackers.map(a => [a.id, a])));
  const edited = groups.reduce((s, g) => s + g.attackers.filter(a => a.source === 'manual').length, 0);

  const ov = wb.addSheet('Overview', { tabColor: P.navy, gridlines: false, cols: Array(10).fill(15.5) });
  banner(ov, `⚔️  BLITZ PLAN (draft) — vs ${plan.enemy_alliance_name}`, `Draft #${plan.id} · ${groups.length} targets · ${assignments} assignments · ${utcStamp()}`, 10);
  cards(ov, 4, [{ label: 'Targets', value: groups.length, color: P.red }, { label: 'Attackers', value: attackers.size, color: P.blue },
    { label: 'Assignments', value: assignments, color: P.navy }, { label: 'Hand-edited', value: edited, color: edited ? P.orange : P.gray }]);
  section(ov, 7, 'How to read this workbook', 10);
  paragraph(ov, 8, 'This is the draft exactly as it stands, including every manual edit. ✏️ marks a pairing that was added or moved by hand after the bot generated the plan. Run /blitzplan convert in Discord to turn it into assignments and war rooms (it re-checks everything against live data first).', 10, { height: 44 });
  paragraph(ov, 9, 'The Index (0–100) is a RELATIVE military assessment of one attack — it is NOT the probability of winning the war.', 10, { height: 20, bold: true, color: P.red });
  classLegend(ov, 10);

  const bt = wb.addSheet('By Target', { tabColor: P.red, freeze: { row: 1 }, cols: [6, 30, 11, 8, 17, 14, 15, 90] });
  header(bt, 1, ['#', 'Nation', 'NS', 'Cities', 'Class', 'Source', 'Discord', 'Reasoning'], 1, ['center', 'left', 'right', 'right', 'center', 'center', 'center', 'left']);
  let row = 2;
  for (const g of groups) {
    const t = g.target, band = { bg: P.band, bold: true, ...BORDER };
    bt.set(row, 1, `#${num(t.order) + 1}`, { ...band, h: 'center' });
    bt.set(row, 2, linkCell(t.id, t.name), { ...band, color: P.navy, underline: true, size: 11 });
    bt.set(row, 3, Math.round(num(t.score)), { ...band, numFmt: '#,##0', h: 'right' });
    bt.set(row, 4, num(t.cities), { ...band, h: 'right' });
    bt.set(row, 5, '', band); bt.set(row, 6, '', band); bt.set(row, 7, '', band);
    bt.set(row, 8, `ENEMY · attackers: ${g.attackers.length}/3`, { ...band, color: P.navy });
    row++;
    for (const a of g.attackers) {
      const d = discordStatus(discordMap, a.id);
      bt.set(row, 1, '', BORDER);
      bt.set(row, 2, linkCell(a.id, `↳ ${a.name}`), { color: P.blue, underline: true, indent: 1, ...BORDER });
      bt.set(row, 3, Math.round(num(a.score)), { numFmt: '#,##0', h: 'right', ...BORDER });
      bt.set(row, 4, num(a.cities), { h: 'right', ...BORDER });
      classBadge(bt, row, 5, a.matchClass);
      bt.set(row, 6, a.source === 'manual' ? '✏️ hand-edited' : 'bot plan', { h: 'center', color: a.source === 'manual' ? P.orange : P.gray, bold: a.source === 'manual', size: 9, ...BORDER });
      bt.set(row, 7, d.t, { color: d.c, h: 'center', size: 9, ...BORDER });
      bt.set(row, 8, a.matchReason || '', { wrap: true, v: 'top', size: 9, ...BORDER });
      row++;
    }
    bt.rowHeight(row, 8); row++;
  }

  const ba = wb.addSheet('By Attacker', { tabColor: P.blue, freeze: { row: 1 }, cols: [28, 11, 8, 14, 9, 80] });
  header(ba, 1, ['Attacker', 'NS', 'Cities', 'Discord', 'Targets', 'Targets (matchup)'], 1, ['left', 'right', 'right', 'center', 'center', 'left']);
  const byA = new Map();
  for (const g of groups) for (const a of g.attackers) { if (!byA.has(a.id)) byA.set(a.id, { a, t: [] }); byA.get(a.id).t.push(`${g.target.name}${a.matchClass ? ` [${a.matchClass}]` : ''}${a.source === 'manual' ? ' ✏️' : ''}`); }
  [...byA.values()].sort((x, y) => y.t.length - x.t.length).forEach((e, i) => {
    const z = i % 2 ? { bg: P.stripe } : {}, d = discordStatus(discordMap, e.a.id);
    ba.set(i + 2, 1, linkCell(e.a.id, e.a.name), { color: P.blue, underline: true, bold: true, ...z, ...BORDER });
    ba.set(i + 2, 2, Math.round(num(e.a.score)), { numFmt: '#,##0', h: 'right', ...z, ...BORDER });
    ba.set(i + 2, 3, num(e.a.cities), { h: 'right', ...z, ...BORDER });
    ba.set(i + 2, 4, d.t, { color: d.c, h: 'center', size: 9, ...z, ...BORDER });
    ba.set(i + 2, 5, e.t.length, { h: 'center', bold: true, ...(e.t.length > 1 ? { bg: 'FDEBD0', color: P.orange } : z), ...BORDER });
    ba.set(i + 2, 6, e.t.join('  ·  '), { wrap: true, v: 'top', ...z, ...BORDER });
  });
  if (byA.size) ba.filter(1, 1, byA.size + 1, 6);
  return wb.toBuffer();
}

// ============================================================
// 3. ENEMY ALLIANCE MEMBERS — /enemy view:members
// ============================================================
function enemyMembersSheet({ allianceName, allianceId, members }) {
  const wb = new Workbook();
  const sum = k => members.reduce((s, m) => s + num(m[k]), 0);
  const vac = members.filter(m => num(m.vacation_mode_turns) > 0).length, beige = members.filter(m => num(m.beige_turns) > 0 && num(m.vacation_mode_turns) === 0).length;

  const ov = wb.addSheet('Overview', { tabColor: P.navy, gridlines: false, cols: Array(10).fill(15.5) });
  banner(ov, `🕵️  ${allianceName} — MEMBER INTELLIGENCE`, `${members.length} members · ${members.length - vac} active · ${utcStamp()}`, 10);
  cards(ov, 4, [{ label: 'Members', value: members.length, color: P.navy }, { label: 'Total score', value: Math.round(sum('score')), color: P.blue },
    { label: 'Aircraft', value: sum('aircraft'), color: P.red }, { label: 'Tanks', value: sum('tanks'), color: P.red }, { label: 'Nukes', value: sum('nukes'), color: sum('nukes') ? P.red : P.green }]);
  cards(ov, 7, [{ label: 'Soldiers', value: sum('soldiers'), color: P.gray }, { label: 'Ships', value: sum('ships'), color: P.gray },
    { label: 'Missiles', value: sum('missiles'), color: P.amber }, { label: 'In beige', value: beige, color: P.amber }, { label: 'Vacation mode', value: vac, color: P.gray }]);
  section(ov, 10, 'About this sheet', 10);
  paragraph(ov, 11, `The "Members" tab lists every member, strongest score first. Use the filter arrows on the header row to sort or filter. Alliance page: ${allianceUrl(allianceId)}`, 10, { height: 34 });

  const ms = wb.addSheet('Members', { tabColor: P.red, freeze: { row: 1, col: 1 }, cols: [28, 10, 8, 12, 11, 10, 9, 10, 8, 10, 10, 16] });
  header(ms, 1, ['Nation', 'NS', 'Cities', 'Soldiers', 'Tanks', 'Aircraft', 'Ships', 'Missiles', 'Nukes', 'Offensive wars', 'Defensive wars', 'Status'], 1,
    ['left', 'right', 'right', 'right', 'right', 'right', 'right', 'right', 'right', 'center', 'center', 'center']);
  const sorted = [...members].sort((a, b) => num(b.score) - num(a.score));
  sorted.forEach((m, i) => {
    const r = i + 2, z = i % 2 ? { bg: P.stripe } : {}, vm = num(m.vacation_mode_turns) > 0, bg = num(m.beige_turns) > 0;
    ms.set(r, 1, linkCell(m.id, m.nation_name), { color: vm ? P.gray : P.blue, underline: true, bold: true, ...z, ...BORDER });
    ms.set(r, 2, Math.round(num(m.score)), { numFmt: '#,##0', h: 'right', ...z, ...BORDER });
    ms.set(r, 3, num(m.num_cities), { h: 'right', ...z, ...BORDER });
    ['soldiers', 'tanks', 'aircraft', 'ships', 'missiles'].forEach((k, j) => ms.set(r, 4 + j, num(m[k]), { numFmt: '#,##0', h: 'right', ...z, ...BORDER }));
    ms.set(r, 9, num(m.nukes), { numFmt: '#,##0', h: 'right', ...(num(m.nukes) ? { color: P.red, bold: true } : z), ...BORDER });
    ms.set(r, 10, num(m.offensive_wars_count), { h: 'center', ...z, ...BORDER });
    ms.set(r, 11, num(m.defensive_wars_count), { h: 'center', ...z, ...BORDER });
    ms.set(r, 12, vm ? '🏖 vacation' : bg ? `🟡 beige ${num(m.beige_turns)}t` : '✅ active', { h: 'center', bold: true, color: vm ? P.gray : bg ? P.amber : P.green, ...z, ...BORDER });
  });
  if (sorted.length) ms.filter(1, 1, sorted.length + 1, 12);
  return wb.toBuffer();
}

// ============================================================
// 4. WAR LISTS — /war defensive | offensive
// ============================================================
function warListSheet({ defensive, wars, allianceName }) {
  const wb = new Workbook();
  const side = defensive ? 'attacker' : 'defender', mine = defensive ? 'defender' : 'attacker';
  const title = defensive ? `DEFENSIVE WARS — ${allianceName}` : `OFFENSIVE WARS — ${allianceName}`;
  const missiles = wars.filter(w => num(w[side]?.missiles) > 0).length, nukes = wars.filter(w => num(w[side]?.nukes) > 0).length;

  const ov = wb.addSheet('Overview', { tabColor: defensive ? P.red : P.blue, gridlines: false, cols: Array(10).fill(15.5) });
  banner(ov, `${defensive ? '🛡️' : '⚔️'}  ${title}`, `${wars.length} active wars · ${utcStamp()}`, 10);
  cards(ov, 4, defensive
    ? [{ label: 'Members under attack', value: wars.length, color: P.red }, { label: 'Wars with missiles', value: missiles, color: missiles ? P.orange : P.green }, { label: 'Wars with nukes', value: nukes, color: nukes ? P.red : P.green }]
    : [{ label: 'Active attacks', value: wars.length, color: P.blue }, { label: 'Alliances hit', value: new Set(wars.map(w => w.defender?.alliance?.name || 'None')).size, color: P.navy }]);
  section(ov, 7, 'About this sheet', 10);
  paragraph(ov, 8, 'One row per active war. Click a nation to open it in-game, or "war" for the war timeline. Use the filter arrows to sort.', 10, { height: 24 });

  const ws = wb.addSheet('Wars', { tabColor: defensive ? P.red : P.blue, freeze: { row: 1 }, cols: [27, 10, 27, 24, 10, 11, 11, 11, 11, 9] });
  header(ws, 1, [defensive ? 'Our member' : 'Our attacker', 'NS', defensive ? 'Attacker' : 'Target', 'Alliance', 'NS', 'Aircraft', 'Tanks', defensive ? 'Missiles' : 'Turns left', defensive ? 'Nukes' : '', 'War'], 1,
    ['left', 'right', 'left', 'left', 'right', 'right', 'right', 'center', 'center', 'center']);
  wars.forEach((w, i) => {
    const r = i + 2, z = i % 2 ? { bg: P.stripe } : {};
    ws.set(r, 1, linkCell(w[mine]?.id, w[mine]?.nation_name || '?'), { color: P.blue, underline: true, bold: true, ...z, ...BORDER });
    ws.set(r, 2, Math.round(num(w[mine]?.score)), { numFmt: '#,##0', h: 'right', ...z, ...BORDER });
    ws.set(r, 3, linkCell(w[side]?.id, w[side]?.nation_name || '?'), { color: P.blue, underline: true, ...z, ...BORDER });
    ws.set(r, 4, w[side]?.alliance?.name || 'None', { ...z, ...BORDER });
    ws.set(r, 5, Math.round(num(w[side]?.score)), { numFmt: '#,##0', h: 'right', ...z, ...BORDER });
    ws.set(r, 6, num(w[side]?.aircraft), { numFmt: '#,##0', h: 'right', ...z, ...BORDER });
    ws.set(r, 7, num(w[side]?.tanks), { numFmt: '#,##0', h: 'right', ...z, ...BORDER });
    ws.set(r, 8, defensive ? num(w[side]?.missiles) : num(w.turnsleft), { h: 'center', ...(defensive && num(w[side]?.missiles) ? { color: P.orange, bold: true } : z), ...BORDER });
    ws.set(r, 9, defensive ? num(w[side]?.nukes) : '', { h: 'center', ...(defensive && num(w[side]?.nukes) ? { color: P.red, bold: true } : z), ...BORDER });
    ws.set(r, 10, { link: `https://politicsandwar.com/nation/war/timeline/war=${w.id}`, text: 'war' }, { color: P.blue, underline: true, h: 'center', ...z, ...BORDER });
  });
  if (wars.length) ws.filter(1, 1, wars.length + 1, 10);
  return wb.toBuffer();
}

// ============================================================
// 5. CONNECTION TEST — /googledocs test
// ============================================================
function testSheet({ serverName }) {
  const wb = new Workbook();
  const ws = wb.addSheet('Connection test', { tabColor: P.green, gridlines: false, cols: Array(10).fill(15.5) });
  banner(ws, '✅  Google Sheets is connected', `${serverName} · ${utcStamp()}`, 10);
  cards(ws, 4, [{ label: 'Working', value: 1, color: P.green }, { label: 'Formatting', value: '✔', color: P.blue }]);
  section(ws, 7, 'What you should see', 10);
  paragraph(ws, 8, 'A dark banner, two cards, a colour legend and a table below with a dark header row and striped rows. If it looks right, bot spreadsheets will look like this.', 10, { height: 34 });
  classLegend(ws, 10);
  header(ws, 13, ['Check', '', '', 'Result'], 1); ws.merge(13, 1, 13, 3); ws.merge(13, 4, 13, 6); ws.fill(13, 5, 13, 6, { bg: P.head });
  [['Colours and tables', 'Working'], ['Links', null]].forEach(([a, b], i) => {
    ws.set(14 + i, 1, a, { ...BORDER }).fill(14 + i, 2, 14 + i, 3, BORDER).merge(14 + i, 1, 14 + i, 3);
    ws.set(14 + i, 4, b === null ? { link: 'https://politicsandwar.com', text: 'politicsandwar.com' } : b, { bold: true, color: b === null ? P.blue : P.green, underline: b === null, ...BORDER }).fill(14 + i, 5, 14 + i, 6, BORDER).merge(14 + i, 4, 14 + i, 6);
  });
  return wb.toBuffer();
}

module.exports = { blitzPlanSheet, blitzDraftSheet, enemyMembersSheet, warListSheet, testSheet };
