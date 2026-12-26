'use strict';
/* =========================================================
   FINALOG — Tableau de bord silos & flux
   Données : LIVRAISON_RECEPTION_CAMIONS_WAGONS_2026.xlsx
             ETAT LES SILO.xlsx
   ========================================================= */
const APP = JSON.parse(document.getElementById('appdata').textContent);
const FIELDS = APP.fields;
function keyOf(r) { return r.t + '|' + r.dt + '|' + r.m + '|' + Math.round(r.n || 0); }
const BASE = APP.records.map((a, i) => {
  const o = { id: 'b' + i };
  FIELDS.forEach((k, j) => { o[k] = a[j]; });
  o.k = keyOf(o);
  return o;
});
const LOTS = APP.lots;
const APP_VERSION = '2026.12.25.27';   // version de ce fichier, affichée et comparée au manifeste
const EMBEDDED = !!(APP.meta && APP.meta.embedded);   // les chiffres sont dans l'application
const LS_KEY = 'finalog.dash.v1';
const SILO_COUNT = 16;   // silos 1..16

const DEFAULTS = {
  capacity: 5500,               // capacité par silo (t) — silos 1 à 14
  caps: { '15': 1500, '16': 1500 }, // exceptions : silos 15 et 16
  syncUrl: '',                 // lien du classeur camions / wagons (facultatif)
  siloUrl: '',                 // lien de l'etat des silos (facultatif)
  drivePath: 'ANAS/CLIENT/SILO', // dossier OneDrive des deux classeurs
  publicLink: (APP.meta && APP.meta.publicLink) || '',   // lien dossier partage (facultatif)
  linkLiv: (APP.meta && APP.meta.linkLiv) || '',         // lien public du classeur camions / wagons
  linkEtat: (APP.meta && APP.meta.linkEtat) || '',       // lien public de l'etat des silos
  lastSyncAt: 0,
  syncBusy: false,
  pw: '',                       // empreinte du mot de passe
  pwAsked: false,               // le code a-t-il deja ete propose ?
  lastSync: '',
  lastSyncNote: '',
  updateUrl: '',                // URL du manifeste de mise à jour (JSON)
  lastUpdateCheck: 0,
  lastUpdateNote: ''
};

let S = {
  tab: 'overview',
  filters: { from: '', to: '', dir: 'all', mode: 'all', prod: 'all', client: 'all', silo: 'all', q: '' },
  page: 1, pageSize: 60, sort: { key: 'dt', dir: -1 },
  edits: {}, added: [], del: {},
  siloVide: {},                 // silos marques vides a la main ("8": 1)
  auDate: '',                   // situation a une date ('' = aujourd'hui)
  settings: { ...DEFAULTS },
  locked: false,
  siloOpen: null,
  pivot: { dir: 'all', mode: 'all' },
  tr: { from: '', to: '', q: '', dir: 'all', mode: 'all' }
};

/* ---------------- persistence ---------------- */
function save() {
  try {
    localStorage.setItem(LS_KEY, JSON.stringify({
      edits: S.edits, added: S.added, del: S.del, siloVide: S.siloVide, auDate: S.auDate, settings: S.settings, filters: S.filters, tr: S.tr
    }));
  } catch (e) { /* quota / mode privé */ }
}
function load() {
  try {
    const raw = localStorage.getItem(LS_KEY);
    if (!raw) return;
    const d = JSON.parse(raw);
    S.edits = d.edits || {}; S.added = d.added || []; S.del = d.del || {}; S.siloVide = d.siloVide || {}; S.auDate = d.auDate || '';
    S.settings = { ...DEFAULTS, ...(d.settings || {}) };
    if (d.filters) S.filters = { ...S.filters, ...d.filters };
    if (d.tr) S.tr = { ...S.tr, ...d.tr };
  } catch (e) { }
}

/* ---------------- formatting ---------------- */
const nf0raw = new Intl.NumberFormat('fr-FR', { maximumFractionDigits: 0 });
const nf2raw = new Intl.NumberFormat('fr-FR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const nf1raw = new Intl.NumberFormat('fr-FR', { minimumFractionDigits: 1, maximumFractionDigits: 1 });
const sp = v => String(v).replace(/[\u202f\u00a0]/g, ' ');
const nf0 = { format: v => sp(nf0raw.format(v)) };
const nf2 = { format: v => sp(nf2raw.format(v)) };
const nf1 = { format: v => sp(nf1raw.format(v)) };
function t(kg) { return nf2.format((kg || 0) / 1000); }          // kg -> "12 345,67"
function t1(kg) { return nf1.format((kg || 0) / 1000); }
function n(v) { return nf0.format(v || 0); }
function pct(v, d = 0) { return nf1.format(v).replace(',0', '') + ' %'; }
function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
const MONTHS = ['Janvier', 'Février', 'Mars', 'Avril', 'Mai', 'Juin', 'Juillet', 'Août', 'Septembre', 'Octobre', 'Novembre', 'Décembre'];
const MONTHS_S = ['Jan', 'Fév', 'Mar', 'Avr', 'Mai', 'Juin', 'Juil', 'Aoû', 'Sep', 'Oct', 'Nov', 'Déc'];
function dmy(iso) { if (!iso) return '—'; const p = iso.slice(0, 10).split('-'); return p[2] + '/' + p[1] + '/' + p[0]; }
function dm(iso) { if (!iso) return '—'; const p = iso.slice(0, 10).split('-'); return p[2] + '/' + p[1]; }
function todayISO() { const d = new Date(); return d.toISOString().slice(0, 10); }

/* ---------------- records ---------------- */
function allRecords() {
  const out = [];
  for (let i = 0; i < BASE.length; i++) {
    const r = BASE[i];
    if (S.del[r.k]) continue;
    const e = S.edits[r.k];
    out.push(e ? Object.assign({}, r, e) : r);
  }
  for (const a of S.added) out.push(a);
  return out;
}
function passFilter(r, f) {
  if (f.from && r.dt.slice(0, 10) < f.from) return false;
  if (f.to && r.dt.slice(0, 10) > f.to) return false;
  if (f.dir !== 'all' && r.d !== (f.dir === 'liv' ? 1 : 0)) return false;
  if (f.mode !== 'all' && r.t !== (f.mode === 'camion' ? 0 : 1)) return false;
  if (f.prod !== 'all' && r.pr !== f.prod) return false;
  if (f.client !== 'all' && r.c !== f.client) return false;
  if (f.silo !== 'all' && r.s !== f.silo) return false;
  if (f.q) {
    const q = f.q.toLowerCase();
    const hay = (r.m + ' ' + r.c + ' ' + r.nv + ' ' + r.lo + ' ' + r.tr + ' ' + r.pr + ' ' + r.s).toLowerCase();
    if (hay.indexOf(q) < 0) return false;
  }
  return true;
}
function view(f) { return allRecords().filter(r => passFilter(r, f || S.filters)); }

/* ---------------- aggregation ---------------- */
function sum(rows, k) { let s = 0; for (const r of rows) s += (r[k] || 0); return s; }
function groupBy(rows, keyFn) {
  const m = new Map();
  for (const r of rows) {
    const k = keyFn(r);
    let g = m.get(k);
    if (!g) { g = { key: k, n: 0, kg: 0, rows: [] }; m.set(k, g); }
    g.n++; g.kg += (r.n || 0); g.rows.push(r);
  }
  return m;
}
function byMonth(rows) {
  const out = [];
  for (let i = 0; i < 12; i++) out.push({ m: i, rec: 0, liv: 0, recN: 0, livN: 0, recC: 0, recW: 0, livC: 0, livW: 0, recCN: 0, recWN: 0, livCN: 0, livWN: 0 });
  for (const r of rows) {
    const mi = parseInt(r.dt.slice(5, 7), 10) - 1;
    if (mi < 0 || mi > 11) continue;
    const o = out[mi], kg = r.n || 0;
    if (r.d === 0) {
      o.rec += kg; o.recN++;
      if (r.t === 1) { o.recW += kg; o.recWN++; } else { o.recC += kg; o.recCN++; }
    } else {
      o.liv += kg; o.livN++;
      if (r.t === 1) { o.livW += kg; o.livWN++; } else { o.livC += kg; o.livCN++; }
    }
  }
  return out;
}
function recapByMonth(rows) {
  // reproduit l'onglet « par mois » : camions / wagons / total par sens
  const out = [];
  for (let i = 0; i < 12; i++) out.push({ m: i, lcN: 0, lcKg: 0, lwN: 0, lwKg: 0, rcN: 0, rcKg: 0, rwN: 0, rwKg: 0 });
  for (const r of rows) {
    const mi = parseInt(r.dt.slice(5, 7), 10) - 1;
    if (mi < 0 || mi > 11) continue;
    const o = out[mi];
    if (r.d === 1) { if (r.t === 0) { o.lcN++; o.lcKg += r.n || 0; } else { o.lwN++; o.lwKg += r.n || 0; } }
    else { if (r.t === 0) { o.rcN++; o.rcKg += r.n || 0; } else { o.rwN++; o.rwKg += r.n || 0; } }
  }
  return out;
}
function siloCap(silo) {
  const c = S.settings.caps && S.settings.caps[String(silo)];
  return (c && c > 0) ? c : (S.settings.capacity || 5500);
}
function siloStock() {
  // Stock actuel par silo = lot marqué « En stock à ce jour » dans ETAT LES SILO.
  // Réception et livraison sont des cumuls d'activité (année en cours), jamais du stock :
  // un silo est vidé puis rempli plusieurs fois, donc rec - liv ne veut pas dire « ce qui reste ».
  const map = new Map();
  const blank = k => ({ silo: k, rec: 0, liv: 0, recN: 0, livN: 0, kg: 0, lots: [], cur: null });
  for (let i = 1; i <= SILO_COUNT; i++) map.set(String(i), blank(String(i)));
  for (const r of allRecords()) {
    const k = String(r.s || '').trim();
    if (!k) continue;
    if (!map.has(k)) map.set(k, blank(k));
    const g = map.get(k);
    if (r.d === 0) { g.rec += r.n || 0; g.recN++; } else { g.liv += r.n || 0; g.livN++; }
  }
  const arr = Array.from(map.values());
  arr.forEach(g => {
    g.lots = lotsOfSilo(g.silo);
    g.cur = g.lots.filter(l => (l.obs || '').toLowerCase().indexOf('en stock') === 0)[0] || null;
    g.lotKg = g.cur ? g.cur.stock : 0;
    // livraisons du même silo datées APRÈS l'arrivée du lot en cours :
    // l'ETAT LES SILO ne les connaît pas encore, la pesée les connaît.
    g.livAfter = 0;
    if (g.cur && g.cur.date) {
      for (const r of allRecords()) {
        if (r.d !== 1) continue;
        if (String(r.s || '').trim() !== String(g.silo)) continue;
        if (String(r.dt || '').slice(0, 10) > String(g.cur.date).slice(0, 10)) g.livAfter += r.n || 0;
      }
    }
    g.kg = Math.max(0, g.lotKg - g.livAfter);
  });
  arr.sort((a, b) => (parseInt(a.silo) || 99) - (parseInt(b.silo) || 99));
  const total = arr.reduce((s, x) => s + x.kg, 0);
  const recTotal = arr.reduce((s, x) => s + x.rec, 0);
  const livTotal = arr.reduce((s, x) => s + x.liv, 0);
  const recN = arr.reduce((s, x) => s + x.recN, 0);
  const livN = arr.reduce((s, x) => s + x.livN, 0);
  return { silos: arr, total, recTotal, livTotal, recN, livN };
}

/* Situation a une date : on part du stock d'aujourd'hui et on retire tout ce
   qui est entre ensuite (receptions ajoutees, livraisons retirees). */
function siloStockAt(dateStr) {
  const D = String(dateStr || '').slice(0, 10);
  const now = siloStock();
  if (!D) return now;
  const recs = allRecords();
  const inDay = {}, outDay = {};
  let inKg = 0, inN = 0, outKg = 0, outN = 0;
  for (const r of recs) {
    const day = String(r.dt || '').slice(0, 10);
    if (day !== D) continue;
    const k = String(r.s || '').trim();
    if (r.d === 0) { inKg += r.n || 0; inN++; inDay[k] = (inDay[k] || 0) + (r.n || 0); }
    else { outKg += r.n || 0; outN++; outDay[k] = (outDay[k] || 0) + (r.n || 0); }
  }
  const silos = now.silos.map(g => {
    const k = String(g.silo);
    let recAfter = 0, livAfter = 0;
    for (const r of recs) {
      if (String(r.s || '').trim() !== k) continue;
      if (String(r.dt || '').slice(0, 10) <= D) continue;
      if (r.d === 0) recAfter += r.n || 0; else livAfter += r.n || 0;
    }
    return Object.assign({}, g, { kgNow: g.kg, kg: Math.max(0, g.kg - recAfter + livAfter),
                                  inDay: inDay[k] || 0, outDay: outDay[k] || 0 });
  });
  const total = silos.reduce((a, x) => a + x.kg, 0);
  return { silos, total, recTotal: now.recTotal, livTotal: now.livTotal, recN: now.recN, livN: now.livN,
           date: D, inKg, inN, outKg, outN };
}
function siloDeclared(silo) {
  let kg = 0;
  for (const l of LOTS) {
    if (String(l.silo) !== String(silo)) continue;
    if ((l.obs || '').toLowerCase().indexOf('en stock') === 0) kg += l.stock;
  }
  return kg;
}
function declaredTotal() {
  let kg = 0;
  for (const l of LOTS) if ((l.obs || '').toLowerCase().indexOf('en stock') === 0) kg += l.stock;
  return kg;
}
function lotsOfSilo(silo) {
  return LOTS.filter(l => String(l.silo) === String(silo));
}
function produits(rows) { return Array.from(groupBy(rows, r => r.pr || '—').values()).sort((a, b) => b.kg - a.kg); }
function clients(rows) { return Array.from(groupBy(rows, r => r.c || '—').values()).sort((a, b) => b.kg - a.kg); }
function navires(rows) { return Array.from(groupBy(rows, r => r.nv || '—').values()).sort((a, b) => b.kg - a.kg); }

/* ================= charts (SVG, sans dépendance) ================= */
function chartBars(labels, series) {
  const W = 720, H = 250, pl = 52, pr = 10, pt = 12, pb = 26;
  const iw = W - pl - pr, ih = H - pt - pb;
  let mx = 0;
  series.forEach(s => s.values.forEach(v => { if (v > mx) mx = v; }));
  const max = Math.max(1000, Math.ceil(mx / 1000000) * 1000);
  const nb = labels.length, bw = iw / nb, k = series.length;
  const bar = Math.min(20, (bw * 0.68) / k);
  let g = '';
  for (let i = 0; i <= 4; i++) {
    const y = pt + ih - (ih * i / 4);
    g += `<line class="grid-l" x1="${pl}" y1="${y.toFixed(1)}" x2="${W - pr}" y2="${y.toFixed(1)}"/>`;
    g += `<text class="axis-l" x="${pl - 8}" y="${(y + 3.5).toFixed(1)}" text-anchor="end">${nf0.format(max * i / 4)}</text>`;
  }
  labels.forEach((lab, i) => {
    const cx = pl + bw * i + bw / 2;
    const totalW = k * bar + (k - 1) * 3;
    series.forEach((sr, j) => {
      const v = sr.values[i] || 0;
      const h = ih * (v / 1000) / max;
      const x = cx - totalW / 2 + j * (bar + 3);
      if (v > 0) g += `<rect x="${x.toFixed(1)}" y="${(pt + ih - h).toFixed(1)}" width="${bar.toFixed(1)}" height="${Math.max(1, h).toFixed(1)}" rx="3" style="fill:${sr.color}"><title>${lab} · ${sr.name} ${t(v)} t (${n(sr.counts ? sr.counts[i] : 0)} pesees)</title></rect>`;
    });
    g += `<text class="axis-l" x="${cx.toFixed(1)}" y="${H - 8}" text-anchor="middle">${lab}</text>`;
  });
  g += `<line x1="${pl}" y1="${pt + ih}" x2="${W - pr}" y2="${pt + ih}" stroke="var(--line)" stroke-width="1"/>`;
  return `<svg class="chart" viewBox="0 0 ${W} ${H}" role="img" aria-label="Tonnage par mois">${g}</svg>`;
}

function chartDonut(items, total) {
  const R = 54, C = 2 * Math.PI * R, cx = 70, cy = 70;
  let off = 0, g = '';
  const sumv = items.reduce((s, x) => s + x.kg, 0) || 1;
  items.forEach(it => {
    const frac = it.kg / sumv, len = C * frac;
    g += `<circle cx="${cx}" cy="${cy}" r="${R}" style="fill:none;stroke:${it.color}" stroke-width="16"
      stroke-dasharray="${len.toFixed(2)} ${(C - len).toFixed(2)}" stroke-dashoffset="${(-off).toFixed(2)}"
      transform="rotate(-90 ${cx} ${cy})"><title>${esc(it.label)} · ${t(it.kg)} t (${(frac * 100).toFixed(1)} %)</title></circle>`;
    off += len;
  });
  return `<svg class="chart" viewBox="0 0 140 140" style="max-width:150px">${g}
    <text x="${cx}" y="${cy - 2}" text-anchor="middle" font-size="15" font-weight="700" fill="var(--ink)">${nf0.format((total || sumv) / 1000)}</text>
    <text x="${cx}" y="${cy + 13}" text-anchor="middle" font-size="9.5" fill="var(--ink3)">tonnes</text></svg>`;
}

function hbars(items, color, fmt) {
  const max = Math.max(1, ...items.map(i => i.kg));
  return items.map(i => `<div class="hbar-row">
    <div class="hbar-lab" title="${esc(i.key)}">${esc(i.key)}</div>
    <div class="hbar-val">${fmt ? fmt(i) : t(i.kg) + ' t'}</div>
    <div class="hbar-track"><i style="width:${(i.kg / max * 100).toFixed(1)}%;background:${color}"></i></div>
  </div>`).join('');
}

const PROD_COLORS = { 'BT': '#1B6FD1', 'MAÏS': '#D99A0B', 'BD': '#7A5AF8', 'ORGE': '#0E9384', 'BTF': '#8A94A6' };
const PROD_LABEL = { 'BT': 'BT — blé tendre', 'BD': 'BD — blé dur', 'MAÏS': 'Maïs', 'ORGE': 'Orge', 'BTF': 'BT fourrager' };
const PROD_SHORT = { 'BT': 'BT', 'BD': 'BD', 'MAÏS': 'Maïs', 'ORGE': 'Orge', 'BTF': 'BTF' };
function prodColor(p) { return PROD_COLORS[p] || '#98A2B3'; }
function prodLabel(p) { return PROD_LABEL[p] || p; }

/* ================= petits composants ================= */
function kpi(label, value, sub, barPct) {
  return `<div class="kpi">
    <div class="kpi-k">${label}</div>
    <div class="kpi-v">${value}</div>
    <div class="kpi-s">${sub || ''}</div>
    ${barPct != null ? `<div class="kpi-bar"><i style="width:${Math.min(100, barPct).toFixed(1)}%"></i></div>` : ''}
  </div>`;
}
function chipDir(d) { return d === 1 ? '<span class="chip liv">Livraison</span>' : '<span class="chip rec">Réception</span>'; }
function chipMode(m) { return m === 1 ? '<span class="chip">Wagon</span>' : '<span class="chip">Camion</span>'; }

function optList(values, sel, allLabel) {
  return `<option value="all">${esc(allLabel)}</option>` + values.map(v =>
    `<option value="${esc(v)}"${v === sel ? ' selected' : ''}>${esc(v)}</option>`).join('');
}

function toast(msg) {
  let el = document.querySelector('.toast');
  if (!el) { el = document.createElement('div'); el.className = 'toast'; document.body.appendChild(el); }
  el.textContent = msg; el.classList.add('on');
  clearTimeout(el._t); el._t = setTimeout(() => el.classList.remove('on'), 2400);
}

/* ================= VUES ================= */
function matrixFlux(rows) {
  const rec = rows.filter(r => r.d === 0), liv = rows.filter(r => r.d === 1);
  const rw = rec.filter(r => r.t === 1), rc = rec.filter(r => r.t === 0);
  const lw = liv.filter(r => r.t === 1), lc = liv.filter(r => r.t === 0);
  const cell = (r, color) => `<td class="r"><b style="color:${color}">${t(sum(r, 'n'))}</b><div class="muted" style="font-size:11px">${n(r.length)} pesées</div></td>`;
  return `<div class="tbl-wrap"><table>
    <thead><tr><th></th><th class="r">Wagons</th><th class="r">Camions</th><th class="r">Total</th></tr></thead>
    <tbody>
      <tr><td><span class="chip rec">Réception</span></td>${cell(rw, 'var(--rec)')}${cell(rc, 'var(--rec)')}<td class="r"><b>${t(sum(rec, 'n'))}</b><div class="muted" style="font-size:11px">${n(rec.length)} pesées</div></td></tr>
      <tr><td><span class="chip liv">Livraison</span></td>${cell(lw, 'var(--brand)')}${cell(lc, 'var(--brand)')}<td class="r"><b>${t(sum(liv, 'n'))}</b><div class="muted" style="font-size:11px">${n(liv.length)} pesées</div></td></tr>
    </tbody>
    <tfoot><tr class="total"><td>Total</td><td class="r">${t(sum(rw, 'n') + sum(lw, 'n'))}</td><td class="r">${t(sum(rc, 'n') + sum(lc, 'n'))}</td><td class="r">${t(sum(rows, 'n'))}</td></tr></tfoot>
  </table></div>`;
}

function chartRec(months) {
  return chartBars(MONTHS_S, [
    { name: 'Camions', color: 'var(--c-blue)', values: months.map(m => m.recC), counts: months.map(m => m.recCN) },
    { name: 'Wagons', color: 'var(--c-teal)', values: months.map(m => m.recW), counts: months.map(m => m.recWN) }
  ]);
}
function chartLiv(months) {
  return chartBars(MONTHS_S, [
    { name: 'Camions', color: 'var(--c-brand)', values: months.map(m => m.livC), counts: months.map(m => m.livCN) },
    { name: 'Wagons', color: 'var(--c-amber)', values: months.map(m => m.livW), counts: months.map(m => m.livWN) }
  ]);
}

function viewOverview() {
  const rows = view();
  const rec = rows.filter(r => r.d === 0), liv = rows.filter(r => r.d === 1);
  const st = siloStock();
  const months = byMonth(rows);
  const prod = produits(rec);
  const cli = clients(rows).slice(0, 8);
  const navs = navires(rows).length;
  const totalProd = prod.reduce((s, x) => s + x.kg, 0);

  const donutItems = prod.map(p => ({ label: prodLabel(p.key), kg: p.kg, color: prodColor(p.key) }));
  const legend = prod.map(p => `<span><i style="background:${prodColor(p.key)}"></i>${esc(prodLabel(p.key))} · <b>${t(p.kg)} t</b></span>`).join('');

  return `
  <div class="grid g4">
    ${kpi('Réception', t(sum(rec, 'n')) + ' <small>t</small>',
    `Wagons <b>${t(sum(rec.filter(r => r.t === 1), 'n'))} t</b> (${n(rec.filter(r => r.t === 1).length)}) · Camions <b>${t(sum(rec.filter(r => r.t === 0), 'n'))} t</b> (${n(rec.filter(r => r.t === 0).length)})`)}
    ${kpi('Livraison', t(sum(liv, 'n')) + ' <small>t</small>',
      `Wagons <b>${t(sum(liv.filter(r => r.t === 1), 'n'))} t</b> (${n(liv.filter(r => r.t === 1).length)}) · Camions <b>${t(sum(liv.filter(r => r.t === 0), 'n'))} t</b> (${n(liv.filter(r => r.t === 0).length)})`)}
    ${kpi('Stock en silo', t(st.total) + ' <small>t</small>', `lots « en stock à ce jour » · ${st.silos.filter(s => s.kg > 0).length} silos sur ${SILO_COUNT}`)}
    ${kpi('Activité', n(rows.length) + ' <small>pesées</small>', `${n(navs)} navires · ${n(new Set(rows.map(r => r.c)).size)} clients`)}
  </div>

  <div class="grid g21 mt16">
    <div class="card">
      <div class="card-h"><div><h3 class="card-t">Réception et livraison par moyen</h3><div class="card-s">Tonnage pesé, camions et wagons séparés</div></div>
        <div class="right"><button class="btn sm" data-act="tab" data-tab="flux">Détail</button></div></div>
      ${matrixFlux(rows)}
    </div>
    <div class="card">
      <div class="card-h"><div><h3 class="card-t">Répartition par produit</h3><div class="card-s">Réception</div></div></div>
      <div class="card-b">
        <div style="display:flex;gap:18px;align-items:center;flex-wrap:wrap">
          ${chartDonut(donutItems, totalProd)}
          <div class="legend" style="flex-direction:column;align-items:flex-start;gap:9px;flex:1">${legend || '<span class="muted">Aucune donnée</span>'}</div>
        </div>
      </div>
    </div>
  </div>

  <div class="grid g2 mt16">
    <div class="card">
      <div class="card-h"><div><h3 class="card-t">Réception par mois</h3><div class="card-s">Camions et wagons</div></div>
        <div class="right legend"><span><i style="background:var(--c-blue)"></i>Camions</span><span><i style="background:var(--c-teal)"></i>Wagons</span></div></div>
      <div class="card-b">${chartRec(months)}</div>
    </div>
    <div class="card">
      <div class="card-h"><div><h3 class="card-t">Livraison par mois</h3><div class="card-s">Camions et wagons</div></div>
        <div class="right legend"><span><i style="background:var(--c-brand)"></i>Camions</span><span><i style="background:var(--c-amber)"></i>Wagons</span></div></div>
      <div class="card-b">${chartLiv(months)}</div>
    </div>
  </div>

  <div class="card mt16">
    <div class="card-h"><div><h3 class="card-t">Silos</h3><div class="card-s">Réception − livraison, silos 1 à 16</div></div>
      <div class="right"><button class="btn sm" data-act="tab" data-tab="silos">Détail</button></div></div>
    <div class="card-b"><div class="silo-visual-grid compact">${st.silos.map(s => siloCard(s, st.total)).join('')}</div></div>
  </div>

  <div class="card mt16">
    <div class="card-h"><div><h3 class="card-t">Principaux clients</h3><div class="card-s">Tonnage réception + livraison</div></div>
      <div class="right"><button class="btn sm" data-act="tab" data-tab="clients">Détail</button></div></div>
    <div class="card-b hbars-2">${cli.length ? hbars(cli, 'var(--brand)') : '<div class="empty-state">Aucune donnée</div>'}</div>
  </div>`;
}

let _scId = 0;
function siloArt(s) {
  const cap = siloCap(s.silo);
  const level = cap ? (s.kg / 1000) / cap : 0;
  const neg = level < 0;
  const f = Math.max(0, Math.min(1, level));
  const over = level > 1.005;
  const id = 'sc' + (++_scId);
  const X = 10, Y = 26, W = 60, H = 100;
  const fillH = H * f;
  const fillY = Y + H - fillH;
  const c1 = over ? 'var(--danger)' : 'var(--silo-accent)';
  const c2 = over ? 'var(--danger)' : 'var(--c-brand)';
  return `<svg class="silo-art" viewBox="0 0 80 150" role="img" aria-label="Silo ${esc(s.silo)}">
    <defs>
      <linearGradient id="${id}" x1="0" y1="0" x2="0" y2="1">
        <stop offset="0" style="stop-color:${c1}"/><stop offset="1" style="stop-color:${c2}"/>
      </linearGradient>
      <clipPath id="${id}c"><rect x="${X}" y="${Y}" width="${W}" height="${H}" rx="3"/></clipPath>
    </defs>
    <path d="M40 5 L73 23 L7 23 Z" style="fill:var(--silo-roof);stroke:var(--silo-line)" stroke-width="1.2" stroke-linejoin="round"/>
    <rect x="${X}" y="${Y}" width="${W}" height="${H}" rx="3" style="fill:var(--silo-body);stroke:var(--silo-line)" stroke-width="1.2"/>
    ${f > 0 ? `<g clip-path="url(#${id}c)"><rect x="${X}" y="${fillY.toFixed(1)}" width="${W}" height="${Math.max(0.6, fillH).toFixed(1)}" fill="url(#${id})"/>
      <rect x="${X}" y="${fillY.toFixed(1)}" width="${W}" height="2" fill="rgba(255,255,255,.45)"/></g>` : ''}
    <path d="M10 126 L26 142 L54 142 L70 126" style="fill:var(--silo-base);stroke:var(--silo-line)" stroke-width="1.2" stroke-linejoin="round"/>
    ${over ? '<path d="M40 -1 L47 11 L33 11 Z" style="fill:var(--danger)"/>' : ''}
    ${neg ? '<text x="40" y="80" text-anchor="middle" font-size="26" font-weight="800" style="fill:var(--danger)">−</text>' : ''}
  </svg>`;
}

/* Etat declare a la main : la carte du silo affiche 0, les totaux ne bougent pas. */
function siloVide(silo) { return !!(S.siloVide && S.siloVide[String(silo)]); }

function siloCard(s, totalKg) {
  const cap = siloCap(s.silo);
  const vide = !s.au && siloVide(s.silo);
  const lvl = cap ? (s.kg / 1000) / cap * 100 : 0;
  const over = !vide && lvl > 100.5, neg = !vide && lvl < -0.5;
  const l = s.cur || {};
  const set = s.au ? '' : `<span class="sc-set"><span class="sc-opt${vide ? ' on' : ''}" data-act="siloState" data-silo="${s.silo}" data-v="1" title="Marquer ce silo vide">vide</span><span class="sc-opt${vide ? '' : ' on'}" data-act="siloState" data-silo="${s.silo}" data-v="0" title="Marquer ce silo plein">plein</span></span>`;
  const jour = s.au ? ((s.inDay || s.outDay) ? 'entrées ' + t(s.inDay) + ' · sorties ' + t(s.outDay) : '') : '';
  const sub = jour || (s.au || vide || !s.kg ? 'capacité ' + n(cap) + ' t' : esc([l.navire, l.nature].filter(Boolean).join(' · ')));
  return `<button class="silo-card${s.kg && !vide ? '' : ' empty'}${over ? ' over' : ''}${neg ? ' neg' : ''}" data-act="silo" data-silo="${s.silo}"
      title="Silo ${s.silo} — réception ${t(s.rec)} t − livraison ${t(s.liv)} t = ${t(s.kg)} t sur ${n(cap)} t">
    <div class="sc-head"><span class="sc-n">Silo ${s.silo}</span>${set}${over ? '<span class="sc-flag" title="Au-dessus de la capacité"><svg viewBox="0 0 10 10"><path d="M5 1l4 7H1z"/></svg></span>' : ''}${neg ? '<span class="sc-flag"><svg viewBox="0 0 10 10"><path d="M5 9L1 2h8z"/></svg></span>' : ''}</div>
    ${siloArt(vide ? Object.assign({}, s, { kg: 0 }) : s)}
    <div class="sc-val">${vide ? '0' : (s.kg ? t(s.kg) : '0')}<small>t</small></div>
    <div class="sc-lvl${over || neg ? ' bad' : ''}">${vide || !s.kg ? 'vide' : nf0.format(lvl) + ' %'}</div>
    <div class="sc-sub">${sub}</div>
  </button>`;
}

function emptyView() {
  const a = authState();
  const ok = a.signedIn && !a.expired;
  return `<div class="card"><div class="card-b" style="padding:48px 24px;text-align:center">
    <div style="font-size:16px;font-weight:600;margin-bottom:10px">${ok ? 'Dernière étape' : 'Bienvenue'}</div>
    <p class="muted" style="max-width:460px;margin:0 auto 22px;font-size:13px;line-height:1.65">
      ${ok ? 'Votre compte est connecté. Appuyez sur <b>Synchroniser</b> pour charger vos chiffres.'
           : 'Connectez-vous une fois à votre compte Microsoft, puis synchronisez : vos chiffres sont lus directement dans vos classeurs OneDrive.'}
    </p>
    <div class="hstack" style="justify-content:center;gap:10px">
      ${ok ? '' : '<button class="btn primary" data-act="login">Se connecter</button>'}
      <button class="btn${ok ? ' primary' : ''}" data-act="sync">Synchroniser</button>
    </div>
  </div></div>`;
}

function viewSilos() {
  const au = String(S.auDate || '').slice(0, 10);
  const st = au ? siloStockAt(au) : siloStock();
  if (au) st.silos.forEach(x => { x.au = true; });
  const occ = st.silos.filter(s => s.kg > 0).length;
  const capTot = st.silos.reduce((a, s) => a + siloCap(s.silo) * 1000, 0);
  const over = st.silos.filter(s => s.kg > siloCap(s.silo) * 1000);

  const table = st.silos.map(s => {
    const cap = siloCap(s.silo);
    const pctv = cap ? (s.kg / 1000) / cap * 100 : 0;
    const l = s.cur || {};
    return `<tr>
      <td><b>Silo ${s.silo}</b></td>
      <td class="r muted">${s.rec ? t(s.rec) : '—'}</td>
      <td class="r muted">${s.liv ? t(s.liv) : '—'}</td>
      <td class="r"><b>${s.kg ? t(s.kg) : '—'}</b></td>
      <td class="r muted">${s.livAfter ? '−' + t(s.livAfter) : '—'}</td>
      <td class="r">${n(cap)}</td>
      <td class="r">${s.kg ? `<span class="${pctv > 100.5 ? 'over-txt' : ''}">${pctv.toFixed(0)} %</span>` : '—'}</td>
      <td>${esc(l.client || '—')}</td>
      <td class="trunc" title="${esc(l.navire || '')}">${esc(l.navire || '—')}</td>
      <td>${(s.lots || []).length ? `<span class="chip">${s.lots.length} lot${s.lots.length > 1 ? 's' : ''}</span>` : '<span class="muted">—</span>'}</td>
    </tr>`;
  }).join('');

  const detail = S.siloOpen ? siloDetail(S.siloOpen) : '';

  return `
  <div class="grid g4">
    ${kpi('Stock en silo', t(st.total) + ' <small>t</small>', au ? `situation au ${dmy(au)} · ${occ} silos sur ${SILO_COUNT}` : `somme des lots « en stock à ce jour » · ${occ} silos sur ${SILO_COUNT}`)}
    ${kpi('Capacité déclarée', n(capTot / 1000) + ' <small>t</small>', `${n(siloCap(1))} t par silo · silos 15 et 16 : ${n(siloCap(15))} t`)}
    ${kpi('Remplissage', pct(st.total / capTot * 100), au ? `au ${dmy(au)} · ${occ} silos avec du stock` : `${occ} silos avec du stock · ${st.silos.length} silos`)}
    ${kpi('Cumul réception 2026', t(st.recTotal) + ' <small>t</small>', `${n(st.recN)} pesées · ${t(st.livTotal)} t livrées`)}
  </div>

  ${over.length ? `<div class="banner mt16"><div>
    <b>${over.length} silo${over.length > 1 ? 's' : ''} au-dessus de la capacité.</b> ${over.map(x => `Silo ${x.silo} : ${t(x.kg)} t pour ${n(siloCap(x.silo))} t (${Math.round(x.kg / 1000 / siloCap(x.silo) * 100)} %)`).join(' · ')}.
    </div></div>` : ''}

  <div class="card mt16">
    <div class="card-h"><div><h3 class="card-t">Niveaux des silos</h3><div class="card-s">${au
        ? `Situation au ${dmy(au)} — entrées ce jour ${t(st.inKg)} t (${n(st.inN)} pesées) · sorties ${t(st.outKg)} t (${n(st.outN)} pesées)`
        : `Silos 1 à ${SILO_COUNT}, dans l'ordre — lot en cours moins les livraisons qui ont suivi`}</div></div>
      <div class="right"><label class="au-lbl" title="Voir les silos tels qu'ils étaient à cette date">Situation au
        <input type="date" data-au value="${au}" max="${(APP.meta && APP.meta.generated) || ''}"></label>${au ? '<button class="btn sm" data-act="auToday">Aujourd’hui</button>' : ''}<button class="btn sm" data-act="tab" data-tab="settings">Capacités</button></div></div>
    <div class="card-b"><div class="silo-visual-grid big">${st.silos.map(s => siloCard(s, st.total)).join('')}</div></div>
  </div>

  <div class="card mt16">
    <div class="card-h"><div><h3 class="card-t">État par silo</h3><div class="card-s">${au
        ? `Stock reconstitué au ${dmy(au)} : stock d'aujourd'hui moins les mouvements postérieurs`
        : `Stock = stock final du lot « en stock à ce jour », moins les livraisons du silo datées après l'arrivée de ce lot`}</div></div></div>
    <div class="tbl-wrap"><table>
      <thead><tr><th>Silo</th><th class="r">Réception 2026 (t)</th><th class="r">Livraison 2026 (t)</th><th class="r">Stock (t)</th><th class="r">Livré depuis le lot (t)</th><th class="r">Capacité (t)</th><th class="r">Niveau</th><th>Client</th><th>Navire</th><th>Lots</th></tr></thead>
      <tbody>${table}</tbody>
      <tfoot><tr class="total"><td>Total</td>
        <td class="r">${t(st.recTotal)}</td>
        <td class="r">${t(st.livTotal)}</td>
        <td class="r">${t(st.total)}</td>
        <td class="r muted">${'−' + t(st.silos.reduce((a, x) => a + x.livAfter, 0))}</td>
        <td class="r">${n(capTot / 1000)}</td>
        <td class="r">${(st.total / capTot * 100).toFixed(0)} %</td>
        <td colspan="2"></td></tr></tfoot>
    </table></div>
  </div>

  ${detail}
  `;
}

function siloDetail(silo) {
  const lots = lotsOfSilo(silo);
  if (!lots.length) return '';
  const encours = lots.filter(l => (l.obs || '').toLowerCase().indexOf('en stock') === 0);
  const rows = lots.map(l => `<tr>
    <td>${dmy(l.date)}</td>
    <td class="trunc" title="${esc(l.navire)}">${esc(l.navire || '—')}</td>
    <td>${esc(l.client || '—')}</td>
    <td>${esc(l.nature || '—')}</td>
    <td>${esc(l.origine || '—')}</td>
    <td class="r">${l.wn ? n(l.wn) : '—'}</td>
    <td class="r">${l.wq ? t(l.wq) : '—'}</td>
    <td class="r">${l.cn ? n(l.cn) : '—'}</td>
    <td class="r">${l.cq ? t(l.cq) : '—'}</td>
    <td class="r"><b>${t(l.stock)}</b></td>
    <td>${/en stock/i.test(l.obs) ? '<span class="chip ok">En stock</span>' : `<span class="chip">${esc(l.obs || '—')}</span>`}</td>
  </tr>`).join('');
  return `<div class="card mt16">
    <div class="card-h"><div><h3 class="card-t">Silo ${esc(silo)} — détail des lots</h3>
      <div class="card-s">${encours.length} lot(s) en stock</div></div>
      <div class="right"><button class="btn sm" data-act="closeSilo">Fermer</button></div></div>
    <div class="tbl-wrap"><table>
      <thead><tr><th>Date</th><th>Navire</th><th>Client</th><th>Nature</th><th>Origine</th><th class="r">Wag.</th><th class="r">t wagon</th><th class="r">Cam.</th><th class="r">t camion</th><th class="r">Stock final</th><th>Observation</th></tr></thead>
      <tbody>${rows}</tbody>
    </table></div></div>`;
}

function filterBar() {
  const f = S.filters;
  const rows = allRecords();
  const prods = Array.from(new Set(rows.map(r => r.pr).filter(Boolean))).sort();
  const clis = Array.from(new Set(rows.map(r => r.c).filter(Boolean))).sort();
  const silos = Array.from(new Set(rows.map(r => r.s).filter(Boolean))).sort((a, b) => parseInt(a) - parseInt(b));
  return `<div class="filters">
    <label class="fld">Du<input class="inp" type="date" data-f="from" value="${f.from}"></label>
    <label class="fld">Au<input class="inp" type="date" data-f="to" value="${f.to}"></label>
    <div class="presets" data-act="preset">
      <button data-p="all" class="${!f.from && !f.to ? 'on' : ''}">Tout</button>
      <button data-p="month" class="${isPreset('month') ? 'on' : ''}">Ce mois</button>
      <button data-p="last" class="${isPreset('last') ? 'on' : ''}">Mois dernier</button>
      <button data-p="year" class="${isPreset('year') ? 'on' : ''}">2026</button>
    </div>
    <label class="fld">Sens<select class="sel" data-f="dir">
      <option value="all"${f.dir === 'all' ? ' selected' : ''}>Tout</option>
      <option value="rec"${f.dir === 'rec' ? ' selected' : ''}>Réception</option>
      <option value="liv"${f.dir === 'liv' ? ' selected' : ''}>Livraison</option>
    </select></label>
    <label class="fld">Moyen<select class="sel" data-f="mode">
      <option value="all"${f.mode === 'all' ? ' selected' : ''}>Tout</option>
      <option value="camion"${f.mode === 'camion' ? ' selected' : ''}>Camions</option>
      <option value="wagon"${f.mode === 'wagon' ? ' selected' : ''}>Wagons</option>
    </select></label>
    <label class="fld">Produit<select class="sel" data-f="prod">${optList(prods, f.prod, 'Tous')}</select></label>
    <label class="fld">Client<select class="sel" data-f="client">${optList(clis, f.client, 'Tous')}</select></label>
    <label class="fld">Silo<select class="sel" data-f="silo">${optList(silos, f.silo, 'Tous')}</select></label>
    <label class="fld" style="flex:1;min-width:170px">Recherche<input class="inp" type="search" data-f="q" value="${esc(f.q)}" placeholder="matricule, navire, client…"></label>
    <button class="btn sm" data-act="resetFilters">Réinitialiser</button>
  </div>`;
}
function isPreset(p) {
  const f = S.filters;
  if (p === 'all') return !f.from && !f.to;
  const d = new Date(), y = d.getFullYear(), m = d.getMonth();
  const iso = (yy, mm, dd) => `${yy}-${String(mm + 1).padStart(2, '0')}-${String(dd).padStart(2, '0')}`;
  if (p === 'month') return f.from === iso(y, m, 1) && f.to === iso(y, m + 1, 0);
  if (p === 'last') { const lm = m === 0 ? 11 : m - 1, ly = m === 0 ? y - 1 : y; return f.from === iso(ly, lm, 1) && f.to === iso(ly, lm + 1, 0); }
  if (p === 'year') return f.from === '2026-01-01' && f.to === '2026-12-31';
  return false;
}

function viewFlux() {
  const rows = view();
  const months = byMonth(rows);
  const recap = recapByMonth(rows);
  const rec = rows.filter(r => r.d === 0), liv = rows.filter(r => r.d === 1);
  const rw = rec.filter(r => r.t === 1), rc = rec.filter(r => r.t === 0);
  const lw = liv.filter(r => r.t === 1), lc = liv.filter(r => r.t === 0);

  const tot = recap.reduce((o, m) => {
    o.lcN += m.lcN; o.lcKg += m.lcKg; o.lwN += m.lwN; o.lwKg += m.lwKg;
    o.rcN += m.rcN; o.rcKg += m.rcKg; o.rwN += m.rwN; o.rwKg += m.rwKg; return o;
  }, { lcN: 0, lcKg: 0, lwN: 0, lwKg: 0, rcN: 0, rcKg: 0, rwN: 0, rwKg: 0 });

  const body = recap.map(m => {
    const lT = m.lcKg + m.lwKg, rT = m.rcKg + m.rwKg;
    if (!m.lcN && !m.lwN && !m.rcN && !m.rwN) return '';
    return `<tr>
      <td>${MONTHS[m.m]}</td>
      <td class="r">${m.lcN || '—'}</td><td class="r">${m.lcKg ? t(m.lcKg) : '—'}</td>
      <td class="r">${m.lwN || '—'}</td><td class="r">${m.lwKg ? t(m.lwKg) : '—'}</td>
      <td class="r"><b>${lT ? t(lT) : '—'}</b></td>
      <td class="r">${m.rcN || '—'}</td><td class="r">${m.rcKg ? t(m.rcKg) : '—'}</td>
      <td class="r">${m.rwN || '—'}</td><td class="r">${m.rwKg ? t(m.rwKg) : '—'}</td>
      <td class="r"><b>${rT ? t(rT) : '—'}</b></td>
    </tr>`;
  }).join('');

  return `
  <div class="card">
    ${filterBar()}
    <div class="card-b" style="display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:18px">
      <div><div class="kpi-k"><span class="dot" style="background:var(--c-teal)"></span>Réception wagons</div><div class="kpi-v" style="font-size:22px">${t(sum(rw, 'n'))} <small>t</small></div><div class="kpi-s">${n(rw.length)} wagons · ${rec.length ? (sum(rw, 'n') / sum(rec, 'n') * 100).toFixed(1) : 0} % de la réception</div></div>
      <div><div class="kpi-k"><span class="dot" style="background:var(--c-blue)"></span>Réception camions</div><div class="kpi-v" style="font-size:22px">${t(sum(rc, 'n'))} <small>t</small></div><div class="kpi-s">${n(rc.length)} camions · ${rec.length ? (sum(rc, 'n') / sum(rec, 'n') * 100).toFixed(1) : 0} % de la réception</div></div>
      <div><div class="kpi-k"><span class="dot" style="background:var(--c-amber)"></span>Livraison wagons</div><div class="kpi-v" style="font-size:22px">${t(sum(lw, 'n'))} <small>t</small></div><div class="kpi-s">${n(lw.length)} wagons · ${liv.length ? (sum(lw, 'n') / sum(liv, 'n') * 100).toFixed(1) : 0} % de la livraison</div></div>
      <div><div class="kpi-k"><span class="dot" style="background:var(--c-brand)"></span>Livraison camions</div><div class="kpi-v" style="font-size:22px">${t(sum(lc, 'n'))} <small>t</small></div><div class="kpi-s">${n(lc.length)} camions · ${liv.length ? (sum(lc, 'n') / sum(liv, 'n') * 100).toFixed(1) : 0} % de la livraison</div></div>
    </div>
  </div>

  <div class="grid g2 mt16">
    <div class="card">
      <div class="card-h"><div><h3 class="card-t">Réception par mois</h3><div class="card-s">Camions et wagons</div></div>
        <div class="right legend"><span><i style="background:var(--c-blue)"></i>Camions</span><span><i style="background:var(--c-teal)"></i>Wagons</span></div></div>
      <div class="card-b">${chartRec(months)}</div>
    </div>
    <div class="card">
      <div class="card-h"><div><h3 class="card-t">Livraison par mois</h3><div class="card-s">Camions et wagons</div></div>
        <div class="right legend"><span><i style="background:var(--c-brand)"></i>Camions</span><span><i style="background:var(--c-amber)"></i>Wagons</span></div></div>
      <div class="card-b">${chartLiv(months)}</div>
    </div>
  </div>

  <div class="card mt16">
    <div class="card-h"><div><h3 class="card-t">Récapitulatif mensuel</h3><div class="card-s">Camions et wagons, par sens — même logique que l'onglet « par mois »</div></div></div>
    <div class="tbl-wrap"><table>
      <thead>
        <tr><th rowspan="2">Mois</th><th colspan="5" style="text-align:center;border-left:1px solid var(--line)">Livraison</th><th colspan="5" style="text-align:center;border-left:1px solid var(--line)">Réception</th></tr>
        <tr><th class="r" style="border-left:1px solid var(--line)">Camions</th><th class="r">t</th><th class="r">Wagons</th><th class="r">t</th><th class="r">Total t</th>
            <th class="r" style="border-left:1px solid var(--line)">Camions</th><th class="r">t</th><th class="r">Wagons</th><th class="r">t</th><th class="r">Total t</th></tr>
      </thead>
      <tbody>${body || '<tr><td colspan="11" class="empty-state">Aucune donnée sur cette période</td></tr>'}</tbody>
      <tfoot><tr class="total">
        <td>Total</td>
        <td class="r">${n(tot.lcN)}</td><td class="r">${t(tot.lcKg)}</td><td class="r">${n(tot.lwN)}</td><td class="r">${t(tot.lwKg)}</td><td class="r">${t(tot.lcKg + tot.lwKg)}</td>
        <td class="r">${n(tot.rcN)}</td><td class="r">${t(tot.rcKg)}</td><td class="r">${n(tot.rwN)}</td><td class="r">${t(tot.rwKg)}</td><td class="r">${t(tot.rcKg + tot.rwKg)}</td>
      </tr></tfoot>
    </table></div>
  </div>`;
}

/* ---------- PESÉES ---------- */
const COLS = [
  { k: 'dt', l: 'Date entrée', get: r => r.dt, cls: '' },
  { k: 'm', l: 'Matricule', get: r => r.m, cls: 'mono' },
  { k: 'd', l: 'Sens', get: r => r.d, cls: '' },
  { k: 'c', l: 'Client', get: r => r.c, cls: '' },
  { k: 'pr', l: 'Produit', get: r => r.pr, cls: '' },
  { k: 's', l: 'Silo', get: r => r.s, cls: '' },
  { k: 'nv', l: 'Navire · local', get: r => r.nv, cls: 'trunc' },
  { k: 'n', l: 'Net (t)', get: r => r.n, cls: 'r' }
];

function sortRows(rows) {
  const { key, dir } = S.sort;
  const col = COLS.find(c => c.k === key);
  const out = rows.slice();
  out.sort((a, b) => {
    let va, vb;
    if (col) { va = col.get(a); vb = col.get(b); }
    else { va = a[key]; vb = b[key]; }
    if (typeof va === 'number' && typeof vb === 'number') return (va - vb) * dir;
    va = String(va == null ? '' : va); vb = String(vb == null ? '' : vb);
    return va.localeCompare(vb, 'fr') * dir;
  });
  return out;
}

function viewPesee() {
  const rows = sortRows(view());
  const pages = Math.max(1, Math.ceil(rows.length / S.pageSize));
  if (S.page > pages) S.page = pages;
  const start = (S.page - 1) * S.pageSize;
  const pageRows = rows.slice(start, start + S.pageSize);

  const head = COLS.map(c => `<th class="${c.cls === 'r' ? 'r ' : ''}${c.cls === 'hide-sm' ? 'hide-sm ' : ''}sortable" data-act="sort" data-k="${c.k}">${c.l}${S.sort.key === c.k ? (S.sort.dir === 1 ? ' ▲' : ' ▼') : ''}</th>`).join('');
  const body = pageRows.map(r => `<tr data-id="${r.id}">
    <td class="mono">${dm(r.dt)} ${r.dt.slice(11, 16)}</td>
    <td class="mono">${esc(r.m)}</td>
    <td><div style="display:flex;gap:4px">${chipDir(r.d)}${chipMode(r.t)}</div></td>
    <td>${esc(r.c)}</td>
    <td>${esc(r.pr)}</td>
    <td class="mono">${esc(r.s)}</td>
    <td class="trunc" title="${esc(r.nv)} · ${esc(r.lo)}">${esc(r.nv)} <span class="muted">· ${esc(r.lo)}</span></td>
    <td class="r"><b>${t(r.n)}</b></td>
    <td class="no-print" style="text-align:right;width:34px"><button class="btn sm ghost" data-act="edit" data-key="${esc(r.k)}" title="Modifier">✎</button></td>
  </tr>`).join('');

  const local = Object.keys(S.edits).length + S.added.length + Object.keys(S.del).length;

  return `
  <div class="card">
    ${filterBar()}
    <div class="card-h" style="border-top:0">
      <div><h3 class="card-t">Pesées</h3><div class="card-s">${n(rows.length)} ligne(s)${local ? ' · ' + n(local) + ' modification(s) locale(s)' : ''}</div></div>
      <div class="right no-print">
        <button class="btn sm" data-act="add">+ Ajouter</button>
        <button class="btn sm" data-act="importCsv">Importer CSV</button>
        <button class="btn sm" data-act="exportCsv">Exporter CSV</button>
        <button class="btn sm" data-act="print">Imprimer</button>
      </div>
    </div>
    <div class="tbl-wrap"><table>
      <thead><tr>${head}<th class="no-print"></th></tr></thead>
      <tbody>${body || '<tr><td colspan="10" class="empty-state">Aucune pesée ne correspond aux filtres</td></tr>'}</tbody>
    </table></div>
    <div class="tbl-foot">
      <span>Lignes ${n(start + 1)}–${n(Math.min(start + S.pageSize, rows.length))} sur ${n(rows.length)}</span>
      <span class="pager no-print">
        <button class="btn sm" data-act="page" data-p="1" ${S.page === 1 ? 'disabled' : ''}>«</button>
        <button class="btn sm" data-act="page" data-p="${S.page - 1}" ${S.page === 1 ? 'disabled' : ''}>‹</button>
        <span style="padding:0 6px">${S.page} / ${pages}</span>
        <button class="btn sm" data-act="page" data-p="${S.page + 1}" ${S.page === pages ? 'disabled' : ''}>›</button>
        <button class="btn sm" data-act="page" data-p="${pages}" ${S.page === pages ? 'disabled' : ''}>»</button>
      </span>
    </div>
  </div>`;
}

/* ---------- NAVIRES ---------- */
function viewNavires() {
  const rows = view();
  const g = groupBy(rows, r => r.nv || '—');
  const list = Array.from(g.values()).map(x => {
    const rec = x.rows.filter(r => r.d === 0), liv = x.rows.filter(r => r.d === 1);
    const dates = x.rows.map(r => r.dt).sort();
    return {
      key: x.key, kg: x.kg, n: x.n,
      recKg: sum(rec, 'n'), livKg: sum(liv, 'n'),
      wN: x.rows.filter(r => r.t === 1).length, cN: x.rows.filter(r => r.t === 0).length,
      prod: Array.from(new Set(x.rows.map(r => r.pr))).filter(Boolean).join(', '),
      silos: Array.from(new Set(x.rows.map(r => r.s))).filter(Boolean).sort((a, b) => parseInt(a) - parseInt(b)).join(', '),
      cli: Array.from(new Set(x.rows.map(r => r.c))).filter(Boolean).join(', '),
      first: dates[0], last: dates[dates.length - 1]
    };
  }).sort((a, b) => b.kg - a.kg);

  const body = list.map(x => `<tr>
    <td><b>${esc(x.key)}</b></td>
    <td class="r">${x.recKg ? t(x.recKg) : '—'}</td>
    <td class="r">${x.livKg ? t(x.livKg) : '—'}</td>
    <td class="r">${n(x.wN)}</td>
    <td class="r">${n(x.cN)}</td>
    <td>${esc(x.prod)}</td>
    <td>${esc(x.silos)}</td>
    <td class="trunc" title="${esc(x.cli)}">${esc(x.cli)}</td>
    <td class="mono">${dm(x.first)} → ${dm(x.last)}</td>
    <td class="no-print" style="text-align:right"><button class="btn sm ghost" data-act="ship" data-ship="${esc(x.key)}">Voir</button></td>
  </tr>`).join('');

  return `
  <div class="card">
    ${filterBar()}
    <div class="card-h" style="border-top:0">
      <div><h3 class="card-t">Navires</h3><div class="card-s">${n(list.length)} navire(s) sur la sélection</div></div>
    </div>
    <div class="tbl-wrap"><table>
      <thead><tr><th>Navire</th><th class="r">Réception (t)</th><th class="r">Livraison (t)</th><th class="r">Wagons</th><th class="r">Camions</th><th>Produit</th><th>Silos</th><th>Clients</th><th>Période</th><th class="no-print"></th></tr></thead>
      <tbody>${body || '<tr><td colspan="10" class="empty-state">Aucun navire</td></tr>'}</tbody>
    </table></div>
  </div>`;
}

/* ---------- CLIENTS & PRODUITS ---------- */
function pivotTable(rows, keyFn, label) { return pivotCore(rows, keyFn, label, S.pivot.dir, S.pivot.mode, false); }
function pivotCore(rows, keyFn, label, dir, mode, withCounts) {
  const sel = rows.filter(r =>
    (dir === 'all' || r.d === (dir === 'liv' ? 1 : 0)) &&
    (mode === 'all' || r.t === (mode === 'camion' ? 0 : 1)));
  const months = new Array(12).fill(0).map(() => ({}));
  const totals = new Map();
  const cnt = new Array(12).fill(0).map(() => ({}));
  const totCnt = new Map();
  for (const r of sel) {
    const k = keyFn(r);
    const mi = parseInt(r.dt.slice(5, 7), 10) - 1;
    if (mi < 0 || mi > 11) continue;
    months[mi][k] = (months[mi][k] || 0) + (r.n || 0);
    totals.set(k, (totals.get(k) || 0) + (r.n || 0));
    if (withCounts) {
      const c0 = cnt[mi][k] || (cnt[mi][k] = { c: 0, w: 0 });
      if (r.t === 1) c0.w++; else c0.c++;
      const tc = totCnt.get(k) || { c: 0, w: 0 };
      if (r.t === 1) tc.w++; else tc.c++;
      totCnt.set(k, tc);
    }
  }
  const nb = (o) => {
    if (!o) return '';
    if (o.c && o.w) return o.c + ' cam. · ' + o.w + ' wag.';
    if (o.w) return o.w + ' wag.';
    return o.c + ' cam.';
  };
  const keys = Array.from(totals.keys()).sort((a, b) => totals.get(b) - totals.get(a));
  const colTot = months.map(m => Object.values(m).reduce((s, v) => s + v, 0));
  const grand = colTot.reduce((s, v) => s + v, 0);
  const activeMonths = months.map((m, i) => i).filter(i => colTot[i] > 0);

  const head = `<tr><th>${label}</th>${activeMonths.map(i => `<th class="r">${MONTHS_S[i]}</th>`).join('')}<th class="r">Total</th></tr>`;
  const body = keys.map(k => {
    const cells = activeMonths.map(i => {
      const v = months[i][k] || 0;
      const sub = withCounts ? nb(cnt[i][k]) : '';
      return `<td class="r">${v ? t1(v) : '<span class="muted">—</span>'}${sub ? `<div class="cell-sub">${sub}</div>` : ''}</td>`;
    }).join('');
    const subT = withCounts ? nb(totCnt.get(k)) : '';
    return `<tr><td>${esc(k)}</td>${cells}<td class="r"><b>${t1(totals.get(k))}</b>${subT ? `<div class="cell-sub">${subT}</div>` : ''}</td></tr>`;
  }).join('');
  const foot = `<tr class="total"><td>Total</td>${activeMonths.map(i => `<td class="r">${t1(colTot[i])}</td>`).join('')}<td class="r">${t1(grand)}</td></tr>`;

  return `<div class="tbl-wrap"><table><thead>${head}</thead><tbody>${body || `<tr><td colspan="${activeMonths.length + 2}" class="empty-state">Aucune donnée</td></tr>`}</tbody><tfoot>${foot}</tfoot></table></div>`;
}

function viewClients() {
  const rows = view();
  const p = S.pivot;
  const seg = (v, cur, label) => `<button data-act="pivot" data-k="${p === undefined ? '' : ''}" data-v="${v}" class="${cur === v ? 'on' : ''}">${label}</button>`;
  return `
  <div class="card">
    ${filterBar()}
    <div class="card-h" style="border-top:0">
      <div><h3 class="card-t">Clients</h3><div class="card-s">Tonnage par mois (t)</div></div>
      <div class="right no-print">
        <div class="presets" data-act="pivotDir">
          <button data-v="all" class="${p.dir === 'all' ? 'on' : ''}">Tout</button>
          <button data-v="rec" class="${p.dir === 'rec' ? 'on' : ''}">Réception</button>
          <button data-v="liv" class="${p.dir === 'liv' ? 'on' : ''}">Livraison</button>
        </div>
        <div class="presets" data-act="pivotMode">
          <button data-v="all" class="${p.mode === 'all' ? 'on' : ''}">Camions + wagons</button>
          <button data-v="camion" class="${p.mode === 'camion' ? 'on' : ''}">Camions</button>
          <button data-v="wagon" class="${p.mode === 'wagon' ? 'on' : ''}">Wagons</button>
        </div>
        <button class="btn sm" data-act="exportPivot">CSV</button>
      </div>
    </div>
    ${pivotTable(rows, r => r.c || '—', 'Client')}
  </div>
  ${transportCard()}
  <div class="card mt16">
    <div class="card-h"><div><h3 class="card-t">Produits</h3><div class="card-s">Tonnage par mois (t)</div></div></div>
    ${pivotTable(rows, r => r.pr || '—', 'Produit')}
  </div>`;
}



/* ---------- TRANSPORTEURS ---------- */
function trRows() {
  const tr = S.tr || {};
  const from = tr.from || '', to = tr.to || '';
  const q = String(tr.q || '').trim().toLowerCase();
  return view().filter(r => {
    const d = String(r.dt || '').slice(0, 10);
    if (from && d < from) return false;
    if (to && d > to) return false;
    if (tr.dir === 'rec' && r.d !== 0) return false;
    if (tr.dir === 'liv' && r.d !== 1) return false;
    if (tr.mode === 'camion' && r.t !== 0) return false;
    if (tr.mode === 'wagon' && r.t !== 1) return false;
    if (q && String(r.tr || '').toLowerCase().indexOf(q) < 0) return false;
    return true;
  });
}
function transportCard() {
  const tr = S.tr || {};
  const rows = trRows();
  return `<div class="card mt16">
    <div class="card-h">
      <div><h3 class="card-t">Transporteurs</h3><div class="card-s">Tonnage par mois (t), et nombre de camions / wagons</div></div>
      <div class="right no-print">
        <div class="presets" data-act="trDir">
          <button data-v="all" class="${tr.dir === 'all' ? 'on' : ''}">Tout</button>
          <button data-v="rec" class="${tr.dir === 'rec' ? 'on' : ''}">Réception</button>
          <button data-v="liv" class="${tr.dir === 'liv' ? 'on' : ''}">Livraison</button>
        </div>
        <div class="presets" data-act="trMode">
          <button data-v="all" class="${tr.mode === 'all' ? 'on' : ''}">Camions + wagons</button>
          <button data-v="camion" class="${tr.mode === 'camion' ? 'on' : ''}">Camions</button>
          <button data-v="wagon" class="${tr.mode === 'wagon' ? 'on' : ''}">Wagons</button>
        </div>
        <button class="btn sm" data-act="exportTr">CSV</button>
      </div>
    </div>
    <div class="filters" style="border-top:0;padding-top:0">
      <label class="fld">Du<input class="inp" type="date" data-t="from" value="${esc(tr.from || '')}"></label>
      <label class="fld">Au<input class="inp" type="date" data-t="to" value="${esc(tr.to || '')}"></label>
      <label class="fld" style="flex:1;min-width:190px">Recherche<input class="inp" type="search" data-t="q" value="${esc(tr.q || '')}" placeholder="nom du transporteur…"></label>
      <button class="btn sm" data-act="trReset">Réinitialiser</button>
    </div>
    ${pivotCore(rows, r => r.tr || '—', 'Transporteur', 'all', 'all', true)}
    ${trSummary(rows)}
  </div>`;
}

/* Synthèse sous le tableau : ce que la sélection courante contient, en
   camions, en wagons et en tonnes. Elle suit les filtres du bloc. */
function trSummary(rows) {
  let cam = 0, wag = 0, kg = 0;
  for (const r of rows) { if (r.t === 1) wag++; else cam++; kg += r.n || 0; }
  return `<div class="tr-total">
    <span class="k">Total de la sélection</span>
    <span class="v"><b>${n(cam)}</b> camions</span>
    <span class="sep">·</span>
    <span class="v"><b>${n(wag)}</b> wagons</span>
    <span class="sep">·</span>
    <span class="v"><b>${t(kg)}</b> t</span>
    <span class="v muted" style="margin-left:auto">${n(rows.length)} pesées</span>
  </div>`;
}

function dataCardHTML() {
  const s = S.settings;
  return `    <div class="card">
      <div class="card-h"><div><h3 class="card-t">Données</h3><div class="card-s">Incluses dans l’application</div></div>
        <span class="chip ok">À jour</span>
      </div>
      <div class="card-b">
        <div class="note">Chiffres du <b>${dmy(APP.meta.generated)}</b> : ${n(BASE.length)} pesées et ${n(LOTS.length)} lots, lus dans vos deux classeurs.</div>
        <div class="hstack" style="gap:8px;flex-wrap:wrap;margin-top:12px">
          <button class="btn primary" data-act="sync" ${s.syncBusy ? 'disabled' : ''}>${s.syncBusy ? 'Synchronisation…' : 'Synchroniser OneDrive'}</button>
          <span class="muted" style="font-size:12.5px">${s.lastSync ? 'Dernière synchro : ' + esc(s.lastSync) : 'Jamais synchronisé'}</span>
        </div>
        ${s.lastSyncNote ? `<div class="note" style="margin-top:10px">${esc(s.lastSyncNote)}</div>` : ''}
        <details style="margin-top:14px">
          <summary style="cursor:pointer;font-size:12.5px;color:var(--muted)">Liens des classeurs</summary>
          <div style="margin-top:10px">
            <label class="fld" style="margin-bottom:10px">Camions / wagons
              <input class="inp" data-s="linkLiv" value="${esc(s.linkLiv || '')}" placeholder="https://1drv.ms/x/..."></label>
            <label class="fld" style="margin-bottom:8px">État des silos
              <input class="inp" data-s="linkEtat" value="${esc(s.linkEtat || '')}" placeholder="https://1drv.ms/x/..."></label>
            <div class="note">Ces deux liens restent sur cet appareil, ils ne sont jamais publiés. Si l’un change, collez le nouveau ici puis synchronisez.</div>
            <div class="note" style="margin-top:6px">Sur téléphone, la synchronisation se lance uniquement avec le bouton : l’application lit vos classeurs sans rien afficher. Si OneDrive ne répond pas, les chiffres déjà présents restent en place.</div>
          </div>
        </details>
      </div>
    </div>
`;
}

function syncCardHTML() {
  const s = S.settings;
  return `    <div class="card">
      <div class="card-h"><div><h3 class="card-t">Synchronisation OneDrive</h3><div class="card-s">Vos deux classeurs, lus dans votre OneDrive</div></div>
        <span class="chip ${authState().signedIn && !authState().expired ? 'ok' : (authState().expired ? 'warn' : '')}">${authState().signedIn && !authState().expired ? 'Compte connecté' : (authState().expired ? 'Session terminée' : 'Non connecté')}</span>
      </div>
      <div class="card-b">
        <div style="font-size:13px;line-height:1.9;color:var(--ink)">
          <div><b>1.</b> Appuyez sur <b>Se connecter</b>, puis entrez le code reçu par e-mail.</div>
          <div><b>2.</b> Appuyez sur <b>Synchroniser</b>. Les chiffres se chargent tout seuls.</div>
        </div>
        <div class="hstack" style="gap:8px;flex-wrap:wrap;margin-top:14px">
          <button class="btn primary" data-act="login">${authState().signedIn && !authState().expired ? 'Changer de compte' : 'Se connecter'}</button>
          <button class="btn" data-act="sync" ${s.syncBusy ? 'disabled' : ''}>${s.syncBusy ? 'Synchronisation…' : 'Synchroniser'}</button>
          <span class="muted" style="font-size:12.5px">${s.lastSync ? 'Dernière synchro : ' + esc(s.lastSync) : 'Jamais synchronisé'}</span>
        </div>
        ${s.lastSyncNote ? `<div class="note" style="margin-top:10px">${esc(s.lastSyncNote)}</div>` : ''}
        <div class="note" style="margin-top:10px">Lecture seule : rien n’est écrit dans vos classeurs.</div>
        <details style="margin-top:12px">
          <summary style="cursor:pointer;font-size:12.5px;color:var(--muted)">Réglages avancés</summary>
          <div style="margin-top:10px">
            <label class="fld" style="margin-bottom:10px">Dossier OneDrive des classeurs
              <input class="inp" data-s="drivePath" value="${esc(s.drivePath || '')}" placeholder="ANAS/CLIENT/SILO"></label>
            <label class="fld" style="margin-bottom:6px">Lien du classeur camions / wagons — facultatif
              <input class="inp" data-s="syncUrl" value="${esc(s.syncUrl)}" placeholder="collez ici l’adresse du fichier"></label>
            <label class="fld" style="margin-bottom:0">Lien de l’état des silos — facultatif
              <input class="inp" data-s="siloUrl" value="${esc(s.siloUrl)}" placeholder="collez ici l’adresse du fichier"></label>
          </div>
        </details>
      </div>
    </div>

`;
}

function updateCardHTML() {
  const s = S.settings;
  return `    <div class="card">
      <div class="card-h"><div><h3 class="card-t">Mise à jour en ligne</h3><div class="card-s">L'application se met à jour seule, sans réinstaller</div></div></div>
      <div class="card-b">
        <div class="kv" style="margin-bottom:14px">
          <dt>Version installée</dt><dd>${esc(APP_VERSION)}</dd>
          <dt>Source</dt><dd>${esc(updSource())}</dd>
          <dt>Dernière vérification</dt><dd>${updWhen(s.lastUpdateCheck)}</dd>
        </div>
        <div class="hstack" style="flex-wrap:wrap">
          <button class="btn" data-act="checkUpdate">Vérifier maintenant</button>
          ${s.lastUpdateNote ? `<span class="muted" style="font-size:11.5px">${esc(s.lastUpdateNote)}</span>` : ''}
        </div>
        <div class="note" style="margin-top:10px">À l’ouverture, l’application vérifie l’adresse fixe. Si une version plus récente y est publiée, elle est téléchargée, son empreinte et sa signature sont vérifiées, puis elle est écrite dans un fichier de l’application et chargée comme une page neuve : vos chiffres, votre code et vos réglages sont conservés. Si la nouvelle page ne s’affiche pas, la version installée revient d’elle-même.</div>
      </div>
    </div>

`;
}

/* ---------- RÉGLAGES ---------- */
function viewSettings() {
  const s = S.settings;
  const EMB = (typeof EMBEDDED !== 'undefined' && EMBEDDED);
  const rows = allRecords();
  const st = siloStock();
  const local = Object.keys(S.edits).length + S.added.length + Object.keys(S.del).length;
  return `
  <div class="grid g2">
    ${EMB ? dataCardHTML() : syncCardHTML()}
    <div class="card">
      <div class="card-h"><div><h3 class="card-t">Capacité des silos</h3><div class="card-s">Tonnes par silo, utilisées pour le niveau</div></div></div>
      <div class="card-b">
        <label class="fld" style="max-width:220px">Capacité par défaut (t)
          <input class="inp" type="number" min="1" step="100" data-s="capacity" value="${s.capacity}"></label>
        <div class="cap-grid" style="margin-top:14px">
          ${Array.from({ length: SILO_COUNT }, (_, i) => i + 1).map(k => `<label class="fld"><span>Silo ${k}</span>
            <input class="inp" type="number" min="0" step="100" data-cap="${k}" value="${s.caps && s.caps[k] ? s.caps[k] : ''}" placeholder="${s.capacity}"></label>`).join('')}
        </div>
        <div class="note" style="margin-top:10px">Laissez vide pour utiliser la capacité par défaut. Remplissez seulement les silos différents.</div>
      </div>
    </div>

    <div class="card">
      <div class="card-h"><div><h3 class="card-t">Sécurité</h3><div class="card-s">Mot de passe demandé à l'ouverture</div></div></div>
      <div class="card-b">
        <div class="hstack" style="margin-bottom:12px">
          <span class="chip ${s.pw ? 'ok' : ''}">${s.pw ? 'Mot de passe actif' : 'Aucun mot de passe'}</span>
        </div>
        <div class="hstack">
          <button class="btn" data-act="setPw">${s.pw ? 'Changer' : 'Définir'} le mot de passe</button>
          ${s.pw ? '<button class="btn danger" data-act="clearPw">Retirer</button>' : ''}
        </div>
      </div>
    </div>

    ${(String(S.settings.updateUrl || '').trim() || (typeof UPD_MANIFEST_URL === 'string' && UPD_MANIFEST_URL)) ? updateCardHTML() : ''}
    <div class="card">
      <div class="card-h"><div><h3 class="card-t">Données</h3><div class="card-s">Sauvegarde et restauration</div></div></div>
      <div class="card-b">
        <div class="kv" style="margin-bottom:14px">
          <dt>Pesées chargées</dt><dd>${n(rows.length)}</dd>
          <dt>Lots silos</dt><dd>${n(LOTS.length)}</dd>
          <dt>Modifications locales</dt><dd>${n(local)}</dd>
          <dt>Source</dt><dd style="font-weight:500;font-size:12px">${esc(APP.meta.sourceFile)}</dd>
        </div>
        <div class="hstack">
          <button class="btn" data-act="backup">Sauvegarder (JSON)</button>
          <button class="btn" data-act="restore">Restaurer</button>
          <button class="btn danger" data-act="resetLocal">Annuler les modifications</button>
        </div>
      </div>
    </div>
  </div>

  <div class="card mt16">
    <div class="card-h"><div><h3 class="card-t">Méthode</h3><div class="card-s">Comment les chiffres sont calculés</div></div></div>
    <div class="card-b note">
      <p style="margin:0 0 8px"><b>Pesées</b> — reprises des onglets « extreaction camions » et « extraction wagons » : une ligne par pesée, net = poids de départ − entrée de poids. Le sens vient du bon : <i>BON DE RECEPTION</i> = entrée, <i>BON DE LIVRAISON</i> = sortie. Le mois est celui de la date d'entrée.</p>
      <p style="margin:0 0 8px"><b>Stock par silo</b> — on prend le lot marqué « En stock à ce jour » dans « ETAT LES SILO » (son stock final), puis on retire les livraisons du même silo datées après l'arrivée de ce lot : l'état des silos ne les connaît pas encore, les pesées oui. Un silo sans lot en stock est vide. La réception et la livraison ne servent pas à calculer le stock : un silo est vidé puis rempli plusieurs fois dans l'année, donc réception − livraison ne dit pas ce qui reste.</p>
      <p style="margin:0 0 8px"><b>Réception et livraison par silo</b> — cumuls 2026 des pesées du classeur, affichés comme activité et jamais comme stock.</p>
      <p style="margin:0 0 8px"><b>Clients</b> — les variantes d'écriture sont regroupées (CASA GARINS/CG → CASA GRAINS, ALIMAROC → ALI MAROC, MOULINS MAGHRIB → MOULINS MAGHREB, etc.).</p>
      <p style="margin:0 0 8px"><b>Produits</b> — OR et ORGE sont regroupés.</p>
      <p style="margin:0 0 8px"><b>Mise à jour</b> — l'application compare sa version à celle du manifeste au démarrage ; une version plus récente est téléchargée, vérifiée par empreinte SHA-256 et conservée sur l'appareil.</p>
      <p style="margin:0"><b>Niveau des silos</b> — stock du silo divisé par sa capacité. La capacité par défaut est de 1 500 t par silo ; un silo peut avoir sa propre valeur.</p>
    </div>
  </div>`;
}

/* Logo FINALOG (fourni par l'utilisateur, integre dans l'application). */
const LOGO_URI = 'data:image/png;base64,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';

/* ================= SHELL / ROUTAGE ================= */
const TABS = [
  { id: 'overview', l: "Vue d'ensemble", t: "Vue d'ensemble", s: "Activité, stock et flux en un coup d'œil" },
  { id: 'silos', l: 'Silos', t: 'Stock des silos', s: 'Niveau et détail des lots par silo' },
  { id: 'flux', l: 'Flux', t: 'Réception & livraison', s: 'Tonnages, moyens de transport et récapitulatif mensuel' },
  { id: 'pesee', l: 'Pesées', t: 'Pesées', s: 'Toutes les lignes, modifiables' },
  { id: 'navires', l: 'Navires', t: 'Navires', s: 'Tonnage par navire' },
  { id: 'clients', l: 'Clients & produits', t: 'Clients & produits', s: 'Répartition mensuelle' },
  { id: 'settings', l: 'Réglages', t: 'Réglages', s: 'Capacité, code d’ouverture, sauvegarde' }
];
const ICONS = {
  overview: '<path d="M3 3h7v7H3zM14 3h7v4h-7zM14 11h7v10h-7zM3 14h7v7H3z"/>',
  silos: '<path d="M4 21V9l4-4 4 4v12M4 21h16M12 21V13l4-3 4 3v8"/>',
  flux: '<path d="M3 7h13l-3-3M21 17H8l3 3"/>',
  pesee: '<path d="M4 6h16M4 12h16M4 18h10"/>',
  navires: '<path d="M3 15l9 5 9-5M5 15V8l7-4 7 4v7"/>',
  clients: '<path d="M16 19v-1a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v1M9 10a3.5 3.5 0 1 0 0-7 3.5 3.5 0 0 0 0 7M22 19v-1a4 4 0 0 0-3-3.8M16 3.2a4 4 0 0 1 0 7.6"/>',
  settings: '<circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.6 1.6 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.6 1.6 0 0 0-1.8-.3 1.6 1.6 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.6 1.6 0 0 0-1-1.5 1.6 1.6 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.6 1.6 0 0 0 .3-1.8 1.6 1.6 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.6 1.6 0 0 0 1.5-1 1.6 1.6 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.6 1.6 0 0 0 1.8.3H9a1.6 1.6 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.6 1.6 0 0 0 1 1.5 1.6 1.6 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.6 1.6 0 0 0-.3 1.8V9a1.6 1.6 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.6 1.6 0 0 0-1.5 1z"/>'
};

function shell() {
  document.body.innerHTML = `
  <div class="app">
    <aside class="sidebar">
      <div class="brand">
        <img class="brand-logo" src="${LOGO_URI}" width="172" height="29" alt="FINALOG">
        <div class="brand-tag">Silos &amp; flux</div>
      </div>
      <nav class="nav" id="nav">${[['Pilotage', ['overview', 'silos', 'flux']], ['Données', ['pesee', 'navires', 'clients']], ['', ['settings']]]
      .map(([label, ids]) => (label ? `<div class="nav-label">${label}</div>` : '<div style="height:10px"></div>') +
        ids.map(id => { const t = TABS.find(x => x.id === id); return `<button class="nav-item" data-act="tab" data-tab="${t.id}">
        <svg viewBox="0 0 24 24">${ICONS[t.id]}</svg><span>${t.l}</span></button>`; }).join('')).join('')}</nav>
      <div class="side-foot">
        ${BASE.length || LOTS.length
          ? '<b>Données au ' + dmy(APP.meta.generated) + '</b><br>' + n(BASE.length) + ' pesées · ' + n(LOTS.length) + ' lots'
          : '<b>Aucune donnée</b><br>connectez-vous pour synchroniser'}
        <br><span style="opacity:.75">version ${APP_VERSION}</span>
        <div class="upd-foot" id="updFoot" data-act="tab" data-tab="settings" title="Mise à jour en ligne — ouvrir les réglages"></div>
      </div>
    </aside>
    <div class="main">
      <div class="print-head" aria-hidden="true">
        <img class="print-logo" src="${LOGO_URI}" alt="FINALOG">
        <div class="print-meta">
          <div class="print-title" id="printTitle">FINALOG</div>
          <div class="print-date" id="printDate"></div>
        </div>
      </div>
      <div class="topbar">
        <div><h1 class="page-title" id="pt"></h1><div class="page-sub" id="ps"></div></div>
        <div class="top-right">
          <button class="btn sm icon-btn" data-act="theme" id="themeBtn" title="Thème clair ou sombre" aria-label="Changer de thème">
            <svg class="ic-moon" viewBox="0 0 24 24"><path d="M21 12.8A9 9 0 1 1 11.2 3a7 7 0 0 0 9.8 9.8z"/></svg>
            <svg class="ic-sun" viewBox="0 0 24 24"><circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/></svg>
          </button>
          <span class="chip" id="syncChip" title="${esc(S.settings.lastSyncNote || '')}">${S.settings.lastSync ? 'Synchro ' + esc(S.settings.lastSync) : ((typeof EMBEDDED !== 'undefined' && EMBEDDED) ? 'Données au ' + dmy(APP.meta.generated) : 'Données locales')}</span>
          <div class="upd-chip" id="updChip" data-act="tab" data-tab="settings" title="Mise à jour en ligne"></div>
          ${(typeof EMBEDDED !== 'undefined' && EMBEDDED)
            ? ((String(S.settings.linkLiv || '').trim() || String(S.settings.publicLink || '').trim()) ? '<button class="btn sm" data-act="sync">Synchroniser OneDrive</button>' : '')
            : '<button class="btn sm" data-act="sync">Synchroniser</button>'}
          <button class="btn sm" data-act="print">Imprimer</button>
          <button class="btn sm" data-act="printPdf">Enregistrer en PDF</button>
        </div>
      </div>
      <div id="authslot"></div>
      <div class="wrap" id="view"></div>
    </div>
  </div>
  <input type="file" id="fileIn" accept=".csv,.xlsx,.json" style="display:none">`;
  document.getElementById('fileIn').addEventListener('change', onFilePicked);
}

/* ================= THEME ================= */
function applyTheme() {
  const t = (S.settings && S.settings.theme === 'dark') ? 'dark' : 'light';
  document.documentElement.setAttribute('data-theme', t);
  const m = document.querySelector('meta[name="theme-color"]');
  if (m) m.setAttribute('content', t === 'dark' ? '#0D1117' : '#E8622C');
}
function setTheme(t) {
  S.settings.theme = (t === 'dark') ? 'dark' : 'light';
  save();
  applyTheme();
  render();            /* les graphiques sont redessines avec les couleurs du theme */
  toast(S.settings.theme === 'dark' ? 'Mode sombre' : 'Mode clair');
}

function render() {
  const tab = TABS.find(t => t.id === S.tab) || TABS[0];
  document.getElementById('pt').textContent = tab.t;
  document.getElementById('ps').textContent = tab.s;
  document.querySelectorAll('#nav .nav-item').forEach(b => b.classList.toggle('on', b.dataset.tab === S.tab));
  const v = document.getElementById('view');
  const map = { overview: viewOverview, silos: viewSilos, flux: viewFlux, pesee: viewPesee, navires: viewNavires, clients: viewClients, settings: viewSettings };
  const noData = (BASE.length === 0 && LOTS.length === 0 && !Object.keys(S.edits).length && !S.added.length);
  /* Un écran qui échoue ne doit jamais laisser le précédent affiché :
     le corps est toujours remplacé, par l'écran demandé ou par un message clair. */
  let html;
  try {
    html = (noData && S.tab !== 'settings') ? emptyView() : map[S.tab]();
  } catch (err) {
    try { console.error('écran ' + S.tab, err); } catch (e) { }
    html = errorView(err);
  }
  v.innerHTML = html;
  const as = document.getElementById('authslot');
  if (as) as.innerHTML = (typeof authBar === 'function') ? authBar() : '';
  const sc = document.getElementById('syncChip');
  if (sc) { sc.textContent = S.settings.lastSync ? 'Synchro ' + S.settings.lastSync : ((typeof EMBEDDED !== 'undefined' && EMBEDDED) ? 'Données au ' + dmy(APP.meta.generated) : 'Aucune donnée'); sc.title = S.settings.lastSyncNote || ''; }
  window.scrollTo({ top: 0, behavior: 'instant' in window ? 'instant' : 'auto' });
  const pt = document.getElementById('printTitle');
  if (pt) pt.textContent = 'FINALOG — ' + tab.t;
  const pd = document.getElementById('printDate');
  if (pd) pd.textContent = 'Données au ' + dmy(APP.meta.generated) + ' · édité le ' + dmy(todayISO()) + ' à ' + new Date().toTimeString().slice(0, 5);
  const uf = document.getElementById('updFoot');
  if (uf) uf.innerHTML = updStatusHTML();
  const uc = document.getElementById('updChip');
  if (uc) uc.innerHTML = updStatusHTML(true);
  if (!window.__updReadySent) {
    window.__updReadySent = 1;
    setTimeout(function () { try { if (typeof updReady === 'function') updReady(); } catch (e) { } }, 400);
  }
}

/* Écran de secours : l'écran demandé n'a pas pu être construit. */
function errorView(err) {
  const msg = String((err && err.message) || err || 'erreur inconnue');
  return `<div class="card">
    <div class="card-h"><div><h3 class="card-t">Cet écran n'a pas pu s'afficher</h3>
      <div class="card-s">Les autres écrans du menu restent disponibles</div></div></div>
    <div class="card-b">
      <div class="note">${esc(msg)}</div>
      <div class="hstack" style="margin-top:12px">
        <button class="btn" data-act="tab" data-tab="overview">Retour à la vue d'ensemble</button>
      </div>
    </div>
  </div>`;
}

/* ================= ÉVÉNEMENTS ================= */
document.addEventListener('change', e => {
  const el = e.target.closest('[data-au]');
  if (!el) return;
  S.auDate = String(el.value || '').slice(0, 10);
  save(); render();
});
document.addEventListener('click', e => {
  const el = e.target.closest('[data-act]');
  if (!el) return;
  const act = el.dataset.act;
  /* Les groupes de boutons portent l'action, chaque bouton porte la valeur :
     la valeur se lit sur le bouton clique, jamais sur le groupe. */
  const val = k => {
    const b = e.target.closest('[data-' + k + ']');
    if (b && b !== el && el.contains(b)) return b.dataset[k];
    return el.dataset[k];
  };

  if (act === 'tab') { S.tab = el.dataset.tab; S.page = 1; try { history.replaceState(null, '', '#' + S.tab); } catch (e) { } render(); return; }
  if (act === 'silo') { S.siloOpen = el.dataset.silo; if (S.tab !== 'silos') S.tab = 'silos'; render(); document.getElementById('view').scrollIntoView({ block: 'start' }); return; }
  if (act === 'siloState') {
    const k = String(el.dataset.silo);
    S.siloVide = S.siloVide || {};
    if (el.dataset.v === '1' && !S.siloVide[k]) S.siloVide[k] = 1; else delete S.siloVide[k];
    save(); render(); return;
  }
  if (act === 'auToday') { S.auDate = ''; save(); render(); return; }
  if (act === 'closeSilo') { S.siloOpen = null; render(); return; }
  if (act === 'preset') { applyPreset(val('p')); S.page = 1; render(); return; }
  if (act === 'resetFilters') { S.filters = { from: '', to: '', dir: 'all', mode: 'all', prod: 'all', client: 'all', silo: 'all', q: '' }; save(); S.page = 1; render(); return; }
  if (act === 'sort') { const k = val('k'); S.sort = { key: k, dir: S.sort.key === k ? -S.sort.dir : (k === 'n' ? -1 : 1) }; render(); return; }
  if (act === 'page') { S.page = parseInt(el.dataset.p, 10) || 1; render(); return; }
  if (act === 'add') { openForm(null); return; }
  if (act === 'edit') { openForm(el.dataset.key); return; }
  if (act === 'del') { delRecord(el.dataset.key); return; }
  if (act === 'print') { doPrint(); return; }
  if (act === 'printPdf') { doPrintPdf(); return; }
  if (act === 'exportCsv') { exportCsv(); return; }
  if (act === 'importCsv') { document.getElementById('fileIn').dataset.mode = 'import'; document.getElementById('fileIn').click(); return; }
  if (act === 'backup') { backup(); return; }
  if (act === 'restore') { document.getElementById('fileIn').dataset.mode = 'restore'; document.getElementById('fileIn').click(); return; }
  if (act === 'resetLocal') { if (confirm('Annuler toutes les modifications locales ?')) { S.edits = {}; S.added = []; S.del = {}; save(); render(); toast('Modifications annulées'); } return; }
  if (act === 'ship') { S.filters.q = el.dataset.ship; S.tab = 'pesee'; S.page = 1; render(); return; }
  if (act === 'pivotDir') { S.pivot.dir = val('v'); render(); return; }
  if (act === 'pivotMode') { S.pivot.mode = val('v'); render(); return; }
  if (act === 'exportPivot') { exportPivot(); return; }
  if (act === 'trDir') { S.tr.dir = val('v'); save(); render(); return; }
  if (act === 'trMode') { S.tr.mode = val('v'); save(); render(); return; }
  if (act === 'trReset') { S.tr = { from: '', to: '', q: '', dir: 'all', mode: 'all' }; save(); render(); return; }
  if (act === 'exportTr') { exportTr(); return; }
  if (act === 'theme') { setTheme(document.documentElement.getAttribute('data-theme') === 'dark' ? 'light' : 'dark'); return; }
  if (act === 'checkUpdate') { checkUpdate(true); return; }
  if (act === 'rollback') { rollbackUpdate(); return; }
  if (act === 'login') { startLogin(); return; }
  if (act === 'setPw') { openPwForm(); return; }
  if (act === 'clearPw') { if (confirm('Retirer le mot de passe ?')) { S.settings.pw = ''; save(); render(); toast('Mot de passe retiré'); } return; }
  if (act === 'sync') { doSync(); return; }
  if (act === 'closeModal') { closeModal(); return; }
});

document.addEventListener('change', e => {
  const f = e.target.dataset.f, s = e.target.dataset.s, cp = e.target.dataset.cap;
  if (cp) {
    const v = parseFloat(e.target.value);
    if (!S.settings.caps) S.settings.caps = {};
    if (v > 0) S.settings.caps[cp] = v; else delete S.settings.caps[cp];
    save(); render(); return;
  }
  const tt = e.target.dataset.t;
  if (tt) { S.tr[tt] = e.target.value; save(); render(); return; }
  if (f) { S.filters[f] = e.target.value; S.page = 1; save(); render(); }
  if (s) { S.settings[s] = (s === 'capacity') ? parseFloat(e.target.value) || 80000 : e.target.value; save(); render(); }
});
document.addEventListener('input', e => {
  if (e.target.dataset.t === 'q') {
    S.tr.q = e.target.value;
    clearTimeout(window._tq); window._tq = setTimeout(() => { save(); render(); const inp = document.querySelector('[data-t="q"]'); if (inp) { inp.focus(); inp.setSelectionRange(inp.value.length, inp.value.length); } }, 260);
    return;
  }
  if (e.target.dataset.f === 'q') {
    S.filters.q = e.target.value; S.page = 1;
    clearTimeout(window._q); window._q = setTimeout(() => { save(); render(); const inp = document.querySelector('[data-f="q"]'); if (inp) { inp.focus(); inp.setSelectionRange(inp.value.length, inp.value.length); } }, 260);
  }
});

function applyPreset(p) {
  const d = new Date(), y = d.getFullYear(), m = d.getMonth();
  const iso = (yy, mm, dd) => `${yy}-${String(mm + 1).padStart(2, '0')}-${String(dd).padStart(2, '0')}`;
  if (p === 'all') { S.filters.from = ''; S.filters.to = ''; }
  else if (p === 'month') { S.filters.from = iso(y, m, 1); S.filters.to = iso(y, m + 1, 0); }
  else if (p === 'last') { const lm = m === 0 ? 11 : m - 1, ly = m === 0 ? y - 1 : y; S.filters.from = iso(ly, lm, 1); S.filters.to = iso(ly, lm + 1, 0); }
  else if (p === 'year') { S.filters.from = '2026-01-01'; S.filters.to = '2026-12-31'; }
  save();
}

/* ================= MODALES ================= */
function openModal(html) {
  closeModal();
  const d = document.createElement('div');
  d.className = 'scrim'; d.id = 'scrim';
  d.innerHTML = html;
  d.addEventListener('click', ev => { if (ev.target === d) closeModal(); });
  document.body.appendChild(d);
}
function closeModal() { const d = document.getElementById('scrim'); if (d) d.remove(); }

function openForm(id) {
  const r = id ? allRecords().find(x => x.k === id) : null;
  const isNew = !r;
  const v = r || { t: 0, d: 0, dt: todayISO() + ' 08:00', dto: '', m: '', e: 0, p: 0, n: 0, c: '', s: '', pr: 'BT', nv: '', tr: '', lo: '' };
  openModal(`<div class="modal">
    <div class="modal-h"><h3>${isNew ? 'Nouvelle pesée' : 'Modifier la pesée'}</h3></div>
    <div class="modal-b">
      <div class="form-grid">
        <label class="fld">Moyen<select class="sel" id="f_t"><option value="0"${v.t === 0 ? ' selected' : ''}>Camion</option><option value="1"${v.t === 1 ? ' selected' : ''}>Wagon</option></select></label>
        <label class="fld">Sens<select class="sel" id="f_d"><option value="0"${v.d === 0 ? ' selected' : ''}>Réception</option><option value="1"${v.d === 1 ? ' selected' : ''}>Livraison</option></select></label>
        <label class="fld">Date d'entrée<input class="inp" id="f_dt" type="datetime-local" value="${esc((v.dt || '').replace(' ', 'T'))}"></label>
        <label class="fld">Matricule<input class="inp" id="f_m" value="${esc(v.m)}"></label>
        <label class="fld">Entrée de poids (kg)<input class="inp" id="f_e" type="number" step="10" value="${v.e || 0}"></label>
        <label class="fld">Poids de départ (kg)<input class="inp" id="f_p" type="number" step="10" value="${v.p || 0}"></label>
        <label class="fld">Net (kg)<input class="inp" id="f_n" type="number" step="10" value="${v.n || 0}"></label>
        <label class="fld">Client<input class="inp" id="f_c" value="${esc(v.c)}" list="cliList"></label>
        <label class="fld">Produit<select class="sel" id="f_pr">${['BT', 'BD', 'MAÏS', 'ORGE', 'BTF'].map(p => `<option${v.pr === p ? ' selected' : ''}>${p}</option>`).join('')}</select></label>
        <label class="fld">Silo<input class="inp" id="f_s" type="number" min="1" max="15" value="${esc(v.s)}"></label>
        <label class="fld">Navire<input class="inp" id="f_nv" value="${esc(v.nv)}"></label>
        <label class="fld">Transporteur<input class="inp" id="f_tr" value="${esc(v.tr)}"></label>
        <label class="fld full">Local de déchargement<input class="inp" id="f_lo" value="${esc(v.lo)}"></label>
      </div>
      <datalist id="cliList">${Array.from(new Set(allRecords().map(x => x.c))).sort().map(c => `<option>${esc(c)}</option>`).join('')}</datalist>
    </div>
    <div class="modal-f">
      ${isNew ? '' : `<button class="btn danger" data-act="del" data-key="${esc(id)}">Supprimer</button>`}
      <button class="btn" data-act="closeModal">Annuler</button>
      <button class="btn primary" id="saveRec">Enregistrer</button>
    </div>
  </div>`);
  document.getElementById('f_e').addEventListener('input', autoNet);
  document.getElementById('f_p').addEventListener('input', autoNet);
  document.getElementById('saveRec').addEventListener('click', () => saveRecord(id));
}
function autoNet() {
  const e = parseFloat(document.getElementById('f_e').value) || 0;
  const p = parseFloat(document.getElementById('f_p').value) || 0;
  if (p > e) document.getElementById('f_n').value = Math.round(p - e);
}
function saveRecord(id) {
  const g = k => document.getElementById(k).value;
  const rec = {
    t: parseInt(g('f_t'), 10), d: parseInt(g('f_d'), 10),
    dt: (g('f_dt') || '').replace('T', ' ').slice(0, 16) || todayISO() + ' 00:00',
    dto: '', m: g('f_m').trim(), e: parseFloat(g('f_e')) || 0, p: parseFloat(g('f_p')) || 0,
    n: parseFloat(g('f_n')) || 0, c: g('f_c').trim(), s: g('f_s').trim(),
    pr: g('f_pr'), nv: g('f_nv').trim(), tr: g('f_tr').trim(), lo: g('f_lo').trim()
  };
  if (!rec.m) { toast('Matricule obligatoire'); return; }
  if (id) { S.edits[id] = rec; }
  else { rec.id = 'u' + Date.now(); rec.k = keyOf(rec); S.added.push(rec); }
  save(); closeModal(); render(); toast('Pesée enregistrée');
}
function delRecord(id) {
  if (!confirm('Supprimer cette pesée ?')) return;
  const isAdded = S.added.some(a => a.k === id);
  if (isAdded) S.added = S.added.filter(a => a.k !== id); else S.del[id] = 1;
  delete S.edits[id];
  save(); closeModal(); render(); toast('Pesée supprimée');
}

/* ================= MOT DE PASSE ================= */
function hashPw(s) {
  let h = 5381;
  for (let i = 0; i < s.length; i++) h = ((h << 5) + h + s.charCodeAt(i)) | 0;
  let h2 = 52711;
  for (let i = s.length - 1; i >= 0; i--) h2 = ((h2 << 5) + h2 ^ s.charCodeAt(i)) | 0;
  return (h >>> 0).toString(36) + '.' + (h2 >>> 0).toString(36) + '.' + s.length;
}
function openPwForm() {
  openModal(`<div class="modal" style="max-width:400px">
    <div class="modal-h"><h3>${S.settings.pw ? 'Changer' : 'Définir'} le mot de passe</h3></div>
    <div class="modal-b">
      ${S.settings.pw ? '<label class="fld" style="margin-bottom:12px">Mot de passe actuel<input class="inp" type="password" id="pw0"></label>' : ''}
      <label class="fld" style="margin-bottom:12px">Nouveau mot de passe<input class="inp" type="password" id="pw1"></label>
      <label class="fld">Confirmer<input class="inp" type="password" id="pw2"></label>
      <div class="note" style="margin-top:10px">Le mot de passe protège l'ouverture de l'application sur cet appareil. Il n'est pas récupérable : notez-le.</div>
    </div>
    <div class="modal-f"><button class="btn" data-act="closeModal">Annuler</button><button class="btn primary" id="savePw">Enregistrer</button></div>
  </div>`);
  document.getElementById('savePw').addEventListener('click', () => {
    const p0 = (document.getElementById('pw0') || {}).value || '';
    const p1 = document.getElementById('pw1').value, p2 = document.getElementById('pw2').value;
    if (S.settings.pw && hashPw(p0) !== S.settings.pw) { toast('Mot de passe actuel incorrect'); return; }
    if (p1.length < 3) { toast('Trop court (3 caractères minimum)'); return; }
    if (p1 !== p2) { toast('Les deux saisies diffèrent'); return; }
    S.settings.pw = hashPw(p1); save(); closeModal(); render(); toast('Mot de passe enregistré');
  });
}
function lockScreen() {
  const d = document.createElement('div');
  d.className = 'lock'; d.id = 'lock';
  d.innerHTML = `<div class="lock-card">
    <div class="brand-mark"><svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><path d="M5 20V9l4-4 4 4v11"/><path d="M13 20V13l3-2.5 3 2.5v7"/><path d="M3 20h18"/></svg></div>
    <h2>FINALOG</h2><p>Entrez le mot de passe pour ouvrir le tableau de bord</p>
    <input type="password" id="lockIn" autocomplete="current-password" placeholder="••••••">
    <div class="err" id="lockErr"></div>
    <button class="btn primary" id="lockBtn">Ouvrir</button>
  </div>`;
  document.body.appendChild(d);
  const go = () => {
    const v = document.getElementById('lockIn').value;
    if (hashPw(v) === S.settings.pw) { d.remove(); } else { document.getElementById('lockErr').textContent = 'Mot de passe incorrect'; }
  };
  document.getElementById('lockBtn').addEventListener('click', go);
  document.getElementById('lockIn').addEventListener('keydown', e => { if (e.key === 'Enter') go(); });
  setTimeout(() => document.getElementById('lockIn').focus(), 80);
}

/* Premier lancement : il choisit son propre code d'ouverture. */
function codeSetup() {
  const d = document.createElement('div');
  d.className = 'lock'; d.id = 'codesetup';
  d.innerHTML = `<div class="lock-card">
    <div class="brand-mark"><svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><path d="M5 20V9l4-4 4 4v11"/><path d="M13 20V13l3-2.5 3 2.5v7"/><path d="M3 20h18"/></svg></div>
    <h2>FINALOG</h2>
    <p>Choisissez le code qui ouvrira l’application</p>
    <input type="password" id="cs1" inputmode="numeric" autocomplete="new-password" placeholder="votre code">
    <input type="password" id="cs2" inputmode="numeric" autocomplete="new-password" placeholder="confirmer" style="margin-top:8px">
    <div class="err" id="csErr"></div>
    <button class="btn primary" id="csBtn">Enregistrer le code</button>
    <button class="btn" id="csLater" style="margin-top:10px;background:none;border:none;color:var(--ink3);font-weight:400">Plus tard</button>
  </div>`;
  document.body.appendChild(d);
  const done = (code) => {
    if (code) S.settings.pw = hashPw(code);
    S.settings.pwAsked = true; save(); d.remove(); render();
    if (code) toast('Code enregistré');
  };
  document.getElementById('csBtn').addEventListener('click', () => {
    const a = document.getElementById('cs1').value.trim(), b = document.getElementById('cs2').value.trim();
    if (a.length < 3) { document.getElementById('csErr').textContent = 'Trois caractères minimum'; return; }
    if (a !== b) { document.getElementById('csErr').textContent = 'Les deux saisies diffèrent'; return; }
    done(a);
  });
  document.getElementById('csLater').addEventListener('click', () => done(''));
  setTimeout(() => document.getElementById('cs1').focus(), 80);
}

/* ================= IMPRESSION =================
   La coque (Electron / Android) sait imprimer et produire un PDF : on passe
   par elle, sans apercu du navigateur. Dans un simple navigateur, on retombe
   sur l'impression de la page, qui a sa propre mise en page (voir @media print). */
function printBridge() {
  if (typeof window === 'undefined') return null;
  return (window.FINALOG_PRINT && typeof window.FINALOG_PRINT.print === 'function') ? window.FINALOG_PRINT : null;
}
function inElectron() { return /Electron/i.test((typeof navigator !== 'undefined' && navigator.userAgent) || ''); }
async function doPrint() {
  const b = printBridge();
  if (b) {
    try {
      const r = b.print();
      const res = (r && typeof r.then === 'function') ? await r : r;
      if (res && res.ok === false) toast('Impression impossible : ' + (res.error || 'imprimante indisponible'));
      return;
    } catch (e) { }
  }
  /* coque ancienne, sans passerelle d'impression : le navigateur integre ne
     sait pas afficher d'apercu, on le dit clairement au lieu d'echouer. */
  if (inElectron()) { toast('Imprimer demande la nouvelle application FINALOG'); return; }
  try { window.print(); } catch (e) { toast('Impression non disponible sur cet appareil'); }
}
async function doPrintPdf() {
  const b = printBridge();
  if (b && typeof b.pdf === 'function') {
    try {
      const r = b.pdf();
      const res = (r && typeof r.then === 'function') ? await r : r;
      if (res && res.ok === false) { toast('PDF impossible : ' + (res.error || '')); return; }
      if (res && res.path) toast('PDF enregistré : ' + res.path);
      else toast('Choisissez « Enregistrer en PDF » dans la fenêtre');
      return;
    } catch (e) { }
  }
  if (inElectron()) { toast('Le PDF demande la nouvelle application FINALOG'); return; }
  try { window.print(); } catch (e) { toast('PDF non disponible sur cet appareil'); }
}

/* ================= EXPORTS ================= */
function download(name, text, mime) {
  const b = new Blob([text], { type: mime || 'text/plain;charset=utf-8' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(b); a.download = name;
  document.body.appendChild(a); a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 400);
}
function csvCell(v) { const s = String(v == null ? '' : v); return /[";\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; }
function exportCsv() {
  const rows = view();
  const head = ['MATRICULE', "DATE D'ENTREE", 'ENTREE DE POIDS', 'DATE DE SORTIE', 'POIDS DE DEPART', 'NET', 'SENS', 'MOYEN', 'CLIENT', 'NAVIRE', 'SILO', 'PRODUIT', 'TRANSPORTEUR', 'LOCAL'];
  const lines = [head.join(';')];
  for (const r of rows) {
    lines.push([r.m, r.dt, r.e, r.dto, r.p, r.n, r.d === 1 ? 'LIVRAISON' : 'RECEPTION', r.t === 1 ? 'WAGON' : 'CAMION', r.c, r.nv, r.s, r.pr, r.tr, r.lo].map(csvCell).join(';'));
  }
  download('FINALOG_pesees_' + todayISO() + '.csv', '\ufeff' + lines.join('\r\n'), 'text/csv;charset=utf-8');
  toast(n(rows.length) + ' lignes exportées');
}
function exportPivot() {
  const { dir, mode } = S.pivot;
  const rows = view().filter(r => (dir === 'all' || r.d === (dir === 'liv' ? 1 : 0)) && (mode === 'all' || r.t === (mode === 'camion' ? 0 : 1)));
  const keys = Array.from(new Set(rows.map(r => r.c))).sort();
  const lines = [['CLIENT'].concat(MONTHS).concat(['TOTAL']).join(';')];
  for (const k of keys) {
    const cells = new Array(12).fill(0);
    rows.filter(r => r.c === k).forEach(r => { const mi = parseInt(r.dt.slice(5, 7), 10) - 1; if (mi >= 0 && mi < 12) cells[mi] += r.n || 0; });
    lines.push([k].concat(cells.map(c => (c / 1000).toFixed(2).replace('.', ','))).concat([(cells.reduce((a, b) => a + b, 0) / 1000).toFixed(2).replace('.', ',')]).join(';'));
  }
  download('FINALOG_clients_' + todayISO() + '.csv', '\ufeff' + lines.join('\r\n'), 'text/csv;charset=utf-8');
  toast('Tableau exporté');
}

function exportTr() {
  const rows = trRows();
  const keys = Array.from(new Set(rows.map(r => r.tr || '—'))).sort();
  const lines = [['TRANSPORTEUR'].concat(MONTHS).concat(['TOTAL']).join(';')];
  let gtot = 0;
  for (const k of keys) {
    const cells = new Array(12).fill(0);
    rows.filter(r => (r.tr || '—') === k).forEach(r => { const mi = parseInt(r.dt.slice(5, 7), 10) - 1; if (mi >= 0 && mi < 12) cells[mi] += r.n || 0; });
    const tot = cells.reduce((x, y) => x + y, 0); gtot += tot;
    lines.push([k].concat(cells.map(c => (c / 1000).toFixed(2).replace('.', ','))).concat([(tot / 1000).toFixed(2).replace('.', ',')]).join(';'));
  }
  lines.push(['TOTAL'].concat(new Array(12).fill('')).concat([(gtot / 1000).toFixed(2).replace('.', ',')]).join(';'));
  download('FINALOG_transporteurs_' + todayISO() + '.csv', '\ufeff' + lines.join('\r\n'), 'text/csv;charset=utf-8');
  toast('Tableau des transporteurs exporté');
}

function backup() {
  const data = { v: 1, at: new Date().toISOString(), edits: S.edits, added: S.added, del: S.del, settings: { capacity: S.settings.capacity, syncUrl: S.settings.syncUrl, siloUrl: S.settings.siloUrl, pw: S.settings.pw } };
  download('FINALOG_sauvegarde_' + todayISO() + '.json', JSON.stringify(data), 'application/json');
  toast('Sauvegarde créée');
}

/* ================= IMPORT CSV / XLSX ================= */
function parseCsv(text) {
  text = text.replace(/^\ufeff/, '');
  const first = text.slice(0, text.indexOf('\n') + 1 || 200);
  const delim = (first.split(';').length >= first.split(',').length) ? ';' : ',';
  const rows = []; let row = [], cell = '', q = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (q) {
      if (c === '"' && text[i + 1] === '"') { cell += '"'; i++; }
      else if (c === '"') q = false;
      else cell += c;
    } else {
      if (c === '"') q = true;
      else if (c === delim) { row.push(cell); cell = ''; }
      else if (c === '\n') { row.push(cell); rows.push(row); row = []; cell = ''; }
      else if (c !== '\r') cell += c;
    }
  }
  if (cell.length || row.length) { row.push(cell); rows.push(row); }
  return rows.filter(r => r.some(c => String(c).trim() !== ''));
}
function normHead(h) {
  return String(h || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase().replace(/[^A-Z0-9]/g, '');
}
function numOf(v) {
  if (v == null || v === '') return 0;
  if (typeof v === 'number') return v;
  const s = String(v).replace(/\s|\u00a0/g, '').replace(',', '.');
  const f = parseFloat(s);
  return isNaN(f) ? 0 : f;
}
function dateOf(v) {
  if (v instanceof Date) return v;
  if (typeof v === 'number') return xlDate(v);
  const s = String(v || '').trim();
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2}))?/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0));
  m = s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})(?:[ T](\d{2}):(\d{2}))?/);
  if (m) { let y = +m[3]; if (y < 100) y += 2000; return new Date(y, +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0)); }
  return null;
}
function xlDate(serial) {
  const ms = Math.round((serial - 25569) * 86400000);
  const d = new Date(ms);
  return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate(), d.getUTCHours(), d.getUTCMinutes());
}
function isoDT(d) {
  if (!d) return '';
  const p = x => String(x).padStart(2, '0');
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`;
}
const PRODNORM = { 'BT': 'BT', 'BD': 'BD', 'MAIS': 'MAÏS', 'MAÏS': 'MAÏS', 'OR': 'ORGE', 'ORGE': 'ORGE', 'BTF': 'BTF' };
function normProd(v) { const k = normHead(v); return PRODNORM[k] || String(v || '').trim().toUpperCase(); }

function rowsToRecords(aoa, sheetName) {
  // aoa: tableau de tableaux, 1re ligne = en-têtes
  if (!aoa || aoa.length < 2) return [];
  const head = aoa[0].map(normHead);
  const idx = (...names) => { for (const nm of names) { const i = head.indexOf(nm); if (i >= 0) return i; } return -1; };
  const iMat = idx('MATRICULE'), iIn = idx('DATEDENTREE', 'DATEENTREE', 'DATEDENTRE', 'DATEENTRE'), iE = idx('ENTREEDEPOIDS'),
    iOut = idx('DATESORTIE'), iP = idx('POIDSDEDEPART', 'POIDSDPART'), iN = idx('NET'),
    iCli = idx('CLIENT'), iCli2 = idx('CLIENT2'), iShip = idx('NAVIRE'), iSilo = idx('SILO'),
    iProd = idx('PRODUIT'), iTr = idx('TRANSPORTEUR'), iLo = idx('LOCAUXDECHARGEMENT', 'LOCAUXDECHARG'),
    iBL = idx('BONDELIVRAISON'), iRL = idx('RECPLIV'), iSens = idx('SENS'), iMoyen = idx('MOYEN');
  if (iN < 0 && iP < 0) return [];
  const isWagon = /wagon/i.test(sheetName || '');
  const out = [];
  for (let r = 1; r < aoa.length; r++) {
    const row = aoa[r];
    if (!row || row.every(c => c === '' || c == null)) continue;
    const d = dateOf(row[iIn]);
    if (!d) continue;
    let dir = null;
    if (iSens >= 0 && row[iSens]) dir = /LIVR/i.test(row[iSens]) ? 1 : 0;
    if (dir === null && iBL >= 0) dir = /RECEP/i.test(String(row[iBL])) ? 0 : (/LIVR/i.test(String(row[iBL])) ? 1 : null);
    if (dir === null && iRL >= 0) dir = /RECEP/i.test(String(row[iRL])) ? 0 : (/LIVR/i.test(String(row[iRL])) ? 1 : null);
    if (dir === null) continue;
    const type = (iMoyen >= 0 && row[iMoyen]) ? (/WAGON/i.test(row[iMoyen]) ? 1 : 0) : (iRL >= 0 || isWagon ? 1 : 0);
    const e = numOf(row[iE]), p = numOf(row[iP]);
    let net = numOf(row[iN]);
    if (!net && p > e) net = p - e;
    const dOut = iOut >= 0 ? dateOf(row[iOut]) : null;
    let cli = iCli >= 0 ? String(row[iCli] || '').trim() : '';
    if (iCli2 >= 0 && row[iCli2]) cli = String(row[iCli2]).trim();
    out.push({
      t: type, d: dir, dt: isoDT(d), dto: dOut ? isoDT(dOut) : '',
      m: String(row[iMat] == null ? '' : row[iMat]).trim(), e, p, n: net,
      c: (cli || '—').toUpperCase(), s: String(row[iSilo] == null ? '' : row[iSilo]).trim(),
      pr: normProd(iProd >= 0 ? row[iProd] : ''),
      nv: String(iShip >= 0 ? row[iShip] || '' : '').trim(),
      tr: String(iTr >= 0 ? row[iTr] || '' : '').trim(),
      lo: String(iLo >= 0 ? row[iLo] || '' : '').trim()
    });
  }
  return out;
}

/* --------- mini lecteur xlsx (zip + xml) --------- */
async function unzip(buf) {
  const u8 = new Uint8Array(buf), dv = new DataView(buf);
  let eocd = -1;
  for (let i = u8.length - 22; i >= Math.max(0, u8.length - 66000); i--) {
    if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('fichier zip invalide');
  const nEnt = dv.getUint16(eocd + 10, true), cdOff = dv.getUint32(eocd + 16, true);
  const dec = new TextDecoder(), files = {};
  let p = cdOff;
  for (let i = 0; i < nEnt; i++) {
    if (dv.getUint32(p, true) !== 0x02014b50) break;
    const method = dv.getUint16(p + 10, true);
    const csize = dv.getUint32(p + 20, true);
    const nlen = dv.getUint16(p + 28, true), elen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true);
    const lho = dv.getUint32(p + 42, true);
    const name = dec.decode(u8.subarray(p + 46, p + 46 + nlen));
    const lnlen = dv.getUint16(lho + 26, true), lelen = dv.getUint16(lho + 28, true);
    const dstart = lho + 30 + lnlen + lelen;
    files[name] = { method, data: u8.subarray(dstart, dstart + csize) };
    p += 46 + nlen + elen + clen;
  }
  return files;
}
async function inflate(f) {
  if (!f) return '';
  if (f.method === 0) return new TextDecoder().decode(f.data);
  if (typeof DecompressionStream === 'undefined') throw new Error('décompression non disponible sur cet appareil');
  const stream = new Blob([f.data]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
  const ab = await new Response(stream).arrayBuffer();
  return new TextDecoder().decode(new Uint8Array(ab));
}
function colIdx(ref) {
  const m = String(ref).match(/^([A-Z]+)/);
  if (!m) return 0;
  let s = 0; for (const ch of m[1]) s = s * 26 + (ch.charCodeAt(0) - 64);
  return s - 1;
}
async function readXlsx(buf) {
  const files = await unzip(buf);
  const get = n => files[n] ? inflate(files[n]) : Promise.resolve('');
  const parse = s => new DOMParser().parseFromString(s, 'application/xml');

  const ssXml = await get('xl/sharedStrings.xml');
  let shared = [];
  if (ssXml) shared = Array.from(parse(ssXml).getElementsByTagName('si'))
    .map(si => Array.from(si.getElementsByTagName('t')).map(t => t.textContent).join(''));

  const stXml = await get('xl/styles.xml');
  const dateXf = new Set();
  if (stXml) {
    const doc = parse(stXml);
    const custom = new Map();
    Array.from(doc.getElementsByTagName('numFmt')).forEach(nf => {
      custom.set(+nf.getAttribute('numFmtId'), nf.getAttribute('formatCode') || '');
    });
    const builtin = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47, 27, 28, 29, 30, 31, 36, 50, 57]);
    const xfs = doc.getElementsByTagName('cellXfs')[0];
    if (xfs) Array.from(xfs.getElementsByTagName('xf')).forEach((xf, i) => {
      const id = +xf.getAttribute('numFmtId');
      const code = custom.get(id) || '';
      if (builtin.has(id) || /(^|[^\\])(yy|dd|d\/m|m\/d)/.test(code)) dateXf.add(i);
    });
  }

  const wbXml = await get('xl/workbook.xml');
  const relXml = await get('xl/_rels/workbook.xml.rels');
  const rels = {};
  if (relXml) Array.from(parse(relXml).getElementsByTagName('Relationship')).forEach(r => { rels[r.getAttribute('Id')] = r.getAttribute('Target'); });
  const sheets = [];
  if (wbXml) {
    Array.from(parse(wbXml).getElementsByTagName('sheet')).forEach(s => {
      const rid = s.getAttribute('r:id') || s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      let target = rels[rid] || '';
      if (target && target[0] !== '/') target = 'xl/' + target.replace(/^\.\//, '');
      sheets.push({ name: s.getAttribute('name'), path: target.replace(/^\//, '') });
    });
  }
  const out = {};
  for (const sh of sheets) {
    const xml = await get(sh.path);
    if (!xml) continue;
    const doc = parse(xml);
    const aoa = [];
    Array.from(doc.getElementsByTagName('row')).forEach(rowEl => {
      const rIdx = (+rowEl.getAttribute('r') || aoa.length + 1) - 1;
      const arr = [];
      Array.from(rowEl.getElementsByTagName('c')).forEach(c => {
        const ci = colIdx(c.getAttribute('r') || 'A1');
        const tAttr = c.getAttribute('t');
        const vEl = c.getElementsByTagName('v')[0];
        const isEl = c.getElementsByTagName('is')[0];
        let val = '';
        if (tAttr === 's') val = shared[+(vEl ? vEl.textContent : 0)] || '';
        else if (tAttr === 'inlineStr') val = isEl ? Array.from(isEl.getElementsByTagName('t')).map(x => x.textContent).join('') : '';
        else if (tAttr === 'str') val = vEl ? vEl.textContent : '';
        else if (tAttr === 'b') val = vEl && vEl.textContent === '1' ? 'VRAI' : 'FAUX';
        else if (vEl) {
          const num = parseFloat(vEl.textContent);
          const sIdx = +(c.getAttribute('s') || -1);
          val = (dateXf.has(sIdx) && !isNaN(num)) ? xlDate(num) : (isNaN(num) ? vEl.textContent : num);
        }
        arr[ci] = val;
      });
      for (let i = 0; i < arr.length; i++) if (arr[i] === undefined) arr[i] = '';
      aoa[rIdx] = arr;
    });
    out[sh.name] = aoa.filter(r => r && r.length);
  }
  return out;
}

/* --------- fichier choisi --------- */
async function onFilePicked(e) {
  const inp = e.target, file = inp.files && inp.files[0];
  const mode = inp.dataset.mode || 'import';
  inp.value = '';
  if (!file) return;
  try {
    if (mode === 'restore') {
      const txt = await file.text();
      const d = JSON.parse(txt);
      if (!d || typeof d !== 'object') throw new Error('sauvegarde illisible');
      S.edits = d.edits || {}; S.added = d.added || []; S.del = d.del || {};
      if (d.settings) S.settings = Object.assign({}, S.settings, d.settings);
      save(); render(); toast('Sauvegarde restaurée');
      return;
    }
    if (/\.json$/i.test(file.name)) { toast('Fichier JSON : utilisez « Restaurer »'); return; }
    let recs = [];
    if (/\.xlsx$/i.test(file.name)) {
      const sheets = await readXlsx(await file.arrayBuffer());
      for (const name of Object.keys(sheets)) {
        const rs = rowsToRecords(sheets[name], name);
        if (rs.length) recs = recs.concat(rs);
      }
    } else {
      recs = rowsToRecords(parseCsv(await file.text()), file.name);
    }
    if (!recs.length) { toast('Aucune pesée reconnue dans ce fichier'); return; }
    // éviter les doublons exacts
    const seen = new Set(allRecords().map(r => r.t + '|' + r.dt + '|' + r.m + '|' + Math.round(r.n)));
    let added = 0;
    recs.forEach(r => {
      const k = r.t + '|' + r.dt + '|' + r.m + '|' + Math.round(r.n);
      if (seen.has(k)) return;
      seen.add(k); r.id = 'u' + Date.now() + '_' + (added++); S.added.push(r);
    });
    save(); render(); toast(added ? added + ' pesée(s) importée(s)' : 'Aucune nouvelle ligne');
  } catch (err) {
    toast('Import impossible : ' + err.message);
  }
}

/* --------- synchronisation OneDrive --------- */
function dlUrl(u) {
  if (!u) return '';
  return u + (u.indexOf('?') >= 0 ? '&' : '?') + 'download=1';
}
async function fetchXlsx(url) {
  const u8 = await netGet(dlUrl(url));
  if (u8.length > 2 && u8[0] === 0x3C && u8[1] === 0x21) throw new Error('session Microsoft expirée');
  return await readXlsx(u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength));
}
/* Applique les deux classeurs lus (octets) a l'application. */
async function applyWorkbookBytes(livBytes, etatBytes) {
  const s = S.settings;
  const sheets = await readXlsx(livBytes.buffer.slice(livBytes.byteOffset, livBytes.byteOffset + livBytes.byteLength));
  let recs = [];
  for (const name of Object.keys(sheets)) {
    const rs = rowsToRecords(sheets[name], name);
    if (rs.length > 50) recs = recs.concat(rs);
  }
  if (!recs.length) throw new Error('aucune pesée reconnue dans le classeur');
  BASE.length = 0;
  recs.forEach((r, i) => { r.id = 'b' + i; r.k = keyOf(r); BASE.push(r); });
  const keys = new Set(BASE.map(r => r.k));
  Object.keys(S.edits).forEach(k => { if (!keys.has(k)) delete S.edits[k]; });
  Object.keys(S.del).forEach(k => { if (!keys.has(k)) delete S.del[k]; });
  let lotsMsg = '';
  if (etatBytes) {
    try {
      const sh2 = await readXlsx(etatBytes.buffer.slice(etatBytes.byteOffset, etatBytes.byteOffset + etatBytes.byteLength));
      const aoa = sh2['ETAT SILO'] || sh2[Object.keys(sh2)[0]];
      const lots = parseLots(aoa);
      if (lots.length) { LOTS.length = 0; lots.forEach(l => LOTS.push(l)); }
      else lotsMsg = ' · état des silos : aucun lot reconnu';
    } catch (e2) { lotsMsg = ' · état des silos non lu'; }
  }
  const now = new Date();
  s.lastSync = dmy(now.toISOString().slice(0, 10)) + ' ' + String(now.getHours()).padStart(2, '0') + ':' + String(now.getMinutes()).padStart(2, '0');
  s.lastSyncNote = 'À jour · ' + recs.length + ' pesées · ' + LOTS.length + ' lots' + lotsMsg;
  s.lastSyncAt = Date.now();
  s.syncBusy = false;
  save(); render();
  try { snapshotData(); } catch (e) { }
  return recs.length;
}

/* Synchronisation : dossier OneDrive partage (sans compte) ou session Microsoft.
   En cas d'echec, les chiffres deja charges restent en place. */
async function doSync(quiet) {
  const s = S.settings;
  const lLiv = String(s.linkLiv || '').trim();
  const lEtat = String(s.linkEtat || '').trim();
  const pub = String(s.publicLink || '').trim();
  if (!pub && !lLiv) {
    const a = authState();
    if (!a.signedIn || a.expired) {
      s.lastSyncNote = 'Connectez-vous d’abord à votre compte Microsoft : c’est la connexion qui donne accès aux classeurs.';
      save();
      if (!quiet) { S.tab = 'settings'; render(); toast('Connectez-vous d’abord'); }
      return;
    }
  }
  if (!quiet) { s.syncBusy = true; save(); render(); toast('Synchronisation…'); }
  try {
    if (lLiv) {
      const liv = await nativeDownload(dlLink(lLiv));
      let etatBytes = null;
      if (lEtat) { try { etatBytes = await nativeDownload(dlLink(lEtat)); } catch (e2) { } }
      const n = await applyWorkbookBytes(liv, etatBytes);
      if (!quiet) toast('Synchronisé : ' + n + ' pesées');
      return;
    }
    if (pub) {
      const livLoc = await odPublicLocate(pub, OD_FILE_LIV);
      if (!livLoc) throw new Error('Classeur des camions introuvable dans le dossier partagé');
      const liv = await odPublicBytes(livLoc);
      let etatBytes = null;
      const etatLoc = await odPublicLocate(pub, OD_FILE_ETAT);
      if (etatLoc) etatBytes = (await odPublicBytes(etatLoc)).bytes;
      const n = await applyWorkbookBytes(liv.bytes, etatBytes);
      if (!quiet) toast('Synchronisé : ' + n + ' pesées');
      return;
    }
    const src = await odResolveWorkbooks();
    const liv = await odBytes(src.cid, src.liv);
    let etatBytes = null;
    if (src.etat) { try { etatBytes = (await odBytes(src.cid, src.etat)).bytes; } catch (e2) { } }
    const n = await applyWorkbookBytes(liv.bytes, etatBytes);
    setAuth({ signedIn: true, expired: false, at: Date.now() });
    if (!quiet) toast('Synchronisé : ' + n + ' pesées');
  } catch (err) {
    let msg = String((err && err.message) || err);
    if (/HTTP 40[13]|session|authentif|sign in|inattendue|page/i.test(msg)) {
      msg = 'Session terminée. Appuyez sur « Se connecter », puis sur « Synchroniser ».';
      markExpired();
    } else if (/introuvable/i.test(msg)) {
      msg = 'Vos classeurs ne sont pas dans ce dossier OneDrive. Vérifiez qu’ils y sont bien.';
    } else if (/réseau|répondu|refusé|non accessible|absent/i.test(msg)) {
      msg = 'OneDrive n’a pas répondu. Réessayez dans un instant.';
    } else if (/aucune pesée/i.test(msg)) {
      msg = 'Le classeur a été lu mais aucune pesée n’a été reconnue.';
    }
    s.lastSyncNote = ((typeof EMBEDDED !== 'undefined' && EMBEDDED) ? 'Hors ligne — chiffres du ' + dmy(APP.meta.generated) + '. ' : '') + msg;
    s.lastSyncAt = Date.now();
    s.syncBusy = false;
    save(); render();
    if (!quiet) toast('Synchronisation impossible');
  }
}
function parseLots(aoa) {
  if (!aoa || aoa.length < 3) return [];
  const head = (aoa.find(r => r && r.some(c => normHead(c) === 'SILO')) || []).map(normHead);
  const start = aoa.indexOf(aoa.find(r => r && r.some(c => normHead(c) === 'SILO'))) + 1;
  const out = [];
  for (let i = start; i < aoa.length; i++) {
    const row = aoa[i]; if (!row) continue;
    const d = dateOf(row[0]);
    if (!d) continue;
    out.push({
      date: isoDT(d).slice(0, 10), silo: String(row[1] || '').trim(),
      wn: numOf(row[2]), wq: numOf(row[3]), cn: numOf(row[6]), cq: numOf(row[7]),
      client: String(row[10] || '').trim(), nature: String(row[12] || '').trim(),
      origine: String(row[13] || '').trim(), navire: String(row[14] || '').trim(),
      stock: numOf(row[16]), obs: String(row[18] || '').trim()
    });
  }
  return out;
}

/* ================= INIT ================= */
function isPhone() {
  try { return /Android|iPhone|iPad|Mobile/i.test(navigator.userAgent || ''); } catch (e) { return false; }
}
function scheduleAutoSync() {
  const emb = (typeof EMBEDDED !== 'undefined' && EMBEDDED);
  const pub = String(S.settings.publicLink || '').trim();
  const lLiv = String(S.settings.linkLiv || '').trim();
  if (emb && !pub && !lLiv) return;
  /* Sur telephone, la lecture des classeurs passe par OneDrive et peut faire
     apparaitre une fenetre : elle ne se lance donc que sur le bouton. */
  if (isPhone()) return;
  const ready = () => { if (S.settings.syncBusy) return false; if (pub || lLiv) return true; const a = authState(); return a.signedIn && !a.expired; };
  setTimeout(() => { if (ready()) doSync(true); }, 2500);
  setInterval(() => {
    if (document.visibilityState === 'visible' && ready()) doSync(true);
  }, 5 * 60 * 1000);
  document.addEventListener('visibilitychange', () => {
    if (document.visibilityState === 'visible' && ready() && Date.now() - (S.settings.lastSyncAt || 0) > 60000) doSync(true);
  });
}

function init() {
  if (applyStoredUpdate()) return;   // une version téléchargée plus récente prend la main
  load();
  try { applyTheme(); } catch (e) { }
  const h = (location.hash || '').replace('#', '');
  if (h && TABS.some(t => t.id === h)) S.tab = h;
  shell();
  render();
  try { snapshotData(); } catch (e) { }
  if (S.settings.pw) lockScreen();
  else if (typeof EMBEDDED !== 'undefined' && EMBEDDED && !S.settings.pwAsked) codeSetup();
  scheduleAutoSync();
  if (String(S.settings.updateUrl || '').trim() || (typeof UPD_MANIFEST_URL === 'string' && UPD_MANIFEST_URL)) setTimeout(() => checkUpdate(false), 6000);
}
document.addEventListener('DOMContentLoaded', init);

/* ================= MISE À JOUR EN LIGNE =================
   Le manifeste (JSON) publié à une adresse fixe décrit la dernière version :
   { "version":"2026.12.21.9", "url":"https://…/shell.html",
     "sha256":"…", "sig":"…", "note":"…" }
   - l'empreinte sha256 couvre le fichier téléchargé ;
   - la signature couvre l'empreinte, avec une clé qui n'existe que dans
     l'application : un fichier déposé par quelqu'un d'autre est refusé ;
   - la version précédente est conservée, et un bouton des Réglages y revient.
   Le fichier publié ne contient ni chiffres ni liens de classeurs : les
   données déjà présentes sur l'appareil sont réinjectées avant l'affichage.
   ========================================================= */
const UPD_KEY = 'finalog.update.v1';
const UPD_PREV = 'finalog.update.prev';
const UPD_APPLIED = 'finalog.update.applied';

/* Adresse fixe du manifeste (remplie à la construction). */
const UPD_MANIFEST_URL = '';

/* Clé de signature : elle vit dans l'application, jamais dans un fichier publié. */
const UPD_SECRET = 'f1n4l0g-2026-9c1e7b4a5d2f8e3c6a0b7d9e4f1c2a8b';

function cmpVer(a, b) {
  const pa = String(a || '0').split('.').map(x => parseInt(x, 10) || 0);
  const pb = String(b || '0').split('.').map(x => parseInt(x, 10) || 0);
  for (let i = 0; i < Math.max(pa.length, pb.length); i++) {
    const x = pa[i] || 0, y = pb[i] || 0;
    if (x !== y) return x < y ? -1 : 1;
  }
  return 0;
}
function storedUpdate() {
  try { const r = localStorage.getItem(UPD_KEY); return r ? JSON.parse(r) : null; } catch (e) { return null; }
}
function hasPrevious() {
  try { return !!localStorage.getItem(UPD_PREV) || !!localStorage.getItem(UPD_KEY); } catch (e) { return false; }
}
function updSource() {
  const u = storedUpdate();
  if (u && u.version && cmpVer(u.version, APP_VERSION) > 0) return 'mise à jour en ligne (' + u.version + ')';
  return 'fournie avec l’application';
}
function updWhen(ts) {
  if (!ts) return 'jamais';
  const d = new Date(ts), p = x => String(x).padStart(2, '0');
  return dmy(d.toISOString().slice(0, 10)) + ' ' + p(d.getHours()) + ':' + p(d.getMinutes());
}

/* Heure courte : aujourd'hui = 14:05, un autre jour = 21/12/2026. */
function updClock(ts) {
  const d = new Date(ts), now = new Date(), p = x => String(x).padStart(2, '0');
  const same = d.getFullYear() === now.getFullYear() && d.getMonth() === now.getMonth() && d.getDate() === now.getDate();
  return same ? p(d.getHours()) + ':' + p(d.getMinutes()) : dmy(d.toISOString().slice(0, 10));
}

/* État de la dernière vérification, lisible d'un coup d'œil : ligne du pied de
   page (et pastille du bandeau sur téléphone). Une capture de n'importe quel
   écran dit donc où en est la mise à jour, sans ouvrir les réglages. */
function updStatusHTML(compact) {
  const s = S.settings || {};
  const st = s.lastUpdateState || '';
  const t = s.lastUpdateCheck ? updClock(s.lastUpdateCheck) : '';
  const dot = c => '<span class="upd-dot ' + c + '"></span>';
  if (st === 'busy') return dot('idle') + '<span>MàJ : vérification…</span>';
  if (!s.lastUpdateCheck) return dot('idle') + '<span>MàJ : pas encore vérifiée</span>';
  if (st === 'fail') {
    const stage = s.lastUpdateStage ? ' (' + s.lastUpdateStage + ')' : '';
    return dot('bad') + '<span>MàJ : échec' + esc(stage) + '</span>' +
      (compact ? '' : '<span class="upd-why">' + esc(s.lastUpdateErr || 'erreur inconnue') + (t ? ' · ' + t : '') + '</span>');
  }
  if (st === 'installed') return dot('ok') + '<span>MàJ : ' + esc(s.lastUpdateVersion || '') + ' installée</span>' +
    (compact ? '' : '<span class="upd-why ok">rechargée depuis l’application</span>');
  if (st === 'avail') return dot('warn') + '<span>MàJ : ' + esc(s.lastUpdateVersion || '') + ' disponible</span>';
  return dot('ok') + '<span>MàJ : à jour · ' + t + '</span>';
}

/* SHA-256 en JS pur : crypto.subtle n'existe pas sur une page file:// */
function sha256hex(str) {
  const K = [
    0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
    0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
    0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
    0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
    0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
    0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
    0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
    0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2];
  const H = [0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19];
  const u8 = new TextEncoder().encode(str);
  const l = u8.length, padTo = Math.ceil((l + 9) / 64) * 64;
  const b = new Uint8Array(padTo); b.set(u8); b[l] = 0x80;
  const dv = new DataView(b.buffer);
  dv.setUint32(padTo - 8, Math.floor(l / 536870912));
  dv.setUint32(padTo - 4, (l << 3) >>> 0);
  const w = new Uint32Array(64);
  const rotr = (x, n) => (x >>> n) | (x << (32 - n));
  for (let i = 0; i < padTo; i += 64) {
    for (let t = 0; t < 16; t++) w[t] = dv.getUint32(i + t * 4);
    for (let t = 16; t < 64; t++) {
      const s0 = rotr(w[t - 15], 7) ^ rotr(w[t - 15], 18) ^ (w[t - 15] >>> 3);
      const s1 = rotr(w[t - 2], 17) ^ rotr(w[t - 2], 19) ^ (w[t - 2] >>> 10);
      w[t] = (w[t - 16] + s0 + w[t - 7] + s1) >>> 0;
    }
    let a = H[0], bb = H[1], c = H[2], d = H[3], e = H[4], f = H[5], g = H[6], h = H[7];
    for (let t = 0; t < 64; t++) {
      const S1 = rotr(e, 6) ^ rotr(e, 11) ^ rotr(e, 25);
      const ch = (e & f) ^ (~e & g);
      const t1 = (h + S1 + ch + K[t] + w[t]) >>> 0;
      const S0 = rotr(a, 2) ^ rotr(a, 13) ^ rotr(a, 22);
      const maj = (a & bb) ^ (a & c) ^ (bb & c);
      const t2 = (S0 + maj) >>> 0;
      h = g; g = f; f = e; e = (d + t1) >>> 0; d = c; c = bb; bb = a; a = (t1 + t2) >>> 0;
    }
    H[0] = (H[0] + a) >>> 0; H[1] = (H[1] + bb) >>> 0; H[2] = (H[2] + c) >>> 0; H[3] = (H[3] + d) >>> 0;
    H[4] = (H[4] + e) >>> 0; H[5] = (H[5] + f) >>> 0; H[6] = (H[6] + g) >>> 0; H[7] = (H[7] + h) >>> 0;
  }
  return H.map(x => x.toString(16).padStart(8, '0')).join('');
}

/* Signature d'une empreinte : sans la clé, impossible d'en produire une valable. */
function updSig(sha) { return sha256hex(UPD_SECRET + '|' + String(sha || '').toLowerCase()); }

/* Les chiffres et les liens restent sur l'appareil : la version téléchargée ne
   contient que l'écran et le code, on lui réinjecte ce qui est déjà ici. */
const DATA_KEY = 'finalog.data.v1';
function snapshotData() {
  try {
    if (!BASE.length) return;
    const payload = {
      fields: FIELDS,
      records: BASE.map(function (o) { return FIELDS.map(function (k) { return o[k]; }); }),
      lots: LOTS,
      meta: Object.assign({}, APP.meta, { embedded: true })
    };
    localStorage.setItem(DATA_KEY, JSON.stringify(payload));
  } catch (e) { }
}
function injectData(html) {
  let payload = null;
  try { payload = localStorage.getItem(DATA_KEY); } catch (e) { }
  if (!payload) return html;
  const safe = payload.replace(/<\//g, '<\\/');
  const re = /(<script id="appdata" type="application\/json">)[\s\S]*?(<\/script>)/;
  if (!re.test(html)) return html;
  return html.replace(re, function (m, a, b) { return a + safe + b; });
}

/* Au démarrage : plus aucune substitution de document. La nouvelle version
   est écrite dans un fichier de l'application et chargée comme une page
   neuve par la coque (Electron / WebView) ; ici on purge seulement ce que
   les anciennes versions avaient stocké. */
function applyStoredUpdate() {
  try {
    localStorage.removeItem(UPD_KEY);
    localStorage.removeItem(UPD_PREV);
    sessionStorage.removeItem(UPD_APPLIED);
  } catch (e) { }
  return false;
}

/* Prévient la coque que la page s'est bien affichée (elle annule alors le
   retour automatique vers la version installée). */
function updReady() {
  try {
    if (window.FINALOG_UPD && typeof window.FINALOG_UPD.ready === 'function') window.FINALOG_UPD.ready();
  } catch (e) { }
}

/* La coque sait écrire un fichier et recharger la page : sans elle, on ne
   remplace rien. */
function updBridge() {
  if (typeof window === 'undefined') return null;
  return (window.FINALOG_UPD && typeof window.FINALOG_UPD.apply === 'function') ? window.FINALOG_UPD : null;
}

/* Une requête qui ne répond pas ne doit pas laisser la vérification en plan. */
function withTimeout(p, ms, label) {
  return new Promise(function (resolve, reject) {
    let done = false;
    const t = setTimeout(function () {
      if (done) return; done = true;
      reject(new Error('délai dépassé (' + label + ')'));
    }, ms);
    p.then(function (v) { if (done) return; done = true; clearTimeout(t); resolve(v); },
           function (e) { if (done) return; done = true; clearTimeout(t); reject(e); });
  });
}
async function fetchText(url) { return await withTimeout(netGetText(url), 12000, 'réseau'); }

function verifyManifest(man) {
  if (!man || !man.version) throw new Error('manifeste illisible');
  if (!man.url) throw new Error('aucune adresse de fichier');
  if (!man.sha256 || !man.sig) throw new Error('manifeste non signé');
  if (updSig(man.sha256) !== String(man.sig).toLowerCase()) throw new Error('signature invalide');
  return man;
}

function updState(state, extra) {
  const s = S.settings;
  s.lastUpdateState = state;
  s.lastUpdateCheck = Date.now();
  s.lastUpdateStage = (extra && extra.stage) || '';
  s.lastUpdateErr = (extra && extra.err) || '';
  if (extra && extra.version) s.lastUpdateVersion = extra.version;
  s.lastUpdateNote = (extra && extra.note) || '';
  save();
  try { render(); } catch (e) { }
}

async function checkUpdate(manual) {
  const url = String(S.settings.updateUrl || '').trim() || UPD_MANIFEST_URL;
  if (manual) toast('Vérification…');
  if (!url) {
    updState('fail', { stage: 'adresse', err: 'aucune adresse de mise à jour', note: 'Échec (adresse) : aucune adresse de mise à jour' });
    if (manual) toast('Aucune adresse de mise à jour');
    return;
  }
  const br = updBridge();
  let etape = 'adresse';
  updState('busy', {});
  try {
    etape = 'manifeste';
    const man = verifyManifest(JSON.parse(await fetchText(url + (url.indexOf('?') >= 0 ? '&' : '?') + 't=' + Date.now())));
    if (cmpVer(man.version, APP_VERSION) <= 0) {
      updState('ok', { version: man.version, note: 'À jour · version ' + APP_VERSION });
      if (manual) toast('Déjà à jour · ' + APP_VERSION);
      return;
    }
    if (!br) {
      updState('avail', { version: man.version, note: 'Version ' + man.version + ' disponible : une nouvelle application vous sera envoyée.' });
      if (manual) toast('Version ' + man.version + ' disponible');
      return;
    }
    etape = 'téléchargement';
    const html = await fetchText(man.url);
    if (html.length < 50000 || html.lastIndexOf('</html>') < 0) throw new Error('fichier incomplet');
    if (sha256hex(html) !== String(man.sha256).toLowerCase()) throw new Error('empreinte incorrecte');
    /* les chiffres de l'appareil sont réinjectés ici, jamais publiés */
    const ready = injectData(html);
    updState('busy', { version: man.version, note: 'Version ' + man.version + ' en cours d’installation…' });
    etape = 'écriture du fichier';
    const res = await br.apply(ready);
    if (!res || res.ok === false) throw new Error((res && res.error) || 'écriture impossible');
    updState('installed', { version: man.version, note: 'Version ' + man.version + ' installée' });
  } catch (e) {
    const msg = (e && e.message) ? e.message : 'erreur réseau';
    updState('fail', { stage: etape, err: msg, note: 'Échec (' + etape + ') : ' + msg });
    if (manual) toast('Vérification impossible');
  }
}

/* Revenir à la version d'avant, ou à celle fournie avec l'application. */
function rollbackUpdate() {
  let prev = null;
  try { prev = localStorage.getItem(UPD_PREV); } catch (e) { }
  try {
    if (prev) { localStorage.setItem(UPD_KEY, prev); localStorage.removeItem(UPD_PREV); }
    else { localStorage.removeItem(UPD_KEY); }
    sessionStorage.removeItem(UPD_APPLIED);
  } catch (e) { }
  try { toast('Retour à la version précédente'); } catch (e) { }
  setTimeout(function () { location.reload(); }, 300);
}

/* ================= SESSION MICROSOFT / ONEDRIVE =================
   L'application se connecte une fois au compte Microsoft de l'utilisateur.
   La session est gardée par la coque (WebView Android / Electron) : les
   requêtes suivantes passent par la passerelle native, qui joint le cookie
   de session. Sans passerelle (page ouverte dans un navigateur), on retombe
   sur fetch() classique.
   Contrat de la passerelle : fetch(url) -> { ok, status, login, base64 }
   =============================================================== */
function netBridge() {
  if (typeof window === 'undefined') return null;
  if (window.FINALOG_NET && typeof window.FINALOG_NET.fetch === 'function') return window.FINALOG_NET;
  if (window.finalogNet && typeof window.finalogNet.fetch === 'function') return window.finalogNet;
  return null;
}
function hasNativeNet() { return !!netBridge(); }

function b64ToBytes(b64) {
  const bin = atob(String(b64 || ''));
  const u8 = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
  return u8;
}
function bytesToText(u8) { return new TextDecoder('utf-8').decode(u8); }

/* Récupère une URL : passerelle native si présente, sinon fetch. */
async function netGet(url) {
  const b = netBridge();
  if (b) {
    const r = await b.fetch(url);
    if (r && r.login) { markExpired(); throw new Error('session Microsoft expirée'); }
    if (!r || r.ok === false) throw new Error((r && r.error) || 'réseau indisponible');
    return b64ToBytes(r.base64);
  }
  const res = await fetch(url, { cache: 'no-store', redirect: 'follow' });
  if (!res.ok) throw new Error('HTTP ' + res.status);
  return new Uint8Array(await res.arrayBuffer());
}
async function netGetText(url) {
  const u8 = await netGet(url);
  const t = bytesToText(u8);
  if (/^\s*<(!DOCTYPE|html)/i.test(t) && t.length > 2000 && !/<\/html>\s*$/i.test(t)) {
    markExpired(); throw new Error('réponse inattendue (connexion ?)');
  }
  return t;
}

/* État de connexion */
function authState() {
  const a = S.settings.auth || {};
  return { signedIn: !!a.signedIn, at: a.at || 0, expired: !!a.expired, native: hasNativeNet() };
}
function setAuth(patch) { S.settings.auth = Object.assign({}, S.settings.auth || {}, patch); save(); }
function markExpired() {
  const a = S.settings.auth || {};
  if (a.signedIn) { setAuth({ expired: true }); try { render(); } catch (e) { } }
}
function startLogin() {
  const f = window.FINALOG_LOGIN || window.finalogLogin;
  if (f && typeof f.open === 'function') { f.open(); return; }
  toast('La connexion Microsoft se fait dans l’application installée');
}
/* Appelée par la coque quand la connexion est terminée */
function onLoginDone(ok) {
  if (ok) { setAuth({ signedIn: true, expired: false, at: Date.now() }); toast('Compte Microsoft connecté'); doSync(false); }
  else { setAuth({ signedIn: false, expired: true }); }
  render();
}

function authBar() {
  if (typeof EMBEDDED !== 'undefined' && EMBEDDED) return '';
  if (!BASE.length && !LOTS.length) return '';   // l'ecran d'accueil porte deja les deux boutons
  const a = authState();
  if (!a.native && !(typeof window !== 'undefined' && (window.FINALOG_LOGIN || window.finalogLogin))) return '';
  if (a.expired || (!a.signedIn && S.settings.lastSync)) {
    return `<div class="authbar warn">
      <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"><circle cx="12" cy="12" r="9"/><path d="M12 8v4M12 16h.01"/></svg>
      <div><b>Session Microsoft expirée.</b> Les chiffres affichés viennent de la dernière lecture${S.settings.lastSync ? ' (' + esc(S.settings.lastSync) + ')' : ''}.
      <button class="btn sm" data-act="login">Reconnecter</button></div></div>`;
  }
  if (!a.signedIn) {
    return `<div class="authbar">
      <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"><path d="M15 3h4a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2h-4M10 17l5-5-5-5M15 12H3"/></svg>
      <div><b>Pas encore connecté.</b> Connectez-vous une fois à votre compte Microsoft pour lire les classeurs OneDrive.
      <button class="btn sm primary" data-act="login">Se connecter</button></div></div>`;
  }
  return '';
}

/* ================= LECTURE DES CLASSEURS ONEDRIVE =================
   OneDrive ne livre pas un classeur quand on ouvre son lien direct : il
   renvoie la page web de l'application. On passe donc par son API de
   donnees, avec la session Microsoft ouverte par la coque :
     1. on localise l'element (identifiant + nom + taille),
     2. on demande son adresse de telechargement signee,
     3. on telecharge les octets du fichier.
   Ordre de recherche : le dossier du lien qu'il a envoye, puis le chemin
   habituel, puis tout le OneDrive. Aucune saisie n'est demandee.
   =============================================================== */
const OD_API = 'https://onedrive.live.com/_api/v2.1';
const OD_DRIVE = 'EE194D2BD0823B7A';                                   // compte OneDrive personnel
const OD_SILO_ID = 'EE194D2BD0823B7A!se5ea0c74e5c54861aaa914b8d0688aea'; // dossier du lien partage (ANAS/CLIENT/SILO)
const OD_FOLDER = 'ANAS/CLIENT/SILO';                                  // chemin habituel
const OD_FILE_LIV = 'LIVRAISON_RECEPTION_CAMIONS_WAGONS_2026.xlsx';
const OD_FILE_ETAT = 'ETAT LES SILO.xlsx';

/* Extrait « COMPTE!ELEMENT » d'un lien OneDrive ou d'un identifiant brut. */
function odItemId(v) {
  if (!v) return '';
  let s = String(v).trim();
  try { s = decodeURIComponent(s); } catch (e) { }
  const m = s.match(/([0-9A-Fa-f]{16})!(s[0-9a-f]{32})/);
  return m ? (m[1].toUpperCase() + '!' + m[2]) : '';
}
function odLooksLikeLink(v) { return /^https?:\/\//i.test(String(v || '').trim()); }

async function odJson(path) {
  const raw = await netGetText(OD_API + path);
  let j;
  try { j = JSON.parse(raw); } catch (e) { throw new Error('OneDrive n’a pas répondu correctement'); }
  if (j && j.error) throw new Error('OneDrive a refusé la demande');
  return j;
}
/* Enfants d'un dossier, par identifiant ('root' pour la racine). */
async function odChildrenOfId(cid, id) {
  const j = await odJson('/drives/' + cid + '/items/' + encodeURIComponent(id || 'root') + '/children?select=id,name,size,folder,file');
  return j.value || [];
}
async function odChildren(cid, folderPath) {
  const p = folderPath
    ? '/root:/' + folderPath.split('/').filter(Boolean).map(encodeURIComponent).join('/') + ':/children'
    : '/root/children';
  const j = await odJson('/drives/' + cid + p + '?select=id,name,size,folder,file');
  return j.value || [];
}
async function odItem(cid, id) {
  return await odJson('/drives/' + cid + '/items/' + encodeURIComponent(id) + '?select=id,name,size,folder,file');
}
function odPick(kids, fileName) {
  const t = String(fileName).toLowerCase();
  return kids.filter(function (k) { return String(k.name || '').toLowerCase() === t; })[0] || null;
}
/* Descend dossier par dossier jusqu'au classeur, par son nom. */
async function odFind(cid, folderPath, fileName) {
  let cur = '';
  const segs = String(folderPath || '').split('/').filter(Boolean);
  for (const seg of segs) {
    const kids = await odChildren(cid, cur);
    const f = kids.filter(function (k) { return String(k.name || '').toLowerCase() === seg.toLowerCase(); })[0];
    if (!f) return null;
    cur = cur ? cur + '/' + f.name : f.name;
  }
  return odPick(await odChildren(cid, cur), fileName);
}
async function odFindAny(cid, folderPath, fileName) {
  const base = String(folderPath || '').replace(/^\/+|\/+$/g, '');
  const tries = [base, 'Documents 1/' + base, 'Documents/' + base];
  for (const p of tries) {
    try { const f = await odFind(cid, p, fileName); if (f) return f; } catch (e) { }
  }
  return null;
}
/* Cherche le classeur partout dans le OneDrive (largeur d'abord, borné). */
async function odSearchDrive(cid, fileName) {
  const queue = [{ id: 'root', depth: 0 }];
  let seen = 0;
  while (queue.length && seen < 400) {
    const cur = queue.shift(); seen++;
    let kids = [];
    try { kids = await odChildrenOfId(cid, cur.id); } catch (e) { continue; }
    const hit = odPick(kids, fileName);
    if (hit) return hit;
    if (cur.depth < 6) {
      for (const k of kids) if (k.folder && k.id) queue.push({ id: k.id, depth: cur.depth + 1 });
    }
  }
  return null;
}
/* Octets d'un classeur : identifiant -> adresse signee -> fichier. */
async function odBytes(cid, itemId) {
  const meta = await odItem(cid, itemId);
  const du = meta['@content.downloadUrl'];
  if (!du) throw new Error('OneDrive n’a pas donné l’adresse du fichier');
  const u8 = await netGet(du);
  if (u8.length > 2 && u8[0] === 0x3C && u8[1] === 0x21) throw new Error('OneDrive a renvoyé une page au lieu du fichier');
  return { bytes: u8, name: meta.name || '', size: meta.size || u8.length };
}
/* Localise un classeur : lien collé, dossier du lien, chemin, puis tout le drive. */
async function odLocate(cid, pastedLink, fileName) {
  const id = odItemId(pastedLink);
  if (id) return { id: id, how: 'lien' };
  if (pastedLink && odLooksLikeLink(pastedLink)) return null;   // lien illisible : on ne devine pas
  try {
    const kids = await odChildrenOfId(cid, OD_SILO_ID);
    const hit = odPick(kids, fileName);
    if (hit) return { id: hit.id, how: 'dossier' };
  } catch (e) { }
  const byPath = await odFindAny(cid, (S.settings && S.settings.drivePath) || OD_FOLDER, fileName);
  if (byPath) return { id: byPath.id, how: 'chemin' };
  const bySearch = await odSearchDrive(cid, fileName);
  if (bySearch) return { id: bySearch.id, how: 'recherche' };
  return null;
}
/* Les deux classeurs, sans rien demander à l'utilisateur. */
async function odResolveWorkbooks() {
  const s = S.settings || {};
  const cid = OD_DRIVE;
  const res = { cid: cid, liv: '', etat: '', notes: [] };
  const liv = await odLocate(cid, s.syncUrl, OD_FILE_LIV);
  if (!liv) throw new Error('Classeur des camions introuvable dans votre OneDrive');
  res.liv = liv.id;
  const etat = await odLocate(cid, s.siloUrl, OD_FILE_ETAT);
  if (!etat) res.notes.push('état des silos introuvable');
  else res.etat = etat.id;
  return res;
}

/* Lit un fichier texte (manifeste) dans le dossier partage public. */
async function odPublicText(link, fileName) {
  const loc = await odPublicLocate(link, fileName);
  if (!loc) throw new Error('fichier ' + fileName + ' absent du dossier partagé');
  const b = await odPublicBytes(loc);
  return bytesToText(b.bytes);
}

/* ---------- telechargement par le navigateur de la coque ----------
   Microsoft ne livre le classeur qu'a un vrai navigateur : la page de
   partage doit s'ouvrir (le lien est alors valide) puis le fichier se
   telecharge. La coque fait cela pour nous et rend les octets en base64. */
function dlBridge() {
  if (typeof window === 'undefined') return null;
  if (window.FINALOG_DL && typeof window.FINALOG_DL.get === 'function') return window.FINALOG_DL;
  return null;
}
async function nativeDownload(url) {
  const b = dlBridge();
  if (!b) throw new Error('téléchargement indisponible sur cet appareil');
  const id = 'd' + Math.random().toString(36).slice(2);
  window.__dlResolve = window.__dlResolve || {};
  let settle = null;
  const cb = new Promise(function (resolve, reject) { settle = { resolve: resolve, reject: reject }; });
  window.__dlResolve[id] = function (b64, err) {
    delete window.__dlResolve[id];
    if (err) settle.reject(new Error(String(err)));
    else settle.resolve(b64ToBytes(b64));
  };
  const r = b.get(url, id);
  if (r && typeof r.then === 'function') {
    const res = await r;
    delete window.__dlResolve[id];
    if (res && res.base64) return b64ToBytes(res.base64);
    if (typeof res === 'string') return b64ToBytes(res);
    throw new Error((res && res.error) || 'téléchargement échoué');
  }
  return await cb;
}
function dlLink(link) {
  const u = String(link || '').trim();
  if (!u) return '';
  return u + (u.indexOf('?') >= 0 ? '&' : '?') + 'download=1';
}

