"""The offer screen inside the self-host page: its HTML, CSS and script (no web framework here).

The browser holds the files, the deal's numbers and your inputs. Each change sends the numbers and inputs to
/api/offer/run and draws what comes back; every figure on the screen is worked out by oyu/forecast.py, never here.
Charts are plain SVG in the DESIGN.md colors, each with a table or printed values beside it.
"""

OFFER_BUTTON = '<button type="button" id="offer-btn">Build my offer</button>'
OFFER_BUTTON_2 = '<button type="button" id="offer-btn-2">Build my offer</button>'

OFFER_CSS = """<style>
main.app.wide{max-width:1360px}
#offer h2{margin:0 0 4px;font-size:20px} #offer h3{font-size:16px;font-weight:800;margin:0}
.of-top{display:flex;justify-content:space-between;gap:12px;align-items:center;flex-wrap:wrap;margin:0 0 14px}
.of-top h1{margin:0;font-size:clamp(22px,3vw,30px)}
.of-hero{background:var(--teal);color:#fff;border:1px solid var(--ink);border-radius:var(--radius);padding:20px 22px;display:grid;grid-template-columns:minmax(0,1.3fr) minmax(0,1fr);gap:18px 28px;margin:0 0 16px}
.of-hero .big{font-size:clamp(38px,6vw,64px);font-weight:850;letter-spacing:-.035em;line-height:1.02;display:block}
.of-hero p{margin:6px 0 0;color:#fff} .of-hero .lab{font-weight:650;font-size:15px}
.of-hero .side{border-left:1px solid #5b9aa5;padding-left:24px;align-self:center}
.of-hero .side b{font-size:22px;display:block;letter-spacing:-.02em}
.of-cols{display:grid;grid-template-columns:372px minmax(0,1fr);gap:18px;align-items:start}
.of-in{position:sticky;top:12px;max-height:calc(100vh - 24px);overflow-y:auto;padding:16px!important;gap:10px!important}
.of-in details{border-top:1px solid var(--line);padding-top:8px} .of-in summary{cursor:pointer;font-weight:750;min-height:36px;padding:6px 0}
.of-in summary small{font-weight:400;margin-left:4px}
.of-item{display:grid;grid-template-columns:minmax(0,1fr) 122px;gap:2px 10px;align-items:center;padding:6px 0}
.of-item>label{font-weight:600;font-size:14px;line-height:1.3;display:block}
.of-item .hint{grid-column:1/-1;font-size:12.5px;line-height:1.35;color:var(--ink-2)} .of-item .hint.ph{color:var(--warn);font-weight:650}
.of-field{display:flex;align-items:center;border:1px solid var(--field);border-radius:10px;background:var(--surface);overflow:hidden;min-height:40px}
.of-field:focus-within{border-color:var(--teal);outline:2px solid var(--teal)}
.of-field input{border:0;outline:0!important;width:100%;min-width:0;text-align:right;padding:6px 4px;font-variant-numeric:tabular-nums;background:transparent;border-radius:0}
.of-field i{font-style:normal;color:var(--ink-2);padding:0 9px 0 4px;font-size:14px} .of-field i:first-child{padding:0 0 0 9px}
.of-field.ph{background:var(--gold-tint);border-color:var(--gold-dark)} .of-field.bad{border-color:var(--bad)}
.of-chip{grid-column:1/-1;justify-self:start;font-size:13px;font-weight:650;text-align:left;min-height:32px;padding:4px 10px;border:1px solid var(--teal);border-radius:9px;background:var(--teal-tint);color:var(--teal-dark)}
.of-chip:hover{background:#d2e6e8} .of-years{grid-column:1/-1;display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:6px;padding:4px 0 8px}
.of-years label{font-size:12px;font-weight:500;color:var(--ink-2);gap:2px} .of-years .of-field{min-height:36px} .of-years .of-field i{display:none} .of-years input{padding:4px 8px;font-size:14px}
.of-item select{width:100%;grid-column:1/-1} .of-links{display:flex;gap:4px 16px;flex-wrap:wrap} .of-links button{min-height:36px;font-size:14px}
.of-out{display:grid;gap:16px;min-width:0} .of-out>section{background:var(--surface);border:1px solid var(--line);border-radius:var(--radius);padding:18px;min-width:0}
.of-out .kpi{border-color:var(--line)} .of-out .kpi b{font-variant-numeric:normal} .of-out .table-scroll{margin-top:10px}
.of-out td,.of-out th{padding:7px 10px} .of-out th.num{text-align:right} .of-out tr.sum td{font-weight:750;border-top:1px solid var(--ink)} .of-out tr.off td{color:var(--ink-2)}
#of-forecast td:first-child,#of-forecast th:first-child{position:sticky;left:0;background:var(--surface);z-index:1} #of-forecast th:first-child{background:var(--ink)} #of-forecast tr.sale td{background:var(--canvas)}
.of-two{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:16px} .of-two>section{background:var(--surface);border:1px solid var(--line);border-radius:var(--radius);padding:18px;min-width:0}
.of-checks{list-style:none;margin:8px 0 0;padding:0;display:grid;gap:8px} .of-checks li{padding-left:64px;position:relative;font-size:15px;line-height:1.4}
.of-checks b{position:absolute;left:0;font-size:13px;line-height:1.6} .of-heat td{text-align:center;font-variant-numeric:tabular-nums;white-space:nowrap;border:2px solid var(--surface)} .of-heat td.me{outline:2px solid var(--ink);outline-offset:-2px;font-weight:800}
.of-heat th{background:var(--surface);color:var(--ink-2);text-align:center;border:0}
.of-seg{grid-column:1/-1;display:flex;flex-wrap:wrap;gap:6px} .of-seg button{flex:1 1 0;white-space:nowrap;font-size:13.5px;font-weight:650;line-height:1.25;min-height:40px;padding:6px 8px;border:1px solid var(--field);border-radius:10px;background:var(--surface);color:var(--ink)}
.of-seg button:hover{background:var(--teal-tint)} .of-seg button[aria-checked=true]{background:var(--teal);border-color:var(--ink);color:#fff}
.of-in h3.of-sub{margin:14px 0 2px;padding-top:12px;border-top:1px solid var(--line);font-size:14.5px} .of-view{display:flex;gap:10px;align-items:end;flex-wrap:wrap;margin:10px 0} .of-view .of-seg{flex:0 1 auto} .of-view .of-seg button{min-width:92px} .of-out tr.me td{background:var(--teal-tint)}
.of-split{display:flex;gap:2px;height:22px;margin:12px 0 4px} .of-split span{border-radius:4px;min-width:3px}
#offer svg{display:block;width:100%;height:auto;overflow:visible;font-family:var(--font)} #offer svg text{fill:var(--ink-2);font-size:12.5px} #offer svg text.v{fill:var(--ink);font-weight:700} #offer svg .hit{fill:transparent;cursor:default} #offer svg .hit:focus{outline:2px solid var(--teal)}
#of-tip{position:fixed;z-index:9;pointer-events:none;background:var(--ink);color:#fff;border-radius:9px;padding:8px 11px;font-size:13px;line-height:1.4;max-width:260px} #of-tip b{display:block;font-size:15px}
.of-key{display:flex;gap:16px;flex-wrap:wrap;font-size:13px;color:var(--ink-2);margin:6px 0} .of-key span::before{content:"";display:inline-block;width:11px;height:11px;border-radius:3px;background:var(--c);margin-right:6px;vertical-align:-1px}
.of-price{display:flex;gap:10px;align-items:end;flex-wrap:wrap} .of-price label{font-size:14px} .of-price .of-field{width:190px}
.of-ranges{display:grid;grid-template-columns:minmax(0,1.4fr) 1fr 1fr;gap:6px 10px;align-items:center;max-width:520px;margin:10px 0;font-size:14px} .of-bar{display:none} #of-err{margin:0 0 14px} #of-work{position:fixed;left:50%;bottom:16px;transform:translateX(-50%);z-index:8;margin:0;padding:10px 14px;width:max-content;max-width:calc(100vw - 32px);border:1px solid var(--ink);border-radius:10px;background:var(--teal-tint);color:var(--ink);font-size:15px}
.of-mini{position:sticky;top:-16px;z-index:2;margin:-16px -16px 0;padding:10px 16px;background:var(--teal);color:#fff;display:flex;justify-content:space-between;align-items:baseline;font-size:14px} .of-mini b{font-size:20px;letter-spacing:-.02em}
#of-forecast td:first-child{min-width:190px} #of-fund td:first-child,#of-pay td:first-child{min-width:170px} .of-stale{opacity:.55} .yes{color:var(--ok);font-weight:700} .no{color:var(--bad);font-weight:700}
@media (max-width:1000px){.of-cols{grid-template-columns:minmax(0,1fr)} .of-in{position:static;max-height:none} .of-two{grid-template-columns:minmax(0,1fr)}}
@media (max-width:640px){#offer .kpis{grid-template-columns:repeat(2,minmax(0,1fr))} #offer .kpi b{font-size:17px} .of-heat td,.of-heat th{padding:8px 5px} #of-targets td:first-child{min-width:130px} #of-forecast td:first-child,#of-fund td:first-child,#of-pay td:first-child{min-width:128px} .of-mini{display:none} .of-hero{grid-template-columns:minmax(0,1fr);padding:16px} .of-hero .side{border-left:0;border-top:1px solid #5b9aa5;padding:14px 0 0}
.of-out>section,.of-two>section{padding:14px} .of-top button{width:100%} .of-in summary{min-height:44px;padding:10px 0} .of-field,.of-chip,.of-links button,.of-seg button{min-height:44px} .of-view .of-seg{flex:1 1 100%}
.of-bar{display:flex;justify-content:space-between;align-items:center;gap:10px;position:sticky;top:0;z-index:5;background:var(--teal);color:#fff;border:1px solid var(--ink);border-radius:12px;padding:9px 14px;margin:0 0 12px;font-size:14px} .of-bar b{font-size:19px}}
</style>"""

OFFER_SECTION = """<div id="offer" class="hidden">
<div class="of-top"><h1 id="of-title">Your offer</h1><button type="button" class="secondary" id="of-back">Back to the files</button></div>
<div class="of-bar"><span>Your offer</span><b id="of-bar-n"></b></div>
<div class="of-hero" id="of-hero" aria-live="polite"></div>
<p id="of-work" class="hidden" role="status"></p>
<div id="of-err" class="error-banner hidden" role="alert"></div>
<div class="of-cols">
<form class="card of-in" id="of-in" autocomplete="off" aria-label="Your inputs"></form>
<div class="of-out" id="of-out">
<section><h2>Your return targets</h2><p class="muted">Each target allows a different top price. Your offer is the lowest of them, so every target is met.</p><div class="table-scroll"><table id="of-targets"></table></div>
<div class="of-price" style="margin-top:14px"><label for="of-price">Try a different price<span class="of-field"><i>$</i><input id="of-price" inputmode="numeric" placeholder="Your offer"></span></label><button type="button" class="secondary" id="of-ask">Use the asking price</button></div></section>
<section id="of-checks-box"><h2>Check before you send it</h2><ul class="of-checks" id="of-checks"></ul></section>
<section><h2 id="of-ret-title">Returns</h2><div class="kpis" id="of-kpis" style="margin-top:10px"></div></section>
<section><h2>10-year forecast</h2><p class="muted" id="of-fc-note"></p><div class="of-view" id="of-view"></div><div id="of-noi"></div><div class="table-scroll"><table id="of-forecast"></table></div></section>
<section id="of-fund-box"><h2>Your capital plan: who pays, and when</h2><p class="muted" id="of-fund-note"></p><div id="of-fund-split"></div><div class="table-scroll"><table id="of-fund"></table></div><p class="muted">New equity and cash flow give the same yearly IRR, because the same dollars go in and come out in the same year. New equity lowers the multiple. Money set aside at closing sits idle until it's spent, so it lowers the IRR, but no month depends on cash flow to pay for the work.</p></section>
<section id="of-pay-box"><h2>Loan payments compared</h2><p class="muted">The same rate and lender limits, with no, some or all interest-only years. A DSCR limit is sized on the full amortizing payment in every row.</p><div class="table-scroll"><table id="of-pay"></table></div></section>
<div class="of-two"><section><h2>What moves your offer</h2><p class="muted">One step each way, everything else as you typed it.</p><div id="of-movers"></div></section>
<section id="of-believe-box"><h2 id="of-believe-title">What you'd have to believe</h2><p class="muted" id="of-believe-note"></p><div class="table-scroll"><table id="of-believe"></table></div></section></div>
<div class="of-two"><section><h2>Offer by growth and exit cap</h2><p class="muted">Down: rent and income growth. Across: exit cap. In $ millions; yours is outlined.</p><div class="table-scroll" style="border:0"><table id="of-grid" class="of-heat"></table></div></section>
<section><h2>Offer by hold period</h2><p class="muted">What you could pay if you sold at the end of each year.</p><div id="of-holds"></div></section></div>
<section><h2>Test your offer across a range</h2><p class="muted">Give a low and a high for what you're least sure of. We run 1,000 versions of the deal inside your ranges and solve the offer in each one. This measures your own ranges, not the market. Each driver moves on its own; in real life they often move together, so the real spread can be wider.</p>
<div class="of-ranges" id="of-ranges"></div><div class="actions"><button type="button" class="secondary" id="of-range-go">Run 1,000 versions</button></div><div id="of-range-out"></div></section>
<section id="of-broker-box"><h2>Broker's numbers next to yours</h2><p class="muted">From the offering memo's financial summary, as printed.</p><div class="table-scroll"><table id="of-broker"></table></div></section>
<section id="of-market-box"><h2>Market data to weigh your inputs against</h2><p class="muted">Public figures for the property's area. None of them feed the model by themselves, and none is a forecast.</p><div class="table-scroll"><table id="of-market"></table></div><p class="muted" id="of-market-missing"></p></section>
<section><h2>Compare cases</h2><p class="muted">Keep this set of inputs as a named case (base, downside, seller's story), then change them and keep another. Cases last until you close this page.</p>
<div class="of-price"><label for="of-case">Case name<input type="text" id="of-case" maxlength="40" placeholder="Base case"></label><button type="button" class="secondary" id="of-keep">Keep this case</button></div><div class="table-scroll hidden" id="of-cases-box"><table id="of-cases"></table></div></section>
<section><h2>Take it with you</h2><p class="muted">The workbook opens with your inputs typed in, live formulas, an Offer Price tab that solves the same price, and a log of where each input came from. The memo and deck read from that workbook.</p>
<div class="actions"><button type="button" data-kind="xlsx">Download the workbook</button><button type="button" class="secondary" data-kind="memo">IC memo (.docx)</button><button type="button" class="secondary" data-kind="deck">IC deck (.pptx)</button>{offer_save}</div><div id="of-dl" class="muted" role="status"></div>
<div class="of-links"><button type="button" class="link" id="of-save-def">Save these inputs as my defaults</button><button type="button" class="link" id="of-inputs">Download my inputs (.csv)</button></div></section>
</div></div></div>
<div id="of-tip" class="hidden" role="tooltip"></div>
"""

OFFER_LEAD = """\nPress Build my offer to turn them into a 10-year forecast you can change line by line, and the most you can pay to hit your returns."""

OFFER_SAVE = '<button type="button" class="secondary" data-kind="save">Save to my deals</button>'

# only on the page when a workspace folder is on
OFFER_SAVE_JS = r"""  if (b.dataset.kind === 'save') { const d = await r.json(); st.replaceChildren(el('span', `Saved ${d.name} (the workbook only, not your files). `)); const a = el('a', 'See your deals'); a.href = '/deals'; st.append(a); return; }
"""

OFFER_JS = r"""
(() => {
const $ = id => document.getElementById(id), box = $('offer'), main = document.querySelector('main.app');
const DEF = 'oyu-offer-defaults', NEVER = ['taxes', 'insurance', 'gpr', 'loan', 'reno_units', 'capex', 'capex_close', 'refi_loan', 'assess_ratio', 'millage'];  // these belong to one deal, not to you
let S = null, inp = {}, src = {}, price = null, last = null, seq = 0, timer = null, cases = [], ranges = {}, openYears = new Set(), hiddenEls = [], picked = {}, stash = {}, view = 'year', viewYear = 1;
const usd = v => v == null ? '-' : (v < 0 ? '-$' : '$') + Math.abs(Math.round(v)).toLocaleString('en-US');
const mm = v => v == null ? '-' : (v < 0 ? '-$' : '$') + (Math.abs(v) >= 1e6 ? (Math.abs(v) / 1e6).toFixed(Math.abs(v) >= 1e8 ? 0 : 1) + 'M' : Math.round(Math.abs(v) / 1e3).toLocaleString('en-US') + 'K');
const pct = (v, d = 2) => v == null ? '-' : (v * 100).toFixed(d) + '%';
const by = (v, k) => v == null ? '-' : k === 'pct' ? pct(v) : k === 'x' ? v.toFixed(2) + 'x' : k === 'money' ? usd(v) : String(+v.toFixed(3));
const shown = (v, k) => v == null ? '' : k === 'pct' ? String(+(v * 100).toFixed(6)) : k === 'money' ? (+v.toFixed(2)).toLocaleString('en-US') : String(+v.toFixed(6));
const read = (t, k) => { t = t.replace(/[$,%x\s]/g, ''); if (t === '') return null; const n = Number(t); return Number.isFinite(n) ? (k === 'pct' ? +(n / 100).toFixed(10) : n) : NaN; };
const NEED = {t_lev_irr: 'lev_irr_used', t_em: 'em', t_unlev_irr: 'unlev_irr_used', t_coc1: 'coc1', t_avg_coc: 'avg_coc', t_cap: 'cap', t_yoc: 'yoc'};
const row = (t, cells, cls, th) => { const tr = el('tr', null, cls); cells.forEach((c, i) => { const d = el(th ? 'th' : 'td', c instanceof Node ? null : c, i ? 'num' : ''); if (c instanceof Node) d.append(c); tr.append(d); }); t.append(tr); return tr; };

async function post(url, extra, note) {
  const t0 = Date.now(), mkt = f.elements.market_consent && f.elements.market_consent.checked && (f.elements.market_address.value.trim() || f.elements.market_county.value.trim()),
    slow = (hasPdf() ? ' PDFs take longer, scans up to a minute.' : '') + (mkt ? ' Fetching public market data can take up to a minute.' : '');
  const tick = () => { const s = Math.round((Date.now() - t0) / 1000); note.textContent = 'Working' + (s > 1 ? ` (${s}s)` : '') + '...' + slow; };
  tick(); const iv = setInterval(tick, 1000);
  try {
    const r = await fetch(url, {method: 'POST', body: form(extra), headers: {'X-OYU-Deals': '1'}});
    if (!r.ok) throw new Error(await why(r));
    note.textContent = ''; return r;
  } catch (e) { note.textContent = e.message; throw e; } finally { clearInterval(iv); }
}
async function why(r) { const t = await r.text(); try { const d = JSON.parse(t).detail; return typeof d === 'string' ? d : 'That request didn\'t go through. Try again.'; } catch (e) { return t || 'Something went wrong. Try again.'; } }

async function open() {
  if (!f.elements.t12.files[0]) { statusEl.textContent = 'Pick the T-12 first: the offer is built on its income and expenses.'; return; }
  try { await sortWords(statusEl); S = await (await post('/api/offer/start', null, statusEl)).json(); } catch (e) { return; }
  hiddenEls = [...main.children].filter(x => x !== box && x.id !== 'of-tip' && x.tagName !== 'FOOTER' && !x.classList.contains('hidden') && !x.classList.contains('brand') && !x.classList.contains('topbar'));
  hiddenEls.forEach(x => x.classList.add('hidden')); box.classList.remove('hidden'); main.classList.add('wide');
  inp = {}; src = {}; picked = {}; stash = {}; view = 'year'; viewYear = 1; price = null; last = null; cases = []; ranges = {}; $('of-price').value = ''; $('of-range-out').replaceChildren(); $('of-dl').textContent = ''; drawCases();
  $('of-title').textContent = S.deal.property || 'Your offer';
  const d = defaults(); if (d) { Object.assign(inp, d); Object.keys(d).forEach(k => src[k] = 'Your saved defaults'); usable(); }
  $('of-ask').classList.toggle('hidden', !S.deal.ask); drawInputs(); drawRanges(); drawStatic(); go(0); window.scrollTo(0, 0);
}
function usable() { if (!S.starter.inputs.gpr_mode) { if (inp.gpr_mode === 'rent_roll') delete inp.gpr_mode; if (inp.ltl_mode === 'leases') delete inp.ltl_mode; }
  Object.keys(inp).forEach(k => { if (k.startsWith('growth.') && !(k.slice(7) in S.deal.expenses)) delete inp[k]; }); }
function defaults() { try { return JSON.parse(localStorage.getItem(DEF)); } catch (e) { return null; } }
$('of-back').onclick = () => { box.classList.add('hidden'); hiddenEls.forEach(x => x.classList.remove('hidden')); main.classList.remove('wide'); window.scrollTo(0, 0); };
$('offer-btn').onclick = open; $('offer-btn-2').onclick = open;

// ---- inputs
function set(k, v, from) { if (v == null || (Array.isArray(v) && v.every(x => x == null))) { delete inp[k]; delete src[k]; } else { inp[k] = v; src[k] = from || 'Typed by you'; } }
function field(kind, v, on, label, ph) {
  const w = el('span', null, 'of-field' + (ph ? ' ph' : '')), i = el('input'); i.inputMode = 'decimal'; i.setAttribute('aria-label', label); i.value = shown(v, kind);
  if (kind === 'money') w.append(el('i', '$')); w.append(i); if (kind === 'pct') w.append(el('i', '%')); if (kind === 'x') w.append(el('i', 'x'));
  i.oninput = () => { const n = read(i.value, kind); w.classList.toggle('bad', Number.isNaN(n)); if (!Number.isNaN(n)) { w.classList.remove('ph'); on(n); } };
  i.onchange = () => { const n = read(i.value, kind); if (!Number.isNaN(n)) i.value = shown(n, kind); drawHints(); };
  return w;
}
const hints = {};
function hint(it) {
  const h = hints[it.key]; if (!h) return; const ph = src[it.key] === S.starter.source;
  const need = inp[it.key] == null ? missing()[it.key] : null;
  h.className = 'hint' + (ph || need ? ' ph' : ''); h.textContent = need ? need : ph ? 'Placeholder. Replace with yours' : inp[it.key] == null ? 'Blank: ' + it.blank : src[it.key] === 'Typed by you' ? '' : src[it.key];
}
// ---- choices: each one shows only the inputs it needs. Switching keeps what you typed and puts it back if you switch again.
const has = k => inp[k] != null, some1 = v => v != null && v > 0 && v < 1;
const CHOICES = {
  basis: {label: 'Measure IRR targets on', now: () => inp.irr_basis || 'yearly', opts: [['yearly', 'Yearly cash flows'], ['monthly', 'Monthly cash flows']], keys: {}},
  size: {label: 'Loan size', now: () => has('loan') && !['max_ltv', 'min_dscr', 'min_dy'].some(has) ? 'set' : 'limits', opts: [['limits', 'Lender\'s limits'], ['set', 'A set amount']], keys: {limits: ['max_ltv', 'min_dscr', 'min_dy'], set: ['loan']}},
  rate: {label: 'Rate type', now: () => has('spread') || has('index') || has('cap_strike') ? 'floating' : 'fixed', opts: [['fixed', 'Fixed'], ['floating', 'Floating']], keys: {fixed: [], floating: ['spread', 'index', 'cap_strike']}},
  pay: {label: 'Payments', now: () => !inp.amort ? 'io' : inp.io_years ? 'partial' : 'amort', opts: [['amort', 'Amortizing'], ['partial', 'Partial I/O'], ['io', 'Full I/O']], keys: {amort: ['amort'], partial: ['amort', 'io_years'], io: []}},
  refi: {label: 'Refinance during the hold', now: () => has('refi_year') || has('refi_loan') ? 'yes' : 'no', opts: [['no', 'No'], ['yes', 'Yes']], keys: {no: [], yes: ['refi_year', 'refi_loan', 'refi_rate', 'refi_amort', 'refi_cost']}},
  when: {label: 'When is it funded?', now: () => inp.capex_upfront === 1 ? 'closing' : inp.capex_upfront ? 'split' : 'later', opts: [['later', 'After closing'], ['closing', 'At closing'], ['split', 'Split']], keys: {later: [], closing: [], split: ['capex_upfront']}},
  who: {label: 'Who pays for what comes after closing?', now: () => inp.capex_equity === 1 ? 'equity' : inp.capex_equity ? 'split' : 'cash', opts: [['cash', 'Cash flow'], ['equity', 'New equity'], ['split', 'Split']], keys: {cash: [], equity: [], split: ['capex_equity']}},
};
const at = c => picked[c] || CHOICES[c].now();
function pick(c, v) {
  const C = CHOICES[c], keep = new Set(C.keys[v] || []); picked[c] = v;
  Object.values(C.keys).flat().forEach(k => { if (!keep.has(k) && has(k)) { stash[k] = [inp[k], src[k]]; set(k, null); } else if (keep.has(k) && !has(k) && stash[k]) { set(k, ...stash[k]); delete stash[k]; } });
  if (c === 'basis') set('irr_basis', v === 'monthly' ? v : null);
  const share = {when: ['capex_upfront', 'closing'], who: ['capex_equity', 'equity']}[c]; if (share) { const [k, all] = share; if (v === all) set(k, 1); else if (v !== 'split' || !some1(inp[k])) set(k, null); }
  drawInputs(); go(0); const b = document.querySelector(`#of-in [data-c="${c}"] [aria-checked=true]`); if (b) b.focus();
}
// what a choice still needs before it does anything
function missing() {
  const m = {}, pay = at('pay'); if (!S) return m;
  if (pay !== 'io') m.amort = 'Needed. Until you type the years, the loan is interest-only'; if (pay === 'partial') m.io_years = 'Needed. Until you type the years, it amortizes from day one';
  if (at('rate') === 'floating') { m.spread = 'Needed. Until you type it, the rate is fixed'; m.index = 'Needed. Your view of the index each year. A blank year uses the rate above'; }
  if (at('refi') === 'yes') { m.refi_year = 'Needed. Has to be before the sale'; m.refi_loan = 'Needed. The new loan pays off the old one'; m.refi_rate = 'Needed. Blank means 0%'; }
  if (at('when') === 'split') m.capex_upfront = 'Needed. Until you type it, nothing is set aside'; if (at('who') === 'split') m.capex_equity = 'Needed. Until you type it, cash flow pays'; if (at('size') === 'set') m.loan = 'Needed. Until you type it, there\'s no loan';
  return m;
}
function seg(label, opts, value, on, id) {
  const w = el('div', null, 'of-seg'); w.setAttribute('role', 'radiogroup'); w.setAttribute('aria-label', label); if (id) w.dataset.c = id;
  opts.forEach(([v, t], i) => { const b = el('button', t); b.type = 'button'; b.setAttribute('role', 'radio'); b.setAttribute('aria-checked', String(v === value)); b.tabIndex = v === value ? 0 : -1; b.onclick = () => on(v);
    b.onkeydown = e => { const d = {ArrowRight: 1, ArrowDown: 1, ArrowLeft: -1, ArrowUp: -1}[e.key]; if (d) { e.preventDefault(); on(opts[(i + d + opts.length) % opts.length][0]); } }; w.append(b); });
  return w;
}
function choice(c, note) { const w = el('div', null, 'of-item'), l = el('label', CHOICES[c].label); l.style.gridColumn = '1/-1'; w.append(l, seg(CHOICES[c].label, CHOICES[c].opts, at(c), v => pick(c, v), c)); if (note) w.append(el('span', note, 'hint')); return w; }
const sub = t => el('h3', t, 'of-sub');
function debtNodes(I) {
  const fl = at('rate') === 'floating', pay = at('pay'), size = at('size'), n = [];
  n.push(choice('size', size === 'limits' ? 'The loan is re-sized at every price, to the tightest limit you type.' : ''));
  if (size === 'limits') n.push(I('max_ltv'), I('min_dscr'), I('min_dy')); else n.push(I('loan'));
  n.push(choice('rate'), I('rate', fl ? 'Rate used to size the loan' : 'Interest rate')); if (fl) n.push(I('spread', 'Spread over the index'), I('index', 'Index (such as SOFR), by year'), I('cap_strike', 'Rate cap strike'));
  n.push(choice('pay', {amort: 'Principal and interest from the first payment.', partial: 'Interest-only (I/O) at first. The amortization schedule starts when those years end.', io: 'Interest-only (I/O) for the whole loan. A DSCR limit is then sized on the interest alone.'}[pay])); if (pay !== 'io') n.push(I('amort')); if (pay === 'partial') n.push(I('io_years'));
  n.push(sub('Loan costs'), I('loan_fee'), I('fin_costs', fl ? 'Other financing costs (put the rate cap\'s price here)' : null)); n.push(choice('refi')); if (at('refi') === 'yes') n.push(...['refi_year', 'refi_loan', 'refi_rate', 'refi_amort', 'refi_cost'].map(k => I(k)));
  return n;
}
function capitalNodes(I) {
  const n = ['reno_units', 'reno_cost', 'reno_premium', 'reno_months', 'capex'].map(k => I(k)); n.push(sub('How the plan is paid for'), choice('when', {later: '', closing: 'Raised with the purchase and held until the work is done.', split: ''}[at('when')]));
  if (at('when') === 'split') n.push(I('capex_upfront')); if (at('when') !== 'closing') { n.push(choice('who')); if (at('who') === 'split') n.push(I('capex_equity')); } n.push(I('capex_close')); return n;
}
const drawHints = () => S.form.groups.forEach(g => g.items.forEach(hint));
function item(it) {
  const w = el('div', null, 'of-item'), l = el('label', it.label), many = it.kind === 'years', ph = src[it.key] === S.starter.source;
  const change = v => { set(it.key, v); hint(it); go(); };
  const list = () => Array.isArray(inp[it.key]) ? inp[it.key] : Array(it.n).fill(null);
  w.append(l, field(it.unit, many ? list()[0] : inp[it.key], v => { if (!many) return change(v); const a = [...list()]; a[0] = v; change(a); if (openYears.has(it.key)) redrawYears(); }, it.label + (many ? `, year ${it.from}` : ''), ph));
  hints[it.key] = el('span', null, 'hint'); w.append(hints[it.key]); hint(it);
  S.suggestions.filter(s => s.key === it.key).forEach(s => {
    if (!s.use) { w.append(el('span', `${by(s.value, it.unit)}: ${s.source}`, 'hint')); return; }
    const b = el('button', `Use ${by(s.value, it.unit)}`, 'of-chip'); b.type = 'button'; b.title = s.source;
    b.append(el('small', ' ' + s.source)); b.onclick = () => { set(it.key, s.value, s.source); drawInputs(); go(0); }; w.append(b);
  });
  let redrawYears = () => {};
  if (many) {
    const t = el('button', openYears.has(it.key) ? 'Hide years' : `Year by year (years ${it.from} to ${it.from + it.n - 1})`, 'link'); t.type = 'button'; t.style.fontSize = '13px'; t.style.justifySelf = 'start'; w.append(t);
    const ys = el('div', null, 'of-years'); w.append(ys);
    redrawYears = () => { ys.replaceChildren(); if (!openYears.has(it.key)) return;
      list().forEach((v, n) => { const lb = el('label', `Year ${n + it.from}`); lb.append(field(it.unit, v, x => { const a = [...list()]; a[n] = x; change(a); if (!n) w.querySelector('input').value = shown(x, it.unit); }, `${it.label}, year ${n + it.from}`)); ys.append(lb); });
      const c = el('button', 'Copy the first year across', 'link'); c.type = 'button'; c.style.cssText = 'grid-column:1/-1;justify-self:start;font-size:13px'; c.onclick = () => { change(list().map(() => list()[0])); redrawYears(); }; ys.append(c); };
    t.onclick = () => { openYears.has(it.key) ? openYears.delete(it.key) : openYears.add(it.key); t.textContent = openYears.has(it.key) ? 'Hide years' : `Year by year (years ${it.from} to ${it.from + it.n - 1})`; redrawYears(); };
    redrawYears();
  }
  return w;
}
function choose(key, label, opts, extra) {
  const w = el('div', null, 'of-item'), l = el('label', label), s = el('select'); l.style.gridColumn = '1/-1'; s.id = 'of-' + key; l.htmlFor = s.id;
  opts.forEach(([v, t]) => { const o = el('option', t); o.value = v; s.append(o); }); s.value = inp[key] || opts[0][0];
  s.onchange = () => { if (s.value === opts[0][0]) set(key, null); else set(key, s.value); drawInputs(); go(0); }; w.append(l, s); if (extra) w.append(extra); return w;
}
function drawInputs() {
  const p = $('of-in'), was = new Set([...p.querySelectorAll('details[open]')].map(d => d.dataset.t)), first = !p.children.length, y = p.scrollTop; p.replaceChildren();
  const head = el('div'); head.append(el('h2', 'Your inputs'), el('p', 'Change anything. The offer and the forecast follow.', 'muted'));
  const links = el('div', null, 'of-links'), st = el('button', 'Fill with a starter case', 'link'), cl = el('button', 'Clear all', 'link'); st.type = cl.type = 'button';
  st.title = 'Round numbers so you can see the model work. Not market data.';
  st.onclick = () => { Object.entries(S.starter.inputs).forEach(([k, v]) => { if (inp[k] == null) set(k, v, typeof v === 'string' ? 'From your rent roll' : S.starter.source); }); picked = {}; drawInputs(); drawRanges(); go(0); };
  cl.onclick = () => { inp = {}; src = {}; picked = {}; stash = {}; drawInputs(); drawRanges(); go(0); };
  links.append(st, cl);
  if (defaults()) { const b = el('button', 'Use my defaults', 'link'); b.type = 'button'; b.onclick = () => { const d = defaults(); Object.entries(d).forEach(([k, v]) => set(k, v, 'Your saved defaults')); picked = {}; usable(); drawInputs(); drawRanges(); go(0); }; links.append(b); }
  head.append(links); const mini = el('div', null, 'of-mini'); mini.append(el('span', 'Your offer'), el('b', '', 'of-now')); p.append(mini, head); now();
  const sec = (title, note, nodes, open) => { const d = el('details'); d.dataset.t = title; d.open = first ? open : was.has(title); const s = el('summary', title); s.append(el('small', ' ' + note)); d.append(s, ...nodes); p.append(d); };
  const targets = S.form.targets.map(t => { const w = el('div', null, 'of-item'), l = el('label', t.label); w.append(l, field(t.kind, inp[t.key], v => { set(t.key, v); go(); }, t.label, src[t.key] === S.starter.source), el('span', t.how, 'hint')); return w; });
  const yy = el('div', null, 'of-item'); yy.append(el('label', 'Year for yield on cost'), field('num', inp.yoc_year, v => { set('yoc_year', v); go(); }, 'Year for yield on cost'), el('span', 'Blank: year 1', 'hint')); targets.push(yy);
  targets.push(choice('basis', 'Monthly counts cash in the month it moves, so the same deal usually shows a higher IRR and a higher offer. Compare it only with other monthly IRRs.'));
  sec('Return targets', 'one or more', targets, true);
  S.form.groups.forEach((g, n) => {
    const nodes = [];
    if (!n) {
      const mr = S.deal.market_rent_monthly, gp = S.deal.income.gpr, A = S.deal.annual;
      const typed = inp.gpr_mode === 'typed' ? field('money', inp.gpr, v => { set('gpr', v); go(); }, 'Gross potential rent, year 1') : null; if (typed) typed.style.gridColumn = '1/-1';
      nodes.push(choose('gpr_mode', 'Year 1 gross potential rent', [['t12', `${A}: ${usd(gp)}`], ...(mr ? [['rent_roll', `Rent roll market rent x 12: ${usd(mr * 12)}`]] : []), ['typed', 'Type my own']], typed));
      if (S.deal.leases.length && mr) nodes.push(choose('ltl_mode', 'Loss-to-lease', [['typed', 'A % you type, or the ' + A + '\'s share'], ['leases', `Lease by lease from the rent roll (${S.deal.lease_count} leases)`]]));
    }
    const I = (k, label) => { const it = g.items.find(x => x.key === k); return item(label ? {...it, label} : it); };
    if (g.title === 'Debt') nodes.push(...debtNodes(I)); else if (g.title === 'Renovations and capital') nodes.push(...capitalNodes(I));
    else g.items.forEach(it => { if (it.key === 'loss_to_lease' && inp.ltl_mode === 'leases') return; nodes.push(item(it)); });
    if (g.lines) { const d = el('details'); d.dataset.t = 'lines'; d.open = was.has('lines'); d.append(el('summary', 'Growth line by line')); g.lines.forEach(l => { const w = el('div', null, 'of-item'); w.append(el('label', l.label), field('pct', inp[l.key], v => { set(l.key, v); go(); }, l.label + ' growth')); d.append(w); }); nodes.push(d); }
    sec(g.title, g.note, nodes, n === 0 && window.innerWidth > 1000);
  });
  p.scrollTop = y;
}
$('of-in').addEventListener('submit', e => e.preventDefault());
$('of-price').oninput = () => { const v = read($('of-price').value, 'money'); if (!Number.isNaN(v)) { price = v || null; go(); } };
$('of-price').onchange = () => { if (price) $('of-price').value = shown(price, 'money'); };
$('of-ask').onclick = () => { price = S.deal.ask.value; $('of-price').value = shown(price, 'money'); go(0); };

// ---- run
// One request at a time: changes made while one runs are sent together when it's back, so a slow PC never builds a queue.
let busy = false, again = false, late = false, waits = [];
function working(on) {
  waits.forEach(clearTimeout); waits = []; late = false; if (!on) return;
  waits.push(setTimeout(() => { late = true; now(); }, 150));
  waits.push(setTimeout(() => { $('of-work').textContent = 'Still working on your last change. The dimmed numbers are from before it.'; $('of-work').classList.remove('hidden'); }, 2000));
}
function go(wait = 220) { clearTimeout(timer); seq++; $('of-out').classList.add('of-stale'); $('of-hero').classList.add('of-stale'); if (!waits.length) working(true); timer = setTimeout(run, wait); }
async function run() {
  if (busy) { again = true; return; }
  const n = seq, eb = $('of-err'); let d = null, err = null; busy = true;
  try {
    const r = await fetch('/api/offer/run', {method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify({deal: S.deal, inputs: inp, price}), signal: AbortSignal.timeout(90000)});
    if (r.ok) d = await r.json(); else err = [names(await why(r)), 'Fix an input'];
  } catch (e) { err = ['The app didn\'t answer, so the numbers below are from before your last change. Check that it\'s still open, then change any input to try again.', 'Not updated']; }
  busy = false; if (again) { again = false; run(); return; }
  if (n !== seq) return;  // a newer change is waiting on its timer
  working(false); $('of-work').classList.add('hidden');
  if (err) { eb.textContent = err[0]; eb.classList.remove('hidden'); now(err[1]); return; }
  last = d; eb.classList.add('hidden'); draw(d); $('of-out').classList.remove('of-stale'); $('of-hero').classList.remove('of-stale');
}
// "exit_cap is 5.5, outside..." reads better with the label on the screen
function names(m) { let out = m; [...S.form.targets, ...S.form.groups.flatMap(g => g.items)].forEach(i => { if (m.startsWith(i.key + ' ') || m.startsWith(i.key + ':')) out = i.label + m.slice(i.key.length); }); return out; }

function now(t) { const v = t || (late ? 'Updating...' : last && last.offer ? usd(last.rounded) : 'No offer yet'); $('of-bar-n').textContent = v; const m = document.querySelector('.of-now'); if (m) m.textContent = v; }
function draw(d) {
  const R = d.returns, ask = d.ask, bind = d.targets.find(t => t.key === d.binding), kinds = Object.fromEntries(S.form.targets.map(t => [t.key, t.kind]));
  const ph = Object.keys(inp).filter(k => src[k] === S.starter.source).length;
  // hero
  const h = $('of-hero'); h.replaceChildren(); const a = el('div'), b = el('div', null, 'side');
  if (d.offer) {
    a.append(el('span', 'The most you can pay and still hit every target', 'lab'), el('span', usd(d.rounded), 'big'));
    a.append(el('p', [S.deal.units ? `${usd(d.rounded / S.deal.units)} a unit` : '', bind ? `set by your ${by(bind.target, kinds[bind.key])} ${bind.label.toLowerCase().replace('irr', 'IRR')} target${d.basis === 'monthly' && bind.key.endsWith('_irr') ? ' on monthly cash flows' : ''}` : '', d.targets.find(t => t.key === d.binding).loan ? `with a ${mm(bind.loan)} loan${bind.limit ? ' (' + bind.limit + ')' : ''}` : 'with no loan'].filter(Boolean).join(', ') + '.'));
  } else {
    const no = d.targets.filter(t => t.why);
    a.append(el('span', 'The most you can pay', 'lab'), el('span', 'No offer yet', 'big'));
    a.append(el('p', d.targets.length ? no.map(t => `${t.label}: ${t.why.toLowerCase()}`).join('. ') + '.' : 'Type at least one return target, or press "Fill with a starter case" to see it work.'));
  }
  if (ph) a.append(el('p', `${ph} input${ph > 1 ? 's are still placeholders' : ' is still a placeholder'}, so this isn't an offer you can use yet.`));
  if (ask && d.offer) {
    const gap = d.offer / ask - 1; b.append(el('span', `Asking price ${usd(ask)}`, 'lab'), el('b', gap < 0 ? `${pct(-gap, 1)} above your offer` .replace(pct(-gap, 1), pct(ask / d.offer - 1, 1)) : `${pct(gap, 1)} of room above the ask`));
    if (d.ask_returns.lev_irr_used != null) b.append(el('p', `Pay the ask and the ${d.basis === 'monthly' ? 'monthly ' : ''}levered IRR is ${pct(d.ask_returns.lev_irr_used)} on these inputs.`));
    b.append(el('p', S.deal.ask.ref)); b.lastChild.style.fontSize = '13px';
  } else if (ask) b.append(el('span', 'Asking price', 'lab'), el('b', usd(ask)));
  else b.append(el('span', 'Asking price', 'lab'), el('b', 'Not in your files'), el('p', 'Add the offering memo, or type a price below to test it.'));
  h.append(a, b); now();
  // targets
  const t = $('of-targets'); t.replaceChildren(); row(t, ['Target', 'You need', 'Highest price', d.at ? `At ${usd(d.at)}` : 'Result', ''], '', true);
  d.targets.forEach(x => { const got = R ? R[NEED[x.key]] : null, ok = got != null && got >= x.target - 1e-7;
    row(t, [x.label + (d.basis === 'monthly' && x.key.endsWith('_irr') ? ', monthly' : '') + (x.key === d.binding ? ' (sets your offer)' : ''), by(x.target, kinds[x.key]), x.price ? usd(x.price) : x.why, by(got, kinds[x.key]), got == null ? '' : el('span', ok ? 'Met' : 'Missed', ok ? 'yes' : 'no')]); });
  if (!d.targets.length) row(t, ['No targets yet. Type one under Return targets.', '', '', '', '']);
  // checks
  const c = $('of-checks'); c.replaceChildren(); const list = [...(ph ? [{level: 'stop', text: `${ph} placeholder input${ph > 1 ? 's' : ''} (highlighted). Replace ${ph > 1 ? 'them' : 'it'} with your own.`}] : []), ...Object.entries(missing()).filter(([k]) => !has(k) && k !== 'index' && k !== 'loan').map(([k, v]) => ({level: 'stop', text: `${S.form.groups.flatMap(g => g.items).find(i => i.key === k).label}: ${v[0].toLowerCase() + v.slice(1)}.`})), ...d.checks];
  list.forEach(x => { const li = el('li'); li.append(el('b', x.level === 'stop' ? 'Fix' : 'Look at', x.level === 'stop' ? 'sev-error' : 'sev-warning'), x.text); c.append(li); });
  if (!list.length) c.append(el('li', 'Nothing stands out. Have a second person read it anyway.'));
  // returns
  $('of-ret-title').textContent = d.at ? `Returns at ${usd(d.at)}` : 'Returns'; const k = $('of-kpis'); k.replaceChildren();
  if (R) [['Levered IRR, yearly', pct(R.lev_irr)], ['Levered IRR, monthly', pct(R.lev_irr_monthly)], ['Equity multiple', by(R.em, 'x')], ['Unlevered IRR', pct(R.unlev_irr)], ['Cash-on-cash, year 1', pct(R.coc1)], ['Going-in cap rate', pct(R.cap)], ['Yield on cost, year ' + R.yoc_year, pct(R.yoc)],
    ['Loan', usd(R.loan)], ['Loan-to-value', pct(R.ltv, 1)], ['DSCR', by(R.dscr, 'x')], ['Debt yield', pct(R.debt_yield)], ['Equity at closing', usd(R.equity)], ...(R.equity_called > .5 ? [['New equity after closing', usd(R.equity_called)]] : []), ['Sale price, year ' + R.hold, usd(R.sale_price)],
    ...(R.waterfall ? [['LP IRR', pct(R.waterfall.lp_irr)], ['LP multiple', by(R.waterfall.lp_em, 'x')], ['GP IRR', pct(R.waterfall.gp_irr)], ['GP promote', usd(R.waterfall.promote)]] : [])]
    .forEach(([n, v]) => { const q = el('div', null, 'kpi'); q.append(el('span', n, 'muted'), el('b', v)); k.append(q); });
  else k.append(el('p', 'Returns show once there is an offer, or a price you typed.', 'muted'));
  forecast(d, R); versions(d, R); movers(d); believe(d); heat(d); holds(d); broker(d);
}

function forecast(d, R) {
  const vw = $('of-view'), M = R && R.months; vw.replaceChildren(); if (M) vw.append(seg('Show the forecast', [['year', 'By year'], ['month', 'By month']], M ? view : 'year', v => { view = v; draw(last); vw.querySelector('[aria-checked=true]').focus(); }));
  if (M && view === 'month') { months(d, R, M, vw); return; }
  $('of-fc-note').textContent = `Sale at the end of year ${d.hold}` + (d.hold < 10 ? '; later years are shown in gray' : '') + '. Year 11 is what the next buyer earns, and sets the sale price when you hold 10 years.' + (R ? '' : ' Taxes that follow the price are left out until there is a price.');
  const t = $('of-forecast'); t.replaceChildren(); const Y = [...Array(11).keys()], N = S.form.names;
  row(t, ['', ...Y.map(y => 'Year ' + (y + 1))], '', true);
  const line = (n, v, cls) => { const tr = row(t, [n, ...Y.map(y => v[y] == null ? '' : Math.round(v[y]).toLocaleString('en-US'))], cls); [...tr.children].slice(d.hold + 1).forEach(x => x.style.color = 'var(--ink-2)'); };
  const inc = Object.keys(S.deal.income), exp = Object.keys(S.deal.expenses), sum = ks => Y.map(y => ks.reduce((a, k) => a + (d.lines[k] ? d.lines[k][y] : 0), 0));
  const some = v => v.some(x => Math.abs(x) >= .5);
  Object.keys(d.lines).filter(k => !exp.includes(k)).forEach(k => { if (some(d.lines[k])) line(N[k] || k, d.lines[k]); });
  if (some(d.added_rent)) line('Renovation premiums', d.added_rent);
  const ti = sum(Object.keys(d.lines).filter(k => !exp.includes(k))).map((v, y) => v + d.added_rent[y]); line('Total income', ti, 'sum');
  exp.forEach(k => { if (some(d.lines[k])) line(N[k] || k, d.lines[k]); }); line('Total expenses', sum(exp), 'sum'); line('Net operating income', d.noi, 'sum');
  if (some(d.reserves)) line('Replacement reserves', d.reserves); if (some(d.capex)) line('Capital spending', d.capex);
  const F = d.funding; if (some(F.set_aside)) line('Paid from money set aside at closing', F.set_aside); if (some(F.equity)) line('Paid with new equity', F.equity);
  if (R) { const H = R.hold, cut = v => v.map((x, i) => i < H ? x : null); if (some(R.debt_service)) line('Debt service', cut(R.debt_service)); line('Cash paid out after debt', cut(R.cash_after_debt), 'sum');
    line('Net sale and refinance proceeds', Y.map(y => y < H ? R.levered[y + 1] - R.cash_after_debt[y] + F.equity[y] : null).map(v => v != null && Math.abs(v) < .5 ? 0 : v)); }
  bars($('of-noi'), d.noi.slice(0, 11).map((v, y) => ({l: String(y + 1), v, on: y < d.hold, tip: `Year ${y + 1} net operating income`})), 'Net operating income by year', width($('of-noi')) < 560 ? [0, 10] : [0, d.hold - 1, 10]);
}

function months(d, R, M, vw) {
  const H = R.hold, sh = M.short; viewYear = Math.min(viewYear, H);
  $('of-fc-note').textContent = `Every 12 months add up to the year. ${sh.months ? `Cash flow falls short in ${sh.months} month${sh.months > 1 ? 's' : ''}, ${usd(sh.total)} in all.` : 'Cash flow covers every month.'} The sale is in month ${H * 12}.`;
  const l = el('label', 'Year in the table'), s = el('select'); s.id = 'of-vy'; l.htmlFor = 'of-vy'; for (let y = 1; y <= H; y++) { const o = el('option', `Year ${y} (months ${12 * y - 11} to ${12 * y})`); o.value = y; s.append(o); } s.value = viewYear; s.onchange = () => { viewYear = +s.value; draw(last); $('of-vy').focus(); }; l.append(s); vw.append(l);
  bars($('of-noi'), M.after.map((v, i) => ({l: (i + 1) % 12 ? '' : (H > 6 && window.innerWidth < 640 && ((i + 1) / 12) % 2 ? '' : 'Yr ' + (i + 1) / 12), v, on: true, c: v < -.005 ? '#b42318' : null, tip: `Month ${i + 1}: ${v < -.005 ? 'cash short after debt service and capital spending' : 'cash paid out after debt service'}`})), 'Cash paid out by month', []);
  $('of-noi').prepend(el('p', sh.months ? 'Cash paid out after debt service, by month. Red months fall short.' : 'Cash paid out after debt service, by month.', 'muted'));
  const t = $('of-forecast'), a = 12 * (viewYear - 1), I = [...Array(12).keys()].map(i => a + i); t.replaceChildren(); row(t, ['', ...I.map(i => 'Month ' + (i + 1)), 'Year ' + viewYear], '', true);
  const line = (n, v, cls, end) => { if (!cls && !end && !I.some(i => Math.abs(v[i]) >= .5)) return; const f = x => Math.round(x || 0).toLocaleString('en-US').replace(/^-0$/, '0'); row(t, [n, ...I.map(i => f(v[i])), end ? f(v[I[11]]) : f(I.reduce((q, i) => q + v[i], 0))], cls); };
  const other = I.map(i => M.levered[i + 1] - M.after[i] + M.capex_equity[i]), ev = []; I.forEach((i, n) => ev[i] = other[n]);
  line('Total income', M.income); line('Net operating income', M.noi, 'sum'); line('Replacement reserves', M.reserves); line('Capital spending from cash flow', M.capex_cash); line('Debt service', M.debt_service); line('Cash paid out after debt', M.after, 'sum');
  line('Capital spending with new equity', M.capex_equity); line('Capital spending from money set aside', M.capex_set); line('Net sale and refinance proceeds', ev); if (R.loan) line('Loan balance, end of month', M.balance, 'off', true); if (R.set_aside > .5) line('Set aside, not yet spent', M.set_aside, 'off', true);
}
function versions(d, R) {
  const v = d.funding_versions, F = d.funding, S3 = a => a.reduce((x, y) => x + y, 0), fb = $('of-fund-box'), pb = $('of-pay-box'); fb.classList.toggle('hidden', !v || !R); pb.classList.toggle('hidden', !d.payment_versions || !R);
  const head = t => row(t, ['', 'Your offer', `Levered IRR${d.basis === 'monthly' ? ', monthly' : ''}`, 'Multiple', 'Cash-on-cash, yr 1'].concat(t.id === 'of-pay' ? ['Loan', 'Loan at the sale'] : ['Months short', 'Equity at closing', 'New equity later']), '', true);
  if (v && R) {
    const parts = [['Set aside at closing', S3(F.set_aside), '#006778'], ['New equity as it\'s spent', S3(F.equity), '#d7a22a'], ['Property cash flow', S3(F.cash), '#101820']].filter(p => p[1] > .5), all = S3(parts.map(p => p[1])), b = $('of-fund-split'); b.replaceChildren();
    $('of-fund-note').textContent = `${usd(all)} over the hold.` + (F.at_closing ? ` Plus ${usd(F.at_closing)} paid at closing.` : '') + ` Returns below are at ${usd(d.at)}.`; const bar = el('div', null, 'of-split'), key = el('div', null, 'of-key');
    parts.forEach(([n, x, c]) => { const q = el('span'); q.style.cssText = `flex:${x / all} 1 0;background:${c}`; tipOn(q, usd(x), n); bar.append(q); const k = el('span', `${n}: ${usd(x)}`); k.style.setProperty('--c', c); key.append(k); }); b.append(bar, key);
    const t = $('of-fund'); t.replaceChildren(); head(t); v.forEach(x => row(t, [x.label + (x.yours ? ' (yours)' : ''), usd(x.offer), pct(x.lev_irr_used), by(x.em, 'x'), pct(x.coc1), x.short.months ? `${x.short.months} (${usd(x.short.total)})` : 'None', usd(x.equity), usd(x.equity_called)], x.yours ? 'me' : ''));
  }
  if (d.payment_versions && R) { const t = $('of-pay'); t.replaceChildren(); head(t); d.payment_versions.forEach(x => row(t, [x.label + (x.yours ? ' (yours)' : ''), usd(x.offer), pct(x.lev_irr_used), by(x.em, 'x'), pct(x.coc1), usd(x.loan), usd(x.balance)], x.yours ? 'me' : '')); }
}

// ---- charts (plain SVG)
const NS = 'http://www.w3.org/2000/svg', sv = (n, a, t) => { const e = document.createElementNS(NS, n); Object.entries(a || {}).forEach(([k, v]) => e.setAttribute(k, v)); if (t != null) e.textContent = t; return e; };
const tip = $('of-tip');
function tipOn(node, big, small) {
  node.setAttribute('tabindex', '0'); node.setAttribute('role', 'img'); node.setAttribute('aria-label', `${small}: ${big}`);
  const show = (x, y) => { tip.replaceChildren(el('b', big), small); tip.classList.remove('hidden'); const r = tip.getBoundingClientRect(); tip.style.left = Math.min(window.innerWidth - r.width - 8, Math.max(8, x + 12)) + 'px'; tip.style.top = Math.max(8, y - r.height - 12) + 'px'; };
  node.addEventListener('pointermove', e => show(e.clientX, e.clientY)); node.addEventListener('focus', () => { const r = node.getBoundingClientRect(); show(r.left, r.top); });
  ['pointerleave', 'blur'].forEach(n => node.addEventListener(n, () => tip.classList.add('hidden')));
}
const width = p => Math.max(280, Math.min(1000, p.clientWidth || 600));
function bars(p, data, title, labels) {
  p.replaceChildren(); const vals = data.filter(x => x.v != null); if (!vals.length) { p.append(el('p', 'Shows once there is an offer.', 'muted')); return; }
  const W = width(p), H = 176, top = 24, bot = 24, max = Math.max(0, ...vals.map(x => x.v)), min = Math.min(0, ...vals.map(x => x.v)), y = v => top + (max - v) / ((max - min) || 1) * (H - top - bot), slot = W / data.length, w = Math.max(1.5, Math.min(24, slot > 12 ? slot - 6 : slot * .7));
  const s = sv('svg', {viewBox: `0 0 ${W} ${H}`, role: 'group', 'aria-label': title}); s.append(sv('line', {x1: 0, x2: W, y1: y(0), y2: y(0), stroke: '#ddd8cc'}));
  data.forEach((x, i) => { const cx = slot * (i + .5);
    if (x.v != null) { const t = Math.min(y(x.v), y(0)), h = Math.max(1, Math.abs(y(x.v) - y(0))), r = Math.min(4, h, w / 2), b = t + h; s.append(sv('path', {d: x.v >= 0 ? `M${cx - w / 2},${b}V${t + r}q0,-${r} ${r},-${r}h${w - 2 * r}q${r},0 ${r},${r}V${b}Z` : `M${cx - w / 2},${t}V${b - r}q0,${r} ${r},${r}h${w - 2 * r}q${r},0 ${r},-${r}V${t}Z`, fill: x.c || (x.on ? '#006778' : '#b9b3a5')}));
      if (labels.includes(i)) s.append(sv('text', {x: cx, y: t - 7, 'text-anchor': 'middle', class: 'v'}, mm(x.v))); }
    if (x.l) s.append(sv('text', {x: cx, y: H - 6, 'text-anchor': data.length > 24 ? 'end' : 'middle'}, x.l)); const hit = sv('rect', {x: slot * i, y: 0, width: slot, height: H, class: 'hit'}); tipOn(hit, x.v == null ? 'No offer' : usd(x.v), x.tip); if (data.length > 24) hit.setAttribute('tabindex', '-1'); s.append(hit); });
  p.append(s);
}
function movers(d) {
  const p = $('of-movers'); p.replaceChildren(); if (!d.movers || !d.movers.length) { p.append(el('p', 'Shows once there is an offer.', 'muted')); return; }
  const key = el('div', null, 'of-key'); [['Input goes up a step', '#006778'], ['Input goes down a step', '#d7a22a']].forEach(([n, c]) => { const k = el('span', n); k.style.setProperty('--c', c); key.append(k); }); p.append(key);
  const W = width(p), rh = 62, H = d.movers.length * rh, max = Math.max(...d.movers.flatMap(m => [Math.abs(m.up), Math.abs(m.down)])) || 1, mid = W / 2, sc = (W / 2 - 62) / max, s = sv('svg', {viewBox: `0 0 ${W} ${H}`, role: 'group', 'aria-label': 'What moves your offer'});
  d.movers.forEach((m, i) => { const y = i * rh; s.append(sv('text', {x: 0, y: y + 15, class: 'v'}, `${m.label} (${pct(m.value)})`), sv('text', {x: W, y: y + 15, 'text-anchor': 'end'}, `+/- ${pct(m.step)}`));
    [[m.up, '#006778', 'up'], [m.down, '#d7a22a', 'down']].forEach(([v, c, dir]) => { const w = Math.max(1, Math.abs(v) * sc), r = Math.min(4, w), up = v >= 0; const pd = up ? `M${mid + 1},${y + 24}h${w - r}q${r},0 ${r},${r}v${18 - 2 * r}q0,${r} -${r},${r}h-${w - r}Z` : `M${mid - 1},${y + 24}h-${w - r}q-${r},0 -${r},${r}v${18 - 2 * r}q0,${r} ${r},${r}h${w - r}Z`;
      if ((m.up >= 0) === (m.down >= 0) && dir === 'down') return; const g = sv('path', {d: pd, fill: c}); s.append(g, sv('text', {x: up ? mid + w + 7 : mid - w - 7, y: y + 37, 'text-anchor': up ? 'start' : 'end', class: 'v'}, (up ? '+' : '') + mm(v)));
      const hit = sv('rect', {x: up ? mid : 0, y: y + 18, width: W / 2, height: 30, class: 'hit'}); tipOn(hit, (up ? '+' : '') + usd(v), `${m.label} ${dir} to ${pct(m.value + (dir === 'up' ? 1 : -1) * m.step)}`); s.append(hit); }); });
  s.append(sv('line', {x1: mid, x2: mid, y1: 20, y2: H, stroke: '#8f8a7d'})); p.append(s);
}
function believe(d) {
  const b = d.believe; $('of-believe-box').classList.toggle('hidden', !b && !!d.offer); const t = $('of-believe'); t.replaceChildren(); t.parentNode.classList.toggle('hidden', !b);
  $('of-believe-title').textContent = b ? `What you'd have to believe to pay ${mm(b.price)}` : 'What you\'d have to believe'; $('of-believe-note').textContent = b ? 'One input changed at a time, until that price hits every target.' : 'Shows when the ask, or a price you type, is above your offer.'; if (!b) return;
  row(t, ['Input', 'Yours', 'Would need to be'], '', true); b.rows.forEach(x => row(t, [x.label, pct(x.now), x.needs == null ? 'Can\'t get there alone' : pct(x.needs)]));
}
function heat(d) {
  const t = $('of-grid'); t.replaceChildren(); const g = d.grid; if (!g) { row(t, ['Needs an offer and an exit cap.']); return; }
  const all = g.rows.flatMap(r => r.offers).filter(v => v != null), lo = Math.min(...all), hi = Math.max(...all); row(t, ['', ...g.caps.map(c => pct(c))], '', true);
  g.rows.forEach((r, i) => { const tr = row(t, [pct(r.growth), ...r.offers.map(v => v == null ? '-' : (v / 1e6).toFixed(1))]); tr.firstChild.style.color = 'var(--ink-2)';
    r.offers.forEach((v, j) => { const td = tr.children[j + 1], q = v == null ? 0 : (v - lo) / ((hi - lo) || 1); td.style.background = `rgb(${[226, 240, 241].map((a, n) => Math.round(a + ([0, 103, 120][n] - a) * q)).join()})`; td.style.color = q > .75 ? '#fff' : '#101820'; if (i === 2 && j === 2) td.className = 'num me'; tipOn(td, usd(v), `Growth ${pct(r.growth)}, exit cap ${pct(g.caps[j])}`); td.removeAttribute('role'); }); });
}
function holds(d) {
  const best = d.holds ? d.holds.reduce((a, h, i) => h.offer != null && (a < 0 || h.offer > d.holds[a].offer) ? i : a, -1) : -1;
  bars($('of-holds'), (d.holds || []).map(h => ({l: String(h.hold), v: h.offer, on: h.hold === d.hold, tip: `Sell at the end of year ${h.hold}` + (h.lev_irr != null ? `. Levered IRR at ${usd(d.at)}: ${pct(h.lev_irr)}` : '')})), 'Offer by hold period', [d.hold - 1, best]);
  if (best >= 0) $('of-holds').append(el('p', `Your hold is in teal. The highest offer is a ${best + 1}-year hold, ${usd(d.holds[best].offer)}.`, 'muted'));
}
function broker(d) {
  const b = S.deal.broker, x = $('of-broker-box'); x.classList.toggle('hidden', !b); if (!b) return; const t = $('of-broker'); t.replaceChildren(); const exp = Object.keys(S.deal.expenses), inc = Object.keys(d.lines).filter(k => !exp.includes(k)), tot = (o, ks) => ks.reduce((a, k) => a + (o[k] || 0), 0);
  const y1 = Object.fromEntries(Object.entries(d.lines).map(([k, v]) => [k, v[0]])), base = {...S.deal.income, ...S.deal.expenses}, A = S.deal.annual;
  row(t, ['', ...b.map(c => 'Broker: ' + c.column), 'Your files: ' + A, 'Your year 1'], '', true);
  [['Total income', 'income', o => tot(o, inc)], ['Total expenses', 'expense', o => tot(o, exp)], ['Taxes', 'taxes', o => o.taxes], ['Insurance', 'insurance', o => o.insurance]].forEach(([n, k, fn]) => row(t, [n, ...b.map(c => usd(c[k])), usd(fn(base)), usd(fn(y1) + (k === 'income' ? d.added_rent[0] : 0))]));
  row(t, ['Net operating income', ...b.map(c => usd(c.noi)), usd(tot(base, inc) - tot(base, exp)), usd(d.noi[0])], 'sum');
}
function drawStatic() {
  const m = S.market; $('of-market-box').classList.toggle('hidden', !m); if (!m) return; const t = $('of-market'); t.replaceChildren(); row(t, ['Figure', 'Value', 'Area', 'Date', 'Source'], '', true); m.facts.forEach(x => { const tr = row(t, [x.label, x.text, x.where, x.when, x.source]); [...tr.children].slice(2).forEach(c => c.className = ''); });
  $('of-market-missing').textContent = m.missing.length ? 'Not found: ' + m.missing.map(x => x.what + ' (' + x.why + ')').join('; ') : '';
}

// ---- range test
function drawRanges() {
  const p = $('of-ranges'); p.replaceChildren(el('b', ''), el('b', 'Low'), el('b', 'High'));
  S.form.drivers.forEach(x => { ranges[x.key] = ranges[x.key] || [null, null]; const sp = S.starter.ranges[x.key], base = inp[x.key];
    if (src[x.key] === S.starter.source && sp && typeof base === 'number' && ranges[x.key][0] == null) ranges[x.key] = [+(base - sp).toFixed(6), +(base + sp).toFixed(6)];
    p.append(el('span', x.label), ...[0, 1].map(i => field('pct', ranges[x.key][i], v => { ranges[x.key][i] = v; }, `${x.label}, ${i ? 'high' : 'low'}`))); });
}
$('of-range-go').onclick = async () => {
  const o = $('of-range-out'); o.textContent = 'Running...'; const rng = Object.fromEntries(Object.entries(ranges).filter(([, r]) => r[0] != null && r[1] != null));
  const r = await fetch('/api/offer/ranges', {method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify({deal: S.deal, inputs: inp, ranges: rng, price: price || (last && last.rounded)})});
  if (!r.ok) { o.textContent = names(await why(r)); return; } const d = await r.json(); o.replaceChildren(); const k = el('div', null, 'kpis');
  [[`${usd(d.price)} still hits every target in`, Math.round(d.chance * 100) + '% of versions'], ['Works in half of versions', usd(d.price_for['50'])], ['Works in 3 of 4', usd(d.price_for['75'])], ['Works in 9 of 10', usd(d.price_for['90'])], ...(d.irr.p50 != null ? [[`Levered IRR at ${mm(d.price)}, middle 80%`, `${pct(d.irr.p10, 1)} to ${pct(d.irr.p90, 1)}`]] : [])].forEach(([n, v]) => { const q = el('div', null, 'kpi'); q.append(el('span', n, 'muted'), el('b', v)); k.append(q); }); o.append(k); curve(o, d);
  o.append(el('p', 'Run it again after you change an input: this result belongs to the inputs at the time.', 'muted'));
};
function curve(p, d) {
  const W = width(p), H = 230, L = 42, B = 28, T = 26, x0 = d.curve[0][0], x1 = d.curve[40][0], x = v => L + (v - x0) / ((x1 - x0) || 1) * (W - L - 14), y = v => T + (1 - v) * (H - T - B), s = sv('svg', {viewBox: `0 0 ${W} ${H}`, role: 'group', 'aria-label': 'Share of versions where each price still works'}); s.style.marginTop = '14px';
  const h3 = el('h3', 'How often each price still works'); h3.style.marginTop = '20px'; p.append(h3); [0, .5, 1].forEach(v => s.append(sv('line', {x1: L, x2: W - 14, y1: y(v), y2: y(v), stroke: '#ddd8cc'}), sv('text', {x: L - 7, y: y(v) + 4, 'text-anchor': 'end'}, v * 100 + '%')));
  const pts = d.curve.map(([a, b]) => `${x(a)},${y(b)}`); s.append(sv('path', {d: `M${x(x0)},${y(0)}L${pts.join('L')}L${x(x1)},${y(0)}Z`, fill: '#006778', 'fill-opacity': '.1'}), sv('polyline', {points: pts.join(' '), fill: 'none', stroke: '#006778', 'stroke-width': 2, 'stroke-linejoin': 'round'}));
  [0, .25, .5, .75, 1].forEach((q, i) => { if (W < 500 && i % 2) return; s.append(sv('text', {x: x(x0 + (x1 - x0) * q), y: H - 6, 'text-anchor': q === 1 ? 'end' : 'middle'}, mm(x0 + (x1 - x0) * q))); });
  if (d.price >= x0 && d.price <= x1) s.append(sv('line', {x1: x(d.price), x2: x(d.price), y1: T, y2: y(0), stroke: '#4a5361', 'stroke-width': 1.5, 'stroke-dasharray': '6 4'}), sv('circle', {cx: x(d.price), cy: y(d.chance), r: 5, fill: '#006778', stroke: '#fff', 'stroke-width': 2}), sv('text', {x: x(d.price), y: 14, 'text-anchor': 'middle', class: 'v'}, `${mm(d.price)}: ${Math.round(d.chance * 100)}%`));
  d.curve.forEach(([a, b]) => { const w = (W - L) / 41, h = sv('rect', {x: x(a) - w / 2, y: T, width: w, height: H - T - B, class: 'hit'}); tipOn(h, Math.round(b * 100) + '% of versions', `still work at ${usd(a)}`); h.setAttribute('tabindex', '-1'); s.append(h); }); p.append(s);
}

// ---- cases
$('of-keep').onclick = () => { if (!last) return; cases.push({name: $('of-case').value.trim() || `Case ${cases.length + 1}`, inp: structuredClone(inp), src: {...src}, price, d: last}); $('of-case').value = ''; drawCases(); };
function drawCases() {
  $('of-cases-box').classList.toggle('hidden', !cases.length); const t = $('of-cases'); t.replaceChildren(); if (!cases.length) return; const n = (c, k) => c.d.returns ? c.d.returns[k] : null, g = c => c.inp;
  row(t, ['', ...cases.map(c => c.name)], '', true); const add = (l, fn) => row(t, [l, ...cases.map(fn)]);
  add('Offer', c => usd(c.d.rounded)).className = 'sum'; add('Price run', c => usd(c.d.at)); add('Levered IRR', c => pct(n(c, 'lev_irr_used')) + (c.d.basis === 'monthly' ? ' monthly' : '')); add('Equity multiple', c => by(n(c, 'em'), 'x')); add('Loan', c => usd(n(c, 'loan')));
  add('Rent and income growth', c => pct(g(c).income_growth)); add('Expense growth', c => pct(g(c).expense_growth)); add('Exit cap', c => pct(g(c).exit_cap)); add('Interest rate', c => pct(g(c).rate)); add('Hold (years)', c => String(c.d.hold));
  row(t, ['', ...cases.map((c, i) => { const w = el('span'), a = el('button', 'Load', 'link'), b = el('button', 'Remove', 'link'); a.type = b.type = 'button'; a.style.marginRight = '12px'; a.onclick = () => { inp = structuredClone(c.inp); src = {...c.src}; picked = {}; stash = {}; price = c.price; $('of-price').value = shown(price, 'money'); drawInputs(); go(0); window.scrollTo({top: 0, behavior: 'smooth'}); }; b.onclick = () => { cases.splice(i, 1); drawCases(); }; w.append(a, b); return w; })]);
}

// ---- downloads
const pack = kind => d => { d.append('kind', kind); d.append('inputs', JSON.stringify(inp)); d.append('sources', JSON.stringify(src)); if (price) d.append('price', price); };
box.querySelectorAll('[data-kind]').forEach(b => b.onclick = async () => {
  const st = $('of-dl'); let r; try { r = await post('/api/offer/export', pack(b.dataset.kind), st); } catch (e) { return; }
{offer_save_js}  const a = document.createElement('a'), cd = /filename="([^"]+)"/.exec(r.headers.get('Content-Disposition') || ''); a.href = URL.createObjectURL(await r.blob()); a.download = cd ? cd[1] : 'offer.xlsx'; a.click(); URL.revokeObjectURL(a.href); st.textContent = 'Downloaded ' + a.download + '.';
});
$('of-save-def').onclick = () => { const d = Object.fromEntries(Object.entries(inp).filter(([k]) => src[k] !== S.starter.source && !NEVER.includes(k))), n = Object.keys(d).length; if (!n) { $('of-dl').textContent = 'Nothing of yours to save yet: placeholders are never saved.'; return; } localStorage.setItem(DEF, JSON.stringify(d)); $('of-dl').textContent = `Saved ${n} input${n > 1 ? 's' : ''} in this browser. They fill in on your next deal. Placeholders and this deal's own dollar figures aren't kept.`; drawInputs(); };
$('of-inputs').onclick = async () => { const r = await fetch('/api/offer/inputs', {method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify({deal: S.deal, inputs: inp, price})}); if (!r.ok) { $('of-dl').textContent = names(await why(r)); return; } const a = document.createElement('a'); a.href = URL.createObjectURL(await r.blob()); a.download = 'my offer inputs.csv'; a.click(); URL.revokeObjectURL(a.href); };
let rw = 0; window.addEventListener('resize', () => { clearTimeout(rw); rw = setTimeout(() => { if (last && !box.classList.contains('hidden')) draw(last); }, 200); });
})();
"""
