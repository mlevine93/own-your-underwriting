"""The shared look for the app screens (self-host web app, hosted app, desktop app).

Same tokens as site/styles.css: teal, gold and black on a warm off-white, one even border on every box,
chunky gold buttons with a black outline. Flat: no shadows of any kind. The rules live in DESIGN.md at the repo root; change them there
first, then here and in site/styles.css. No outside fonts or files, so the app works offline.
Kept free of any web framework so oyu/browser.py and the in-browser build can import the package.
"""

APP_CSS = """<style>
:root{--ink:#101820;--ink-2:#4a5361;--line:#ddd8cc;--field:#8f8a7d;--canvas:#f7f5ef;--surface:#fff;
--teal:#006778;--teal-dark:#004f5c;--teal-tint:#e2f0f1;--gold:#d7a22a;--gold-dark:#c4901c;--gold-tint:#fbf3dc;
--ok:#157f3d;--warn:#8a5a00;--bad:#b42318;--bad-bg:#fdecea;--radius:14px;
--font:"Inter","Segoe UI Variable Text","Segoe UI",system-ui,-apple-system,"Helvetica Neue",Arial,sans-serif}
*{box-sizing:border-box}
body{margin:0;background:var(--canvas);color:var(--ink);font:16px/1.55 var(--font);-webkit-font-smoothing:antialiased}
main.app{max-width:1040px;margin:0 auto;padding:22px 22px 40px}
a{color:var(--teal);text-underline-offset:3px} a:hover{color:var(--teal-dark);text-decoration-thickness:2px}
:focus-visible{outline:3px solid var(--teal);outline-offset:3px;border-radius:4px}
::selection{background:var(--gold);color:var(--ink)}
h1,h2,h3{margin:0;line-height:1.15;letter-spacing:-.02em}
h1{font-size:clamp(28px,4.4vw,38px);font-weight:850;letter-spacing:-.025em;margin:0 0 8px}
h2{font-size:24px;font-weight:800;letter-spacing:-.025em;margin:38px 0 6px}
p{margin:0 0 12px} p.lead{color:var(--ink-2);font-size:17px;margin:0 0 22px;max-width:760px}
.brand{display:flex;align-items:center;gap:10px;font-weight:800;font-size:17px;letter-spacing:-.01em;margin:0 0 22px;color:var(--ink);text-decoration:none}
h1.brand{font-size:clamp(24px,3.6vw,30px);font-weight:850;letter-spacing:-.02em;margin:6px 0 8px}
.mark-icon{width:26px;height:26px;border-radius:7px;background:var(--teal);border:1px solid var(--ink);position:relative;flex:none}
.mark-icon::after{content:"";position:absolute;inset:7px 6px;border-top:2px solid #fff;border-bottom:2px solid #fff;
background:linear-gradient(var(--gold),var(--gold)) center/100% 2px no-repeat}
form.card,.card,form#f{background:var(--surface);border:1px solid var(--ink);border-radius:var(--radius);padding:22px;display:grid;gap:14px;margin:0 0 18px}
label{font-weight:650;display:grid;gap:6px}
input,select{font:inherit;font-size:15px;color:var(--ink);background:var(--surface);border:1px solid var(--field);border-radius:10px;padding:8px 10px;max-width:100%}
input[type=file],input[type=date],input[type=text],input[type=email],input:not([type]){width:100%;min-width:0}
input[type=file]{padding:8px;border-style:dashed;background:var(--canvas);cursor:pointer}
input[type=file]::file-selector-button{font:inherit;font-weight:700;font-size:14px;margin-right:10px;padding:6px 12px;border:2px solid var(--ink);border-radius:9px;background:var(--surface);color:var(--ink);cursor:pointer}
label,form#f>*{min-width:0}
input:focus,select:focus{border-color:var(--teal);outline:2px solid var(--teal);outline-offset:0}
input[type=checkbox]{width:18px;height:18px;accent-color:var(--teal)}
button{font:inherit;font-weight:800;font-size:15px;background:var(--gold);color:var(--ink);border:2px solid var(--ink);border-radius:12px;padding:10px 18px;min-height:44px;cursor:pointer;transition:background .15s,transform .06s}
button:hover{background:var(--gold-dark)} button:active{transform:translateY(1px)}
button.secondary{background:var(--surface)} button.secondary:hover{background:var(--teal-tint)}
button.link{background:none;border:0;color:var(--teal);padding:0;min-height:0;text-decoration:underline;font-weight:600}
small,.muted{color:var(--ink-2);font-weight:400;font-size:14px}
.actions{display:flex;gap:10px;flex-wrap:wrap;margin:16px 0} #status{margin:10px 0;color:var(--ink-2);font-weight:650} .hidden{display:none!important}
.check{font-weight:500;display:flex;gap:8px;align-items:center;min-height:44px}
.stack{display:grid;gap:12px}
.table-scroll{overflow-x:auto;background:var(--surface);border:1px solid var(--line);border-radius:12px}
table{border-collapse:collapse;width:100%;font-size:14px;background:var(--surface)}
th,td{text-align:left;padding:9px 12px;border-bottom:1px solid var(--line);vertical-align:top}
th{background:var(--ink);color:#fff;font-weight:650;font-size:13px;white-space:nowrap}
tr:last-child td{border-bottom:0}
td.num{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}
tr.review td{background:var(--gold-tint)}
td select{font-size:14px;padding:6px 8px;max-width:260px}
.res-ok{color:var(--ok);font-weight:700} .res-close{color:var(--warn);font-weight:700} .res-check{color:var(--bad);font-weight:700}
.sev-error{color:var(--bad);font-weight:700} .sev-warning{color:var(--warn);font-weight:700}
.error-banner{border:2px solid var(--bad);color:var(--bad);background:var(--bad-bg);border-radius:10px;padding:10px 14px;font-weight:650;margin:12px 0}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:10px}
.kpi{background:var(--surface);border:1px solid var(--line);border-radius:12px;padding:10px 12px}
.kpi span{display:block;font-size:13px} .kpi b{display:block;font-size:19px;letter-spacing:-.01em;font-variant-numeric:tabular-nums}
.topbar{display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap;margin:0 0 18px;font-size:14px;color:var(--ink-2)}
.grid2{display:grid;grid-template-columns:repeat(auto-fit,minmax(300px,1fr));gap:18px}
.note{background:var(--gold-tint);border-radius:10px;padding:12px 14px}
#summary-title{scroll-margin-top:16px} h3.group{font-size:17px;font-weight:800;margin:6px 0 -4px} h3.group small{margin-left:6px}
details.more{border-top:1px solid var(--line);padding-top:10px} details.more>summary{cursor:pointer;font-weight:700;color:var(--teal);min-height:32px}
details.more[open]>summary{margin-bottom:12px} details.more .stack{gap:14px}
.next{background:var(--teal-tint);border:1px solid var(--teal);border-radius:12px;padding:14px 18px;margin:8px 0 0}
.next ol{margin:6px 0 0;padding-left:20px} .next li{margin:4px 0} td .flag-why{display:block;color:var(--warn);font-size:13px;margin-top:4px}
footer{margin-top:32px;padding-top:16px;border-top:1px solid var(--line);color:var(--ink-2);font-size:14px}
@media (max-width:640px){main.app{padding:16px 16px 32px} form.card,.card,form#f{padding:16px} .actions button{width:100%} td select{max-width:100%}}
</style>"""
