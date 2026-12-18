/*!
 * SNU – ServiceNow Analyst Utility v1.6.0
 * Tabs: 📊 My Tickets · ⏱️ SLA · ⚡ Bulk · 🔍 Triage (workload-balanced assignee recommendations,
 *       app/ticket exclusions, 🏖️ away list with quick presets, incidents handed over in Work in Progress)
 * On ServiceNow → panel. On a SharePoint list page → bridge (reads list, hands it to the panel).
 * Triage never writes work notes.
 * Contains NO instance URLs, group names, app names, people or data – those are stored in your browser via ⚙️.
 */
(() => {
  'use strict';
  const VERSION = '1.6.0';
  const esc = (s) => String(s ?? '').replace(/[&<>"']/g, c =>
    ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  /* SharePoint columns (InternalName) → SNU keys. Edit here if the list changes. */
  const SP_FIELDS = {
    text: {
      name: 'Title',
      clarity: 'Application_x0020_ID',
      supportGroup: 'Support_x0020_Group',
      queue: 'Queue_x0020_Group',
      coverage: 'Support_x0020_Coverage',
      status: 'Support_x0020_Status',
      tower: 'Tower',
      critical: 'BusinessCritical',
      gxp: 'GxP_x0020__x0026__x0020_ERES',
      risk: 'Risk_x0020_Tier'
    },
    people: {
      manager: 'Application_x0020_Manager_x0020_',
      deputy: 'Application_x0020_Manager_x0027_',
      lead: 'App_x0020_Leads',
      team: 'SupportSPOC',
      l2vendor: 'Vendor_x0020_lead'
    }
  };

  /* ═════════════ 🌉 BRIDGE MODE (runs on the SharePoint list page) ═════════════ */
  function runBridge() {
    if (window.__SNU_BRIDGE) return;
    window.__SNU_BRIDGE = true;
    const m = location.pathname.match(/^(.*?)\/Lists\/([^/]+)/i);
    const SITE = location.origin + m[1];
    const LIST_PATH = decodeURIComponent(m[1] + '/Lists/' + m[2]);
    const P = `@p='${encodeURIComponent(LIST_PATH.replace(/'/g, "''"))}'`;
    const ppl = Object.values(SP_FIELDS.people);
    const select = ['ID', ...Object.values(SP_FIELDS.text), ...ppl.flatMap(f => [f + '/Title', f + '/EMail'])].join(',');

    const ui = document.createElement('div');
    ui.style.cssText = 'position:fixed;right:20px;bottom:20px;z-index:2147483647;width:360px;padding:14px 16px;' +
      'background:#0f1220;color:#e6e8f2;border-radius:14px;box-shadow:0 18px 50px rgba(0,0,0,.45);' +
      'font:13px/1.45 "Segoe UI",system-ui,sans-serif;border-top:4px solid #6d5dfc';
    document.body.appendChild(ui);
    const say = (html) => { ui.innerHTML = '<b style="font-size:14px">🛠️ SNU Bridge</b><div style="margin-top:6px">' + html + '</div>'; };

    (async () => {
      try {
        say('📡 Reading the list…');
        let url = `${SITE}/_api/web/GetList(@p)/items?${P}&$top=5000&$select=${select}&$expand=${ppl.join(',')}`;
        const raw = [];
        while (url) {
          const r = await fetch(url, { credentials: 'include', headers: { Accept: 'application/json;odata=nometadata' } });
          if (!r.ok) throw new Error('HTTP ' + r.status);
          const j = await r.json();
          raw.push(...(j.value || []));
          url = j['odata.nextLink'] || null;
        }
        const people = (x) => (Array.isArray(x) ? x : x ? [x] : [])
          .filter(p => p && p.Title).map(p => ({ n: p.Title, e: p.EMail || '' }));
        const apps = raw.map(it => {
          const o = { id: it.ID };
          for (const [k, f] of Object.entries(SP_FIELDS.text)) {
            const val = it[f];
            o[k] = Array.isArray(val) ? val.join(', ') : (val == null ? '' : String(val));
          }
          for (const [k, f] of Object.entries(SP_FIELDS.people)) o[k] = people(it[f]);
          return o;
        });
        deliver({ type: 'snu-sp-data', v: 1, ts: Date.now(), apps });
      } catch (e) {
        say('❌ ' + esc(e.message) + '<br><small>Make sure the list opens normally, then click the bookmark again.</small>');
        window.__SNU_BRIDGE = false;
      }
    })();

    function deliver(payload) {
      say(`✅ Read <b>${payload.apps.length}</b> apps. Looking for your ServiceNow tab…`);
      const op = window.opener;
      let sent = false;
      const onMsg = (e) => {
        if (!e.data || e.data.type !== 'snu-bridge-ack') return;
        if (!/^https:\/\/[a-z0-9-]+\.service-now\.com$/i.test(e.origin)) return;
        if (op && e.source !== op) return;
        sent = true;
        removeEventListener('message', onMsg);
        e.source.postMessage(payload, e.origin);
        say(`🚀 Sent ${payload.apps.length} apps to ServiceNow. Closing this tab…`);
        window.__SNU_BRIDGE = false;
        setTimeout(() => { window.close(); say('🚀 Sent! You can close this tab.'); }, 1200);
      };
      addEventListener('message', onMsg);
      if (op) { try { op.postMessage({ type: 'snu-bridge-hello' }, '*'); } catch (e) {} }
      setTimeout(() => { if (!sent) { removeEventListener('message', onMsg); manual(payload); } }, op ? 4000 : 0);
    }

    function manual(payload) {
      const json = JSON.stringify(payload);
      say('⚠️ Couldn\'t reach the ServiceNow tab automatically.<br>Copy this, then in SNU → 🔍 Triage → 📋 paste it.' +
        '<textarea readonly style="width:100%;height:70px;margin-top:8px;background:#1b2140;color:#9aa0b8;border:0;border-radius:8px;font-size:11px">' +
        esc(json) + '</textarea>' +
        '<button id="snuCopy" style="margin-top:8px;width:100%;padding:9px;border:0;border-radius:9px;color:#fff;font-weight:700;cursor:pointer;' +
        'background:linear-gradient(135deg,#6d5dfc,#00c2ff)">📋 Copy</button>');
      ui.querySelector('#snuCopy').onclick = async () => {
        try { await navigator.clipboard.writeText(json); }
        catch (e) { const ta = ui.querySelector('textarea'); ta.select(); document.execCommand('copy'); }
        ui.querySelector('#snuCopy').textContent = '✅ Copied – paste into SNU';
      };
      window.__SNU_BRIDGE = false;
    }
  }

  const IS_SN = /\.service-now\.com$/i.test(location.hostname) || !!window.g_ck;
  if (!IS_SN) {
    if (/\/Lists\//i.test(location.pathname)) runBridge();
    else alert('🛠️ SNU runs on ServiceNow, or on a SharePoint list page (bridge mode).');
    return;
  }

  /* ═════════════ 🛠️ PANEL MODE (ServiceNow) ═════════════ */
  if (window.__SNU) { window.__SNU.toggle(); return; }
  const BASE = location.origin;

  /* ───────────── Session helpers ───────────── */
  const fromWin = (key) => {
    try { if (window[key]) return window[key]; } catch (e) {}
    try {
      const f = document.querySelector('#gsft_main');
      if (f && f.contentWindow && f.contentWindow[key]) return f.contentWindow[key];
    } catch (e) {}
    return null;
  };
  const CK = fromWin('g_ck') || '';
  let UID = (window.NOW && window.NOW.user && window.NOW.user.userID) ||
            (fromWin('g_user') || {}).userID || '';

  if (!CK) { alert('⚠️ SNU: Open a ServiceNow page and log in first.'); return; }

  async function api(path, opts = {}) {
    const res = await fetch(BASE + path, {
      credentials: 'same-origin',
      ...opts,
      headers: {
        Accept: 'application/json',
        'Content-Type': 'application/json',
        'X-UserToken': CK,
        ...(opts.headers || {})
      }
    });
    if (!res.ok) {
      let msg = 'HTTP ' + res.status;
      try { const j = await res.json(); if (j.error && j.error.message) msg += ' – ' + j.error.message; } catch (e) {}
      throw new Error(msg);
    }
    return res.status === 204 ? {} : res.json();
  }

  const enc = encodeURIComponent;
  const table = (t, query, fields, limit = 200) =>
    api(`/api/now/table/${t}?sysparm_query=${enc(query)}&sysparm_fields=${enc(fields)}` +
        `&sysparm_limit=${limit}&sysparm_display_value=all&sysparm_exclude_reference_link=true`)
      .then(j => j.result || []);

  const v = (f) => (f && typeof f === 'object') ? (f.value ?? '') : (f ?? '');
  const d = (f) => (f && typeof f === 'object') ? (f.display_value ?? f.value ?? '') : (f ?? '');
  const link = (tbl, id) => `${BASE}/${tbl || 'task'}.do?sys_id=${id}`;

  async function ensureUid() {
    if (UID) return UID;
    const r = await table('sys_user', 'sys_id=javascript:gs.getUserID()', 'sys_id', 1);
    UID = r[0] ? v(r[0].sys_id) : '';
    if (!UID) throw new Error('Could not detect your user – are you logged in?');
    return UID;
  }

  /* ───────────── Time helpers ───────────── */
  const toDate = (s) => s ? new Date(String(s).replace(' ', 'T') + 'Z') : null;
  const fmtDur = (ms) => {
    const m = Math.round(Math.abs(ms) / 60000);
    if (m < 60) return m + 'm';
    const h = Math.floor(m / 60);
    if (h < 24) return h + 'h ' + (m % 60) + 'm';
    const dd = Math.floor(h / 24);
    return dd + 'd ' + (h % 24) + 'h';
  };
  const ago = (s) => { const t = toDate(s); return t ? fmtDur(Date.now() - t) + ' ago' : ''; };
  const dueIn = (s) => {
    const t = toDate(s); if (!t) return '—';
    const ms = t - Date.now();
    return ms >= 0 ? 'due in ' + fmtDur(ms) : 'overdue ' + fmtDur(ms);
  };
  const pad2 = (n) => String(n).padStart(2, '0');
  const isoOf = (t) => `${t.getFullYear()}-${pad2(t.getMonth() + 1)}-${pad2(t.getDate())}`;
  const today = () => isoOf(new Date());
  const plusDays = (n) => { const t = new Date(); t.setHours(12, 0, 0, 0); t.setDate(t.getDate() + n); return isoOf(t); };
  const fmtDay = (iso) => new Date(iso + 'T12:00:00').toLocaleDateString([], { weekday: 'short', day: 'numeric', month: 'short' });

  /* ───────────── Styles ───────────── */
  const CSS = `
  :host{all:initial}
  *{box-sizing:border-box;font-family:Inter,"Segoe UI",system-ui,-apple-system,sans-serif}
  .panel{width:640px;max-height:86vh;display:flex;flex-direction:column;background:rgba(15,18,32,.94);
    backdrop-filter:blur(16px);color:#e6e8f2;border:1px solid rgba(255,255,255,.08);border-radius:18px;
    box-shadow:0 24px 70px rgba(0,0,0,.5);overflow:hidden;font-size:13px}
  .hdr{display:flex;align-items:center;justify-content:space-between;padding:12px 14px;
    background:linear-gradient(135deg,#6d5dfc 0%,#3a8dff 55%,#00c2ff 100%);cursor:move;user-select:none}
  .title{font-weight:800;font-size:15px;color:#fff;letter-spacing:.02em}
  .title span{font-weight:500;opacity:.8;font-size:11px;margin-left:6px}
  .hbtns button{background:rgba(255,255,255,.18);border:0;color:#fff;width:28px;height:28px;border-radius:9px;
    cursor:pointer;margin-left:6px;font-size:13px;transition:.15s}
  .hbtns button:hover{background:rgba(255,255,255,.34)}
  .tabs{display:flex;gap:6px;padding:10px 12px 0;border-bottom:1px solid rgba(255,255,255,.06)}
  .tabs button{flex:1;background:transparent;border:0;color:#9aa0b8;padding:10px 6px;border-radius:10px 10px 0 0;
    cursor:pointer;font-weight:700;font-size:12.5px;border-bottom:2px solid transparent;transition:.15s}
  .tabs button:hover{color:#fff}
  .tabs button.on{color:#fff;border-bottom-color:#6d5dfc;background:rgba(109,93,252,.14)}
  .badge{background:rgba(255,255,255,.12);border-radius:99px;padding:1px 7px;font-size:11px;margin-left:4px}
  .badge.red{background:#ff4d6d;color:#fff}
  .body{flex:1;min-height:0;overflow:auto;padding:12px 12px 14px}
  .body::-webkit-scrollbar{width:8px}.body::-webkit-scrollbar-thumb{background:rgba(255,255,255,.12);border-radius:8px}
  .tab{display:none}.tab.on{display:block}
  .collapsed .tabs,.collapsed .body,.collapsed .ftr{display:none}
  .stats{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:10px}
  .chip{flex:1;min-width:90px;background:rgba(255,255,255,.05);border:1px solid rgba(255,255,255,.07);
    border-radius:12px;padding:9px 12px}
  .chip b{display:block;font-size:20px;color:#fff;line-height:1.1}
  .chip small{color:#9aa0b8;font-size:11px}
  .chip.red b{color:#ff8fa3}.chip.amber b{color:#ffc078}.chip.yellow b{color:#ffe066}.chip.green b{color:#8ce99a}
  .chip.mute b{color:#7d84a3}
  .toolbar{display:flex;gap:8px;align-items:center;margin-bottom:10px}
  .toolbar #search{flex:1}
  .selall{display:flex;align-items:center;gap:6px;color:#9aa0b8;font-size:12px;white-space:nowrap;cursor:pointer}
  input,textarea,select{width:100%;background:rgba(255,255,255,.05);border:1px solid rgba(255,255,255,.12);
    color:#e6e8f2;border-radius:10px;padding:9px 11px;font-size:13px;outline:none;transition:.15s}
  input:focus,textarea:focus,select:focus{border-color:#6d5dfc;box-shadow:0 0 0 3px rgba(109,93,252,.25)}
  input[type=checkbox]{width:16px;height:16px;padding:0;accent-color:#6d5dfc;cursor:pointer;flex:none}
  input[type=date]{color-scheme:dark;flex:1;padding:6px 10px;cursor:pointer}
  select option,select optgroup{background:#151a2e}
  select optgroup{color:#9aa0b8}
  textarea{min-height:66px;resize:vertical}
  .btn{background:rgba(255,255,255,.08);border:1px solid rgba(255,255,255,.12);color:#fff;border-radius:10px;
    padding:9px 12px;cursor:pointer;font-weight:700;white-space:nowrap;transition:.15s;font-size:12.5px}
  .btn:hover{background:rgba(255,255,255,.15)}
  .btn.primary{background:linear-gradient(135deg,#6d5dfc,#00c2ff);border:0}
  .btn.primary:hover{filter:brightness(1.1)}
  .btn.wide{width:100%;margin-top:10px;padding:11px}
  .btn.sm{padding:6px 10px;font-size:12px}
  .btn:disabled{opacity:.5;cursor:not-allowed}
  .row{display:grid;grid-template-columns:auto 1fr auto;gap:10px;align-items:center;padding:10px 12px;
    border-radius:12px;background:rgba(255,255,255,.03);border:1px solid rgba(255,255,255,.05);margin-bottom:6px;transition:.15s}
  .row:hover{background:rgba(255,255,255,.065);border-color:rgba(109,93,252,.3)}
  .row.sla{grid-template-columns:1fr auto}
  .num{color:#8ab4ff;font-weight:800;text-decoration:none}
  .num:hover{text-decoration:underline}
  .desc{color:#c9cde0;margin-top:3px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
  .meta{display:flex;gap:6px;margin-top:6px;flex-wrap:wrap}
  .pill{font-size:11px;padding:2px 8px;border-radius:999px;background:rgba(255,255,255,.08);color:#c9cde0;margin-left:4px}
  .meta .pill,.acts .pill,.tline .pill,.skip .pill{margin-left:0}
  .p1{background:rgba(255,77,109,.2);color:#ff8fa3}.p2{background:rgba(255,159,67,.2);color:#ffc078}
  .p3{background:rgba(255,212,59,.15);color:#ffe066}.p4,.p5{background:rgba(81,207,102,.15);color:#8ce99a}
  .ago{color:#7d84a3;font-size:11px;text-align:right;white-space:nowrap}
  .right{text-align:right}
  .pct{font-weight:800;font-size:15px}
  .bar{height:6px;background:rgba(255,255,255,.08);border-radius:99px;overflow:hidden;margin-top:8px}
  .bar i{display:block;height:100%;border-radius:99px;transition:width .6s}
  .ok .bar i{background:#51cf66}.ok .pct{color:#8ce99a}
  .warn .bar i{background:#ffd43b}.warn .pct{color:#ffe066}
  .hot .bar i{background:#ff922b}.hot .pct{color:#ffc078}
  .breach .bar i{background:#ff4d6d}.breach .pct{color:#ff8fa3}
  .breach{border-color:rgba(255,77,109,.35)!important}
  .lbl{color:#9aa0b8;font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.05em;margin:12px 0 5px}
  .grid{display:grid;grid-template-columns:1fr 1fr;gap:0 10px}
  .hint{color:#7d84a3;font-size:11px;margin-top:5px}
  .divider{display:flex;align-items:center;gap:8px;color:#7d84a3;font-size:11px;margin:16px 0 0}
  .divider:before,.divider:after{content:"";flex:1;height:1px;background:rgba(255,255,255,.08)}
  .ac{position:relative}
  .sugg{position:absolute;left:0;right:0;top:100%;margin-top:4px;background:#1b2140;border:1px solid rgba(255,255,255,.14);
    border-radius:10px;z-index:5;max-height:190px;overflow:auto;display:none;box-shadow:0 10px 30px rgba(0,0,0,.4)}
  .sugg div{padding:8px 11px;cursor:pointer}
  .sugg div:hover{background:rgba(109,93,252,.28)}
  .sugg small{color:#9aa0b8;margin-left:6px}
  .log{margin-top:12px;font-family:ui-monospace,Consolas,monospace;font-size:12px;max-height:200px;overflow:auto}
  .log div{padding:5px 2px;border-bottom:1px dashed rgba(255,255,255,.07)}
  .empty{text-align:center;color:#7d84a3;padding:34px 10px}
  .err{color:#ff8fa3}
  .spin{width:24px;height:24px;border:3px solid rgba(255,255,255,.15);border-top-color:#6d5dfc;border-radius:50%;
    margin:0 auto 10px;animation:sp .8s linear infinite}
  @keyframes sp{to{transform:rotate(360deg)}}
  .ftr{display:flex;justify-content:space-between;padding:8px 14px;font-size:11px;color:#7d84a3;
    border-top:1px solid rgba(255,255,255,.06)}
  .srcinfo{flex:1;color:#9aa0b8;font-size:12px}
  .card{padding:10px 12px;border-radius:12px;background:rgba(255,255,255,.03);border:1px solid rgba(255,255,255,.05);margin-bottom:8px}
  .card:hover{border-color:rgba(109,93,252,.3)}
  .card.done{opacity:.6}
  .tline{display:flex;align-items:center;gap:6px;flex-wrap:wrap;min-width:0}
  .app{margin-top:8px;padding:10px 12px;border-radius:10px;background:rgba(109,93,252,.08);border:1px solid rgba(109,93,252,.25)}
  .appname{font-weight:800;color:#fff}
  .kvs{display:grid;grid-template-columns:1fr 1fr;gap:7px 14px;margin-top:8px}
  .kv small{display:block;color:#7d84a3;font-size:10.5px;text-transform:uppercase;letter-spacing:.04em}
  .kv span{color:#e6e8f2;font-size:12px;word-break:break-word}
  .mail{color:#8ab4ff;text-decoration:none}.mail:hover{text-decoration:underline}
  .acts{display:flex;gap:8px;align-items:center;margin-top:10px;flex-wrap:wrap}
  .nomatch{color:#ffc078;font-size:12px;margin-top:8px}
  .seg{display:flex;background:rgba(255,255,255,.05);border:1px solid rgba(255,255,255,.1);border-radius:10px;padding:3px;gap:3px}
  .seg button{background:transparent;border:0;color:#9aa0b8;padding:6px 10px;border-radius:8px;cursor:pointer;font-weight:700;font-size:12px}
  .seg button.on{background:linear-gradient(135deg,#6d5dfc,#3a8dff);color:#fff}
  .cfg{padding:12px;border-radius:12px;background:rgba(109,93,252,.08);border:1px solid rgba(109,93,252,.25);margin-bottom:10px}
  .lnk{color:#8ab4ff;text-decoration:none}.lnk:hover{text-decoration:underline}
  .sec{margin-top:8px;padding:8px 12px;border-radius:12px;background:rgba(255,255,255,.03);border:1px solid rgba(255,255,255,.06)}
  .sec>summary{cursor:pointer;font-weight:700;color:#c9cde0;outline:none}
  #wlList{max-height:320px;overflow:auto;margin-top:4px}
  .wl{display:grid;grid-template-columns:22px 150px 1fr 56px;gap:8px;align-items:center;padding:3px 0;font-size:12px}
  .wln{white-space:nowrap;overflow:hidden;text-overflow:ellipsis;color:#e6e8f2}
  .wl.away .wln{color:#7d84a3;font-style:italic}
  .awb{background:transparent;border:0;cursor:pointer;opacity:.25;font-size:13px;padding:0;transition:.15s}
  .awb:hover{opacity:.7}.awb.on{opacity:1}
  .wlbar{display:flex;height:8px;background:rgba(255,255,255,.07);border-radius:99px;overflow:hidden}
  .wlbar i{display:block;height:100%}
  .wlbar .a{background:#ff8fa3}.wlbar .b{background:#8ab4ff}.wlbar .c{background:#6d5dfc}
  .wlc{text-align:right;color:#9aa0b8}.wlc b{color:#b4a9ff}
  .awpop{margin:6px 0 8px;padding:10px 12px;border-radius:10px;background:rgba(0,194,255,.06);border:1px solid rgba(0,194,255,.25)}
  .awtitle{font-weight:700;font-size:12px;color:#e6e8f2}
  .awgrid{display:grid;grid-template-columns:repeat(3,1fr);gap:6px;margin-top:8px}
  .awgrid .btn{display:flex;flex-direction:column;align-items:flex-start;white-space:normal;text-align:left;padding:7px 9px}
  .awgrid .btn.cur{border-color:#00c2ff;background:rgba(0,194,255,.14)}
  .awgrid small{color:#9aa0b8;font-weight:500;font-size:10.5px;margin-top:2px}
  .appd{margin-top:8px}
  .appd>summary{cursor:pointer;padding:7px 10px;border-radius:10px;background:rgba(109,93,252,.08);
    border:1px solid rgba(109,93,252,.25);font-size:12px;outline:none}
  .rec{margin-top:8px;padding:10px 12px;border-radius:10px;background:rgba(81,207,102,.06);border:1px solid rgba(81,207,102,.22)}
  .reclbl{font-size:11px;color:#8ce99a;font-weight:800;text-transform:uppercase;letter-spacing:.05em;margin-bottom:6px}
  .rec select{flex:1;padding:7px 10px}
  .warn-t{color:#ffc078;font-size:11px;margin-top:4px}
  .warn-t .btn,.nomatch .btn{margin-left:6px;padding:3px 8px;font-size:11px}
  .exhdr{display:flex;justify-content:space-between;align-items:center;gap:8px;margin:12px 0 4px;
    padding-top:8px;border-top:1px dashed rgba(255,255,255,.08)}
  .skip{display:grid;grid-template-columns:auto auto 1fr;gap:8px;align-items:center;padding:3px 0 3px 10px;font-size:12px}
  .skip .desc{margin:0}
  `;

  /* ───────────── Markup ───────────── */
  const HTML = `
  <div class="panel" id="panel">
    <header class="hdr" id="hdr">
      <div class="title">🛠️ SNU <span>Analyst Utility v${VERSION}</span></div>
      <div class="hbtns">
        <button data-act="refresh" title="Refresh">⟳</button>
        <button data-act="min" title="Minimize">—</button>
        <button data-act="close" title="Close">✕</button>
      </div>
    </header>
    <nav class="tabs">
      <button data-tab="tickets" class="on">📊 Tickets <span class="badge" id="bdgT">·</span></button>
      <button data-tab="sla">⏱️ SLA <span class="badge" id="bdgS">·</span></button>
      <button data-tab="bulk">⚡ Bulk</button>
      <button data-tab="triage">🔍 Triage <span class="badge" id="bdgR">·</span></button>
    </nav>
    <div class="body">
      <section class="tab on" id="tab-tickets">
        <div class="stats" id="tstats"></div>
        <div class="toolbar">
          <label class="selall"><input type="checkbox" id="selAll"> All</label>
          <input id="search" placeholder="🔎 Filter by number, text, type, state…">
          <button class="btn" id="toBulk" title="Send selected to Bulk Actions">Selected → ⚡</button>
        </div>
        <div id="tlist"></div>
      </section>

      <section class="tab" id="tab-sla">
        <div class="stats" id="sstats"></div>
        <div id="slist"></div>
      </section>

      <section class="tab" id="tab-bulk">
        <div class="lbl" style="margin-top:0">Ticket numbers</div>
        <textarea id="bNums" placeholder="INC0012345, SCTASK0067890 … (comma, space or new line)"></textarea>
        <button class="btn primary wide" id="bMe">✅ Assign all to me</button>

        <div class="divider"><span>or combine any of these</span></div>
        <div class="grid">
          <div>
            <div class="lbl">Assign to user</div>
            <div class="ac"><input id="bUser" placeholder="Type a name…" autocomplete="off"><div class="sugg"></div></div>
          </div>
          <div>
            <div class="lbl">Assignment group</div>
            <div class="ac"><input id="bGroup" placeholder="Type a group…" autocomplete="off"><div class="sugg"></div></div>
          </div>
        </div>
        <div class="lbl">State</div>
        <select id="bState">
          <option value="">— no change —</option>
          <option value="pending">⏸️ Pending</option>
          <option value="wip">🔧 Work in Progress</option>
          <option value="done">✅ Resolved / Closed Complete</option>
          <option value="cancel">🚫 Canceled / Closed Skipped</option>
        </select>
        <div class="hint">ℹ️ The right code is picked per ticket type – Incident: Pending -5 · WIP 9 · Resolved 6 · Canceled 8 │ SC Task: -5 · 2 · 3 · 7.
          Pending / Resolved incidents may require a pending reason or resolution code – if one fails, finish it in the form.</div>
        <div class="lbl">Work note (optional – only added if you type one)</div>
        <textarea id="bNote" placeholder="Leave empty to change nothing but the fields above…"></textarea>
        <button class="btn primary wide" id="bApply">🚀 Apply to all</button>
        <div class="log" id="bLog"></div>
      </section>

      <section class="tab" id="tab-triage">
        <div class="toolbar">
          <div class="srcinfo" id="spInfo">📚 No app catalog yet – click 🔄 Sync</div>
          <button class="btn primary" id="spSync" title="Fetch the app list from SharePoint">🔄 Sync</button>
          <button class="btn" id="spPaste" title="Paste bridge data manually">📋</button>
          <button class="btn" id="trCfgBtn" title="Triage settings">⚙️</button>
          <button class="btn" id="spClear" title="Clear cached app data">🗑️</button>
        </div>
        <div id="trCfg" class="cfg" style="display:none">
          <div class="lbl" style="margin-top:0">Queue groups – where unassigned tickets come from</div>
          <input id="cfgGroups" placeholder="GROUP.ONE, GROUP.TWO">
          <div class="lbl">Workload groups – whose open tickets count as load (blank = queue groups)</div>
          <input id="cfgWl" placeholder="GROUP.ONE">
          <div class="lbl">SharePoint app list URL</div>
          <input id="cfgSp" placeholder="https://…/Lists/<name>/…">
          <div class="lbl">🙈 Excluded applications – one per line, * = wildcard</div>
          <textarea id="cfgEx" style="min-height:96px" placeholder="Exact app name&#10;SAP*&#10;desc:*APS group addition*"></textarea>
          <div class="hint">Matched against the SharePoint app, Business Application, Impacted Applications, Catalog item, CI, Service and Service offering.
            Prefix with <b>desc:</b> to match the short description instead, e.g. <b>desc:*APS group addition*</b>.
            Case and punctuation are ignored. Excluded tickets move to the 🙈 Skipped section.</div>
          <div class="lbl">🏖️ Away list – one per line: name or email | last day away YYYY-MM-DD</div>
          <textarea id="cfgAway" style="min-height:72px" placeholder="jane.doe@example.com | 2026-12-31&#10;John Smith"></textarea>
          <div class="hint">Away people are never auto-recommended (you can still pick them manually). No date = away until you remove the line.
            Expired lines are dropped on save. Quicker: click 🏖️ next to a name in Team workload or on a recommendation.</div>
          <label class="selall" style="margin-top:12px"><input type="checkbox" id="cfgFb"> No app support team available? Recommend the least-loaded group member</label>
          <button class="btn primary wide" id="cfgSave">💾 Save settings</button>
        </div>
        <div id="spImport" style="display:none;margin-bottom:10px">
          <textarea id="spImportTxt" placeholder="Paste the JSON copied from the SharePoint bridge…"></textarea>
          <button class="btn wide" id="spImportGo">⬇️ Import</button>
        </div>

        <div class="stats" id="trStats"></div>
        <details class="sec" open>
          <summary>👥 Team workload <span class="hint" id="wlSum"></span></summary>
          <div class="hint" style="margin:6px 0 4px">🟥 INC · 🟦 SCTASK · 🟪 queued in this triage plan · click 🏖️ to mark someone away / back</div>
          <div id="wlList"></div>
        </details>
        <details class="sec">
          <summary>🔎 App lookup</summary>
          <input id="appSearch" style="margin-top:8px" placeholder="Search an app by name or Clarity ID…">
          <div id="appResults"></div>
        </details>

        <div class="toolbar" style="margin-top:12px">
          <div class="seg" id="trSeg">
            <button data-f="all" class="on">All</button>
            <button data-f="incident">🚨 INC</button>
            <button data-f="sc_task">📦 SCTASK</button>
          </div>
          <label class="selall"><input type="checkbox" id="trAll" checked> All</label>
          <span style="flex:1"></span>
          <button class="btn sm" id="trReset" title="Discard manual picks, re-plan">↺</button>
          <button class="btn sm" id="trLoad" title="Reload queue + workload">⟳</button>
          <button class="btn sm primary" id="trApply">🚀 Assign checked</button>
        </div>
        <div class="hint" id="trLinks" style="margin:-4px 0 8px"></div>
        <div class="log" id="trLog" style="margin:0 0 8px"></div>
        <div id="trList"></div>
      </section>
    </div>
    <footer class="ftr"><span id="stamp">Loading…</span><span>${esc(location.host)}</span></footer>
  </div>`;

  /* ───────────── Mount (Shadow DOM = SN styles can't touch us) ───────────── */
  const host = document.createElement('div');
  host.id = 'snu-host';
  let pos = null;
  try { pos = JSON.parse(localStorage.getItem('snu-pos') || 'null'); } catch (e) {}
  if (pos && (parseInt(pos.l) > innerWidth - 120 || parseInt(pos.t) > innerHeight - 60)) pos = null;
  Object.assign(host.style, {
    position: 'fixed', zIndex: '2147483647',
    top: pos ? pos.t : '72px', left: pos ? pos.l : 'auto', right: pos ? 'auto' : '24px'
  });
  const root = host.attachShadow({ mode: 'open' });
  root.innerHTML = `<style>${CSS}</style>${HTML}`;
  document.body.appendChild(host);

  const $ = (s) => root.querySelector(s);
  const $$ = (s) => [...root.querySelectorAll(s)];
  const LOADING = '<div class="empty"><div class="spin"></div>Loading…</div>';
  const errBox = (e) => `<div class="empty err">⚠️ ${esc(e.message || e)}</div>`;
  const chip = (n, l, c = '') => `<div class="chip ${c}"><b>${n}</b><small>${esc(l)}</small></div>`;
  const stamp = () => { $('#stamp').textContent = '🕒 Updated ' + new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' }); };
  const gotoTab = (tab) => root.querySelector(`[data-tab=${tab}]`).click();

  /* ───────────── Drag / minimize / close ───────────── */
  let drag = null;
  $('#hdr').addEventListener('mousedown', (e) => {
    if (e.target.closest('button')) return;
    const r = host.getBoundingClientRect();
    drag = { x: e.clientX - r.left, y: e.clientY - r.top };
    e.preventDefault();
  });
  const onMove = (e) => {
    if (!drag) return;
    host.style.left = Math.max(0, Math.min(innerWidth - 120, e.clientX - drag.x)) + 'px';
    host.style.top = Math.max(0, Math.min(innerHeight - 50, e.clientY - drag.y)) + 'px';
    host.style.right = 'auto';
  };
  const onUp = () => {
    if (!drag) return;
    drag = null;
    localStorage.setItem('snu-pos', JSON.stringify({ l: host.style.left, t: host.style.top }));
  };
  addEventListener('mousemove', onMove);
  addEventListener('mouseup', onUp);

  function destroy() {
    removeEventListener('mousemove', onMove);
    removeEventListener('mouseup', onUp);
    removeEventListener('message', onBridgeMsg);
    host.remove();
    delete window.__SNU;
  }

  $('#hdr').addEventListener('click', (e) => {
    const b = e.target.closest('[data-act]'); if (!b) return;
    if (b.dataset.act === 'refresh') { loadTickets(); loadSla(); if (TR_LOADED) loadTriage(); }
    if (b.dataset.act === 'min') $('#panel').classList.toggle('collapsed');
    if (b.dataset.act === 'close') destroy();
  });

  $$('.tabs button').forEach(b => b.addEventListener('click', () => {
    $$('.tabs button').forEach(x => x.classList.toggle('on', x === b));
    $$('.tab').forEach(t => t.classList.toggle('on', t.id === 'tab-' + b.dataset.tab));
    if (b.dataset.tab === 'triage' && !TR_LOADED) loadTriage();
  }));

  /* ───────────── 📊 My Tickets ───────────── */
  let TICKETS = [];
  async function loadTickets() {
    $('#tlist').innerHTML = LOADING;
    try {
      const uid = await ensureUid();
      TICKETS = await table('task',
        `assigned_to=${uid}^active=true^ORDERBYpriority^ORDERBYDESCsys_updated_on`,
        'sys_id,number,short_description,state,priority,sys_class_name,sys_updated_on', 250);
      renderTicketStats();
      renderTickets();
      $('#bdgT').textContent = TICKETS.length;
      stamp();
    } catch (e) { $('#tlist').innerHTML = errBox(e); }
  }

  function renderTicketStats() {
    const high = TICKETS.filter(t => ['1', '2'].includes(v(t.priority))).length;
    const stale = TICKETS.filter(t => { const x = toDate(v(t.sys_updated_on)); return x && Date.now() - x > 3 * 864e5; }).length;
    const types = {};
    TICKETS.forEach(t => { const k = d(t.sys_class_name) || 'Task'; types[k] = (types[k] || 0) + 1; });
    const top = Object.entries(types).sort((a, b) => b[1] - a[1]).slice(0, 2);
    $('#tstats').innerHTML =
      chip(TICKETS.length, 'Open tickets') +
      chip(high, '🔥 P1 / P2', high ? 'red' : 'green') +
      chip(stale, '🕸️ Stale > 3 days', stale ? 'amber' : 'green') +
      top.map(([k, n]) => chip(n, k)).join('');
  }

  function renderTickets() {
    const f = $('#search').value.trim().toLowerCase();
    const rows = TICKETS.filter(t => !f ||
      [d(t.number), d(t.short_description), d(t.sys_class_name), d(t.state)].join(' ').toLowerCase().includes(f));
    $('#selAll').checked = false;
    $('#tlist').innerHTML = rows.length ? rows.map(t => {
      const p = v(t.priority);
      const pLabel = String(d(t.priority)).replace(/^\d\s*-\s*/, '');
      return `<div class="row">
        <input type="checkbox" class="ck" value="${esc(d(t.number))}">
        <div style="min-width:0">
          <a class="num" href="${link(v(t.sys_class_name), v(t.sys_id))}" target="_blank">${esc(d(t.number))}</a>
          <div class="desc" title="${esc(d(t.short_description))}">${esc(d(t.short_description) || '(no short description)')}</div>
          <div class="meta">
            ${p ? `<span class="pill p${esc(p)}">P${esc(p)} · ${esc(pLabel)}</span>` : ''}
            <span class="pill">${esc(d(t.sys_class_name))}</span>
            <span class="pill">${esc(d(t.state))}</span>
          </div>
        </div>
        <div class="ago">${esc(ago(v(t.sys_updated_on)))}</div>
      </div>`;
    }).join('') : `<div class="empty">${TICKETS.length ? 'No matches for that filter 🤷' : '🎉 Inbox zero! Nothing assigned to you.'}</div>`;
  }

  $('#search').addEventListener('input', renderTickets);
  $('#selAll').addEventListener('change', (e) => $$('#tlist .ck').forEach(c => { c.checked = e.target.checked; }));
  $('#toBulk').addEventListener('click', () => {
    const sel = $$('#tlist .ck:checked').map(c => c.value);
    if (!sel.length) { alert('Tick some tickets first ☑️'); return; }
    $('#bNums').value = sel.join(', ');
    gotoTab('bulk');
  });

  /* ───────────── ⏱️ SLA Watch ───────────── */
  async function loadSla() {
    $('#slist').innerHTML = LOADING;
    try {
      const uid = await ensureUid();
      const rows = await table('task_sla',
        `task.assigned_to=${uid}^active=true`,
        'task,task.short_description,task.sys_class_name,sla,stage,has_breached,business_percentage,planned_end_time', 300);

      const items = rows.map(s => {
        const pct = parseFloat(v(s.business_percentage)) || 0;
        const breached = String(v(s.has_breached)) === 'true' || pct >= 100;
        const cls = breached ? 'breach' : pct >= 75 ? 'hot' : pct >= 50 ? 'warn' : 'ok';
        return { s, pct, breached, cls };
      }).sort((a, b) => (b.breached - a.breached) || (b.pct - a.pct));

      const n = (c) => items.filter(i => i.cls === c).length;
      $('#sstats').innerHTML =
        chip(n('breach'), '🔴 Breached', n('breach') ? 'red' : 'green') +
        chip(n('hot'), '🟠 At risk ≥75%', n('hot') ? 'amber' : 'green') +
        chip(n('warn'), '🟡 Watch 50–75%', 'yellow') +
        chip(n('ok'), '🟢 Healthy', 'green');

      const bad = n('breach') + n('hot');
      $('#bdgS').textContent = bad ? bad + ' ⚠' : items.length;
      $('#bdgS').classList.toggle('red', !!bad);

      $('#slist').innerHTML = items.length ? items.map(({ s, pct, breached, cls }) => `
        <div class="row sla ${cls}">
          <div style="min-width:0">
            <a class="num" href="${link(v(s['task.sys_class_name']), v(s.task))}" target="_blank">${esc(d(s.task))}</a>
            <span class="pill">${esc(d(s.sla))}</span>
            <div class="desc" title="${esc(d(s['task.short_description']))}">${esc(d(s['task.short_description']))}</div>
            <div class="bar"><i style="width:${Math.min(pct, 100)}%"></i></div>
          </div>
          <div class="right">
            <div class="pct">${breached ? 'BREACHED' : pct.toFixed(0) + '%'}</div>
            <div class="ago">${esc(dueIn(v(s.planned_end_time)))}</div>
            <div class="ago">${esc(d(s.stage))}</div>
          </div>
        </div>`).join('') : '<div class="empty">✨ No active SLAs on your tickets.</div>';
      stamp();
    } catch (e) {
      $('#slist').innerHTML = errBox(e) + '<div class="empty" style="padding-top:0">(Your role may not have read access to task_sla.)</div>';
    }
  }

  /* ───────────── ⚡ Bulk Actions ───────────── */
  const STATE_MAP = {
    pending: { _: '-5' },
    wip:     { incident: '9', _: '2' },
    done:    { incident: '6', _: '3' },
    cancel:  { incident: '8', change_task: '4', _: '7' }
  };

  function autocomplete(input, tbl, fields, queryFn, extra) {
    const box = input.parentElement.querySelector('.sugg');
    let timer;
    input.addEventListener('input', () => {
      input.dataset.sysid = '';
      clearTimeout(timer);
      const q = input.value.trim();
      if (q.length < 2) { box.style.display = 'none'; return; }
      timer = setTimeout(async () => {
        try {
          const rows = await table(tbl, queryFn(q), fields, 8);
          box.innerHTML = rows.length
            ? rows.map(r => `<div data-id="${esc(v(r.sys_id))}" data-name="${esc(d(r.name))}">${esc(d(r.name))}${extra(r)}</div>`).join('')
            : '<div style="cursor:default;color:#7d84a3">No matches</div>';
          box.style.display = 'block';
        } catch (e) {
          box.innerHTML = `<div class="err">${esc(e.message)}</div>`;
          box.style.display = 'block';
        }
      }, 250);
    });
    box.addEventListener('mousedown', (e) => {
      const it = e.target.closest('[data-id]'); if (!it) return;
      e.preventDefault();
      input.value = it.dataset.name;
      input.dataset.sysid = it.dataset.id;
      box.style.display = 'none';
    });
    input.addEventListener('blur', () => setTimeout(() => { box.style.display = 'none'; }, 150));
  }

  autocomplete($('#bUser'), 'sys_user', 'sys_id,name,email',
    q => `active=true^nameLIKE${q}^ORuser_nameLIKE${q}^ORDERBYname`,
    r => d(r.email) ? `<small>${esc(d(r.email))}</small>` : '');
  autocomplete($('#bGroup'), 'sys_user_group', 'sys_id,name',
    q => `active=true^nameLIKE${q}^ORDERBYname`, () => '');

  const parseNums = () => [...new Set($('#bNums').value.split(/[\s,;]+/).map(s => s.trim().toUpperCase()).filter(Boolean))];
  const addLog = (icon, n, msg) => { $('#bLog').insertAdjacentHTML('beforeend', `<div>${icon} <b>${esc(n)}</b> — ${esc(msg)}</div>`); };
  const setBusy = (on) => $$('#tab-bulk .btn').forEach(b => { b.disabled = on; });

  async function patchRecord(tbl, id, body) {
    const opts = { method: 'PATCH', body: JSON.stringify(body) };
    try {
      return await api(`/api/now/table/${tbl}/${id}`, opts);
    } catch (e) {
      if (tbl !== 'task' && /HTTP 40[34]/.test(e.message)) return api(`/api/now/table/task/${id}`, opts);
      throw e;
    }
  }

  async function runBulk(body, label) {
    const nums = parseNums();
    if (!nums.length) { alert('Add some ticket numbers first 🎫'); return; }
    if (!Object.keys(body).length) { alert('Pick at least one change to apply.'); return; }
    if (!confirm(`${label}\n\nApply to ${nums.length} ticket(s)?`)) return;

    setBusy(true);
    $('#bLog').innerHTML = '';
    try {
      const found = await table('task', 'numberIN' + nums.join(','), 'sys_id,number,sys_class_name', nums.length);
      const map = {};
      found.forEach(r => { map[String(v(r.number)).toUpperCase()] = r; });
      let ok = 0;
      for (const n of nums) {
        const r = map[n];
        if (!r) { addLog('❌', n, 'Not found / no access'); continue; }
        const cls = v(r.sys_class_name);
        const b = { ...body };
        if (b.__state) {
          const sm = STATE_MAP[b.__state];
          b.state = sm[cls] ?? sm._;
          delete b.__state;
        }
        try {
          await patchRecord(cls, v(r.sys_id), b);
          ok++;
          addLog('✅', n, 'Updated' + (b.state ? ` (state → ${b.state})` : ''));
        } catch (e) { addLog('❌', n, e.message); }
      }
      addLog(ok === nums.length ? '🏁' : '⚠️', 'Done', `${ok}/${nums.length} updated`);
      loadTickets();
      loadSla();
      if (TR_LOADED) loadTriage();
    } catch (e) {
      addLog('❌', 'Error', e.message);
    } finally {
      setBusy(false);
    }
  }

  $('#bMe').addEventListener('click', async () => {
    try { runBulk({ assigned_to: await ensureUid() }, '✅ Assign to ME'); }
    catch (e) { alert(e.message); }
  });

  $('#bApply').addEventListener('click', () => {
    const body = {}, parts = [];
    const u = $('#bUser'), g = $('#bGroup'), st = $('#bState'), note = $('#bNote').value.trim();
    if (u.value.trim()) {
      if (!u.dataset.sysid) { alert('Pick the user from the suggestion list 👤'); return; }
      body.assigned_to = u.dataset.sysid; parts.push('👤 Assign to: ' + u.value);
    }
    if (g.value.trim()) {
      if (!g.dataset.sysid) { alert('Pick the group from the suggestion list 👥'); return; }
      body.assignment_group = g.dataset.sysid; parts.push('👥 Group: ' + g.value);
    }
    if (st.value) { body.__state = st.value; parts.push('🔄 State: ' + st.options[st.selectedIndex].text); }
    if (note) { body.work_notes = note; parts.push('📝 Work note added'); }
    runBulk(body, parts.join('\n'));
  });

  /* ═════════════ 🔍 TRIAGE – who should take each unassigned ticket? ═════════════ */
  const K = { sp: 'snu-sp-url', cache: 'snu-sp-cache', qg: 'snu-tr-groups', wg: 'snu-wl-groups',
              fb: 'snu-tr-fallback', ex: 'snu-tr-exclude', away: 'snu-tr-away' };
  const QUEUES = {
    incident: {
      label: 'Incidents', short: 'INC',
      open: '1,10,9,-5',                                   // New, Assigned, WIP, Pending
      fields: 'sys_id,number,short_description,priority,state,cmdb_ci,cmdb_ci_business_app,u_impacted_applications,' +
              'business_service,service_offering,assignment_group,sys_created_on,sla_due',
      load: (g) => `active=true^assignment_group.nameIN${g}^assigned_to.active=true^state!=6`
    },
    sc_task: {
      label: 'SC Tasks', short: 'SCTASK',
      open: '-5,1,2',                                      // Pending, Open, WIP
      fields: 'sys_id,number,short_description,priority,state,cmdb_ci,cmdb_ci_business_app,cat_item,request_item,' +
              'business_service,service_offering,assignment_group,sys_created_on,sla_due',
      load: (g) => `active=true^assignment_group.nameIN${g}^assigned_to.active=true`
    }
  };
  const lsList = (k) => (localStorage.getItem(k) || '').split(',').map(s => s.replace(/\^/g, '').trim()).filter(Boolean);
  const lsJson = (k) => { try { const a = JSON.parse(localStorage.getItem(k) || '[]'); return Array.isArray(a) ? a : []; } catch (e) { return []; } };
  const trGroups = () => lsList(K.qg);
  const wlGroups = () => { const w = lsList(K.wg); return w.length ? w : trGroups(); };
  const optOn = (k) => localStorage.getItem(k) !== '0';
  const spUrl = () => localStorage.getItem(K.sp) || '';
  const spOrigin = () => { try { return new URL(spUrl()).origin; } catch (e) { return ''; } };
  const norm = (s) => String(s ?? '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
  const queueQuery = (tbl) => `assigned_toISEMPTY^stateIN${QUEUES[tbl].open}^assignment_group.nameIN${trGroups().join(',')}` +
                              '^ORDERBYpriority^ORDERBYsys_created_on';
  const loadQuery = (tbl) => QUEUES[tbl].load(wlGroups().join(','));

  let APPS = [], APPS_N = [], APPS_TS = 0;
  let TR = [], TR_ERR = [], TR_LOADED = false, TR_FILTER = 'all', SKIP_OPEN = false, AW_OPEN = '';
  let LOAD = new Map(), PLANNED = new Map();
  const USERS = new Map(), MEMBERS = new Map(), BYMAIL = new Map(), BYNAME = new Map();

  const remember = (id, nm, email) => {
    if (!id) return;
    const prev = USERS.get(id) || {};
    USERS.set(id, { id, name: nm || prev.name || '', email: email || prev.email || '' });
    if (email) BYMAIL.set(String(email).toLowerCase(), id);
    if (nm) BYNAME.set(norm(nm), id);
  };
  const name = (id) => (USERS.get(id) || {}).name || 'Unknown user';
  const idOf = (p) => (p.e && BYMAIL.get(String(p.e).toLowerCase())) || (p.n && BYNAME.get(norm(p.n))) || '';
  const loadOf = (id) => LOAD.get(id) || { inc: 0, sc: 0 };
  const total = (id) => { const l = loadOf(id); return l.inc + l.sc; };

  /* ── 🙈 Exclusions (stored in this browser only) ──
     "Some App*" matches app / item / CI / service names · "desc:*text*" matches the short description */
  let EX = [];
  const exRules = () => lsJson(K.ex);
  const saveEx = (list) => {
    const seen = new Set(), out = [];
    list.map(s => String(s).trim()).filter(Boolean).forEach(s => { const k = s.toLowerCase(); if (!seen.has(k)) { seen.add(k); out.push(s); } });
    localStorage.setItem(K.ex, JSON.stringify(out));
  };
  const ruleObj = (raw) => {
    const isDesc = /^desc:/i.test(raw), pat = isDesc ? raw.slice(5) : raw;
    return { raw, desc: isDesc, ok: !!norm(pat.replace(/\*/g, '')),
             rx: new RegExp('^' + pat.split('*').map(p => norm(p)).join('.*') + '$') };
  };
  const compileEx = () => { EX = exRules().map(ruleObj).filter(r => r.ok); };
  const appNamesOf = (x) => [
    x.m && x.m.app.name,
    d(x.t.cmdb_ci_business_app),
    ...String(d(x.t.u_impacted_applications) || '').split(','),
    d(x.t.cat_item),
    d(x.t.cmdb_ci),
    d(x.t.business_service),
    d(x.t.service_offering)
  ].map(norm).filter(Boolean);
  const ruleHits = (r, x) => r.desc ? r.rx.test(norm(d(x.t.short_description))) : appNamesOf(x).some(n => r.rx.test(n));
  const excludedBy = (x) => { const hit = EX.find(r => ruleHits(r, x)); return hit ? hit.raw : ''; };
  const appNameOf = (x) => (x.m && x.m.app.name) || String(d(x.t.cmdb_ci_business_app) || '').trim() ||
    String(d(x.t.u_impacted_applications) || '').split(',')[0].trim() ||
    String(d(x.t.cat_item) || '').trim() || String(d(x.t.cmdb_ci) || '').trim() || String(d(x.t.business_service) || '').trim();
  function applyEx() {
    compileEx();
    TR.forEach(x => { x.ex = excludedBy(x); });
    plan();
    renderTriage();
  }
  compileEx();

  /* ── 🏖️ Away list (stored in this browser only): "name or email | last day away YYYY-MM-DD" ── */
  let AWAY = new Map();   // sys_id → last day away ('' = until removed)
  const awayRules = () => lsJson(K.away);
  const parseAway = (line) => {
    const [who = '', until = ''] = String(line).split('|').map(s => s.trim());
    const isMail = who.includes('@');
    return { line, who, until, ok: !!who && (!until || /^\d{4}-\d{2}-\d{2}$/.test(until)),
             active: !until || until >= today(), p: { n: isMail ? '' : who, e: isMail ? who : '' } };
  };
  const saveAway = (lines) => localStorage.setItem(K.away, JSON.stringify(
    lines.map(s => String(s).trim()).filter(Boolean).filter(l => parseAway(l).active)));
  function compileAway() {
    AWAY = new Map();
    const missing = [];
    awayRules().map(parseAway).filter(a => a.ok && a.active).forEach(a => {
      const id = idOf(a.p);
      if (id) AWAY.set(id, a.until); else missing.push(a.who);
    });
    return missing;
  }
  const isAway = (id) => AWAY.has(id);
  const awayTxt = (id) => { const u = AWAY.get(id); return u ? `away until ${fmtDay(u)}` : 'away'; };

  /* Quick presets – "until" is the LAST day away (inclusive). Duplicate dates (e.g. on Fridays) are dropped. */
  function awayPresets() {
    const dow = new Date().getDay();                  // 0 Sun … 6 Sat
    const toFri = (5 - dow + 7) % 7;                  // days until this (or next) Friday
    const nextWork = dow === 5 ? 3 : dow === 6 ? 2 : 1;
    const list = [
      { label: 'Today only', until: plusDays(0) },
      { label: 'Today + next workday', until: plusDays(nextWork) },
      { label: 'Rest of this week', until: plusDays(toFri) },
      { label: 'Through next week', until: plusDays(toFri + 7) },
      { label: '2 weeks', until: plusDays(13) },
      { label: 'Until I mark back', until: '' }
    ];
    const seen = new Set();
    return list.filter(p => !seen.has(p.until) && seen.add(p.until));
  }

  function awayPop(id) {
    const cur = isAway(id) ? AWAY.get(id) : null;
    return `<div class="awpop">
      <div class="awtitle">🏖️ ${esc(name(id))} is away… <span class="hint">${cur === null ? '(last day away, inclusive)' : '· currently ' + esc(awayTxt(id))}</span></div>
      <div class="awgrid">${awayPresets().map(p => `
        <button class="btn sm${cur === p.until ? ' cur' : ''}" data-awset="${esc(id)}" data-until="${p.until}">${esc(p.label)}
          <small>${p.until ? 'back after ' + esc(fmtDay(p.until)) : 'no end date'}</small></button>`).join('')}</div>
      <div class="toolbar" style="margin:8px 0 0">
        <span class="hint" style="margin:0">📅 Other date:</span>
        <input type="date" class="awdate" data-id="${esc(id)}" min="${today()}" value="${esc(cur || '')}">
        ${cur !== null ? `<button class="btn sm" data-awback="${esc(id)}">✅ Back now</button>` : ''}
        <button class="btn sm" data-awclose="1" title="Close">✕</button>
      </div>
    </div>`;
  }

  function setAway(id, until) {            // until: 'YYYY-MM-DD' | '' (no end) | null (back)
    const u = USERS.get(id) || {}, key = u.email || u.name;
    if (!key) { alert('Can\'t identify this user – add them in ⚙️ instead.'); return false; }
    const rest = awayRules().filter(l => { const a = parseAway(l); return !(a.ok && idOf(a.p) === id); });
    saveAway(until === null ? rest : [...rest, until ? `${key} | ${until}` : key]);
    return true;
  }
  const refreshAway = () => { compileAway(); plan(); renderTriage(); };

  function onAwayClick(e) {
    const o = e.target.closest('[data-awopen]'), s = e.target.closest('[data-awset]'),
          b = e.target.closest('[data-awback]'), c = e.target.closest('[data-awclose]');
    if (!o && !s && !b && !c) return false;
    if (o) AW_OPEN = AW_OPEN === o.dataset.awopen ? '' : o.dataset.awopen;
    if (c) AW_OPEN = '';
    if (s && setAway(s.dataset.awset, s.dataset.until || '')) AW_OPEN = '';
    if (b && setAway(b.dataset.awback, null)) AW_OPEN = '';
    refreshAway();
    return true;
  }
  function onAwayChange(e) {
    const i = e.target.closest('.awdate');
    if (!i) return false;
    if (!i.value) return true;
    if (i.value < today()) { alert('That date is already in the past 📅'); return true; }
    if (setAway(i.dataset.id, i.value)) AW_OPEN = '';
    refreshAway();
    return true;
  }

  /* ── App catalog cache ── */
  function setApps(apps, ts) {
    APPS = apps;
    APPS_TS = ts || Date.now();
    APPS_N = APPS.map(a => ({ a, n: norm(a.name), c: norm(a.clarity) })).filter(x => x.n.length >= 3);
    const age = Date.now() - APPS_TS;
    $('#spInfo').innerHTML = `📚 <b>${APPS.length}</b> apps · synced ${esc(fmtDur(age))} ago` +
      (age > 864e5 ? ' <span class="err">· stale, re-sync</span>' : '');
  }
  function importApps(data) {
    if (!data || data.type !== 'snu-sp-data' || !Array.isArray(data.apps)) throw new Error('This is not SNU bridge data.');
    setApps(data.apps, data.ts);
    try { localStorage.setItem(K.cache, JSON.stringify({ ts: APPS_TS, apps: APPS })); } catch (e) {}
    loadTriage();
  }
  try {
    const c = JSON.parse(localStorage.getItem(K.cache) || 'null');
    if (c && Array.isArray(c.apps)) setApps(c.apps, c.ts);
  } catch (e) {}

  /* Bridge handshake: only messages from YOUR configured SharePoint origin are accepted */
  const onBridgeMsg = (e) => {
    const spo = spOrigin();
    if (!e.data || !spo || e.origin !== spo) return;
    if (e.data.type === 'snu-bridge-hello') e.source.postMessage({ type: 'snu-bridge-ack' }, e.origin);
    else if (e.data.type === 'snu-sp-data') { try { importApps(e.data); } catch (err) { alert(err.message); } }
  };
  addEventListener('message', onBridgeMsg);

  /* ── Settings ── */
  function openCfg() {
    $('#cfgGroups').value = trGroups().join(', ');
    $('#cfgWl').value = lsList(K.wg).join(', ');
    $('#cfgSp').value = spUrl();
    $('#cfgEx').value = exRules().join('\n');
    $('#cfgAway').value = awayRules().join('\n');
    $('#cfgFb').checked = optOn(K.fb);
    $('#trCfg').style.display = '';
  }
  $('#trCfgBtn').addEventListener('click', () => {
    if ($('#trCfg').style.display === 'none') openCfg(); else $('#trCfg').style.display = 'none';
  });
  $('#cfgSave').addEventListener('click', () => {
    const sp = $('#cfgSp').value.trim();
    if (sp) {
      try {
        const x = new URL(sp);
        if (x.protocol !== 'https:' || !/\/Lists\//i.test(x.pathname)) throw new Error();
        localStorage.setItem(K.sp, x.href);
      } catch (e) { alert('That doesn\'t look like a SharePoint list URL (needs https and /Lists/<name>/) 🤔'); return; }
    } else localStorage.removeItem(K.sp);
    const exLines = $('#cfgEx').value.split(/\r?\n/);
    if (exLines.some(l => l.trim() && !ruleObj(l.trim()).ok)) {
      alert('An exclusion line made only of * or symbols would hide everything – please remove it 🙈');
      return;
    }
    const awLines = $('#cfgAway').value.split(/\r?\n/).map(s => s.trim()).filter(Boolean);
    const badAw = awLines.find(l => !parseAway(l).ok);
    if (badAw) { alert(`🏖️ Away line not understood:\n"${badAw}"\n\nUse: name or email | YYYY-MM-DD  (date optional)`); return; }
    const clean = (s) => s.split(',').map(x => x.trim()).filter(Boolean).join(',');
    localStorage.setItem(K.qg, clean($('#cfgGroups').value));
    localStorage.setItem(K.wg, clean($('#cfgWl').value));
    saveEx(exLines);
    saveAway(awLines);
    localStorage.setItem(K.fb, $('#cfgFb').checked ? '1' : '0');
    $('#trCfg').style.display = 'none';
    loadTriage();
  });

  $('#spSync').addEventListener('click', () => {
    if (!spUrl()) { openCfg(); alert('Set the SharePoint app list URL in ⚙️ first.'); return; }
    const w = window.open(spUrl(), 'snu_bridge');
    if (!w) { alert('Pop-up blocked – allow pop-ups for ServiceNow, then retry.'); return; }
    $('#spInfo').innerHTML = '👉 In the SharePoint tab, click your <b>🛠️ SNU</b> bookmark…';
  });
  $('#spPaste').addEventListener('click', () => {
    const b = $('#spImport'); b.style.display = b.style.display === 'none' ? '' : 'none';
  });
  $('#spImportGo').addEventListener('click', () => {
    try {
      importApps(JSON.parse($('#spImportTxt').value));
      $('#spImportTxt').value = '';
      $('#spImport').style.display = 'none';
    } catch (e) { alert('Import failed: ' + e.message); }
  });
  $('#spClear').addEventListener('click', () => {
    if (!confirm('Clear the cached app catalog from this browser?')) return;
    localStorage.removeItem(K.cache);
    APPS = []; APPS_N = [];
    $('#spInfo').textContent = '📚 No app catalog yet – click 🔄 Sync';
    $('#appResults').innerHTML = '';
    TR.forEach(x => { x.m = null; buildCands(x); x.ex = excludedBy(x); });
    plan();
    renderTriage();
  });

  /* ── App card + matching ── */
  function appCard(a) {
    const kv = (k, val) => val ? `<div class="kv"><small>${esc(k)}</small><span>${esc(val)}</span></div>` : '';
    const ppl = (k, arr) => arr && arr.length ? `<div class="kv"><small>${esc(k)}</small><span>${arr.map(p =>
      p.e ? `<a class="mail" href="mailto:${esc(p.e)}">${esc(p.n)}</a>` : esc(p.n)).join(', ')}</span></div>` : '';
    return `<div class="app">
      <div class="appname">🎯 ${esc(a.name)}
        ${a.clarity ? `<span class="pill">Clarity ${esc(a.clarity)}</span>` : ''}
        ${a.status ? `<span class="pill">${esc(a.status)}</span>` : ''}
      </div>
      <div class="kvs">
        ${ppl('Support team', a.team)}${kv('Support group', a.supportGroup)}
        ${kv('Coverage', a.coverage)}${kv('Tower', a.tower)}
        ${kv('Business critical', a.critical)}${kv('GxP & ERES', a.gxp)}${kv('Risk tier', a.risk)}
        ${ppl('App manager', a.manager)}${ppl('Deputy', a.deputy)}
        ${ppl('App lead', a.lead)}${ppl('L2 vendor', a.l2vendor)}
      </div>
    </div>`;
  }

  function matchTicket(t) {
    const exact = [
      [norm(d(t.cmdb_ci_business_app)), 100, 'Business App'],
      ...String(d(t.u_impacted_applications) || '').split(',').map(s => [norm(s), 95, 'Impacted app']),
      [norm(d(t.cmdb_ci)), 90, 'CI'],
      [norm(d(t.business_service)), 90, 'Service'],
      [norm(d(t.service_offering)), 85, 'Service offering']
    ].filter(([s]) => s);
    const fieldsTxt = ' ' + exact.map(([s]) => s).join(' ') + ' ' + norm(d(t.cat_item)) + ' ';
    const text = ' ' + norm(d(t.short_description)) + ' ';
    let best = null;
    const offer = (a, score, why) => { if (!best || score > best.score) best = { app: a, score, why }; };
    for (const x of APPS_N) {
      for (const [s, sc, why] of exact) if (s === x.n) offer(x.a, sc, why);
      if (x.c.length >= 4 && (fieldsTxt.includes(' ' + x.c + ' ') || text.includes(' ' + x.c + ' '))) offer(x.a, 88, 'Clarity ID');
      if (x.n.length >= 4) {
        if (fieldsTxt.includes(' ' + x.n + ' ')) offer(x.a, 60 + Math.min(x.n.length, 25), 'Name in CI / service');
        else if (text.includes(' ' + x.n + ' ')) offer(x.a, 35 + Math.min(x.n.length, 25), 'Name in description');
      }
    }
    return best;
  }

  /* ── Data loaders ── */
  async function countByAssignee(tbl) {
    const q = loadQuery(tbl), out = new Map();
    try {   // Aggregate API: one call, grouped by assignee
      const j = await api(`/api/now/stats/${tbl}?sysparm_query=${enc(q)}&sysparm_count=true&sysparm_group_by=assigned_to`);
      (Array.isArray(j.result) ? j.result : []).forEach(r => {
        const g = (r.groupby_fields || [])[0];
        if (g && g.value) out.set(g.value, Number(r.stats && r.stats.count) || 0);
      });
    } catch (e) {   // fallback: fetch rows and count locally
      const rows = await table(tbl, q, 'assigned_to', 5000);
      rows.forEach(r => { const id = v(r.assigned_to); if (id) out.set(id, (out.get(id) || 0) + 1); });
    }
    return out;
  }

  async function loadMembers() {
    MEMBERS.clear();
    const names = [...new Set([...trGroups(), ...wlGroups()])];
    const rows = await table('sys_user_grmember', `group.nameIN${names.join(',')}^user.active=true`,
      'user,user.name,user.email,group.name', 2000);
    rows.forEach(r => {
      const id = v(r.user), g = String(d(r['group.name'])).toLowerCase();
      remember(id, d(r['user.name']), d(r['user.email']));
      if (!MEMBERS.has(g)) MEMBERS.set(g, new Set());
      MEMBERS.get(g).add(id);
    });
  }

  async function resolvePeople(people) {
    const mails = [...new Set(people.map(p => String(p.e || '').toLowerCase()).filter(e => e && !BYMAIL.has(e)))];
    for (let i = 0; i < mails.length; i += 50) {
      const rows = await table('sys_user', `active=true^emailIN${mails.slice(i, i + 50).join(',')}`, 'sys_id,name,email', 100);
      rows.forEach(r => remember(v(r.sys_id), d(r.name), d(r.email)));
    }
    const names = [...new Set(people.filter(p => !idOf(p)).map(p => String(p.n || '').replace(/\^/g, '').trim()).filter(Boolean))];
    for (let i = 0; i < names.length; i += 20) {
      const q = 'active=true^' + names.slice(i, i + 20).map((n, k) => (k ? '^OR' : '') + 'name=' + n).join('');
      const rows = await table('sys_user', q, 'sys_id,name,email', 100);
      rows.forEach(r => remember(v(r.sys_id), d(r.name), d(r.email)));
    }
  }

  /* ── Candidates + plan ── */
  function buildCands(x) {
    const mem = MEMBERS.get(String(d(x.t.assignment_group)).toLowerCase());
    const seen = new Set(), list = [];
    const add = (id, src) => {
      if (!id || seen.has(id)) return;
      seen.add(id);
      list.push({ id, src, member: mem ? mem.has(id) : null });
    };
    const team = x.m ? (x.m.app.team || []) : [];
    team.forEach(p => add(idOf(p), 'team'));
    x.unresolved = team.filter(p => !idOf(p)).map(p => p.n);
    (mem ? [...mem] : []).forEach(id => add(id, 'group'));
    x.cands = list;
  }

  /* Greedy balance: tickets in priority order; each pick adds +1 to that person's effective load.
     Excluded tickets and 🏖️ away people are ignored. */
  function plan() {
    const extra = new Map();
    const eff = (id) => total(id) + (extra.get(id) || 0);
    TR.forEach(x => {
      if (x.done || x.ex) return;
      if (!x.manual) {
        const team = x.cands.filter(c => c.src === 'team' && c.member !== false);
        const here = team.filter(c => !isAway(c.id));
        x.teamAll = team.length;
        x.awaySkipped = team.length - here.length;
        const pool = here.length ? here
          : (optOn(K.fb) ? x.cands.filter(c => c.src === 'group' && !isAway(c.id)) : []);
        const best = pool.slice().sort((a, b) =>
          (eff(a.id) - eff(b.id)) || (loadOf(a.id).inc - loadOf(b.id).inc) || name(a.id).localeCompare(name(b.id)))[0];
        x.pick = best ? best.id : '';
        x.basis = !best ? '' : here.length ? 'team' : 'group';
        x.poolSize = pool.length;
      }
      x.queued = x.pick ? (extra.get(x.pick) || 0) : 0;
      if (x.pick) extra.set(x.pick, (extra.get(x.pick) || 0) + 1);
    });
    PLANNED = extra;
  }

  /* Shown on the card and in confirm dialogs only – never written to the ticket */
  function reason(x) {
    if (!x.pick) return '';
    const l = loadOf(x.pick);
    const load = `${l.inc + l.sc} open (${l.inc} INC · ${l.sc} SCTASK)` +
      (x.queued ? `, +${x.queued} earlier in this triage batch` : '');
    if (x.manual) return `chosen manually; ${name(x.pick)} currently has ${load}` +
      (isAway(x.pick) ? ` – ⚠️ ${awayTxt(x.pick)}` : '');
    const app = x.m ? `"${x.m.app.name}"${x.m.app.clarity ? ` (Clarity ${x.m.app.clarity})` : ''}` : '';
    const skipped = x.awaySkipped ? `; skipped ${x.awaySkipped} who ${x.awaySkipped > 1 ? 'are' : 'is'} 🏖️ away` : '';
    if (x.basis === 'team')
      return `listed in the Application Support Team for ${app}; lowest workload of ${x.poolSize} available team member(s)${skipped} – ${load}`;
    const why = x.teamAll && x.awaySkipped === x.teamAll
      ? `the whole app support team for ${app} is 🏖️ away`
      : `no eligible app support team${app ? ` for ${app}` : ''}`;
    return `${why}; lowest workload in ${d(x.t.assignment_group)} – ${load}`;
  }

  /* ── Load everything ── */
  async function loadTriage() {
    TR_LOADED = true;
    AW_OPEN = '';
    compileEx();
    $('#trLinks').innerHTML = '';
    if (!trGroups().length) {
      $('#trStats').innerHTML = '';
      $('#wlList').innerHTML = '';
      $('#trList').innerHTML = '<div class="empty">👥 Set your queue + workload groups in ⚙️ to start triaging.</div>';
      openCfg();
      return;
    }
    $('#trList').innerHTML = LOADING;
    $('#trLog').innerHTML = '';
    TR_ERR = [];
    const tbls = Object.keys(QUEUES);
    const queues = Promise.all(tbls.map(tbl =>
      table(tbl, queueQuery(tbl), QUEUES[tbl].fields, 200)
        .then(rows => rows.map(t => ({ tbl, t, m: APPS_N.length ? matchTicket(t) : null })))
        .catch(e => { TR_ERR.push(`Queue (${QUEUES[tbl].label}): ${e.message}`); return []; })));
    const counts = Promise.all(tbls.map(tbl =>
      countByAssignee(tbl).catch(e => { TR_ERR.push(`Workload (${QUEUES[tbl].label}): ${e.message}`); return new Map(); })));
    const members = loadMembers().catch(e => { TR_ERR.push(`Group members: ${e.message} – "in group" checks disabled`); });

    const [qres, cnts] = await Promise.all([queues, counts, members]);
    LOAD = new Map();
    cnts[0].forEach((n, id) => LOAD.set(id, { inc: n, sc: 0 }));
    cnts[1].forEach((n, id) => LOAD.set(id, { inc: loadOf(id).inc, sc: n }));

    const pr = (x) => Number(v(x.t.priority)) || 9;
    TR = qres.flat().sort((a, b) => (pr(a) - pr(b)) ||
      String(v(a.t.sys_created_on)).localeCompare(String(v(b.t.sys_created_on))));
    TR.forEach(x => { x.ex = excludedBy(x); });

    const awayPeople = awayRules().map(parseAway).filter(a => a.ok && a.active).map(a => a.p);
    try { await resolvePeople([...TR.filter(x => !x.ex).flatMap(x => x.m ? (x.m.app.team || []) : []), ...awayPeople]); }
    catch (e) { TR_ERR.push('Resolving users: ' + e.message); }
    const missing = compileAway();
    if (missing.length) TR_ERR.push(`🏖️ Away list – not found in ServiceNow: ${missing.join(', ')}`);

    TR.forEach(buildCands);
    plan();
    const lk = (tbl, q, label) => `<a class="lnk" target="_blank" href="${BASE}/${tbl}_list.do?sysparm_query=${enc(q)}">${esc(label)}</a>`;
    $('#trLinks').innerHTML =
      `↗ Queue: ${lk('incident', queueQuery('incident'), 'INC')} · ${lk('sc_task', queueQuery('sc_task'), 'SCTASK')}` +
      ` │ Workload: ${lk('incident', loadQuery('incident'), 'INC')} · ${lk('sc_task', loadQuery('sc_task'), 'SCTASK')}`;
    renderTriage();
    stamp();
  }

  /* ── Render ── */
  const inFilter = (x) => TR_FILTER === 'all' || x.tbl === TR_FILTER;
  const visible = () => TR.map((x, i) => ({ x, i })).filter(({ x }) => !x.ex && inFilter(x));

  function updateApplyCount() {
    const n = visible().filter(({ x }) => !x.done && x.pick && x.sel !== false).length;
    $('#trApply').textContent = `🚀 Assign checked (${n})`;
    $('#trApply').disabled = !n;
  }

  function renderLoad() {
    const ids = new Set();
    wlGroups().forEach(g => (MEMBERS.get(g.toLowerCase()) || []).forEach(id => ids.add(id)));
    TR.filter(x => !x.ex).forEach(x => (x.cands || []).filter(c => c.src === 'team').forEach(c => ids.add(c.id)));
    AWAY.forEach((_, id) => ids.add(id));
    const rows = [...ids].map(id => ({ id, l: loadOf(id), p: PLANNED.get(id) || 0, a: isAway(id) }))
      .sort((a, b) => (a.a - b.a) || (a.l.inc + a.l.sc + a.p) - (b.l.inc + b.l.sc + b.p) || name(a.id).localeCompare(name(b.id)));
    const max = Math.max(1, ...rows.map(r => r.l.inc + r.l.sc + r.p));
    const pct = (n) => (n / max * 100).toFixed(1) + '%';
    const awayN = rows.filter(r => r.a).length;
    $('#wlSum').textContent = rows.length ? `· ${rows.length} people${awayN ? ` · 🏖️ ${awayN} away` : ''}` : '';
    $('#wlList').innerHTML = rows.length ? rows.map(r => `
      <div class="wl${r.a ? ' away' : ''}" title="${esc(name(r.id))}: ${r.l.inc} INC · ${r.l.sc} SCTASK${r.p ? ` · +${r.p} planned` : ''}${r.a ? ' · ' + esc(awayTxt(r.id)) : ''}">
        <button class="awb${r.a ? ' on' : ''}" data-awopen="wl|${esc(r.id)}" title="${r.a ? esc(awayTxt(r.id)) + ' – click to change / mark back' : 'Mark as away'}">🏖️</button>
        <span class="wln">${esc(name(r.id))}${r.a && AWAY.get(r.id) ? ` <span class="hint">→ ${esc(fmtDay(AWAY.get(r.id)))}</span>` : ''}</span>
        <div class="wlbar"><i class="a" style="width:${pct(r.l.inc)}"></i><i class="b" style="width:${pct(r.l.sc)}"></i><i class="c" style="width:${pct(r.p)}"></i></div>
        <span class="wlc">${r.l.inc + r.l.sc}${r.p ? ` <b>+${r.p}</b>` : ''}</span>
      </div>${AW_OPEN === 'wl|' + r.id ? awayPop(r.id) : ''}`).join('') : '<div class="hint">No team members loaded yet.</div>';
  }

  function trCard(x, i) {
    const { tbl, t, m } = x;
    const num = esc(d(t.number));
    const href = link(tbl, v(t.sys_id));
    if (x.done) {
      return `<div class="card done"><div class="tline"><a class="num" href="${href}" target="_blank">${num}</a>
        <span class="pill p4">✅ Assigned to ${esc(x.done)}</span></div>
        <div class="desc">${esc(d(t.short_description))}</div>
        ${x.warn ? `<div class="warn-t">⚠️ ${esc(x.warn)}</div>` : ''}</div>`;
    }
    const p = v(t.priority), sd = v(t.sla_due), sdT = toDate(sd);
    const pills = [
      ['🧩', d(t.cmdb_ci_business_app)], ['🖥️', d(t.cmdb_ci)], ['🛎️', d(t.business_service)],
      ['📦', d(t.cat_item)], ['👥', d(t.assignment_group)]
    ].filter(([, s]) => s).map(([ic, s]) => `<span class="pill">${ic} ${esc(s)}</span>`).join('');

    const byLoad = (a, b) => (isAway(a.id) - isAway(b.id)) || (total(a.id) - total(b.id)) || name(a.id).localeCompare(name(b.id));
    const team = x.cands.filter(c => c.src === 'team').sort(byLoad);
    const others = x.cands.filter(c => c.src === 'group').sort(byLoad);
    const opt = (c) => {
      const l = loadOf(c.id);
      return `<option value="${esc(c.id)}" ${c.id === x.pick ? 'selected' : ''}>${esc(name(c.id))} — ${l.inc + l.sc} (${l.inc} INC · ${l.sc} SC)` +
        `${isAway(c.id) ? ' 🏖️ ' + esc(awayTxt(c.id)) : ''}${c.member === false ? ' ⚠ not in group' : ''}</option>`;
    };
    const select = `<select class="pick" data-i="${i}">
        <option value="">— choose assignee —</option>
        ${team.length ? `<optgroup label="🎯 App support team">${team.map(opt).join('')}</optgroup>` : ''}
        ${others.length ? `<optgroup label="👥 Others in ${esc(d(t.assignment_group))}">${others.map(opt).join('')}</optgroup>` : ''}
      </select>`;

    const appNm = appNameOf(x);
    const outside = team.filter(c => c.member === false).length;
    const noTeam = m && !(m.app.team || []).length
      ? `<div class="warn-t">⚠️ This app has no Application Support Team in SharePoint.
           <button class="btn" data-exclude="${i}" title="Stop triaging this app">🚫 Exclude app</button></div>`
      : '';
    const warns = [
      x.err ? `❌ ${x.err}` : '',
      x.unresolved && x.unresolved.length ? `⚠️ Not found in ServiceNow: ${x.unresolved.join(', ')}` : '',
      outside ? `⚠️ ${outside} team member(s) aren't in ${d(t.assignment_group)} – change the group first if you want them.` : '',
      x.pick && isAway(x.pick) ? `🏖️ ${name(x.pick)} is ${awayTxt(x.pick)}` : ''
    ].filter(Boolean).map(w => `<div class="warn-t">${esc(w)}</div>`).join('') + noTeam;

    const appLine = m
      ? `<details class="appd"><summary>🎯 <b>${esc(m.app.name)}</b>
           <span class="pill ${m.score >= 85 ? 'p4' : 'p3'}">${m.score >= 85 ? '✔' : '≈'} ${esc(m.why)}</span>
           ${m.app.coverage ? `<span class="pill">${esc(m.app.coverage)}</span>` : ''}
           <span class="hint">· details</span></summary>${appCard(m.app)}</details>`
      : `<div class="nomatch">🤔 No app match${APPS.length ? '' : ' – sync the app list (🔄) for team-based picks'}
           <button class="btn" data-exclude="${i}" title="Skip tickets like this">🚫 Exclude</button></div>`;

    const awKey = x.pick ? `c${i}|${x.pick}` : '';
    return `<div class="card">
      <div style="display:flex;justify-content:space-between;gap:8px;align-items:center">
        <div class="tline">
          <input type="checkbox" class="trck" data-i="${i}" ${x.pick && x.sel !== false ? 'checked' : ''} ${x.pick ? '' : 'disabled'}>
          <a class="num" href="${href}" target="_blank">${num}</a>
          ${p ? `<span class="pill p${esc(p)}">P${esc(p)}</span>` : ''}
          <span class="pill">${esc(QUEUES[tbl].short)}</span>
          <span class="pill">${esc(d(t.state))}</span>
          ${sdT ? `<span class="pill ${sdT < Date.now() ? 'p1' : ''}">⏱️ ${esc(dueIn(sd))}</span>` : ''}
        </div>
        <div class="ago">🕒 ${esc(ago(v(t.sys_created_on)))}</div>
      </div>
      <div class="desc" title="${esc(d(t.short_description))}">${esc(d(t.short_description) || '(no short description)')}</div>
      <div class="meta">${pills}</div>
      ${appLine}
      <div class="rec">
        <div class="reclbl">👉 ${x.manual ? 'Your pick' : 'Recommended assignee'}</div>
        <div class="toolbar" style="margin:0">
          ${select}
          <button class="btn sm primary" data-assign="${i}" ${x.pick ? '' : 'disabled'}>✅ Assign</button>
          <button class="btn sm" data-take="${i}" title="Assign to me">🙋 Me</button>
          ${x.pick ? `<button class="btn sm" data-awopen="${esc(awKey)}" title="${esc(name(x.pick))} is out? Mark away">🏖️</button>` : ''}
          <button class="btn sm" data-exclude="${i}" title="Exclude ${appNm ? '&quot;' + esc(appNm) + '&quot;' : 'tickets like this'}">🚫</button>
        </div>
        ${awKey && AW_OPEN === awKey ? awayPop(x.pick) : ''}
        <div class="hint">${x.pick ? '💡 ' + esc(reason(x)) : 'No recommendation – pick someone manually.'}</div>
        ${warns}
      </div>
    </div>`;
  }

  function renderSkipped() {
    const rows = TR.filter(x => x.ex && !x.done && inFilter(x));
    if (!rows.length) return '';
    const groups = new Map();
    rows.forEach(x => { if (!groups.has(x.ex)) groups.set(x.ex, []); groups.get(x.ex).push(x); });
    return `<details class="sec" id="skipSec" style="margin-top:12px" ${SKIP_OPEN ? 'open' : ''}>
      <summary>🙈 Skipped – excluded (${rows.length})</summary>` +
      [...groups].map(([rule, list]) => `
        <div class="exhdr">
          <span>🚫 <b>${esc(rule)}</b> <span class="hint">· ${list.length} ticket(s)</span></span>
          <button class="btn sm" data-include="${esc(rule)}">↩ Triage again</button>
        </div>` +
        list.map(x => `<div class="skip">
          <a class="num" href="${link(x.tbl, v(x.t.sys_id))}" target="_blank">${esc(d(x.t.number))}</a>
          <span class="pill">${esc(QUEUES[x.tbl].short)}</span>
          <span class="desc" title="${esc(d(x.t.short_description))}">${esc(d(x.t.short_description))}</span>
        </div>`).join('')
      ).join('') + '</details>';
  }

  function renderTriage() {
    const open = TR.filter(x => !x.done && !x.ex);
    const skipped = TR.filter(x => !x.done && x.ex).length;
    const cnt = (k) => open.filter(x => x.tbl === k).length;
    const hot = open.filter(x => ['1', '2'].includes(v(x.t.priority))).length;
    const rec = open.filter(x => x.pick).length;
    $('#trStats').innerHTML =
      chip(open.length, 'Unassigned', open.length ? 'amber' : 'green') +
      chip(cnt('incident'), '🚨 Incidents') +
      chip(cnt('sc_task'), '📦 SC Tasks') +
      chip(hot, '🔥 P1 / P2', hot ? 'red' : 'green') +
      chip(`${rec}/${open.length}`, '👉 Recommended', rec === open.length ? 'green' : 'amber') +
      (skipped ? chip(skipped, '🙈 Skipped', 'mute') : '') +
      (AWAY.size ? chip(AWAY.size, '🏖️ Away', 'mute') : '');
    $('#bdgR').textContent = open.length;
    $('#bdgR').classList.toggle('red', hot > 0);
    $$('#trSeg button').forEach(b => b.classList.toggle('on', b.dataset.f === TR_FILTER));
    const rows = visible();
    $('#trList').innerHTML =
      TR_ERR.map(e => `<div class="hint err" style="margin-bottom:8px">⚠️ ${esc(e)}</div>`).join('') +
      (rows.length ? rows.map(({ x, i }) => trCard(x, i)).join('')
        : `<div class="empty">🎉 Queue is clear${skipped ? ' – only excluded tickets left' : ' – nothing unassigned'}.</div>`) +
      renderSkipped();
    const ss = $('#skipSec');
    if (ss) ss.addEventListener('toggle', () => { SKIP_OPEN = ss.open; });
    updateApplyCount();
    renderLoad();
  }

  /* ── Actions ── */
  /* KPI: incidents must land in Work in Progress. The state can only be set while the ticket is yours,
     so the order is: assign to me → set WIP → re-assign to the pick. SC Tasks: just set Assigned to. */
  const WIP = { incident: '9' };
  const howNote = (list) => list.some(x => WIP[x.tbl] && String(v(x.t.state)) !== WIP[x.tbl])
    ? 'Incidents: assigned to you → set to Work in Progress → re-assigned to the pick. No work notes.'
    : 'Only "Assigned to" is changed – no work notes.';

  async function assignOne(x, uid) {
    const id = v(x.t.sys_id), wip = WIP[x.tbl];
    x.warn = '';
    if (!wip || String(v(x.t.state)) === wip) {
      await patchRecord(x.tbl, id, { assigned_to: uid });
    } else {
      const me = await ensureUid();
      let step = 'assigning it to you';
      try {
        await patchRecord(x.tbl, id, { assigned_to: me });
        step = 'setting Work in Progress';
        await patchRecord(x.tbl, id, { state: wip });
        if (uid !== me) {
          step = `re-assigning it to ${name(uid)}`;
          const r = await patchRecord(x.tbl, id, { assigned_to: uid });
          const st = String((r && r.result && r.result.state) || '');
          if (st && st !== wip) x.warn = `State is ${st}, not Work in Progress, after the hand-over – a ServiceNow rule may have reset it.`;
        }
      } catch (e) {
        throw new Error(`Failed while ${step}: ${e.message}` +
          (step === 'assigning it to you' ? '' : ' – ⚠️ the ticket is currently assigned to YOU, finish it in the form'));
      }
    }
    x.done = name(uid);
    x.err = '';
    const l = loadOf(uid);
    LOAD.set(uid, { inc: l.inc + (x.tbl === 'incident' ? 1 : 0), sc: l.sc + (x.tbl === 'incident' ? 0 : 1) });
  }

  $('#trList').addEventListener('change', (e) => {
    if (onAwayChange(e)) return;
    const s = e.target.closest('.pick'), c = e.target.closest('.trck');
    if (s) {
      const x = TR[+s.dataset.i];
      x.pick = s.value;
      x.manual = true;
      AW_OPEN = '';
      plan();
      renderTriage();
    }
    if (c) { TR[+c.dataset.i].sel = c.checked; updateApplyCount(); }
  });

  $('#trList').addEventListener('click', async (e) => {
    if (onAwayClick(e)) return;
    const a = e.target.closest('[data-assign]'), tk = e.target.closest('[data-take]');
    const ex = e.target.closest('[data-exclude]'), inc = e.target.closest('[data-include]');

    if (ex) {
      const x = TR[+ex.dataset.exclude];
      const guess = appNameOf(x) || `desc:*${String(d(x.t.short_description)).split(/\s+/).slice(0, 6).join(' ')}*`;
      const raw = (prompt('🚫 Exclude rule – edit if needed\n(* = wildcard · desc: = match short description)', guess) || '').trim();
      if (!raw) return;
      const r = ruleObj(raw);
      if (!r.ok) { alert('That rule would hide everything 🙈'); return; }
      const same = TR.filter(y => !y.done && !y.ex && ruleHits(r, y)).length;
      if (!confirm(`🚫 Exclude "${raw}"?\n\n${same} ticket(s) in the current queue will move to 🙈 Skipped.\nUndo any time with "↩ Triage again" or in ⚙️.`)) return;
      saveEx([...exRules(), raw]);
      applyEx();
      return;
    }
    if (inc) {
      const rule = inc.dataset.include;
      saveEx(exRules().filter(r => r !== rule));
      applyEx();
      return;
    }
    if (a && !a.disabled) {
      const x = TR[+a.dataset.assign];
      if (!x.pick) return;
      const awayLine = isAway(x.pick) ? `\n\n🏖️ Heads-up: ${name(x.pick)} is ${awayTxt(x.pick)}.` : '';
      if (!confirm(`Assign ${d(x.t.number)} to ${name(x.pick)}?\n\nWhy: ${reason(x)}${awayLine}\n\n${howNote([x])}`)) return;
      a.disabled = true;
      try { await assignOne(x, x.pick); } catch (err) { x.err = err.message; }
      plan();
      renderTriage();
    }
    if (tk && !tk.disabled) {
      const x = TR[+tk.dataset.take];
      tk.disabled = true;
      try {
        const me = await ensureUid();
        if (!USERS.has(me)) remember(me, 'you', '');
        await assignOne(x, me);
        loadTickets();
        loadSla();
      } catch (err) { x.err = err.message; }
      plan();
      renderTriage();
    }
  });

  /* 🏖️ quick presets from the Team workload list */
  $('#wlList').addEventListener('click', onAwayClick);
  $('#wlList').addEventListener('change', onAwayChange);

  $('#trApply').addEventListener('click', async () => {
    const list = visible().filter(({ x }) => !x.done && x.pick && x.sel !== false).map(({ x }) => x);
    if (!list.length) return;
    const summary = list.slice(0, 25).map(x => `${d(x.t.number)} → ${name(x.pick)}${isAway(x.pick) ? ' 🏖️' : ''}`).join('\n') +
      (list.length > 25 ? `\n…and ${list.length - 25} more` : '');
    if (!confirm(`Assign ${list.length} ticket(s)?\n\n${summary}\n\n${howNote(list)}`)) return;
    const btn = $('#trApply');
    btn.disabled = true;
    $('#trLog').innerHTML = '';
    const log = (html) => $('#trLog').insertAdjacentHTML('beforeend', `<div>${html}</div>`);
    const jobs = list.map(x => ({ x, uid: x.pick }));   // freeze picks before loads change
    let ok = 0;
    for (const { x, uid } of jobs) {
      try { await assignOne(x, uid); ok++; log(`✅ <b>${esc(d(x.t.number))}</b> → ${esc(name(uid))}${x.warn ? ' ⚠️ ' + esc(x.warn) : ''}`); }
      catch (err) { x.err = err.message; log(`❌ <b>${esc(d(x.t.number))}</b> — ${esc(err.message)}`); }
    }
    log(`${ok === jobs.length ? '🏁' : '⚠️'} <b>Done</b> — ${ok}/${jobs.length} assigned`);
    if (UID && jobs.some(j => j.uid === UID)) { loadTickets(); loadSla(); }
    plan();
    renderTriage();
  });

  $('#trSeg').addEventListener('click', (e) => {
    const b = e.target.closest('[data-f]'); if (!b) return;
    TR_FILTER = b.dataset.f;
    renderTriage();
  });
  $('#trAll').addEventListener('change', (e) => {
    visible().forEach(({ x }) => { if (!x.done && x.pick) x.sel = e.target.checked; });
    renderTriage();
  });
  $('#trReset').addEventListener('click', () => { TR.forEach(x => { x.manual = false; }); plan(); renderTriage(); });
  $('#trLoad').addEventListener('click', loadTriage);

  $('#appSearch').addEventListener('input', (e) => {
    const raw = e.target.value.trim(), q = norm(raw);
    if (q.length < 2) { $('#appResults').innerHTML = ''; return; }
    if (!APPS.length) { $('#appResults').innerHTML = '<div class="hint">Sync the app catalog first 🔄</div>'; return; }
    const hits = APPS.filter(a => norm(a.name).includes(q) || String(a.clarity || '').includes(raw)).slice(0, 6);
    $('#appResults').innerHTML = hits.length ? hits.map(a => appCard(a)).join('') : '<div class="hint">No app matches 🤷</div>';
  });

  /* ───────────── Public handle + boot ───────────── */
  window.__SNU = {
    version: VERSION,
    toggle() { host.style.display = host.style.display === 'none' ? '' : 'none'; },
    destroy
  };

  loadTickets();
  loadSla();
  if (trGroups().length) loadTriage();
})();
