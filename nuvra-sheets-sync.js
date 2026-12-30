/**
 * Universal 2-Way Google Sheets Sync + Industry Smart Assistant Kit (0 AI Credits)
 * Mounts cleanly into ALL 14 standalone vertical SaaS systems:
 * ClinicOS, FitPass, DairyFlow, FactoryOS, ShopFlow, DirectStay, PropDesk,
 * BuildQuote, MenuFlow, FurniCatalog, PulseCRM, GlowBook, AutoHub, EduEnroll.
 */
(function (global) {
  function getAppsScriptCode(appName, sheetTabs) {
    const tabsJson = JSON.stringify(sheetTabs || ['Data']);
    return `// ============================================================
// ${appName} — Free Google Sheets 2-Way Cloud Sync Bridge
// 1. Open your Google Sheet -> Extensions -> Apps Script
// 2. Paste this code -> Save -> Deploy -> New deployment -> Web app
// 3. Execute as: Me | Who has access: Anyone -> Copy Web App URL
// ============================================================
const TABS = ${tabsJson};

function getOrCreateSheet(ss, name) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}

function doGet(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const meta = getOrCreateSheet(ss, '_CLOUD_STATE');
  const raw = meta.getRange('A1').getValue();
  return ContentService.createTextOutput(raw || '{"ok":true,"empty":true}')
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const payload = JSON.parse(e.postData.contents || '{}');
  const meta = getOrCreateSheet(ss, '_CLOUD_STATE');
  meta.getRange('A1').setValue(JSON.stringify({ ok: true, updatedAt: new Date().toISOString(), state: payload.state }));

  if (payload.tables) {
    Object.keys(payload.tables).forEach(function(tabName) {
      const rows = payload.tables[tabName];
      if (!rows || !rows.length) return;
      const sh = getOrCreateSheet(ss, tabName);
      sh.clearContents();
      const headers = Object.keys(rows[0]);
      const values = [headers].concat(rows.map(function(r) {
        return headers.map(function(h) {
          const v = r[h];
          return typeof v === 'object' ? JSON.stringify(v) : (v === undefined || v === null ? '' : v);
        });
      }));
      sh.getRange(1, 1, values.length, headers.length).setValues(values);
      sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    });
  }
  return ContentService.createTextOutput(JSON.stringify({ ok: true, syncedAt: new Date().toISOString() }))
    .setMimeType(ContentService.MimeType.JSON);
}`;
  }

  class SheetsSyncClient {
    constructor(appKey, appName, tabNames) {
      this.appKey = appKey;
      this.appName = appName;
      this.tabNames = tabNames;
      this.urlKey = `${appKey}_gsheet_url`;
      this.lastSyncKey = `${appKey}_gsheet_last`;
    }
    getUrl() { return localStorage.getItem(this.urlKey) || ''; }
    setUrl(url) { localStorage.setItem(this.urlKey, (url || '').trim()); }
    getLastSync() { return localStorage.getItem(this.lastSyncKey) || 'لم تتم المزامنة بعد'; }
    getScript() { return getAppsScriptCode(this.appName, this.tabNames); }

    async push(state, tables) {
      const url = this.getUrl();
      if (!url) throw new Error('الرجاء لصق رابط Google Apps Script Web App أولاً');
      await fetch(url, {
        method: 'POST',
        mode: 'no-cors',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({ app: this.appName, state, tables })
      });
      const ts = new Date().toLocaleString('ar-EG');
      localStorage.setItem(this.lastSyncKey, ts);
      return { ok: true, syncedAt: ts };
    }

    async pull() {
      const url = this.getUrl();
      if (!url) throw new Error('الرجاء لصق رابط Google Apps Script Web App أولاً');
      const r = await fetch(url);
      const data = await r.json();
      if (data && data.state) {
        const ts = new Date().toLocaleString('ar-EG');
        localStorage.setItem(this.lastSyncKey, ts);
        return data.state;
      }
      throw new Error('الشيت فارغ حالياً — اضغط رفع البيانات أولاً');
    }

    exportCsv(filename, rows) {
      if (!rows || !rows.length) return;
      const headers = Object.keys(rows[0]);
      const esc = v => `"${String(v == null ? '' : (typeof v === 'object' ? JSON.stringify(v) : v)).replace(/"/g, '""')}"`;
      const csv = '\uFEFF' + headers.join(',') + '\n' + rows.map(r => headers.map(h => esc(r[h])).join(',')).join('\n');
      const a = document.createElement('a');
      a.href = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8' }));
      a.download = filename;
      a.click();
    }
  }

  function snapshotLocalStorage(prefixHint) {
    const out = {};
    const tables = {};
    for (let i = 0; i < localStorage.length; i++) {
      const k = localStorage.key(i);
      if (!k || k.endsWith('_gsheet_url') || k.endsWith('_gsheet_last')) continue;
      if (prefixHint && !k.includes(prefixHint) && localStorage.length > 6) continue;
      try {
        const parsed = JSON.parse(localStorage.getItem(k));
        out[k] = parsed;
        if (Array.isArray(parsed) && parsed.length && typeof parsed[0] === 'object') {
          tables[k.slice(0, 28)] = parsed;
        } else if (parsed && typeof parsed === 'object') {
          Object.keys(parsed).forEach(sub => {
            if (Array.isArray(parsed[sub]) && parsed[sub].length && typeof parsed[sub][0] === 'object') {
              tables[sub.slice(0, 28)] = parsed[sub];
            }
          });
        }
      } catch {}
    }
    return { state: out, tables };
  }

  function generateSmartInsights(slug, snap) {
    const alerts = [];
    const tables = snap.tables || {};
    const allArrays = Object.entries(tables);
    const totalRecords = allArrays.reduce((s, [, arr]) => s + arr.length, 0);

    if (slug === 'fit-pass' && tables.members) {
      const exp = tables.members.filter(m => m.daysLeft > 0 && m.daysLeft <= 7);
      const dead = tables.members.filter(m => m.daysLeft <= 0);
      if (exp.length) alerts.push({ level: 'warn', text: `🔥 ${exp.length} عضو تنتهي اشتراكاتهم خلال 7 أيام — أرسل لهم عرض التجديد عبر واتساب الآن لرفع الإيراد.` });
      if (dead.length) alerts.push({ level: 'danger', text: `⛔ ${dead.length} اشتراك منتهي — البوابة ستحظر الدخول تلقائياً حتى التجديد.` });
      if (tables.classes) {
        const full = tables.classes.filter(c => c.booked >= c.cap);
        if (full.length) alerts.push({ level: 'ok', text: `⚡ كلاس "${full[0].name}" مكتمل السعة (${full[0].booked}/${full[0].cap}) — يُنصح بفتح موعد إضافي.` });
      }
    } else if (slug === 'dairy-erp') {
      const st = Object.values(snap.state || {})[0] || {};
      if (typeof st.milkTank === 'number' && st.milkTank < 350) alerts.push({ level: 'danger', text: `🥛 رصيد تانك اللبن الخام منخفض (${st.milkTank} لتر) — اطلب توريدة مزرعة قبل وردية الصباح.` });
      if (tables.coldStock) {
        const soon = tables.coldStock.filter(c => (new Date(c.expDate) - new Date()) / 86400000 <= 10);
        if (soon.length) alerts.push({ level: 'warn', text: `❄️ ${soon.length} باتش في الثلاجة يقترب من انتهاء الصلاحية (FEFO) — حمّله أولاً على عربية التوزيع!` });
      }
      if (tables.shops) {
        const due = tables.shops.reduce((s, x) => s + Math.max(0, (x.totalBought || 0) - (x.paid || 0)), 0);
        if (due > 0) alerts.push({ level: 'warn', text: `💰 إجمالي الآجل المتبقي عند المحلات: ${due.toLocaleString()} جنيه — تابع التحصيل في خط سير اليوم.` });
      }
    } else if (slug === 'factory-os' && tables.workOrders) {
      const running = tables.workOrders.filter(w => w.status === 'RUNNING').length;
      alerts.push({ level: 'ok', text: `⚙️ يوجد ${running} أمر تشغيل نشط على خطوط الإنتاج حالياً — راقب نسبة الهالك وجودة ISO 9001.` });
      alerts.push({ level: 'warn', text: `📦 تنبيه MRP: تحقق من أرصدة الخامات قبل إطلاق أوامر تشغيل جديدة لتجنب توقف الخط.` });
    }

    if (!alerts.length) {
      alerts.push({ level: 'ok', text: `✅ النظام يعمل بكفاءة — تم رصد ${totalRecords} سجل نشط جاهز للمزامنة الفورية مع Google Sheets.` });
      alerts.push({ level: 'warn', text: `☁️ نصيحة تشغيلية: اربط Google Sheet الخاص بنشاطك لحفظ نسخة سحابية تلقائية ومشاركة البيانات بين الموبايل والكمبيوتر مجاناً.` });
    }
    return alerts;
  }

  function mount(config) {
    if (typeof document === 'undefined' || document.getElementById('nckFab')) return;
    const slug = (config && config.slug) || 'app';
    const name = (config && config.name) || document.title.split('—')[0].trim();
    const accent = (config && config.accent) || '#0D9488';
    const prefix = (config && config.storagePrefix) || '';
    const client = new SheetsSyncClient(slug, name, (config && config.tabs) || ['Records']);

    const css = document.createElement('style');
    css.textContent = `
      .nck-bar{position:fixed;bottom:18px;inset-inline-start:18px;z-index:85;display:flex;gap:8px;flex-wrap:wrap;font-family:'Cairo',system-ui,sans-serif}
      .nck-btn{border:1.5px solid ${accent};background:#0F172A;color:#F8FAFC;border-radius:99px;padding:9px 15px;font-family:inherit;font-size:12px;font-weight:800;cursor:pointer;box-shadow:0 10px 26px rgba(0,0,0,.32);display:inline-flex;align-items:center;gap:6px;transition:transform .15s}
      .nck-btn:hover{transform:translateY(-2px)}
      .nck-btn.sheets{background:${accent};color:#0B1120;border-color:#fff}
      .nck-modal{display:none;position:fixed;inset:0;z-index:1160;background:rgba(9,12,16,.72);backdrop-filter:blur(6px);align-items:center;justify-content:center;padding:16px;font-family:'Cairo',system-ui,sans-serif;direction:rtl}
      .nck-modal.open{display:flex}
      .nck-card{background:#FFFFFF;color:#0F172A;border:2px solid ${accent};border-radius:18px;width:760px;max-width:96vw;max-height:90vh;overflow-y:auto;padding:20px;box-shadow:0 24px 60px rgba(0,0,0,.4)}
      .nck-tabs{display:flex;gap:6px;margin:12px 0 14px;border-bottom:1px solid #E2E8F0;padding-bottom:10px;flex-wrap:wrap}
      .nck-tab{padding:7px 13px;border-radius:9px;border:1px solid #CBD5E1;background:#F8FAFC;color:#0F172A;font-family:inherit;font-size:12px;font-weight:800;cursor:pointer}
      .nck-tab.active{background:#0F172A;color:#fff;border-color:${accent}}
      .nck-alert{padding:11px 13px;border-radius:11px;border-inline-start:4px solid ${accent};background:#F8FAFC;margin-bottom:8px;font-size:12px;font-weight:700}
      .nck-alert.warn{border-inline-start-color:#D97706;background:#FFFBEB;color:#92400E}
      .nck-alert.danger{border-inline-start-color:#DC2626;background:#FEF2F2;color:#991B1B}
      .nck-pre{background:#0F172A;color:#E2E8F0;padding:12px;border-radius:10px;font-size:11px;overflow:auto;max-height:200px;direction:ltr;text-align:left}
      .nck-inp{width:100%;padding:9px 11px;border-radius:9px;border:1px solid #CBD5E1;font-family:inherit;font-size:12px;margin:6px 0 10px}
      .nck-act{padding:8px 13px;border-radius:9px;border:0;background:#0F172A;color:#fff;font-family:inherit;font-size:12px;font-weight:800;cursor:pointer}
      .nck-act.acc{background:${accent};color:#0B1120}
    `;
    document.head.appendChild(css);

    const bar = document.createElement('div');
    bar.id = 'nckFab';
    bar.className = 'nck-bar';
    bar.innerHTML = `<button type="button" class="nck-btn" id="nckOpenAssist">🧠 المساعد الذكي</button><button type="button" class="nck-btn sheets" id="nckOpenSheets">📊 ربط Google Sheets</button>`;
    document.body.appendChild(bar);

    const modal = document.createElement('div');
    modal.className = 'nck-modal';
    modal.innerHTML = `<div class="nck-card">
      <div style="display:flex;justify-content:space-between;align-items:center">
        <b style="font-size:16px">⚡ ${name} — المساعد الذكي ومزامنة Google Sheets</b>
        <button type="button" id="nckClose" style="border:1px solid #CBD5E1;background:#F8FAFC;border-radius:8px;width:32px;height:32px;cursor:pointer;font-weight:900">✕</button>
      </div>
      <div class="nck-tabs">
        <button type="button" class="nck-tab active" data-t="assist">🧠 المساعد التشغيلي الذكي (0 AI Credits)</button>
        <button type="button" class="nck-tab" data-t="sheets">📊 مزامنة Google Sheets الحية (2-Way Sync)</button>
      </div>
      <div id="nckBody"></div>
    </div>`;
    document.body.appendChild(modal);

    let tab = 'assist';
    function render() {
      const body = modal.querySelector('#nckBody');
      const snap = snapshotLocalStorage(prefix);
      if (tab === 'assist') {
        const insights = generateSmartInsights(slug, snap);
        const tabNames = Object.keys(snap.tables);
        body.innerHTML = insights.map(i => `<div class="nck-alert ${i.level}">${i.text}</div>`).join('') +
          `<div style="margin-top:12px;display:flex;gap:8px;flex-wrap:wrap">
            <button type="button" class="nck-act acc" id="nckGoSheets">☁️ مزامنة البيانات مع Google Sheets الآن</button>
            ${tabNames.length ? `<button type="button" class="nck-act" id="nckExpCsv">⬇️ تصدير Excel / CSV (${tabNames[0]})</button>` : ''}
          </div>`;
        body.querySelector('#nckGoSheets').onclick = () => { tab = 'sheets'; syncTabs(); render(); };
        const csvBtn = body.querySelector('#nckExpCsv');
        if (csvBtn) csvBtn.onclick = () => client.exportCsv(`${slug}-${tabNames[0]}.csv`, snap.tables[tabNames[0]]);
      } else {
        body.innerHTML = `
          <div style="font-size:12px;color:#475569;margin-bottom:8px">اربط هذا النظام بشيت Google Sheets الخاص بك مجاناً (0 جنيه استضافة) لمزامنة كل الأجهزة تلقائياً:</div>
          <input class="nck-inp" id="nckUrl" value="${client.getUrl()}" placeholder="https://script.google.com/macros/s/.../exec" />
          <div style="display:flex;gap:8px;flex-wrap:wrap;margin-bottom:10px">
            <button type="button" class="nck-act" id="nckSave">حفظ الرابط</button>
            <button type="button" class="nck-act acc" id="nckPush">☁️ رفع البيانات للشيت الآن</button>
            <button type="button" class="nck-act" id="nckPull">⬇️ سحب من الشيت</button>
            <button type="button" class="nck-act" id="nckCopy">📋 نسخ كود Apps Script</button>
          </div>
          <div id="nckStatus" style="font-size:12px;font-weight:800;color:#0F766E;margin-bottom:8px">آخر مزامنة: ${client.getLastSync()}</div>
          <pre class="nck-pre">${client.getScript().replace(/</g, '&lt;')}</pre>`;
        body.querySelector('#nckSave').onclick = () => { client.setUrl(body.querySelector('#nckUrl').value); body.querySelector('#nckStatus').textContent = '✅ تم حفظ رابط الشيت بنجاح'; };
        body.querySelector('#nckCopy').onclick = () => { navigator.clipboard?.writeText(client.getScript()); body.querySelector('#nckStatus').textContent = '📋 تم نسخ كود Google Apps Script — الصقه في الشيت > Extensions > Apps Script'; };
        body.querySelector('#nckPush').onclick = async () => {
          try {
            client.setUrl(body.querySelector('#nckUrl').value);
            const r = await client.push(snap.state, snap.tables);
            body.querySelector('#nckStatus').textContent = '✅ تمت المزامنة مع Google Sheets: ' + r.syncedAt;
          } catch (e) { body.querySelector('#nckStatus').textContent = '⚠️ ' + e.message; }
        };
        body.querySelector('#nckPull').onclick = async () => {
          try {
            client.setUrl(body.querySelector('#nckUrl').value);
            const remote = await client.pull();
            Object.entries(remote || {}).forEach(([k, v]) => localStorage.setItem(k, JSON.stringify(v)));
            body.querySelector('#nckStatus').textContent = '✅ تم سحب البيانات — جاري تحديث الصفحة...';
            setTimeout(() => location.reload(), 800);
          } catch (e) { body.querySelector('#nckStatus').textContent = '⚠️ ' + e.message; }
        };
      }
    }

    function syncTabs() {
      modal.querySelectorAll('.nck-tab').forEach(b => b.classList.toggle('active', b.dataset.t === tab));
    }
    bar.querySelector('#nckOpenAssist').onclick = () => { tab = 'assist'; syncTabs(); modal.classList.add('open'); render(); };
    bar.querySelector('#nckOpenSheets').onclick = () => { tab = 'sheets'; syncTabs(); modal.classList.add('open'); render(); };
    modal.querySelector('#nckClose').onclick = () => modal.classList.remove('open');
    modal.onclick = e => { if (e.target === modal) modal.classList.remove('open'); };
    modal.querySelectorAll('.nck-tab').forEach(b => b.onclick = () => { tab = b.dataset.t; syncTabs(); render(); });
  }

  global.SheetsSyncClient = SheetsSyncClient;
  global.NuvraCloudKit = { mount };
})(typeof window !== 'undefined' ? window : globalThis);
