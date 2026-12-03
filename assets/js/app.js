/* Pillai & Sons — Employee Media Portal (front-end, hosted on GitHub Pages).
 * Talks to the Google Apps Script API in apps-script/ through the address in assets/js/config.js.
 */
(function () {
  'use strict';

  /* ================= helpers ================= */
  var S = { token: null, user: null, locations: [], categories: [], today: '', limits: {}, queue: [], uploading: false, admin: null };
  var directUploads = true;  // set to false if the browser cannot reach Google Drive directly
  var $ = function (id) { return document.getElementById(id); };
  // The address staff are given for the portal (shown in WhatsApp messages and the new-logins list).
  var PORTAL_LINK = (window.PORTAL_CONFIG || {}).PORTAL_LINK || location.href.split(/[?#]/)[0];
  var esc = function (s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); };
  var fmtMB = function (b) { if (b < 1048576) return Math.max(1, Math.round(b / 1024)) + ' KB'; return b >= 1073741824 ? (b / 1073741824).toFixed(2) + ' GB' : (b / 1048576).toFixed(b < 10485760 ? 1 : 0) + ' MB'; };
  var MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  var niceDate = function (d) { return d ? Number(d.slice(8, 10)) + ' ' + MONTHS[Number(d.slice(5, 7)) - 1] + ' ' + d.slice(0, 4) : ''; };
  var addDays = function (d, n) { var t = new Date(d + 'T00:00:00Z'); t.setUTCDate(t.getUTCDate() + n); return t.toISOString().slice(0, 10); };
  var timeIST = function (iso) { try { return new Date(iso).toLocaleString('en-IN', { timeZone: 'Asia/Kolkata', day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit' }); } catch (e) { return iso; } };
  var sleep = function (ms) { return new Promise(function (r) { setTimeout(r, ms); }); };
  var store = {
    get: function (k) { try { return window.localStorage.getItem(k); } catch (e) { return null; } },
    set: function (k, v) { try { window.localStorage.setItem(k, v); } catch (e) {} },
    del: function (k) { try { window.localStorage.removeItem(k); } catch (e) {} }
  };

  /** Sends one request to the portal's Google Apps Script API (see assets/js/config.js). */
  function run(fn) {
    var args = Array.prototype.slice.call(arguments, 1);
    var url = (window.PORTAL_CONFIG || {}).API_URL || '';
    if (!/^https:\/\/script\.google\.com\/macros\/s\/.+\/exec$/.test(url) || /PASTE_/.test(url)) {
      return Promise.reject(new Error('The portal is not connected yet. Put the Apps Script Web app address in assets/js/config.js.'));
    }
    return fetch(url, {
      method: 'POST',
      // text/plain keeps this a "simple" request, so the browser does not need a CORS pre-check
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ action: fn, args: args }),
      redirect: 'follow'
    }).then(function (res) {
      if (!res.ok) throw new Error('Network error (' + res.status + '). Please try again.');
      return res.json().catch(function () { throw new Error('The server sent an unexpected reply. Please try again.'); });
    }, function () {
      throw new Error('No connection to the server. Check your internet and try again.');
    }).then(function (j) {
      if (!j || !j.ok) throw new Error((j && j.error) || 'Something went wrong.');
      return j.data;
    });
  }
  /** Calls that need a login; handles expired sessions in one place. */
  function api(fn) {
    var args = [fn, S.token].concat(Array.prototype.slice.call(arguments, 1));
    return run.apply(null, args).catch(function (e) {
      if (/SESSION_EXPIRED/.test(e.message)) { sessionExpired(); throw new Error('Your session has expired. Please sign in again.'); }
      throw e;
    });
  }
  function cleanErr(e) { return String(e && e.message || e).replace(/^Exception:\s*/, '').replace(/^Error:\s*/, ''); }

  function note(el, type, html) { $(el).innerHTML = html ? '<div class="note note--' + type + '">' + html + '</div>' : ''; }
  var toastT;
  function toast(msg) { var t = $('toast'); t.textContent = msg; t.classList.remove('hidden'); clearTimeout(toastT); toastT = setTimeout(function () { t.classList.add('hidden'); }, 3500); }
  function busy(btn, on, label) {
    if (on) { btn.dataset.label = btn.innerHTML; btn.disabled = true; btn.innerHTML = '<span class="spinner"></span>' + (label || ''); }
    else { btn.disabled = false; if (btn.dataset.label) btn.innerHTML = btn.dataset.label; }
  }
  function loading(el, text) { $(el).innerHTML = '<div class="loading"><span class="spinner spinner--dark"></span>' + esc(text || 'Loading…') + '</div>'; }
  function show(view) { ['view-login', 'view-change', 'view-app'].forEach(function (v) { $(v).classList.toggle('hidden', v !== view); }); window.scrollTo(0, 0); }

  function modal(html, onMount) {
    var root = $('modal-root');
    root.innerHTML = '<div class="modal-bg"><div class="modal" role="dialog" aria-modal="true">' + html + '</div></div>';
    var bg = root.firstChild;
    bg.addEventListener('click', function (e) { if (e.target === bg) closeModal(); });
    bg.querySelectorAll('[data-close]').forEach(function (b) { b.onclick = closeModal; });
    if (onMount) onMount(bg.firstChild);
  }
  function closeModal() { $('modal-root').innerHTML = ''; }
  function copyText(t) {
    if (navigator.clipboard) navigator.clipboard.writeText(t).then(function () { toast('Copied'); }, function () { toast('Select the text and copy it'); });
  }

  /* ================= Excel (.xlsx) writer =================
   * Builds a real Excel workbook in the browser — no add-ons, nothing sent anywhere.
   * sheets: [{ name, title, subtitle, header:[...], rows:[[...]], footer:[...], widths:[...] }]
   * A cell is a number, a string, or { link: url, text: 'Open' }.
   */
  var XLSX = (function () {
    var enc = new TextEncoder();
    var CRC = (function () { var t = [], c; for (var n = 0; n < 256; n++) { c = n; for (var k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
    function crc32(b) { var c = 0xFFFFFFFF; for (var i = 0; i < b.length; i++) c = CRC[(c ^ b[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
    function zip(files) {
      var parts = [], central = [], offset = 0;
      files.forEach(function (f) {
        var name = enc.encode(f.name), data = enc.encode(f.data), crc = crc32(data);
        var h = new DataView(new ArrayBuffer(30));
        h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x0800, true); h.setUint16(8, 0, true);
        h.setUint16(10, 0, true); h.setUint16(12, 0x21, true); h.setUint32(14, crc, true);
        h.setUint32(18, data.length, true); h.setUint32(22, data.length, true); h.setUint16(26, name.length, true); h.setUint16(28, 0, true);
        parts.push(new Uint8Array(h.buffer), name, data);
        var c = new DataView(new ArrayBuffer(46));
        c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x0800, true);
        c.setUint16(10, 0, true); c.setUint16(12, 0, true); c.setUint16(14, 0x21, true); c.setUint32(16, crc, true);
        c.setUint32(20, data.length, true); c.setUint32(24, data.length, true); c.setUint16(28, name.length, true);
        c.setUint32(42, offset, true);
        central.push(new Uint8Array(c.buffer), name);
        offset += 30 + name.length + data.length;
      });
      var csize = central.reduce(function (s, a) { return s + a.length; }, 0);
      var e = new DataView(new ArrayBuffer(22));
      e.setUint32(0, 0x06054b50, true); e.setUint16(8, files.length, true); e.setUint16(10, files.length, true);
      e.setUint32(12, csize, true); e.setUint32(16, offset, true);
      return new Blob(parts.concat(central).concat([new Uint8Array(e.buffer)]), { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    }
    function x(s) { return String(s == null ? '' : s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
    function col(i) { var s = ''; i++; while (i > 0) { var m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }
    function cell(v, ref, style) {
      var st = style ? ' s="' + style + '"' : '';
      if (v === null || v === undefined || v === '') return '';
      if (typeof v === 'number' && isFinite(v)) return '<c r="' + ref + '"' + st + '><v>' + v + '</v></c>';
      if (typeof v === 'object' && v.link) {
        return '<c r="' + ref + '" s="5" t="str"><f>HYPERLINK("' + x(String(v.link).replace(/"/g, '""')) + '","' + x(String(v.text || 'Open').replace(/"/g, '""')) + '")</f><v>' + x(v.text || 'Open') + '</v></c>';
      }
      return '<c r="' + ref + '"' + st + ' t="inlineStr"><is><t xml:space="preserve">' + x(v) + '</t></is></c>';
    }
    function sheetXml(sh) {
      var rows = [], r = 0;
      function addRow(vals, style) { r++; rows.push('<row r="' + r + '">' + vals.map(function (v, i) { return cell(v, col(i) + r, style); }).join('') + '</row>'); }
      if (sh.title) addRow([sh.title], 1);
      if (sh.subtitle) addRow([sh.subtitle], 4);
      if (sh.title || sh.subtitle) { r++; }
      addRow(sh.header, 2);
      var headRow = r;
      sh.rows.forEach(function (v) { addRow(v, 0); });
      if (sh.footer) addRow(sh.footer, 3);
      var widths = sh.header.map(function (h, i) {
        var w = (sh.widths && sh.widths[i]) || Math.min(60, Math.max(10, String(h).length + 2));
        return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>';
      }).join('');
      var last = col(Math.max(0, sh.header.length - 1)) + Math.max(headRow, r);
      return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="' + headRow + '" topLeftCell="B' + (headRow + 1) + '" activePane="bottomRight" state="frozen"/></sheetView></sheetViews>' +
        '<cols>' + widths + '</cols><sheetData>' + rows.join('') + '</sheetData>' +
        '<autoFilter ref="A' + headRow + ':' + last + '"/></worksheet>';
    }
    var STYLES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="6"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="14"/><name val="Calibri"/></font>' +
      '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font>' +
      '<font><i/><sz val="10"/><color rgb="FF7A828C"/><name val="Calibri"/></font><font><u/><sz val="11"/><color rgb="FF1D6FA3"/><name val="Calibri"/></font></fonts>' +
      '<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
      '<fill><patternFill patternType="solid"><fgColor rgb="FF14161A"/><bgColor indexed="64"/></patternFill></fill>' +
      '<fill><patternFill patternType="solid"><fgColor rgb="FFE7F1FB"/><bgColor indexed="64"/></patternFill></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="6"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
      '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
      '<xf numFmtId="0" fontId="2" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment wrapText="1" vertical="center"/></xf>' +
      '<xf numFmtId="0" fontId="3" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1"/>' +
      '<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
      '<xf numFmtId="0" fontId="5" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
    function build(sheets) {
      var used = {};
      sheets.forEach(function (s, i) {
        var n = String(s.name || 'Sheet' + (i + 1)).replace(/[\[\]:*?\/\\]/g, ' ').slice(0, 31) || 'Sheet' + (i + 1);
        while (used[n.toLowerCase()]) n = n.slice(0, 28) + ' ' + (i + 1);
        used[n.toLowerCase()] = 1; s._name = n;
      });
      var files = [
        { name: '[Content_Types].xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
          sheets.map(function (s, i) { return '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'; }).join('') + '</Types>' },
        { name: '_rels/.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>' },
        { name: 'xl/workbook.xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>' +
          sheets.map(function (s, i) { return '<sheet name="' + x(s._name) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>'; }).join('') + '</sheets><definedNames>' +
          sheets.map(function (s, i) {
            var head = (s.title ? 1 : 0) + (s.subtitle ? 1 : 0); head = head ? head + 2 : 1;
            var lastRow = head + s.rows.length + (s.footer ? 1 : 0);
            return '<definedName name="_xlnm._FilterDatabase" localSheetId="' + i + '" hidden="1">\'' + x(s._name).replace(/'/g, "''") + '\'!$A$' + head + ':$' + col(Math.max(0, s.header.length - 1)) + '$' + lastRow + '</definedName>';
          }).join('') + '</definedNames></workbook>' },
        { name: 'xl/_rels/workbook.xml.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          sheets.map(function (s, i) { return '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>'; }).join('') +
          '<Relationship Id="rId' + (sheets.length + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>' },
        { name: 'xl/styles.xml', data: STYLES }
      ];
      sheets.forEach(function (s, i) { files.push({ name: 'xl/worksheets/sheet' + (i + 1) + '.xml', data: sheetXml(s) }); });
      return zip(files);
    }
    return {
      download: function (filename, sheets) {
        var a = document.createElement('a');
        a.href = URL.createObjectURL(build(sheets));
        a.download = filename; document.body.appendChild(a); a.click(); a.remove();
        setTimeout(function () { URL.revokeObjectURL(a.href); }, 10000);
      },
      build: build
    };
  })();
  window.__XLSX = XLSX; // used by the automated tests
  function xlsxBtn(id, label) { return '<button class="btn btn--ghost btn--sm" id="' + id + '">⬇ ' + (label || 'Download Excel') + '</button>'; }
  var PERIOD_WORD = { day: 'Day', week: 'Week', month: 'Month' };

  /* ================= start-up ================= */
  document.querySelectorAll('[data-toggle-pw]').forEach(function (b) {
    b.onclick = function () { var i = $(b.dataset.togglePw); var hid = i.type === 'password'; i.type = hid ? 'text' : 'password'; b.textContent = hid ? 'Hide' : 'Show'; };
  });

  var saved = store.get('ps_token');
  if (saved) {
    S.token = saved;
    note('login-msg', 'info', 'Signing you back in…');
    run('apiResume', saved).then(onSession).catch(function () { store.del('ps_token'); S.token = null; note('login-msg'); });
  }

  $('login-form').onsubmit = function (e) {
    e.preventDefault();
    var btn = $('login-btn'); busy(btn, true, ' Signing in…'); note('login-msg');
    run('apiLogin', $('login-id').value, $('login-pw').value)
      .then(function (s) { $('login-pw').value = ''; onSession(s); })
      .catch(function (err) { note('login-msg', 'err', esc(cleanErr(err))); })
      .then(function () { busy(btn, false); });
  };

  function onSession(s) {
    S.token = s.token; S.user = s.user; S.locations = s.locations; S.categories = s.categories;
    S.today = s.today; S.limits = s.limits;
    store.set('ps_token', s.token);
    note('login-msg');
    $('pw-rule').textContent = 'At least ' + s.limits.minPassword + ' characters, with letters and numbers.';
    if (s.mustChange) { openChange(true); return; }
    enterApp();
  }

  function sessionExpired() {
    store.del('ps_token'); S.token = null;
    if (S.uploading) return; // never yank the page mid-upload; the upload will report the error
    show('view-login'); note('login-msg', 'warn', 'Your session has ended. Please sign in again.');
  }

  function logout() {
    if (S.uploading && !confirm('An upload is still running. Sign out anyway?')) return;
    store.del('ps_token'); S.token = null; S.user = null; S.queue = []; S.admin = null;
    renderQueue(); $('menu').classList.add('hidden');
    show('view-login');
  }

  /* ================= change password ================= */
  function openChange(forced) {
    $('change-intro').textContent = forced ? 'Welcome! Please choose your own password before you continue.' : 'Choose a new password.';
    $('change-cancel').classList.toggle('hidden', !!forced);
    ['pw-cur', 'pw-new', 'pw-new2'].forEach(function (i) { $(i).value = ''; });
    note('change-msg'); show('view-change');
  }
  $('change-cancel').onclick = function () { show('view-app'); };
  $('change-form').onsubmit = function (e) {
    e.preventDefault();
    if ($('pw-new').value !== $('pw-new2').value) { note('change-msg', 'err', 'The two new passwords do not match.'); return; }
    var btn = $('change-btn'); busy(btn, true, ' Saving…');
    api('apiChangePassword', $('pw-cur').value, $('pw-new').value)
      .then(function (s) { S.token = s.token; store.set('ps_token', s.token); toast('Password saved'); enterApp(); })
      .catch(function (err) { note('change-msg', 'err', esc(cleanErr(err))); })
      .then(function () { busy(btn, false); });
  };

  /* ================= shell ================= */
  var TABS = [
    { id: 'upload', label: 'Upload', roles: ['uploader', 'manager', 'admin'] },
    { id: 'dashboard', label: 'Showroom dashboard', roles: ['manager', 'admin'] },
    { id: 'employees', label: 'Employee report', roles: ['manager', 'admin'] },
    { id: 'log', label: 'All uploads', roles: ['manager', 'admin'] },
    { id: 'users', label: 'Logins', roles: ['admin'] },
    { id: 'locations', label: 'Locations', roles: ['admin'] }
  ];
  var loaded = {};

  function enterApp() {
    $('me-name').textContent = S.user.name;
    $('me-role').textContent = S.user.role;
    var tabs = TABS.filter(function (t) { return t.roles.indexOf(S.user.role) >= 0; });
    $('tabs').classList.toggle('hidden', tabs.length < 2);
    document.querySelector('[data-act="change-pw"]').classList.toggle('hidden', S.user.role !== 'admin');  // only the admin changes passwords
    $('tabs-in').innerHTML = tabs.map(function (t) { return '<button class="tab" data-tab="' + t.id + '">' + t.label + '</button>'; }).join('');
    $('tabs-in').querySelectorAll('.tab').forEach(function (b) { b.onclick = function () { openTab(b.dataset.tab); }; });
    loaded = {};
    setupUploadForm();
    fillLocationSelects();
    show('view-app');
    openTab('upload');
  }

  function openTab(id) {
    document.querySelectorAll('.tabpane').forEach(function (p) { p.classList.toggle('hidden', p.id !== 'tab-' + id); });
    document.querySelectorAll('.tab').forEach(function (b) { b.classList.toggle('is-on', b.dataset.tab === id); });
    if (loaded[id]) return;
    loaded[id] = true;
    if (id === 'upload') loadRecent();
    if (id === 'dashboard') { setDashPeriod('day'); loadDashboard(); }
    if (id === 'employees') { setEmpDefaults('day'); loadEmployees(); }
    if (id === 'log') { setRange('l', S.today, S.today); loadLog(); }
    if (id === 'users' || id === 'locations') loadAdmin();
  }

  $('menu-btn').onclick = function (e) { e.stopPropagation(); var m = $('menu'); m.classList.toggle('hidden'); $('menu-btn').setAttribute('aria-expanded', !m.classList.contains('hidden')); };
  document.addEventListener('click', function () { $('menu').classList.add('hidden'); });
  $('menu').querySelectorAll('button').forEach(function (b) {
    b.onclick = function () { if (b.dataset.act === 'logout') logout(); else openChange(false); };
  });

  window.addEventListener('beforeunload', function (e) { if (S.uploading) { e.preventDefault(); e.returnValue = ''; } });

  function fillLocationSelects() {
    var opts = '<option value="">All my locations (' + S.locations.length + ')</option>' +
      S.locations.map(function (l) { return '<option value="' + l.id + '">' + esc(l.name) + '</option>'; }).join('');
    ['d-loc', 'e-loc', 'l-loc'].forEach(function (id) { $(id).innerHTML = opts; });
    $('l-cat').innerHTML = '<option value="">All</option>' + S.categories.map(function (c) { return '<option>' + esc(c.label) + '</option>'; }).join('');
  }

  /* ================= upload form ================= */
  function setupUploadForm() {
    var box = $('loc-box');
    var last = store.get('ps_loc_' + S.user.loginId);
    if (!S.locations.length) {
      box.innerHTML = '<div class="note note--err">No location is assigned to your login yet. Ask the admin to add one.</div>';
    } else if (S.locations.length === 1) {
      box.innerHTML = '<div class="small muted" style="margin-bottom:4px">You are uploading for</div><div class="loc-pill"><span class="dot"></span><b>' + esc(S.locations[0].name) + '</b></div>' +
        '<input type="hidden" id="up-loc" value="' + S.locations[0].id + '">';
    } else {
      box.innerHTML = '<label class="f" for="up-loc">You are uploading for</label><select class="input" id="up-loc"><option value="">— Choose location —</option>' +
        S.locations.map(function (l) { return '<option value="' + l.id + '"' + (l.id === last ? ' selected' : '') + '>' + esc(l.name) + '</option>'; }).join('') + '</select>';
      $('up-loc').onchange = function () { store.set('ps_loc_' + S.user.loginId, this.value); refreshUploadBtn(); };
    }
    var d = $('up-date');
    d.value = S.today; d.max = S.today; d.min = addDays(S.today, -S.limits.maxBackdateDays);
    $('date-hint').textContent = 'Today is ' + niceDate(S.today) + '. Change it only if the photos were taken on an earlier day.';
    d.onchange = refreshUploadBtn;

    $('cats').innerHTML = S.categories.map(function (c, i) {
      return '<div class="cat"><input type="radio" name="cat" id="cat-' + i + '" value="' + c.code + '"><label for="cat-' + i + '"><span class="ic" aria-hidden="true">' + c.icon + '</span>' + esc(c.label) + '</label></div>';
    }).join('');
    $('cats').querySelectorAll('input').forEach(function (r) { r.onchange = refreshUploadBtn; });

    $('lim-files').textContent = S.limits.maxFiles;
    $('lim-size').textContent = fmtMB(S.limits.maxFileBytes);
    S.queue = []; renderQueue();
  }

  $('pick-btn').onclick = function () { $('file-any').click(); };
  $('cam-photo-btn').onclick = function () { $('file-photo').click(); };
  $('cam-video-btn').onclick = function () { $('file-video').click(); };
  ['file-any', 'file-photo', 'file-video'].forEach(function (id) {
    $(id).onchange = function () { addFiles(this.files); this.value = ''; };
  });
  var drop = $('drop');
  ['dragenter', 'dragover'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add('is-over'); }); });
  ['dragleave', 'drop'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove('is-over'); }); });
  drop.addEventListener('drop', function (e) { if (e.dataTransfer && e.dataTransfer.files) addFiles(e.dataTransfer.files); });

  function isMedia(f) {
    if (/^(image|video)\//.test(f.type)) return true;
    var ext = (f.name.split('.').pop() || '').toLowerCase();
    return S.limits.extensions.indexOf(ext) >= 0;
  }
  function isVideo(f) { return /^video\//.test(f.type) || /\.(mp4|mov|m4v|3gp|avi|mkv|webm)$/i.test(f.name); }

  function addFiles(list) {
    if (S.uploading) { toast('Please wait for the current upload to finish.'); return; }
    // Remove finished items when adding a fresh batch.
    S.queue = S.queue.filter(function (q) { return q.status !== 'done'; });
    var rejected = [];
    Array.prototype.forEach.call(list, function (f) {
      if (!isMedia(f)) { rejected.push(f.name + ' (not a photo or video)'); return; }
      if (f.size === 0) { rejected.push(f.name + ' (empty file)'); return; }
      if (f.size > S.limits.maxFileBytes) { rejected.push(f.name + ' (larger than ' + fmtMB(S.limits.maxFileBytes) + ')'); return; }
      if (S.queue.length >= S.limits.maxFiles) { rejected.push(f.name + ' (more than ' + S.limits.maxFiles + ' files)'); return; }
      var dup = S.queue.some(function (q) { return q.file.name === f.name && q.file.size === f.size; });
      if (dup) return;
      S.queue.push({ file: f, status: 'ready', progress: 0, video: isVideo(f), url: null, error: '' });
    });
    note('up-msg', rejected.length ? 'warn' : '', rejected.length ? 'Skipped: ' + rejected.map(esc).join('; ') : '');
    renderQueue();
  }

  function renderQueue() {
    var q = $('queue');
    q.innerHTML = S.queue.map(function (it, i) {
      var cls = it.status === 'done' ? ' is-done' : it.status === 'error' ? ' is-err' : '';
      var status = { ready: 'Ready', uploading: 'Uploading ' + Math.floor(it.progress) + '%', waiting: 'Network issue — retrying…', done: 'Uploaded ✓', error: 'Failed: ' + esc(it.error) }[it.status];
      var rm = (!S.uploading && it.status !== 'done') ? '<button class="link link--danger small" data-rm="' + i + '" aria-label="Remove">✕</button>' : '';
      return '<li class="qi' + cls + '" id="qi-' + i + '"><div class="qi__thumb" id="th-' + i + '">' + (it.video ? '🎬' : '🖼️') + '</div>' +
        '<div><div class="qi__name">' + esc(it.file.name) + '</div><div class="qi__meta">' + (it.video ? 'Video' : 'Photo') + ' · ' + fmtMB(it.file.size) +
        ' · <span class="qi__status">' + status + '</span></div><div class="bar"><i style="width:' + (it.status === 'done' ? 100 : it.progress) + '%"></i></div></div>' + rm + '</li>';
    }).join('');
    q.querySelectorAll('[data-rm]').forEach(function (b) { b.onclick = function () { S.queue.splice(Number(b.dataset.rm), 1); renderQueue(); }; });
    // thumbnails for photos (small files only, to save memory on phones)
    S.queue.forEach(function (it, i) {
      if (it.video || it.file.size > 25 * 1048576) return;
      if (!it.thumb) it.thumb = URL.createObjectURL(it.file);
      var img = new Image(); img.alt = ''; img.onload = function () { var t = $('th-' + i); if (t) { t.innerHTML = ''; t.appendChild(img); } }; img.src = it.thumb;
    });
    refreshUploadBtn();
  }

  function updateItem(i) {
    var it = S.queue[i], li = $('qi-' + i); if (!li) return;
    li.querySelector('.bar i').style.width = (it.status === 'done' ? 100 : it.progress) + '%';
    li.querySelector('.qi__status').innerHTML = { uploading: 'Uploading ' + Math.floor(it.progress) + '%', waiting: 'Network issue — retrying…', done: 'Uploaded ✓', error: 'Failed: ' + esc(it.error), ready: 'Ready' }[it.status];
    li.className = 'qi' + (it.status === 'done' ? ' is-done' : it.status === 'error' ? ' is-err' : '');
  }

  function formValues() {
    var loc = $('up-loc') ? $('up-loc').value : '';
    var cat = document.querySelector('input[name=cat]:checked');
    return { locationId: loc, category: cat ? cat.value : '', date: $('up-date').value, description: $('up-desc').value.trim() };
  }

  function refreshUploadBtn() {
    var pending = S.queue.filter(function (q) { return q.status === 'ready' || q.status === 'error'; });
    var bytes = pending.reduce(function (s, q) { return s + q.file.size; }, 0);
    var done = S.queue.filter(function (q) { return q.status === 'done'; }).length;
    var v = formValues();
    var btn = $('upload-btn');
    $('clear-btn').classList.toggle('hidden', !S.queue.length || S.uploading);
    if (S.uploading) return;
    btn.disabled = !pending.length || !v.locationId || !v.category || !v.date;
    btn.textContent = pending.length ? 'Upload ' + pending.length + ' file' + (pending.length > 1 ? 's' : '') + ' (' + fmtMB(bytes) + ')' : 'Upload';
    var missing = [];
    if (pending.length) { if (!v.locationId) missing.push('location'); if (!v.category) missing.push('category'); if (!v.date) missing.push('date'); }
    $('q-summary').textContent = !S.queue.length ? 'No files added yet.' :
      missing.length ? 'Choose the ' + missing.join(' and ') + ' to continue.' :
      (done ? done + ' uploaded' + (pending.length ? ' · ' : '') : '') + (pending.length ? pending.length + ' waiting' : '');
  }

  $('clear-btn').onclick = function () { S.queue = []; note('up-msg'); renderQueue(); };

  $('upload-btn').onclick = function () {
    var v = formValues();
    var todo = [];
    S.queue.forEach(function (q, i) { if (q.status === 'ready' || q.status === 'error') todo.push(i); });
    if (!todo.length) return;
    S.uploading = true; note('up-msg');
    var btn = $('upload-btn'); busy(btn, true, ' Uploading…');
    $('clear-btn').classList.add('hidden');
    lockForm(true);
    renderQueue();

    var nextIdx = 0, PARALLEL = 2;
    function worker() {
      if (nextIdx >= todo.length) return Promise.resolve();
      var i = todo[nextIdx++];
      return uploadOne(i, v).then(worker);
    }
    var workers = [];
    for (var w = 0; w < Math.min(PARALLEL, todo.length); w++) workers.push(worker());
    Promise.all(workers).then(function () {
      S.uploading = false; lockForm(false); busy(btn, false);
      var ok = S.queue.filter(function (q) { return q.status === 'done'; }).length;
      var bad = S.queue.filter(function (q) { return q.status === 'error'; }).length;
      if (!S.token) { show('view-login'); note('login-msg', 'warn', 'Your session ended during the upload. Sign in again and re-add the files marked Failed.'); }
      note('up-msg', bad ? 'warn' : 'ok', bad ? ok + ' uploaded, ' + bad + ' failed. Press Upload again to retry the failed files.'
                                           : '✓ All ' + ok + ' file' + (ok > 1 ? 's' : '') + ' uploaded. Add more files, or change the category for the next set.');
      renderQueue();
      loadRecent();
    });
  };

  function lockForm(on) {
    ['up-date', 'up-desc', 'pick-btn', 'cam-photo-btn', 'cam-video-btn'].forEach(function (id) { $(id).disabled = on; });
    if ($('up-loc')) $('up-loc').disabled = on;
    $('cats').querySelectorAll('input').forEach(function (r) { r.disabled = on; });
  }

  function readChunk(blob) {
    return new Promise(function (resolve, reject) {
      var fr = new FileReader();
      fr.onload = function () { var s = fr.result; resolve(s.slice(s.indexOf(',') + 1)); };
      fr.onerror = function () { reject(new Error('Could not read the file from your phone.')); };
      fr.readAsDataURL(blob);
    });
  }

  var FATAL = /SESSION_EXPIRED|session has expired|not assigned|Choose|date|larger than|Only photos|empty|cannot|not connected yet/i;

  function uploadOne(i, v) {
    var it = S.queue[i];
    var f = it.file;
    it.status = 'uploading'; it.progress = 0; it.error = ''; updateItem(i);

    return api('apiStartUpload', { locationId: v.locationId, category: v.category, date: v.date, description: v.description,
                                   fileName: f.name, mimeType: f.type, size: f.size })
      .then(function (st) {
        var offset = 0, chunk = st.chunkBytes, fails = 0;
        var direct = !!st.sessionUrl && directUploads;
        // Sends one piece straight to Google Drive. Returns {done, fileId} or {done:false, next}.
        function sendDirect(end) {
          return fetch(st.sessionUrl, {
            method: 'PUT',
            headers: { 'Content-Range': 'bytes ' + offset + '-' + end + '/' + f.size },
            body: f.slice(offset, end + 1)
          }).then(function (res) {
            if (res.status === 200 || res.status === 201) return res.json().then(function (j) { return { done: true, fileId: j.id }; });
            if (res.status === 308) {
              var m = /bytes=0-(\d+)/.exec(res.headers.get('Range') || '');
              return { done: false, next: m ? Number(m[1]) + 1 : null };
            }
            throw new Error('DRIVE_' + res.status);
          });
        }
        function step() {
          if (offset >= f.size) return Promise.resolve({ done: true });
          var end = Math.min(offset + chunk, f.size) - 1;
          var piece = direct ? sendDirect(end)
            : readChunk(f.slice(offset, end + 1)).then(function (b64) { return api('apiUploadChunk', st.uploadId, offset, b64); });
          return piece
            .then(function (r) {
              fails = 0;
              if (it.status === 'waiting') it.status = 'uploading';
              if (r.done) return direct ? api('apiFinishUpload', st.uploadId, r.fileId) : r;
              // If the browser cannot read Drive's Range header, ask the server where Drive is up to.
              var ahead = r.next != null ? Promise.resolve({ done: false, next: r.next }) : api('apiUploadStatus', st.uploadId);
              return ahead.then(function (s) {
                if (s.done) return s;
                offset = s.next; it.progress = offset / f.size * 100; updateItem(i);
                return step();
              });
            }, function (err) {
              var msg = cleanErr(err);
              // The browser could not reach Drive directly (for example, blocked by the browser): use the relay for all later files.
              if (direct && offset === 0 && err instanceof TypeError) { directUploads = false; direct = false; return step(); }
              if (FATAL.test(msg) || /UPLOAD_EXPIRED/.test(msg) || ++fails > 8) throw err;
              it.status = 'waiting'; updateItem(i);
              var wait = Math.min(30000, 1500 * Math.pow(2, fails - 1));
              return sleep(wait).then(function () { return api('apiUploadStatus', st.uploadId); })
                .then(function (s) { if (s.done) return s; offset = s.next; it.status = 'uploading'; return step(); },
                      function () { return step(); }); // status check failed too: just try the piece again
            });
        }
        return step();
      })
      .then(function (r) { it.status = 'done'; it.progress = 100; it.url = r.url; updateItem(i); })
      .catch(function (err) {
        var msg = cleanErr(err);
        if (/UPLOAD_EXPIRED/.test(msg)) msg = 'upload timed out — press Upload to retry';
        if (/^DRIVE_/.test(msg)) msg = 'Google Drive was busy — press Upload to retry';
        it.status = 'error'; it.error = msg; updateItem(i);
      });
  }

  function loadRecent() {
    $('recent').innerHTML = '<li class="muted">Loading…</li>';
    api('apiMyRecent').then(function (r) {
      $('my-photos').textContent = r.todayPhotos; $('my-videos').textContent = r.todayVideos;
      $('recent').innerHTML = r.items.length ? r.items.map(function (x) {
        return '<li><div><a href="' + esc(x.url) + '" target="_blank" rel="noopener">' + (x.mediaType === 'Video' ? '🎬 ' : '🖼️ ') + esc(x.category) + '</a><div class="muted small">' + esc(x.location) + ' · ' + niceDate(x.date) + '</div></div><div class="muted small nowrap">' + timeIST(x.uploadedAt) + '</div></li>';
      }).join('') : '<li class="muted">Nothing uploaded in the last 7 days.</li>';
    }).catch(function (e) { $('recent').innerHTML = '<li class="muted">' + esc(cleanErr(e)) + '</li>'; });
  }
  $('recent-refresh').onclick = loadRecent;

  /* ================= shared report bits ================= */
  function setRange(p, from, to) { $(p + '-from').value = from; $(p + '-to').value = to; $(p + '-from').max = S.today; $(p + '-to').max = S.today; }
  function monthStart(d) { return d.slice(0, 8) + '01'; }
  function heatStyle(n, max) {
    if (!n) return 'color:#B0B6BD';
    var t = Math.min(1, n / (max || 1));
    // single-hue sequential (brand blue): light → dark
    var l = 94 - t * 52;
    return 'background:hsl(203,70%,' + l + '%);color:' + (l < 62 ? '#fff' : '#14325A');
  }
  var tip = $('tip');
  function bindTips(root) {
    root.querySelectorAll('[data-tip]').forEach(function (el) {
      el.onmousemove = function (e) { tip.textContent = el.dataset.tip; tip.classList.remove('hidden'); tip.style.left = Math.min(e.clientX + 12, window.innerWidth - tip.offsetWidth - 8) + 'px'; tip.style.top = (e.clientY - 34) + 'px'; };
      el.onmouseleave = function () { tip.classList.add('hidden'); };
    });
  }

  /* ================= dashboard ================= */
  var dashPeriod = 'day';
  var QUICK = {
    day: [['today', 'Today'], ['yday', 'Yesterday'], ['7d', 'Last 7 days'], ['thismonth', 'This month']],
    week: [['thisweek', 'This week'], ['4w', 'Last 4 weeks'], ['12w', 'Last 12 weeks']],
    month: [['thismonth', 'This month'], ['6m', 'Last 6 months'], ['12m', 'Last 12 months'], ['thisyear', 'This year']]
  };
  function weekStart(d) { return addDays(d, -((new Date(d + 'T00:00:00Z').getUTCDay() + 6) % 7)); }
  function monthsBack(d, n) { var t = new Date(d.slice(0, 8) + '01T00:00:00Z'); t.setUTCMonth(t.getUTCMonth() - n); return t.toISOString().slice(0, 10); }
  function quickRange(q) {
    var t = S.today;
    return {
      today: [t, t], yday: [addDays(t, -1), addDays(t, -1)], '7d': [addDays(t, -6), t], thismonth: [monthStart(t), t],
      thisweek: [weekStart(t), t], '4w': [addDays(weekStart(t), -21), t], '12w': [addDays(weekStart(t), -77), t],
      '6m': [monthsBack(t, 5), t], '12m': [monthsBack(t, 11), t], thisyear: [t.slice(0, 4) + '-01-01', t]
    }[q];
  }
  function drawQuick() {
    $('dash-quick').innerHTML = QUICK[dashPeriod].map(function (q) { return '<button class="chip" data-q="' + q[0] + '">' + q[1] + '</button>'; }).join('');
    $('dash-quick').querySelectorAll('.chip').forEach(function (c) {
      c.onclick = function () { var r = quickRange(c.dataset.q); setRange('d', r[0], r[1]); loadDashboard(); };
    });
  }
  function setDashPeriod(p) {
    dashPeriod = p;
    $('d-period').querySelectorAll('button').forEach(function (x) { x.classList.toggle('is-on', x.dataset.p === p); });
    drawQuick();
    var r = quickRange({ day: 'today', week: '4w', month: '6m' }[p]);
    setRange('d', r[0], r[1]);
  }
  $('d-period').querySelectorAll('button').forEach(function (b) { b.onclick = function () { setDashPeriod(b.dataset.p); loadDashboard(); }; });
  drawQuick();
  $('d-go').onclick = loadDashboard;

  function loadDashboard() {
    loading('dash-out', 'Counting uploads…');
    api('apiDashboard', { from: $('d-from').value, to: $('d-to').value, locationId: $('d-loc').value, period: dashPeriod })
      .then(renderDashboard).catch(function (e) { note('dash-out', 'err', esc(cleanErr(e))); });
  }

  function periodHead(p, period) {
    if (period === 'day') return Number(p.key.slice(8)) + ' ' + MONTHS[Number(p.key.slice(5, 7)) - 1];
    return p.label;
  }

  function renderDashboard(d) {
    var title = d.from === d.to ? niceDate(d.from) : niceDate(d.from) + ' – ' + niceDate(d.to);
    var word = PERIOD_WORD[d.period];
    var multi = d.periods.length > 1;
    var h = '<div class="tiles">' +
      tile(d.totals.total, 'Files uploaded') + tile(d.totals.photos, 'Photos') + tile(d.totals.videos, 'Videos') +
      tile(d.activeLocations + ' / ' + d.locations.length, 'Locations uploading') + tile(d.activeEmployees, 'Staff uploading') +
      tile(d.totals.sizeMB >= 1024 ? (d.totals.sizeMB / 1024).toFixed(1) + ' GB' : d.totals.sizeMB + ' MB', 'Data added') + '</div>';

    h += '<div class="card" style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;padding:12px 18px">' +
      '<div class="small"><b>Excel report</b> · ' + esc(title) + ' · ' + word.toLowerCase() + '-wise · outlet summary + ' + word.toLowerCase() + '-wise photos &amp; videos per outlet</div>' + xlsxBtn('dash-xlsx') + '</div>';

    if (d.idleLocations.length) {
      h += '<div class="note note--warn"><b>⚠ No uploads from ' + d.idleLocations.length + ' location' + (d.idleLocations.length > 1 ? 's' : '') + ' (' + esc(title) + '):</b> ' + d.idleLocations.map(esc).join(', ') + '</div>';
    }

    if (multi) {
      var tot = function (k) { return d.periodTotals[k].p + d.periodTotals[k].v; };
      var max = Math.max.apply(null, d.periods.map(function (p) { return tot(p.key); }).concat([1]));
      h += '<div class="card"><div class="card__head"><h3 style="margin:0">Files uploaded per ' + word.toLowerCase() + '</h3><span class="small muted">All locations shown</span></div><div class="trend" id="trend">' +
        d.periods.map(function (p) {
          var c = d.periodTotals[p.key], n = c.p + c.v;
          return '<div class="trend__col" data-tip="' + esc(p.label) + ': ' + c.p + ' photos, ' + c.v + ' videos"><i style="height:' + (n / max * 100) + '%"></i></div>';
        }).join('') + '</div><div class="trend__axis"><span>' + esc(periodHead(d.periods[0], d.period)) + '</span><span>peak ' + max + '</span><span>' + esc(periodHead(d.periods[d.periods.length - 1], d.period)) + '</span></div></div>';
    }

    // Outlet summary table
    var maxT = Math.max.apply(null, d.locations.map(function (l) { return l.total; }).concat([1]));
    h += '<div class="card"><div class="card__head"><h3 style="margin:0">Uploads by showroom · ' + esc(title) + '</h3></div>' +
      '<div class="tbl-wrap"><table class="tbl"><thead><tr><th class="sticky-col">Showroom</th><th class="num">Photos</th><th class="num">Videos</th><th class="num" style="min-width:140px">Total</th>' +
      d.categories.map(function (c) { return '<th class="num" title="' + esc(c) + '">' + esc(shortCat(c)) + '</th>'; }).join('') +
      '<th class="num">Staff</th></tr></thead><tbody>' +
      d.locations.map(function (l) {
        return '<tr class="' + (l.total > 0 ? '' : 'zero') + '"><td class="sticky-col">' + esc(l.name) + '</td><td class="num">' + l.photos + '</td><td class="num">' + l.videos + '</td>' +
          '<td class="num"><div class="inbar">' + (l.total > 0 ? '<i style="width:' + (l.total / maxT * 90) + 'px"></i>' : '') + '<b>' + l.total + '</b></div></td>' +
          d.categories.map(function (c) { return '<td class="num">' + (l.cats[c] || '<span class="muted">·</span>') + '</td>'; }).join('') +
          '<td class="num">' + l.employees + '</td></tr>';
      }).join('') + '</tbody><tfoot><tr><td class="sticky-col">Total</td><td class="num">' + d.totals.photos + '</td><td class="num">' + d.totals.videos + '</td><td class="num">' + d.totals.total + '</td>' +
      d.categories.map(function (c) { return '<td class="num">' + (d.catTotals[c] || 0) + '</td>'; }).join('') + '<td class="num">' + d.activeEmployees + '</td></tr></tfoot></table></div></div>';

    // Period matrix: photos / videos per outlet per day, week or month
    if (multi) {
      var maxC = 1;
      d.locations.forEach(function (l) { d.periods.forEach(function (p) { var c = l.cells[p.key]; if (c.p + c.v > maxC) maxC = c.p + c.v; }); });
      h += '<div class="card"><div class="card__head"><h3 style="margin:0">' + word + '-wise photos &amp; videos per showroom</h3></div>' +
        '<div class="small muted" style="margin-bottom:8px">Each cell: total files, with <b>photos / videos</b> underneath. Darker = more uploads. Grey dot = nothing uploaded.</div>' +
        '<div class="tbl-wrap"><table class="tbl"><thead><tr><th class="sticky-col">Showroom</th>' +
        d.periods.map(function (p) { return '<th class="num">' + esc(periodHead(p, d.period)) + '</th>'; }).join('') + '<th class="num">Photos</th><th class="num">Videos</th><th class="num">Total</th></tr></thead><tbody>' +
        d.locations.map(function (l) {
          return '<tr class="' + (l.total > 0 ? '' : 'zero') + '"><td class="sticky-col">' + esc(l.name) + '</td>' + d.periods.map(function (p) {
            var c = l.cells[p.key], n = c.p + c.v;
            return '<td class="num"><span class="heat" style="' + heatStyle(n, maxC) + '" data-tip="' + esc(l.name) + ' · ' + esc(p.label) + ': ' + c.p + ' photos, ' + c.v + ' videos">' + (n || '·') + '</span>' + (n ? '<div class="pv">' + c.p + ' / ' + c.v + '</div>' : '') + '</td>';
          }).join('') + '<td class="num">' + l.photos + '</td><td class="num">' + l.videos + '</td><td class="num"><b>' + l.total + '</b></td></tr>';
        }).join('') + '</tbody><tfoot><tr><td class="sticky-col">Total</td>' +
        d.periods.map(function (p) { var c = d.periodTotals[p.key]; return '<td class="num">' + (c.p + c.v) + '<div class="pv">' + c.p + ' / ' + c.v + '</div></td>'; }).join('') +
        '<td class="num">' + d.totals.photos + '</td><td class="num">' + d.totals.videos + '</td><td class="num">' + d.totals.total + '</td></tr></tfoot></table></div></div>';
    }

    $('dash-out').innerHTML = h;
    bindTips($('dash-out'));
    $('dash-xlsx').onclick = function () { XLSX.download(dashboardFileName(d), dashboardSheets(d)); };
  }

  function scopeLabel() { var v = $('d-loc').value; return v ? $('d-loc').options[$('d-loc').selectedIndex].text : 'All locations'; }
  function dashboardFileName(d) { return 'Pillai-outlet-uploads_' + d.period + '-wise_' + d.from + '_to_' + d.to + '.xlsx'; }
  function dashboardSheets(d) {
    var word = PERIOD_WORD[d.period];
    var sub = niceDate(d.from) + ' to ' + niceDate(d.to) + ' · ' + scopeLabel() + ' · downloaded ' + timeIST(new Date().toISOString());
    var summary = {
      name: 'Outlet summary', title: 'Pillai & Sons — uploads by outlet', subtitle: sub,
      header: ['Outlet', 'City', 'Photos', 'Videos', 'Total files'].concat(d.categories).concat(['Staff uploading', 'Data added (MB)']),
      widths: [42, 16, 10, 10, 12].concat(d.categories.map(function () { return 14; })).concat([14, 16]),
      rows: d.locations.map(function (l) { return [l.name, l.city, l.photos, l.videos, l.total].concat(d.categories.map(function (c) { return l.cats[c] || 0; })).concat([l.employees, l.sizeMB]); }),
      footer: ['Total', '', d.totals.photos, d.totals.videos, d.totals.total].concat(d.categories.map(function (c) { return d.catTotals[c] || 0; })).concat([d.activeEmployees, d.totals.sizeMB])
    };
    var head = ['Outlet', 'City'], widths = [42, 16], foot = ['Total', ''];
    d.periods.forEach(function (p) {
      var l = d.period === 'day' ? niceDate(p.key) : p.label;
      head.push(l + ' – Photos', l + ' – Videos', l + ' – Total'); widths.push(12, 12, 12);
      var c = d.periodTotals[p.key]; foot.push(c.p, c.v, c.p + c.v);
    });
    head.push('Total photos', 'Total videos', 'Total files'); widths.push(12, 12, 12);
    foot.push(d.totals.photos, d.totals.videos, d.totals.total);
    var matrix = {
      name: 'Outlet ' + word.toLowerCase() + '-wise', title: 'Pillai & Sons — ' + word.toLowerCase() + '-wise photos & videos per outlet', subtitle: sub,
      header: head, widths: widths, footer: foot,
      rows: d.locations.map(function (l) {
        var row = [l.name, l.city];
        d.periods.forEach(function (p) { var c = l.cells[p.key]; row.push(c.p, c.v, c.p + c.v); });
        return row.concat([l.photos, l.videos, l.total]);
      })
    };
    var long = {
      name: word + ' x outlet (list)', title: 'Pillai & Sons — one row per ' + word.toLowerCase() + ' and outlet (for pivot tables)', subtitle: sub,
      header: [word, 'From', 'To', 'Outlet', 'City', 'Photos', 'Videos', 'Total files'], widths: [26, 12, 12, 42, 16, 10, 10, 12], rows: []
    };
    d.periods.forEach(function (p) {
      var range = periodRange(p, d);
      d.locations.forEach(function (l) { var c = l.cells[p.key]; long.rows.push([d.period === 'day' ? niceDate(p.key) : p.label, range[0], range[1], l.name, l.city, c.p, c.v, c.p + c.v]); });
    });
    var totals = {
      name: 'Totals by ' + word.toLowerCase(), title: 'Pillai & Sons — all outlets, ' + word.toLowerCase() + '-wise', subtitle: sub,
      header: [word, 'Photos', 'Videos', 'Total files'], widths: [30, 12, 12, 12],
      rows: d.periods.map(function (p) { var c = d.periodTotals[p.key]; return [d.period === 'day' ? niceDate(p.key) : p.label, c.p, c.v, c.p + c.v]; }),
      footer: ['Total', d.totals.photos, d.totals.videos, d.totals.total]
    };
    return [summary, matrix, totals, long];
  }
  /** First and last date of a period, clipped to the chosen range. */
  function periodRange(p, d) {
    var a, b;
    if (d.period === 'day') { a = b = p.key; }
    else if (d.period === 'month') { a = p.key + '-01'; var t = new Date(a + 'T00:00:00Z'); t.setUTCMonth(t.getUTCMonth() + 1); b = addDays(t.toISOString().slice(0, 10), -1); }
    else {
      var y = Number(p.key.slice(0, 4)), w = Number(p.key.slice(6));
      var jan4 = new Date(Date.UTC(y, 0, 4)); var mon = addDays(jan4.toISOString().slice(0, 10), -((jan4.getUTCDay() + 6) % 7));
      a = addDays(mon, (w - 1) * 7); b = addDays(a, 6);
    }
    return [a < d.from ? d.from : a, b > d.to ? d.to : b];
  }
  function tile(v, label) { return '<div class="tile"><b>' + esc(v) + '</b><span>' + esc(label) + '</span></div>'; }
  function shortCat(c) {
    return { 'Vehicle Delivery Photos': 'Delivery', 'Customer Video Testimonials': 'Testimonial', 'Showroom Photos & Videos': 'Showroom',
             'Event Photos & Videos': 'Event', 'ATL Activities': 'ATL', 'BTL Activities': 'BTL', 'Expo Activities': 'Expo' }[c] || c;
  }

  /* ================= employee report ================= */
  var empPeriod = 'day';
  $('e-period').querySelectorAll('button').forEach(function (b) {
    b.onclick = function () {
      empPeriod = b.dataset.p;
      $('e-period').querySelectorAll('button').forEach(function (x) { x.classList.toggle('is-on', x === b); });
      setEmpDefaults(empPeriod); loadEmployees();
    };
  });
  function setEmpDefaults(p) {
    var t = S.today;
    if (p === 'day') setRange('e', addDays(t, -6), t);
    if (p === 'week') setRange('e', addDays(t, -7 * 7 - ((new Date(t + 'T00:00:00Z').getUTCDay() + 6) % 7)), t);
    if (p === 'month') { var d = new Date(t + 'T00:00:00Z'); d.setUTCDate(1); d.setUTCMonth(d.getUTCMonth() - 5); setRange('e', d.toISOString().slice(0, 10), t); }
  }
  $('e-go').onclick = loadEmployees;

  function loadEmployees() {
    loading('emp-out', 'Building the report…');
    api('apiEmployeeReport', { from: $('e-from').value, to: $('e-to').value, period: empPeriod, locationId: $('e-loc').value })
      .then(renderEmployees).catch(function (e) { note('emp-out', 'err', esc(cleanErr(e))); });
  }

  function renderEmployees(r) {
    var max = 1;
    r.employees.forEach(function (p) { r.periods.forEach(function (pd) { var c = p.cells[pd.key]; if (c.p + c.v > max) max = c.p + c.v; }); });
    var unit = { day: 'day', week: 'week', month: 'month' }[r.period];
    var h = '<div class="tiles">' + tile(r.employees.filter(function (p) { return p.total; }).length, 'Staff who uploaded') +
      tile(r.zeroUploaders, 'Staff with no uploads') +
      tile(r.employees.reduce(function (s, p) { return s + p.photos; }, 0), 'Photos') +
      tile(r.employees.reduce(function (s, p) { return s + p.videos; }, 0), 'Videos') + '</div>';
    h += '<div class="card"><div class="card__head"><h3 style="margin:0">Uploads per employee, ' + unit + '-wise · ' + niceDate(r.from) + ' – ' + niceDate(r.to) + '</h3>' + xlsxBtn('emp-xlsx') + '</div>' +
      '<div class="small muted" style="margin-bottom:8px">Each cell: total files, with <b>photos / videos</b> underneath. Names in red uploaded nothing in this period.</div>' +
      '<div class="tbl-wrap"><table class="tbl"><thead><tr><th class="sticky-col">Employee</th>' +
      r.periods.map(function (p) { return '<th class="num">' + esc(p.label) + '</th>'; }).join('') +
      '<th class="num">Photos</th><th class="num">Videos</th><th class="num">Total</th><th>Last upload</th></tr></thead><tbody>' +
      r.employees.map(function (p) {
        return '<tr class="' + (p.total ? '' : 'zero') + '"><td class="sticky-col"><b>' + esc(p.name) + '</b> <span class="muted small">' + esc(p.loginId) + '</span><div class="muted small">' + esc(p.locations.join(', ')) + '</div></td>' +
          r.periods.map(function (pd) {
            var c = p.cells[pd.key], n = c.p + c.v;
            return '<td class="num"><span class="heat" style="' + heatStyle(n, max) + '" data-tip="' + esc(p.name) + ' · ' + esc(pd.label) + ': ' + c.p + ' photos, ' + c.v + ' videos">' + (n || '·') + '</span>' + (n ? '<div class="pv">' + c.p + ' / ' + c.v + '</div>' : '') + '</td>';
          }).join('') +
          '<td class="num">' + p.photos + '</td><td class="num">' + p.videos + '</td><td class="num"><b>' + p.total + '</b></td><td>' + (p.lastUpload ? niceDate(p.lastUpload) : '—') + '</td></tr>';
      }).join('') + '</tbody><tfoot><tr><td class="sticky-col">Total</td>' +
      r.periods.map(function (pd) { var c = r.colTotals[pd.key]; return '<td class="num">' + (c.p + c.v) + '<div class="pv">' + c.p + ' / ' + c.v + '</div></td>'; }).join('') +
      '<td class="num">' + r.employees.reduce(function (s, p) { return s + p.photos; }, 0) + '</td><td class="num">' + r.employees.reduce(function (s, p) { return s + p.videos; }, 0) + '</td><td class="num">' + r.employees.reduce(function (s, p) { return s + p.total; }, 0) + '</td><td></td></tr></tfoot></table></div></div>';
    $('emp-out').innerHTML = h;
    bindTips($('emp-out'));
    $('emp-xlsx').onclick = function () {
      var word = PERIOD_WORD[r.period];
      var lbl = function (p) { return r.period === 'day' ? niceDate(p.key) : p.label; };
      var locTxt = $('e-loc').value ? $('e-loc').options[$('e-loc').selectedIndex].text : 'All locations';
      var sub = niceDate(r.from) + ' to ' + niceDate(r.to) + ' · ' + locTxt + ' · downloaded ' + timeIST(new Date().toISOString());
      var head = ['Employee', 'Login ID', 'Locations'], widths = [24, 16, 40], foot = ['Total', '', ''];
      r.periods.forEach(function (p) { head.push(lbl(p) + ' – Photos', lbl(p) + ' – Videos', lbl(p) + ' – Total'); widths.push(12, 12, 12); var c = r.colTotals[p.key]; foot.push(c.p, c.v, c.p + c.v); });
      var tp = r.employees.reduce(function (s, p) { return s + p.photos; }, 0), tv = r.employees.reduce(function (s, p) { return s + p.videos; }, 0);
      head.push('Total photos', 'Total videos', 'Total files', 'Last upload'); widths.push(12, 12, 12, 14); foot.push(tp, tv, tp + tv, '');
      var matrix = { name: 'Employee ' + word.toLowerCase() + '-wise', title: 'Pillai & Sons — ' + word.toLowerCase() + '-wise uploads per employee', subtitle: sub,
        header: head, widths: widths, footer: foot,
        rows: r.employees.map(function (p) {
          var row = [p.name, p.loginId, p.locations.join(', ')];
          r.periods.forEach(function (pd) { var c = p.cells[pd.key]; row.push(c.p, c.v, c.p + c.v); });
          return row.concat([p.photos, p.videos, p.total, p.lastUpload ? niceDate(p.lastUpload) : '']);
        }) };
      var long = { name: word + ' x employee (list)', title: 'Pillai & Sons — one row per ' + word.toLowerCase() + ' and employee (for pivot tables)', subtitle: sub,
        header: [word, 'Employee', 'Login ID', 'Locations', 'Photos', 'Videos', 'Total files'], widths: [26, 24, 16, 40, 10, 10, 12], rows: [] };
      r.periods.forEach(function (pd) { r.employees.forEach(function (p) { var c = p.cells[pd.key]; long.rows.push([lbl(pd), p.name, p.loginId, p.locations.join(', '), c.p, c.v, c.p + c.v]); }); });
      XLSX.download('Pillai-employee-uploads_' + r.period + '-wise_' + r.from + '_to_' + r.to + '.xlsx', [matrix, long]);
    };
  }

  /* ================= uploads log ================= */
  $('l-go').onclick = loadLog;
  function loadLog() {
    loading('log-out', 'Loading uploads…');
    api('apiUploadsLog', { from: $('l-from').value, to: $('l-to').value, locationId: $('l-loc').value, category: $('l-cat').value,
                           mediaType: $('l-type').value, loginId: $('l-user').value.trim() })
      .then(renderLog).catch(function (e) { note('log-out', 'err', esc(cleanErr(e))); });
  }
  function renderLog(r) {
    var admin = S.user.role === 'admin';
    var h = '<div class="card"><div class="card__head"><h3 style="margin:0">' + r.total + ' upload' + (r.total === 1 ? '' : 's') + (r.total > r.items.length ? ' (showing newest ' + r.items.length + ')' : '') + '</h3>' + xlsxBtn('log-xlsx') + '</div>';
    if (!r.items.length) { $('log-out').innerHTML = h + '<p class="muted">No uploads match.</p></div>'; $('log-xlsx').onclick = function () {}; return; }
    h += '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>Uploaded</th><th>Activity date</th><th>Location</th><th>Category</th><th>Type</th><th>Employee</th><th>Note</th><th class="num">Size</th><th></th></tr></thead><tbody>' +
      r.items.map(function (x, i) {
        return '<tr><td>' + timeIST(x.uploadedAt) + '</td><td>' + niceDate(x.date) + '</td><td>' + esc(x.location) + '</td><td>' + esc(x.category) + '</td><td>' + (x.mediaType === 'Video' ? '🎬 Video' : '🖼️ Photo') + '</td>' +
          '<td>' + esc(x.employee) + ' <span class="muted small">' + esc(x.loginId) + '</span></td><td style="white-space:normal;max-width:220px">' + esc(x.description) + '</td><td class="num">' + x.sizeMB + ' MB</td>' +
          '<td class="nowrap"><a href="' + esc(x.url) + '" target="_blank" rel="noopener">Open</a>' + (admin ? ' &nbsp; <button class="link link--danger small" data-del="' + i + '">Delete</button>' : '') + '</td></tr>';
      }).join('') + '</tbody></table></div></div>';
    $('log-out').innerHTML = h;
    $('log-xlsx').onclick = function () {
      var btn = $('log-xlsx'); busy(btn, true, ' Preparing…');
      var q = { from: $('l-from').value, to: $('l-to').value, locationId: $('l-loc').value, category: $('l-cat').value,
                mediaType: $('l-type').value, loginId: $('l-user').value.trim(), forExport: true };
      api('apiUploadsLog', q).then(function (all) {
        XLSX.download('Pillai-uploads-list_' + q.from + '_to_' + q.to + '.xlsx', [{
          name: 'Uploads', title: 'Pillai & Sons — individual uploads', subtitle: niceDate(q.from) + ' to ' + niceDate(q.to) + ' · ' + all.total + ' files · downloaded ' + timeIST(new Date().toISOString()),
          header: ['Uploaded at', 'Activity date', 'Location', 'Category', 'Type', 'Employee', 'Login ID', 'Note', 'Size (MB)', 'File name', 'Drive link'],
          widths: [18, 14, 40, 28, 8, 22, 16, 30, 10, 60, 10],
          rows: all.items.map(function (x) { return [timeIST(x.uploadedAt), niceDate(x.date), x.location, x.category, x.mediaType, x.employee, x.loginId, x.description, x.sizeMB, x.fileName, { link: x.url, text: 'Open' }]; })
        }]);
      }).catch(function (e) { toast(cleanErr(e)); }).then(function () { busy(btn, false); });
    };
    $('log-out').querySelectorAll('[data-del]').forEach(function (b) {
      b.onclick = function () {
        var x = r.items[Number(b.dataset.del)];
        modal('<h2>Delete this upload?</h2><p>' + esc(x.fileName) + '</p><p class="small muted">The file goes to the Drive trash (it can be restored for 30 days) and stops counting in the reports.</p><div class="modal__foot"><button class="btn btn--ghost" data-close>Cancel</button><button class="btn" id="del-ok">Delete</button></div>', function () {
          $('del-ok').onclick = function () {
            busy($('del-ok'), true);
            api('apiDeleteUpload', x.ref).then(function () { closeModal(); toast('Upload deleted'); loadLog(); })
              .catch(function (e) { busy($('del-ok'), false); toast(cleanErr(e)); });
          };
        });
      };
    });
  }

  /* ================= admin: users & locations ================= */
  function loadAdmin() {
    loading('users-out'); loading('locs-out');
    loadStartingPassword();
    return api('apiAdminData').then(function (d) { S.admin = d; renderUsers(); renderLocs(); })
      .catch(function (e) { note('users-out', 'err', esc(cleanErr(e))); note('locs-out', 'err', esc(cleanErr(e))); });
  }
  function locName(id) {
    if (id === 'ALL') return 'All locations';
    var l = S.admin.locations.filter(function (x) { return x.id === id; })[0]; return l ? l.name : id + ' (missing)';
  }
  $('u-search').oninput = renderUsers; $('u-filter').onchange = renderUsers;

  function renderUsers() {
    if (!S.admin) return;
    var q = $('u-search').value.trim().toLowerCase(), f = $('u-filter').value;
    var list = S.admin.users.filter(function (u) {
      if (f === 'inactive' ? u.active : (f && u.role !== f)) return false;
      if (!q) return true;
      return (u.name + ' ' + u.loginId + ' ' + u.locations.map(locName).join(' ')).toLowerCase().indexOf(q) >= 0;
    });
    $('users-out').innerHTML = '<div class="small muted" style="margin-bottom:8px">' + list.length + ' of ' + S.admin.users.length + ' logins</div>' +
      '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>Name</th><th>Login ID</th><th>Role</th><th>Locations</th><th>Status</th><th>Last sign-in</th><th></th></tr></thead><tbody>' +
      list.map(function (u) {
        return '<tr><td><b>' + esc(u.name) + '</b><div class="muted small">' + esc(u.phone) + '</div></td><td>' + esc(u.loginId) + '</td><td><span class="tag tag--' + u.role + '">' + u.role + '</span></td>' +
          '<td style="white-space:normal;max-width:320px" class="small">' + esc(u.locations.map(locName).join(', ')) + '</td>' +
          '<td>' + (u.active ? '<span class="tag tag--on">Active</span>' : '<span class="tag tag--off">Disabled</span>') + (u.mustChange ? ' <span class="tag" title="Has not set own password yet">temp pw</span>' : '') + '</td>' +
          '<td class="small">' + (u.lastLogin ? timeIST(u.lastLogin) : '<span class="muted">never</span>') + '</td>' +
          '<td class="nowrap"><button class="link small" data-edit="' + esc(u.loginId) + '">Edit</button> &nbsp; <button class="link small" data-reset="' + esc(u.loginId) + '">Reset password</button></td></tr>';
      }).join('') + '</tbody></table></div>';
    $('users-out').querySelectorAll('[data-edit]').forEach(function (b) { b.onclick = function () { userForm(S.admin.users.filter(function (u) { return u.loginId === b.dataset.edit; })[0]); }; });
    $('users-out').querySelectorAll('[data-reset]').forEach(function (b) { b.onclick = function () { resetPw(b.dataset.reset); }; });
  }

  function locChecks(selected) {
    var byCity = {};
    S.admin.locations.filter(function (l) { return l.active; }).forEach(function (l) { (byCity[l.city] = byCity[l.city] || []).push(l); });
    var all = selected.indexOf('ALL') >= 0;
    return '<label><input type="checkbox" id="loc-all"' + (all ? ' checked' : '') + '> <b>All locations</b> (for head-office staff)</label>' +
      Object.keys(byCity).sort().map(function (c) {
        return '<div class="city">' + esc(c) + '</div>' + byCity[c].map(function (l) {
          return '<label><input type="checkbox" class="loc-cb" value="' + l.id + '"' + (selected.indexOf(l.id) >= 0 ? ' checked' : '') + (all ? ' disabled' : '') + '> ' + esc(l.name) + ' <span class="muted small">' + l.id + '</span></label>';
        }).join('');
      }).join('');
  }

  function shareText(r) {
    return 'Pillai & Sons Media Portal\nLogin ID: ' + r.loginId + '\nTemporary password: ' + r.tempPassword + '\nOpen: ' + PORTAL_LINK + '\nThe admin manages this password. Ask the admin if you need it changed.';
  }
  function showSecret(title, r) {
    var t = shareText(r);
    modal('<h2>' + esc(title) + '</h2><p>Give these details to <b>' + esc(r.name) + '</b>. The password is shown only once.</p>' +
      '<div class="small muted">Login ID</div><div class="secret" style="margin-bottom:10px">' + esc(r.loginId) + '</div>' +
      '<div class="small muted">Temporary password</div><div class="secret">' + esc(r.tempPassword) + '</div>' +
      '<div class="modal__foot"><a class="btn btn--ghost" target="_blank" rel="noopener" href="https://wa.me/?text=' + encodeURIComponent(t) + '">Share on WhatsApp</a><button class="btn btn--ghost" id="cp-sec">Copy</button><button class="btn" data-close>Done</button></div>',
      function () { $('cp-sec').onclick = function () { copyText(t); }; });
  }

  function userForm(u) {
    var isNew = !u;
    u = u || { loginId: '', name: '', phone: '', email: '', role: 'uploader', locations: [], active: true };
    modal('<h2>' + (isNew ? 'Add employee' : 'Edit ' + esc(u.name)) + '</h2>' +
      '<div class="row"><div class="grow field"><label class="f">Full name</label><input class="input" id="uf-name" value="' + esc(u.name) + '"></div>' +
      '<div class="grow field"><label class="f">Login ID</label><input class="input" id="uf-id" value="' + esc(u.loginId) + '"' + (isNew ? ' placeholder="e.g. ravi.tnj"' : ' disabled') + ' autocapitalize="none"></div></div>' +
      '<div class="row"><div class="grow field"><label class="f">Mobile</label><input class="input" id="uf-phone" inputmode="tel" value="' + esc(u.phone) + '"></div>' +
      '<div class="grow field"><label class="f">Email <span class="muted">(optional)</span></label><input class="input" id="uf-email" value="' + esc(u.email) + '"></div></div>' +
      '<div class="row"><div class="grow field"><label class="f">Role</label><select class="input" id="uf-role">' +
      [['uploader', 'Uploader — uploads only'], ['manager', 'Manager — uploads + reports for their locations'], ['admin', 'Admin — everything']].map(function (r) { return '<option value="' + r[0] + '"' + (u.role === r[0] ? ' selected' : '') + '>' + r[1] + '</option>'; }).join('') + '</select></div>' +
      (isNew ? '' : '<div class="field"><label class="f">Status</label><select class="input" id="uf-active"><option value="1"' + (u.active ? ' selected' : '') + '>Active</option><option value="0"' + (u.active ? '' : ' selected') + '>Disabled</option></select></div>') + '</div>' +
      '<div class="field" id="uf-locs-wrap"><label class="f">Locations this person uploads for</label><div class="loc-checks" id="uf-locs">' + locChecks(u.locations) + '</div></div>' +
      '<div id="uf-msg"></div><div class="modal__foot"><button class="btn btn--ghost" data-close>Cancel</button><button class="btn" id="uf-save">' + (isNew ? 'Create login' : 'Save') + '</button></div>',
      function () {
        var syncRole = function () { $('uf-locs-wrap').classList.toggle('hidden', $('uf-role').value === 'admin'); };
        $('uf-role').onchange = syncRole; syncRole();
        $('loc-all').onchange = function () { document.querySelectorAll('.loc-cb').forEach(function (c) { c.disabled = $('loc-all').checked; }); };
        $('uf-save').onclick = function () {
          var locs = $('loc-all').checked ? ['ALL'] : Array.prototype.map.call(document.querySelectorAll('.loc-cb:checked'), function (c) { return c.value; });
          var payload = { isNew: isNew, loginId: $('uf-id').value, name: $('uf-name').value, phone: $('uf-phone').value, email: $('uf-email').value,
                          role: $('uf-role').value, locations: locs, active: isNew ? true : $('uf-active').value === '1' };
          busy($('uf-save'), true);
          api('apiSaveUser', payload).then(function (r) {
            loadAdmin();
            if (isNew) showSecret('Login created', r); else { closeModal(); toast('Saved'); }
          }).catch(function (e) { busy($('uf-save'), false); note('uf-msg', 'err', esc(cleanErr(e))); });
        };
      });
  }
  $('u-add').onclick = function () { userForm(null); };

  function loadStartingPassword() {
    return api('apiGetStartingPassword').then(function (r) { $('sp-pw').value = r.password; })
      .catch(function (e) { note('sp-msg', 'err', esc(cleanErr(e))); });
  }
  $('sp-save').onclick = function () {
    busy($('sp-save'), true);
    api('apiSetStartingPassword', $('sp-pw').value).then(function () {
      busy($('sp-save'), false); note('sp-msg', 'ok', 'Saved. New logins and password resets will use this password.');
    }).catch(function (e) { busy($('sp-save'), false); note('sp-msg', 'err', esc(cleanErr(e))); });
  };

  function resetPw(loginId) {
    modal('<h2>Reset password for ' + esc(loginId) + '?</h2><p>The password will be set to the current starting password. The person will be signed out everywhere. Only the admin can change it.</p><div class="modal__foot"><button class="btn btn--ghost" data-close>Cancel</button><button class="btn" id="rp-ok">Reset password</button></div>', function () {
      $('rp-ok').onclick = function () {
        busy($('rp-ok'), true);
        api('apiResetPassword', loginId).then(function (r) { showSecret('Password reset', r); loadAdmin(); })
          .catch(function (e) { busy($('rp-ok'), false); toast(cleanErr(e)); });
      };
    });
  }

  $('u-bulk').onclick = function () {
    var ids = S.admin ? S.admin.locations.filter(function (l) { return l.active; }).map(function (l) { return l.id + ' = ' + l.name; }).join('\n') : '';
    modal('<h2>Add many employees</h2><p class="small">One person per line:<br><code>loginId, Full Name, mobile, role, location IDs</code><br>Role is <i>uploader</i>, <i>manager</i> or <i>admin</i>. Separate several location IDs with spaces.</p>' +
      '<textarea class="input" id="bk-text" rows="8" placeholder="ravi.tnj, Ravi Kumar, 9876543210, uploader, L24&#10;priya.kbk, Priya S, 9876500000, manager, L07 L08 L09 L10"></textarea>' +
      '<details style="margin-top:8px"><summary class="small">Location IDs</summary><pre class="small" style="white-space:pre-wrap;max-height:180px;overflow:auto">' + esc(ids) + '</pre></details>' +
      '<div id="bk-msg"></div><div class="modal__foot"><button class="btn btn--ghost" data-close>Cancel</button><button class="btn" id="bk-ok">Create logins</button></div>', function () {
        $('bk-ok').onclick = function () {
          busy($('bk-ok'), true);
          api('apiBulkAddUsers', $('bk-text').value).then(function (r) {
            loadAdmin();
            var list = r.created.map(function (c) { return [c.name, c.loginId, c.tempPassword]; });
            modal('<h2>' + r.created.length + ' login' + (r.created.length === 1 ? '' : 's') + ' created</h2>' +
              (r.errors.length ? '<div class="note note--warn">' + r.errors.map(esc).join('<br>') + '</div>' : '') +
              (list.length ? '<p class="small">Download the list now — temporary passwords are shown only once.</p><div class="tbl-wrap" style="max-height:300px"><table class="tbl"><thead><tr><th>Name</th><th>Login ID</th><th>Temporary password</th></tr></thead><tbody>' +
                list.map(function (x) { return '<tr><td>' + esc(x[0]) + '</td><td>' + esc(x[1]) + '</td><td><code>' + esc(x[2]) + '</code></td></tr>'; }).join('') + '</tbody></table></div>' : '') +
              '<div class="modal__foot">' + (list.length ? '<button class="btn btn--ghost" id="bk-csv">Download list (Excel)</button>' : '') + '<button class="btn" data-close>Done</button></div>', function () {
                if ($('bk-csv')) $('bk-csv').onclick = function () { XLSX.download('new-logins.xlsx', [{ name: 'New logins', title: 'Pillai & Sons Media Portal — new logins', subtitle: 'Temporary passwords: each person sets their own at first sign-in', header: ['Name', 'Login ID', 'Temporary password', 'Portal'], widths: [26, 18, 22, 48], rows: list.map(function (x) { return x.concat([PORTAL_LINK]); }) }]); };
              });
          }).catch(function (e) { busy($('bk-ok'), false); note('bk-msg', 'err', esc(cleanErr(e))); });
        };
      });
  };

  function renderLocs() {
    if (!S.admin) return;
    $('locs-out').innerHTML = '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>ID</th><th>Name</th><th>City</th><th>Channel</th><th>Type</th><th>Status</th><th></th></tr></thead><tbody>' +
      S.admin.locations.map(function (l) {
        return '<tr><td>' + l.id + '</td><td><b>' + esc(l.name) + '</b></td><td>' + esc(l.city) + '</td><td>' + esc(l.channel) + '</td><td>' + esc(l.type) + '</td><td>' + (l.active ? '<span class="tag tag--on">Active</span>' : '<span class="tag tag--off">Closed</span>') + '</td><td><button class="link small" data-loc="' + l.id + '">Edit</button></td></tr>';
      }).join('') + '</tbody></table></div>';
    $('locs-out').querySelectorAll('[data-loc]').forEach(function (b) { b.onclick = function () { locForm(S.admin.locations.filter(function (l) { return l.id === b.dataset.loc; })[0]); }; });
  }
  function locForm(l) {
    var isNew = !l;
    l = l || { name: '', city: '', channel: 'ARENA', type: 'Sales', active: true, address: '' };
    var inp = function (id, label, v) { return '<div class="grow field"><label class="f">' + label + '</label><input class="input" id="lf-' + id + '" value="' + esc(v) + '"></div>'; };
    modal('<h2>' + (isNew ? 'Add location' : 'Edit ' + esc(l.id)) + '</h2>' + inp('name', 'Display name (e.g. Thanjavur – ARENA (AMC Road))', l.name) +
      '<div class="row">' + inp('city', 'City', l.city) + inp('channel', 'Channel (ARENA / NEXA / True Value…)', l.channel) + inp('type', 'Type (Sales / Service…)', l.type) + '</div>' + inp('address', 'Address', l.address) +
      (isNew ? '' : '<div class="field"><label class="f">Status</label><select class="input" id="lf-active"><option value="1"' + (l.active ? ' selected' : '') + '>Active</option><option value="0"' + (l.active ? '' : ' selected') + '>Closed (hidden from staff)</option></select></div>') +
      '<div id="lf-msg"></div><div class="modal__foot"><button class="btn btn--ghost" data-close>Cancel</button><button class="btn" id="lf-save">Save</button></div>', function () {
        $('lf-save').onclick = function () {
          busy($('lf-save'), true);
          api('apiSaveLocation', { isNew: isNew, id: l.id, name: $('lf-name').value, city: $('lf-city').value, channel: $('lf-channel').value, type: $('lf-type').value,
                                   address: $('lf-address').value, active: isNew ? true : $('lf-active').value === '1' })
            .then(function () { closeModal(); toast('Saved — staff see the change at their next sign-in'); loadAdmin(); })
            .catch(function (e) { busy($('lf-save'), false); note('lf-msg', 'err', esc(cleanErr(e))); });
        };
      });
  }
  $('loc-add').onclick = function () { locForm(null); };
})();
