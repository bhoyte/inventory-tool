/* Nabis Inventory Investigation Platform */
(function () {
  'use strict';

  var SESSION_KEY = 'nabis_inv_platform_v2';
  var SETTINGS_KEY = 'nabis_inv_settings_v1';
  var LEADER_SESSION_KEY = 'nabis_leader_session_v1';
  var LEADER_SESSION_MS = 30 * 60 * 1000;
  var WORKBOOK_KEY = 'nabis_inv_workbook_v1';
  var SOURCES_KEY = 'nabis_inv_sources_v1';
  var WINS_KEY = 'nabis_inv_wins_v1';
  var ALL_SHEET = '__all__';
  var workbook = loadWorkbook();
  var importSources = loadImportSources();
  var pendingImport = null;
  var activeSheet = '';
  var activeQueue = 'all';
  var activeView = 'investigate';
  var filtered = [];
  var pageRows = [];
  var selectedKey = null;
  var sortCol = 'priority';
  var sortDir = -1;
  var groupBySku = false;
  var currentPage = 1;
  var pageSize = 100;
  var investigatorModes = {};
  var cases = loadCases();
  var settings = loadSettings();
  var skuAddressMap = {};
  var lastSnapshot = {};
  var importDiff = null;
  var charts = {};
  var impactCharts = {};
  var wins = loadWins();
  var lineage = { model: null, selected: null, view: { tx: 0, ty: 0, scale: 1 } };

  var SCHEMA_MAP = {
    picc: {
      lob: ['lob'], qty: ['current quantity'], pick: ['outstanding pick quantity'],
      address: ['address'], sku: ['sku'], date: ['received date'], tag: ['product id tag'],
      desc: ['item description'], metrc: ['metrc amount'], batch: ['item batch'],
      notes: ['invetsigation notes', 'investigation notes']
    },
    standard: {
      qty: ['current quantity'], address: ['warehouse location', 'address'], sku: ['sku'],
      tag: ['product id tag'], desc: ['item description'], metrc: ['metrc amount', 'metric'], asn: ['asn']
    },
    bloom: {
      lob: ['warehouse'], qty: ['current quantity'], address: ['warehouse location'], sku: ['sku'],
      date: ['received date'], tag: ['product id tag'], desc: ['item description'], metrc: ['metrc amount']
    },
    acreage: {
      receiptId: ['item receipt location id'], asn: ['asn'], lob: ['lob'], warehouse: ['warehouse'],
      qty: ['current quantity'], address: ['warehouse location'], sku: ['sku'], date: ['received date'],
      tag: ['product id tag'], desc: ['item description'], metrc: ['metric', 'metrc amount']
    },
    metrc: {
      tag: ['tag', 'label', 'package label', 'metrc tag', 'package tag', 'uid', 'product id tag'],
      qty: ['quantity', 'qty', 'remaining quantity', 'current quantity', 'metrc amount', 'on hand', 'units'],
      address: ['location', 'address', 'warehouse location', 'sublocation'],
      desc: ['item', 'product', 'item name', 'product name', 'item description', 'strain', 'item strain'],
      batch: ['batch', 'production batch', 'item batch', 'production batch number', 'source production batch'],
      notes: ['notes', 'note', 'investigation notes', 'invetsigation notes', 'lab test status'],
      date: ['received date', 'package date', 'date', 'packaged date', 'received from manifest date'],
      sku: ['sku', 'product id', 'item id']
    },
    stakeholder: {
      sku: ['sku', 'product id', 'item id', 'uuid'],
      tag: ['tag', 'label', 'metrc', 'uid', 'product id tag'],
      address: ['location', 'address', 'bin', 'warehouse location', 'loc'],
      qty: ['quantity', 'qty', 'on hand', 'on-hand', 'current quantity', 'units'],
      metrc: ['metrc', 'metrc amount', 'metric', 'compliance qty'],
      desc: ['description', 'product', 'item', 'item description', 'name'],
      batch: ['batch', 'lot', 'item batch'],
      notes: ['notes', 'comment', 'comments', 'investigation notes'],
      date: ['date', 'received', 'received date']
    }
  };

  var CANONICAL_FIELDS = [
    { id: 'sku', label: 'SKU', required: true },
    { id: 'tag', label: 'METRC tag' },
    { id: 'address', label: 'Location' },
    { id: 'qty', label: 'On-hand qty' },
    { id: 'metrc', label: 'METRC amount' },
    { id: 'desc', label: 'Description' },
    { id: 'batch', label: 'Batch' },
    { id: 'notes', label: 'Notes' },
    { id: 'date', label: 'Date' },
    { id: 'pick', label: 'Pick status' },
    { id: 'lob', label: 'LOB / warehouse' }
  ];

  function $(id) { return document.getElementById(id); }

  function loadWorkbook() {
    try {
      var w = JSON.parse(localStorage.getItem(WORKBOOK_KEY) || 'null');
      if (w && w.sheets && w.sheetNames) return w;
    } catch (e) {}
    return { sheets: {}, sheetNames: [], fileName: '' };
  }
  function saveWorkbook() {
    try { localStorage.setItem(WORKBOOK_KEY, JSON.stringify(workbook)); } catch (e) { toast('Dataset too large to auto-save — export session often'); }
  }
  function loadImportSources() {
    try { return JSON.parse(localStorage.getItem(SOURCES_KEY) || '[]'); } catch (e) { return []; }
  }
  function saveImportSources() {
    try { localStorage.setItem(SOURCES_KEY, JSON.stringify(importSources)); } catch (e) {}
  }
  function reconcileImportSources() {
    if (importSources.length) return;
    var added = false;
    workbook.sheetNames.forEach(function (name) {
      if (name === ALL_SHEET) return;
      var rows = workbook.sheets[name] || [];
      if (!rows.length) return;
      importSources.push({
        file: rows[0].importFile || '(saved session)',
        sheet: name,
        type: rows[0].importType || 'unknown',
        rows: rows.length,
        at: rows[0].importedAt || new Date().toISOString(),
        mode: 'add'
      });
      added = true;
    });
    if (added) saveImportSources();
  }
  function renderSourceList() {
    var el = $('sourceList');
    if (!el) return;
    if (!importSources.length) { el.innerHTML = '<li>No files loaded yet</li>'; return; }
    el.innerHTML = importSources.slice().reverse().slice(0, 8).map(function (s) {
      return '<li><strong>' + esc(s.sheet) + '</strong> · ' + esc(s.file) + '<br>' + s.rows + ' rows · ' + esc(s.type) + ' · ' + new Date(s.at).toLocaleString() + '</li>';
    }).join('');
  }

  var PHOTO_DB = 'nabis_inv_photos_v1';
  var photoDbPromise = null;
  var lightboxPhoto = null;

  function openPhotoDb() {
    if (photoDbPromise) return photoDbPromise;
    photoDbPromise = new Promise(function (resolve, reject) {
      var req = indexedDB.open(PHOTO_DB, 1);
      req.onupgradeneeded = function (e) {
        var db = e.target.result;
        if (!db.objectStoreNames.contains('photos')) {
          var store = db.createObjectStore('photos', { keyPath: 'id' });
          store.createIndex('caseKey', 'caseKey', { unique: false });
        }
      };
      req.onsuccess = function (e) { resolve(e.target.result); };
      req.onerror = function () { reject(req.error); };
    });
    return photoDbPromise;
  }

  function photoId() {
    return 'ph_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 8);
  }

  function compressImage(file, maxDim, quality) {
    maxDim = maxDim || 1600;
    quality = quality || 0.82;
    return new Promise(function (resolve, reject) {
      var url = URL.createObjectURL(file);
      var img = new Image();
      img.onload = function () {
        URL.revokeObjectURL(url);
        var w = img.width, h = img.height;
        if (w > maxDim || h > maxDim) {
          if (w > h) { h = Math.round(h * maxDim / w); w = maxDim; }
          else { w = Math.round(w * maxDim / h); h = maxDim; }
        }
        var canvas = document.createElement('canvas');
        canvas.width = w;
        canvas.height = h;
        canvas.getContext('2d').drawImage(img, 0, 0, w, h);
        canvas.toBlob(function (blob) {
          if (blob) resolve(blob);
          else reject(new Error('Compress failed'));
        }, 'image/jpeg', quality);
      };
      img.onerror = reject;
      img.src = url;
    });
  }

  function dbPutPhoto(record) {
    return openPhotoDb().then(function (db) {
      return new Promise(function (resolve, reject) {
        var tx = db.transaction('photos', 'readwrite');
        tx.objectStore('photos').put(record);
        tx.oncomplete = function () { resolve(record); };
        tx.onerror = function () { reject(tx.error); };
      });
    });
  }

  function dbGetPhoto(id) {
    return openPhotoDb().then(function (db) {
      return new Promise(function (resolve, reject) {
        var req = db.transaction('photos', 'readonly').objectStore('photos').get(id);
        req.onsuccess = function () { resolve(req.result); };
        req.onerror = function () { reject(req.error); };
      });
    });
  }

  function dbDeletePhoto(id) {
    return openPhotoDb().then(function (db) {
      return new Promise(function (resolve, reject) {
        var tx = db.transaction('photos', 'readwrite');
        tx.objectStore('photos').delete(id);
        tx.oncomplete = function () { resolve(); };
        tx.onerror = function () { reject(tx.error); };
      });
    });
  }

  function dbPhotosForCase(caseKey) {
    return openPhotoDb().then(function (db) {
      return new Promise(function (resolve, reject) {
        var req = db.transaction('photos', 'readonly').objectStore('photos').index('caseKey').getAll(caseKey);
        req.onsuccess = function () { resolve(req.result || []); };
        req.onerror = function () { reject(req.error); };
      });
    });
  }

  function dbAllPhotos() {
    return openPhotoDb().then(function (db) {
      return new Promise(function (resolve, reject) {
        var req = db.transaction('photos', 'readonly').objectStore('photos').getAll();
        req.onsuccess = function () { resolve(req.result || []); };
        req.onerror = function () { reject(req.error); };
      });
    });
  }

  function ensurePhotoIds(c) {
    if (!c.photoIds) c.photoIds = [];
    return c.photoIds;
  }

  function addPhotoToCase(caseKey, file, caption) {
    return compressImage(file).then(function (blob) {
      var id = photoId();
      var record = {
        id: id,
        caseKey: caseKey,
        blob: blob,
        caption: caption || file.name || 'Evidence photo',
        addedAt: new Date().toISOString(),
        addedBy: auditor() || 'Unknown',
        fileName: (file.name || 'photo.jpg').replace(/\.[^.]+$/, '') + '.jpg'
      };
      return dbPutPhoto(record).then(function () {
        var c = cases[caseKey];
        if (c) {
          ensurePhotoIds(c).push(id);
          logAction(c, 'Photo evidence added', auditor());
          saveCases();
        }
        return record;
      });
    });
  }

  function removePhotoFromCase(caseKey, photoIdVal) {
    return dbDeletePhoto(photoIdVal).then(function () {
      var c = cases[caseKey];
      if (c && c.photoIds) {
        c.photoIds = c.photoIds.filter(function (id) { return id !== photoIdVal; });
        logAction(c, 'Photo evidence removed', auditor());
        saveCases();
      }
    });
  }

  function photoObjectUrl(record) {
    return URL.createObjectURL(record.blob);
  }

  function renderPhotoSection(r, c) {
    var grid = $('photoGrid');
    if (!grid) return;
    grid.innerHTML = '<div style="color:var(--muted);font-size:.74rem">Loading…</div>';
    dbPhotosForCase(r.key).then(function (photos) {
      if (!photos.length) {
        grid.innerHTML = '<div class="photo-drop">No photos yet — use Add photo or drop images here</div>';
        return;
      }
      grid.innerHTML = photos.map(function (p) {
        var url = photoObjectUrl(p);
        return '<div class="photo-thumb" data-id="' + esc(p.id) + '" data-url="' + esc(url) + '">' +
          '<img src="' + url + '" alt="' + esc(p.caption) + '">' +
          '<button class="del" data-del="' + esc(p.id) + '" title="Remove">×</button></div>';
      }).join('');
      grid.querySelectorAll('.photo-thumb').forEach(function (el) {
        el.onclick = function (e) {
          if (e.target.classList.contains('del')) return;
          openLightbox(el.getAttribute('data-id'));
        };
      });
      grid.querySelectorAll('.del').forEach(function (btn) {
        btn.onclick = function (e) {
          e.stopPropagation();
          if (!confirm('Remove this photo?')) return;
          removePhotoFromCase(r.key, btn.getAttribute('data-del')).then(function () {
            renderPhotoSection(r, c);
            toast('Photo removed');
          });
        };
      });
    }).catch(function () { grid.innerHTML = '<div style="color:var(--danger);font-size:.74rem">Could not load photos</div>'; });
  }

  function openLightbox(id) {
    dbGetPhoto(id).then(function (p) {
      if (!p) return;
      lightboxPhoto = p;
      $('lightboxImg').src = photoObjectUrl(p.blob);
      $('lightboxCaption').innerHTML = '<strong>' + esc(p.caption) + '</strong><br>' +
        esc(p.addedBy) + ' · ' + new Date(p.addedAt).toLocaleString() + '<br>' +
        '<span class="mono" style="font-size:.68rem">Case: ' + esc(p.caseKey.slice(0, 60)) + '</span>';
      $('photoLightbox').classList.add('show');
    });
  }

  function handlePhotoFiles(caseKey, files) {
    var list = Array.prototype.slice.call(files || []).filter(function (f) { return f.type.indexOf('image/') === 0; });
    if (!list.length) { toast('No images selected'); return Promise.resolve(); }
    var chain = Promise.resolve();
    list.forEach(function (file) {
      chain = chain.then(function () { return addPhotoToCase(caseKey, file); });
    });
    return chain.then(function () {
      toast(list.length + ' photo(s) attached');
      var r = findRow(caseKey);
      if (r) { openDetail(caseKey); }
    }).catch(function () { toast('Failed to attach photo'); });
  }

  function exportEvidencePackage() {
    if (typeof JSZip === 'undefined') { toast('ZIP library not loaded'); return; }
    toast('Building evidence package…');
    dbAllPhotos().then(function (photos) {
      var zip = new JSZip();
      zip.file('session.json', JSON.stringify({
        cases: cases,
        wins: wins,
        exportedAt: new Date().toISOString(),
        auditor: auditor(),
        version: 2
      }, null, 2));
      var manifest = photos.map(function (p) {
        return { id: p.id, caseKey: p.caseKey, caption: p.caption, addedAt: p.addedAt, addedBy: p.addedBy, fileName: p.fileName };
      });
      zip.file('photos/manifest.json', JSON.stringify(manifest, null, 2));
      var folder = zip.folder('photos');
      photos.forEach(function (p) {
        folder.file(p.id + '.jpg', p.blob);
      });
      return zip.generateAsync({ type: 'blob' });
    }).then(function (blob) {
      var a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = 'ROC_Evidence_' + new Date().toISOString().slice(0, 10) + '.zip';
      a.click();
      toast('Evidence package downloaded');
    }).catch(function () { toast('Export failed'); });
  }

  function importEvidencePackage(file) {
    if (!file || typeof JSZip === 'undefined') return;
    toast('Importing evidence…');
    var reader = new FileReader();
    reader.onload = function (e) {
      JSZip.loadAsync(e.target.result).then(function (zip) {
        return zip.file('session.json').async('string').then(function (txt) {
          var data = JSON.parse(txt);
          if (data.cases) cases = data.cases;
          if (data.wins) {
            data.wins.forEach(function (w) {
              if (!wins.some(function (x) { return x.id === w.id; })) wins.push(w);
            });
          }
          saveCases();
          saveWins();
          return zip.file('photos/manifest.json').async('string').catch(function () { return '[]'; });
        }).then(function (manifestTxt) {
          var manifest = JSON.parse(manifestTxt || '[]');
          var chain = Promise.resolve();
          manifest.forEach(function (meta) {
            chain = chain.then(function () {
              return zip.file('photos/' + meta.id + '.jpg').async('blob').then(function (blob) {
                return dbPutPhoto({
                  id: meta.id,
                  caseKey: meta.caseKey,
                  blob: blob,
                  caption: meta.caption,
                  addedAt: meta.addedAt,
                  addedBy: meta.addedBy,
                  fileName: meta.fileName
                });
              });
            });
          });
          return chain;
        });
      }).then(function () {
        applyQueue();
        toast('Evidence package imported');
      }).catch(function () { toast('Invalid evidence package'); });
    };
    reader.readAsArrayBuffer(file);
  }

  function loadWins() {
    try { return JSON.parse(localStorage.getItem(WINS_KEY) || '[]'); } catch (e) { return []; }
  }
  function saveWins() {
    try { localStorage.setItem(WINS_KEY, JSON.stringify(wins)); } catch (e) { toast('Could not save wins archive'); }
  }
  function caseOpenedAt(c) {
    if (!c || !c.history || !c.history.length) return null;
    return c.history[0].at;
  }
  function winIdFor(r, closedAt) {
    return r.key + '|' + (closedAt || '');
  }
  function archiveWin(r, c, silent) {
    if (!r || !c || c.status !== 'closed' || !c.closedAt) return;
    var id = winIdFor(r, c.closedAt);
    if (wins.some(function (w) { return w.id === id; })) return;
    var opened = caseOpenedAt(c);
    var closed = new Date(c.closedAt);
    var daysToResolve = opened ? Math.max(0, Math.round((closed - new Date(opened)) / 86400000)) : null;
    var by = auditor();
    if (!by && c.history && c.history.length) {
      for (var i = c.history.length - 1; i >= 0; i--) {
        if (c.history[i].by) { by = c.history[i].by; break; }
      }
    }
    wins.push({
      id: id,
      caseKey: r.key,
      closedAt: c.closedAt,
      openedAt: opened,
      daysToResolve: daysToResolve,
      investigator: by || 'Unknown',
      site: 'Nabis ROC',
      product: r.product,
      address: r.address,
      sku: r.sku,
      tag: r.tag,
      batch: r.batch,
      qty: r.qty,
      metrc: r.metrc,
      variance: r.variance,
      varianceAbs: r.variance != null ? Math.abs(r.variance) : null,
      flags: (r.flags || []).slice(),
      priority: r.priority,
      findings: (c.findings || '').trim(),
      sheet: r.sheet,
      photoIds: (c.photoIds || []).slice(),
      photoCount: (c.photoIds || []).length
    });
    saveWins();
    c.archivedWinId = id;
    saveCases();
    if (!silent) toast('Recorded in Impact report');
  }
  function sealCase(r, c) {
    if (c.status !== 'closed') return;
    if (!c.closedAt) c.closedAt = new Date().toISOString();
  }
  function findRowAnywhere(key) {
    var rows = activeRows();
    for (var i = 0; i < rows.length; i++) if (rows[i].key === key) return rows[i];
    var names = workbook.sheetNames;
    for (var s = 0; s < names.length; s++) {
      if (names[s] === ALL_SHEET) continue;
      var sheetRows = workbook.sheets[names[s]] || [];
      for (var j = 0; j < sheetRows.length; j++) if (sheetRows[j].key === key) return sheetRows[j];
    }
    return null;
  }
  function winsInYear(year) {
    return wins.filter(function (w) { return new Date(w.closedAt).getFullYear() === year; });
  }
  function winsInMonth(year, month) {
    return wins.filter(function (w) {
      var d = new Date(w.closedAt);
      return d.getFullYear() === year && d.getMonth() === month;
    });
  }
  function computeImpactStats() {
    var now = new Date();
    var y = now.getFullYear();
    var ytd = winsInYear(y);
    var prior = winsInYear(y - 1);
    var month = winsInMonth(y, now.getMonth());
    var days = ytd.filter(function (w) { return w.daysToResolve != null; }).map(function (w) { return w.daysToResolve; });
    var avgDays = days.length ? (days.reduce(function (a, b) { return a + b; }, 0) / days.length) : null;
    var varUnits = ytd.reduce(function (s, w) { return s + (w.varianceAbs || 0); }, 0);
    var yoy = prior.length ? Math.round((ytd.length - prior.length) / prior.length * 100) : (ytd.length ? 100 : 0);
    var flagCounts = {};
    ytd.forEach(function (w) {
      (w.flags || []).forEach(function (f) { flagCounts[f] = (flagCounts[f] || 0) + 1; });
    });
    var byInvestigator = {};
    ytd.forEach(function (w) {
      var inv = w.investigator || 'Unknown';
      byInvestigator[inv] = (byInvestigator[inv] || 0) + 1;
    });
    return {
      year: y, ytd: ytd, prior: prior, month: month, total: wins.length,
      ytdCount: ytd.length, priorCount: prior.length, monthCount: month.length,
      yoy: yoy, avgDays: avgDays, varUnits: varUnits, flagCounts: flagCounts, byInvestigator: byInvestigator
    };
  }
  function destroyImpactCharts() {
    Object.keys(impactCharts).forEach(function (k) { if (impactCharts[k]) impactCharts[k].destroy(); });
    impactCharts = {};
  }
  function renderImpact() {
    var el = $('impactContent');
    var stats = computeImpactStats();
    var yoyClass = stats.yoy >= 0 ? 'yoy-up' : 'yoy-down';
    var yoySign = stats.yoy >= 0 ? '+' : '';

    el.innerHTML =
      '<div class="impact-hero">' +
      '<h2>Investigation Impact — ' + stats.year + '</h2>' +
      '<p>Opt-in record of resolved investigations. Nothing is archived unless you explicitly check "Record in Impact" when closing.</p>' +
      '</div>' +
      '<div style="display:flex;gap:8px;flex-wrap:wrap;margin-bottom:14px">' +
      '<button class="btn primary" id="btnImpactReport">Download management report</button>' +
      '<button class="btn" id="btnExportWinsCsv">Export wins CSV</button>' +
      '<button class="btn danger" id="btnClearWins">Clear wins archive</button>' +
      '</div>' +
      '<div class="dash-grid">' +
      '<div class="dash-card"><div class="l">Resolved YTD (' + stats.year + ')</div><div class="v" style="color:var(--ok)">' + stats.ytdCount + '</div></div>' +
      '<div class="dash-card"><div class="l">Resolved ' + (stats.year - 1) + '</div><div class="v">' + stats.priorCount + '</div></div>' +
      '<div class="dash-card"><div class="l">YoY change</div><div class="v ' + yoyClass + '">' + yoySign + stats.yoy + '%</div></div>' +
      '<div class="dash-card"><div class="l">This month</div><div class="v">' + stats.monthCount + '</div></div>' +
      '<div class="dash-card"><div class="l">All-time resolved</div><div class="v">' + stats.total + '</div></div>' +
      '<div class="dash-card"><div class="l">Avg days to resolve (YTD)</div><div class="v">' + (stats.avgDays != null ? stats.avgDays.toFixed(1) : '—') + '</div></div>' +
      '<div class="dash-card"><div class="l">Variance units addressed (YTD)</div><div class="v">' + Math.round(stats.varUnits).toLocaleString() + '</div></div>' +
      '</div>' +
      '<div class="chart-row">' +
      '<div class="chart-box wide"><h3>Resolutions by month — ' + stats.year + '</h3><div class="chart-wrap"><canvas id="chartImpactMonthly"></canvas></div></div>' +
      '<div class="chart-box"><h3>Year over year</h3><div class="chart-wrap"><canvas id="chartImpactYoy"></canvas></div></div>' +
      '<div class="chart-box"><h3>By issue type (YTD)</h3><div class="chart-wrap"><canvas id="chartImpactFlags"></canvas></div></div>' +
      '</div>' +
      '<div class="section-header" style="margin:16px 0 8px"><div><div class="section-title">Recent wins</div><div class="section-subtitle">Last 50 sealed investigations</div></div></div>' +
      '<div style="overflow:auto;max-height:400px;border:1px solid var(--border);border-radius:var(--radius)">' +
      '<table class="win-table"><thead><tr><th>Closed</th><th>Investigator</th><th>Product</th><th>Location</th><th>Var</th><th>📷</th><th>Days</th><th>Findings</th></tr></thead>' +
      '<tbody id="winsTableBody"></tbody></table></div>';

    var tbody = $('winsTableBody');
    var recent = wins.slice().sort(function (a, b) { return b.closedAt.localeCompare(a.closedAt); }).slice(0, 50);
    if (!recent.length) {
      tbody.innerHTML = '<tr><td colspan="8" style="text-align:center;color:var(--muted);padding:24px">No wins recorded yet. Check "Record in Impact" when approving a closure to add one.</td></tr>';
    } else {
      tbody.innerHTML = recent.map(function (w) {
        var v = w.variance != null ? ((w.variance > 0 ? '+' : '') + w.variance) : '—';
        var photos = w.photoCount || (w.photoIds ? w.photoIds.length : 0);
        var photoCell = photos ? '<span class="photo-badge link view-win-photos" data-ids="' + esc((w.photoIds || []).join(',')) + '">' + photos + '</span>' : '—';
        return '<tr><td style="white-space:nowrap">' + new Date(w.closedAt).toLocaleDateString() + '</td>' +
          '<td>' + esc(w.investigator) + '</td><td title="' + esc(w.product) + '">' + esc((w.product || '').slice(0, 28)) + '</td>' +
          '<td class="mono" style="font-size:.68rem">' + esc(w.address || '—') + '</td>' +
          '<td>' + v + '</td><td>' + photoCell + '</td><td>' + (w.daysToResolve != null ? w.daysToResolve : '—') + '</td>' +
          '<td style="max-width:220px;font-size:.72rem">' + esc((w.findings || '').slice(0, 100)) + (w.findings && w.findings.length > 100 ? '…' : '') + '</td></tr>';
      }).join('');
    }

    $('btnImpactReport').onclick = exportImpactReport;
    $('btnExportWinsCsv').onclick = exportWinsCsv;
    $('btnClearWins').onclick = clearWinsArchive;
    document.querySelectorAll('.view-win-photos').forEach(function (el) {
      el.onclick = function () {
        var ids = el.getAttribute('data-ids').split(',').filter(Boolean);
        if (ids[0]) openLightbox(ids[0]);
      };
    });

    destroyImpactCharts();
    var tx = cssVar('--text'), mt = cssVar('--muted'), bd = cssVar('--border');
    var pal = [cssVar('--ok'), cssVar('--accent'), cssVar('--metrc'), cssVar('--warn'), cssVar('--purple')];

    var months = [];
    var monthCounts = [];
    for (var m = 0; m < 12; m++) {
      months.push(new Date(stats.year, m, 1).toLocaleString('default', { month: 'short' }));
      monthCounts.push(winsInMonth(stats.year, m).length);
    }
    impactCharts.monthly = new Chart($('chartImpactMonthly'), {
      type: 'line',
      data: {
        labels: months,
        datasets: [{ label: 'Resolved', data: monthCounts, borderColor: cssVar('--ok'), backgroundColor: 'rgba(34,197,94,.15)', fill: true, tension: 0.3 }]
      },
      options: {
        plugins: { legend: { display: false } },
        scales: { x: { ticks: { color: mt }, grid: { color: bd } }, y: { ticks: { color: mt, stepSize: 1 }, grid: { color: bd } } },
        maintainAspectRatio: false
      }
    });

    var years = [stats.year - 2, stats.year - 1, stats.year].filter(function (yr) { return yr >= 2020; });
    impactCharts.yoy = new Chart($('chartImpactYoy'), {
      type: 'bar',
      data: {
        labels: years.map(String),
        datasets: [{ label: 'Cases resolved', data: years.map(function (yr) { return winsInYear(yr).length; }), backgroundColor: pal[0], borderRadius: 6 }]
      },
      options: {
        plugins: { legend: { display: false } },
        scales: { x: { ticks: { color: mt }, grid: { display: false } }, y: { ticks: { color: mt, stepSize: 1 }, grid: { color: bd } } },
        maintainAspectRatio: false
      }
    });

    var flagEntries = Object.entries(stats.flagCounts).sort(function (a, b) { return b[1] - a[1]; }).slice(0, 8);
    impactCharts.flags = new Chart($('chartImpactFlags'), {
      type: 'doughnut',
      data: {
        labels: flagEntries.map(function (e) { return e[0].replace(/_/g, ' '); }),
        datasets: [{ data: flagEntries.map(function (e) { return e[1]; }), backgroundColor: pal, borderColor: bd }]
      },
      options: { plugins: { legend: { position: 'bottom', labels: { color: tx, boxWidth: 12 } } }, maintainAspectRatio: false }
    });
  }
  function exportImpactReport() {
    var stats = computeImpactStats();
    var lines = [
      'NABIS ROC — INVENTORY INVESTIGATION IMPACT REPORT',
      'Generated: ' + new Date().toLocaleString(),
      'Site: Rochester, NY',
      '',
      '=== ' + stats.year + ' YEAR TO DATE ===',
      'Cases resolved: ' + stats.ytdCount,
      'Resolved in ' + (stats.year - 1) + ': ' + stats.priorCount,
      'Year-over-year change: ' + (stats.yoy >= 0 ? '+' : '') + stats.yoy + '%',
      'Resolved this month: ' + stats.monthCount,
      'All-time resolved: ' + stats.total,
      'Average days to resolve (YTD): ' + (stats.avgDays != null ? stats.avgDays.toFixed(1) : 'n/a'),
      'Variance units addressed (YTD): ' + Math.round(stats.varUnits).toLocaleString(),
      'Cases with photo evidence (YTD): ' + stats.ytd.filter(function (w) { return (w.photoCount || 0) > 0; }).length,
      '',
      '--- By investigator (YTD) ---'
    ];
    Object.keys(stats.byInvestigator).sort(function (a, b) { return stats.byInvestigator[b] - stats.byInvestigator[a]; }).forEach(function (inv) {
      lines.push(inv + ': ' + stats.byInvestigator[inv] + ' cases');
    });
    lines.push('', '--- Monthly resolutions (' + stats.year + ') ---');
    for (var m = 0; m < 12; m++) {
      var cnt = winsInMonth(stats.year, m).length;
      if (cnt) lines.push(new Date(stats.year, m, 1).toLocaleString('default', { month: 'long' }) + ': ' + cnt);
    }
    lines.push('', '--- Recent wins (last 15) ---');
    wins.slice().sort(function (a, b) { return b.closedAt.localeCompare(a.closedAt); }).slice(0, 15).forEach(function (w, i) {
      lines.push((i + 1) + '. [' + new Date(w.closedAt).toLocaleDateString() + '] ' + (w.product || '—') + ' @ ' + (w.address || '—') +
        ' | Var: ' + (w.variance != null ? w.variance : 'n/a') + ' | ' + w.investigator);
      lines.push('   ' + (w.findings || '').slice(0, 200));
    });
    var text = lines.join('\n');
    var blob = new Blob([text], { type: 'text/plain' });
    var a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = 'ROC_Impact_Report_' + stats.year + '_' + new Date().toISOString().slice(0, 10) + '.txt';
    a.click();
    toast('Management report downloaded');
  }
  function exportWinsCsv() {
    var headers = ['closedAt', 'investigator', 'product', 'address', 'sku', 'tag', 'batch', 'qty', 'metrc', 'variance', 'daysToResolve', 'flags', 'findings'];
    var lines = [headers.join(',')];
    wins.slice().sort(function (a, b) { return b.closedAt.localeCompare(a.closedAt); }).forEach(function (w) {
      lines.push([
        w.closedAt, '"' + (w.investigator || '').replace(/"/g, '""') + '"',
        '"' + (w.product || '').replace(/"/g, '""') + '"', '"' + (w.address || '').replace(/"/g, '""') + '"',
        w.sku, w.tag, w.batch, w.qty, w.metrc, w.variance, w.daysToResolve,
        '"' + (w.flags || []).join(';') + '"', '"' + (w.findings || '').replace(/"/g, '""') + '"'
      ].join(','));
    });
    var a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([lines.join('\n')], { type: 'text/csv' }));
    a.download = 'investigation_wins_' + new Date().toISOString().slice(0, 10) + '.csv';
    a.click();
    toast('Wins CSV exported');
  }
  function clearWinsArchive() {
    if (!confirm('Delete the permanent wins archive? This cannot be undone. Export a report first.')) return;
    wins = [];
    saveWins();
    Object.keys(cases).forEach(function (k) { if (cases[k].archivedWinId) delete cases[k].archivedWinId; });
    saveCases();
    renderImpact();
    toast('Wins archive cleared');
  }

  function loadCases() {
    try { return JSON.parse(localStorage.getItem(SESSION_KEY) || '{}'); } catch (e) { return {}; }
  }
  function saveCases() {
    try { localStorage.setItem(SESSION_KEY, JSON.stringify(cases)); } catch (e) { toast('Could not save session'); }
  }
  function loadSettings() {
    try {
      var s = JSON.parse(localStorage.getItem(SETTINGS_KEY) || '{}');
      if (s.theme) document.documentElement.setAttribute('data-theme', s.theme);
      if (s.auditor && $('auditorName')) $('auditorName').value = s.auditor;
      if (s.pageSize && $('pageSize')) { pageSize = s.pageSize; $('pageSize').value = String(pageSize); }
      return s;
    } catch (e) { return {}; }
  }
  function saveSettings() {
    settings.auditor = $('auditorName').value;
    settings.theme = document.documentElement.getAttribute('data-theme');
    settings.pageSize = pageSize;
    try { localStorage.setItem(SETTINGS_KEY, JSON.stringify(settings)); } catch (e) {}
  }
  function auditor() { return ($('auditorName').value || '').trim(); }
  function hashPin(p) {
    var h = 5381;
    for (var i = 0; i < p.length; i++) h = ((h << 5) + h) ^ p.charCodeAt(i);
    return String(h >>> 0);
  }
  function isLeader() {
    try {
      var s = JSON.parse(sessionStorage.getItem(LEADER_SESSION_KEY) || 'null');
      return s && s.until && Date.now() < s.until;
    } catch (e) { return false; }
  }
  function leaderDisplayName() {
    try {
      var s = JSON.parse(sessionStorage.getItem(LEADER_SESSION_KEY) || 'null');
      return (s && s.name) || settings.leaderName || 'Leader';
    } catch (e) { return settings.leaderName || 'Leader'; }
  }
  function setLeaderSession(name) {
    sessionStorage.setItem(LEADER_SESSION_KEY, JSON.stringify({
      name: name || settings.leaderName || 'Leader',
      until: Date.now() + LEADER_SESSION_MS
    }));
  }
  function clearLeaderSession() {
    sessionStorage.removeItem(LEADER_SESSION_KEY);
  }
  function tryLeaderSignIn(pin, name) {
    pin = (pin || '').trim();
    if (!settings.leaderPin) {
      if (pin.length < 4) { toast('PIN must be at least 4 characters'); return false; }
      settings.leaderPin = hashPin(pin);
      settings.leaderName = (name || '').trim() || 'Supervisor';
      saveSettings();
      setLeaderSession(settings.leaderName);
      toast('Leader PIN set — you are signed in');
      return true;
    }
    if (hashPin(pin) !== settings.leaderPin) { toast('Incorrect PIN'); return false; }
    setLeaderSession((name || '').trim() || settings.leaderName);
    toast('Signed in as leader');
    return true;
  }
  function updateLeaderButton() {
    var btn = $('btnLeader');
    if (!btn) return;
    if (isLeader()) {
      btn.textContent = 'Leader ✓';
      btn.classList.add('leader-on');
      btn.title = 'Signed in as ' + leaderDisplayName() + ' · click to manage';
    } else {
      btn.textContent = 'Leader';
      btn.classList.remove('leader-on');
      btn.title = 'Sign in to approve submitted investigations';
    }
  }
  function investigatorStatusOptions(current) {
    var opts = ['open', 'in_progress', 'blocked', 'ready'];
    if (current === 'pending_approval') opts.push('pending_approval');
    if (isLeader()) {
      if (opts.indexOf('pending_approval') < 0 && current === 'pending_approval') opts.push('pending_approval');
      opts.push('closed');
    }
    return opts;
  }
  function submitForApproval(r, c) {
    if (!canClose(c)) return;
    c.status = 'pending_approval';
    c.submittedAt = new Date().toISOString();
    c.submittedBy = auditor();
    logAction(c, 'Submitted for leader approval', auditor());
    saveCases();
    applyCaseToRow(r);
    applyQueue();
    updateClosureUI(r);
    renderTabs();
    renderSheetProgress();
    openDetail(r.key);
    toast('Submitted — awaiting leader approval');
  }
  function withdrawSubmission(r, c) {
    if (c.status !== 'pending_approval') return;
    c.status = 'in_progress';
    delete c.submittedAt;
    delete c.submittedBy;
    logAction(c, 'Submission withdrawn', auditor());
    saveCases();
    applyCaseToRow(r);
    applyQueue();
    updateClosureUI(r);
    openDetail(r.key);
    toast('Submission withdrawn — continue investigation');
  }
  function approveAndClose(r, c) {
    if (!isLeader()) { toast('Leader sign-in required'); return; }
    if (c.status !== 'pending_approval') return;
    var recordImpact = $('recordImpactCheck') && $('recordImpactCheck').checked;
    c.status = 'closed';
    c.closedAt = new Date().toISOString();
    c.approvedBy = leaderDisplayName();
    logAction(c, 'Approved and closed by leader' + (recordImpact ? ' · recorded in Impact' : ''), c.approvedBy);
    sealCase(r, c);
    if (recordImpact) archiveWin(r, c);
    saveCases();
    applyCaseToRow(r);
    applyQueue();
    renderTabs();
    renderSheetProgress();
    updateClosureUI(r);
    toast(recordImpact ? 'Case closed and recorded in Impact' : 'Case closed (not archived to Impact)');
  }

  function recordClosedCaseToImpact(r, c) {
    if (!r || !c || c.status !== 'closed' || !c.closedAt) return;
    if (c.archivedWinId) { toast('Already recorded in Impact'); return; }
    archiveWin(r, c);
    saveCases();
    updateClosureUI(r);
  }
  function returnForRevision(r, c) {
    if (!isLeader()) { toast('Leader sign-in required'); return; }
    if (c.status !== 'pending_approval') return;
    var note = prompt('Reason for return (optional):', '');
    c.status = 'in_progress';
    delete c.submittedAt;
    delete c.submittedBy;
    logAction(c, 'Returned for revision' + (note ? ': ' + note : ''), leaderDisplayName());
    saveCases();
    applyCaseToRow(r);
    applyQueue();
    updateClosureUI(r);
    openDetail(r.key);
    toast('Returned to investigator');
  }
  function openLeaderModal() {
    var setup = !settings.leaderPin;
    $('leaderModalHint').textContent = setup
      ? 'No leader PIN is configured yet. Set a PIN your supervisor will use to approve case closures.'
      : (isLeader() ? 'You are signed in as ' + leaderDisplayName() + '.' : 'Sign in to approve or return submitted investigations.');
    $('leaderNameField').style.display = setup ? '' : 'none';
    $('leaderPinInput').value = '';
    if ($('leaderNameInput')) $('leaderNameInput').value = settings.leaderName || '';
    $('leaderSignIn').style.display = isLeader() ? 'none' : '';
    $('leaderSignOut').style.display = isLeader() ? '' : 'none';
    $('leaderModal').classList.add('show');
    setTimeout(function () { $('leaderPinInput').focus(); }, 100);
  }
  function toast(msg) {
    var el = $('toast');
    el.textContent = msg;
    el.classList.add('show');
    clearTimeout(toast._t);
    toast._t = setTimeout(function () { el.classList.remove('show'); }, 2400);
  }
  function esc(s) {
    return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  function hilite(text, q) {
    var safe = esc(text);
    if (!q) return safe;
    try {
      var re = new RegExp('(' + q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + ')', 'gi');
      return safe.replace(re, '<mark>$1</mark>');
    } catch (e) { return safe; }
  }
  function copyText(btn, text) {
    var done = function () {
      if (!btn) return;
      var prev = btn.textContent;
      btn.textContent = 'copied';
      btn.classList.add('copied');
      setTimeout(function () { btn.textContent = prev; btn.classList.remove('copied'); }, 1200);
    };
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(text).then(done, function () { fallbackCopy(text); done(); });
    } else { fallbackCopy(text); done(); }
  }
  function fallbackCopy(text) {
    var ta = document.createElement('textarea');
    ta.value = text;
    ta.style.cssText = 'position:fixed;opacity:0';
    document.body.appendChild(ta);
    ta.select();
    try { document.execCommand('copy'); } catch (e) {}
    document.body.removeChild(ta);
  }
  function copyBtn(val) { return '<button class="copy-btn" data-copy="' + esc(val) + '">copy</button>'; }
  function normHeader(h) { return String(h || '').trim().toLowerCase(); }

  function isMetrcTagValue(v) {
    if (v == null || v === '') return false;
    return /^1A4[\dA-Z]{15,}$/i.test(String(v).replace(/[\s-]/g, ''));
  }
  function looksLikeDataCell(v) {
    if (v == null || v === '') return false;
    var t = String(v).trim();
    if (isMetrcTagValue(t)) return true;
    if (/^\d+(\.\d+)?\s*(ea|each|units?|g|grams?|oz|lb|mg|ml|pc|pcs)\b/i.test(t)) return true;
    if (/^\d{1,2}\/\d{1,2}\/\d{2,4}$/.test(t)) return true;
    return false;
  }
  function headerColumnMatch(headerNorm, key) {
    if (!headerNorm || !key) return false;
    if (headerNorm === key) return true;
    if (headerNorm.indexOf(key) === 0) {
      var next = headerNorm.charAt(key.length);
      return !next || /[\s_\-\/]/.test(next);
    }
    if (key.indexOf(headerNorm) === 0) {
      var next2 = key.charAt(headerNorm.length);
      return !next2 || /[\s_\-\/]/.test(next2);
    }
    return false;
  }

  var HEADER_HINTS = [
    'tag', 'label', 'package label', 'location', 'sublocation', 'item', 'quantity', 'qty', 'units',
    'sku', 'batch', 'production batch', 'packaged date', 'received date', 'metrc', 'current quantity',
    'warehouse location', 'item description', 'product', 'category', 'strain', 'unit of measure'
  ];

  function expandSheetRange(sheet) {
    var range = null;
    Object.keys(sheet).forEach(function (key) {
      if (key.charAt(0) === '!') return;
      try {
        var addr = XLSX.utils.decode_cell(key);
        if (!range) {
          range = { s: { r: addr.r, c: addr.c }, e: { r: addr.r, c: addr.c } };
        } else {
          if (addr.r < range.s.r) range.s.r = addr.r;
          if (addr.c < range.s.c) range.s.c = addr.c;
          if (addr.r > range.e.r) range.e.r = addr.r;
          if (addr.c > range.e.c) range.e.c = addr.c;
        }
      } catch (e) { /* skip invalid cell ref */ }
    });
    if (range) return range;
    if (sheet['!ref']) return XLSX.utils.decode_range(sheet['!ref']);
    return null;
  }

  function splitCsvLine(line) {
    var out = [], cur = '', inQ = false;
    for (var i = 0; i < line.length; i++) {
      var ch = line[i];
      if (ch === '"') {
        if (inQ && line[i + 1] === '"') { cur += '"'; i++; continue; }
        inQ = !inQ;
        continue;
      }
      if (!inQ && ch === ',') { out.push(cur.trim()); cur = ''; continue; }
      cur += ch;
    }
    out.push(cur.trim());
    return out;
  }

  function tableMaxCols(table) {
    var m = 0;
    (table || []).forEach(function (row) {
      if (row) m = Math.max(m, row.length);
    });
    return m;
  }

  function maybeExpandDelimitedTable(table) {
    var padded = padTableRows(table);
    if (tableMaxCols(padded) > 1) return padded;
    if (!padded.length) return padded;
    var needsSplit = padded.some(function (row) {
      var s = String(row[0] || '');
      return s.indexOf('\t') >= 0 || (s.indexOf(',') >= 0 && splitCsvLine(s).length > 1);
    });
    if (!needsSplit) return padded;
    var delim = padded.some(function (row) { return String(row[0] || '').indexOf('\t') >= 0; }) ? '\t' : ',';
    return padded.map(function (row) {
      var s = String(row[0] || '');
      return delim === '\t' ? s.split('\t') : splitCsvLine(s);
    });
  }

  function sheetToTableViaCsv(sheet) {
    try {
      var csv = XLSX.utils.sheet_to_csv(sheet, { FS: ',', RS: '\n', blankrows: false });
      if (!csv || csv.indexOf(',') < 0) return null;
      var lines = csv.split(/\r?\n/).filter(function (l) { return l.trim(); });
      if (lines.length < 1) return null;
      var table = lines.map(function (line) { return splitCsvLine(line); });
      return tableMaxCols(table) > 1 ? table : null;
    } catch (e) { return null; }
  }

  function sheetToTable(sheet) {
    if (!sheet) return [];
    try {
      var viaJson = XLSX.utils.sheet_to_json(sheet, {
        header: 1, defval: '', blankrows: false, raw: false, dateNF: 'm/d/yyyy'
      });
      if (viaJson && viaJson.length) {
        var fromJson = viaJson.map(function (row) {
          return (row || []).map(function (c) { return c == null ? '' : String(c).trim(); });
        });
        fromJson = maybeExpandDelimitedTable(fromJson);
        if (tableMaxCols(fromJson) > 1 || fromJson.length > 1) return fromJson;
      }
    } catch (e) { /* fall through */ }
    var viaCsv = sheetToTableViaCsv(sheet);
    if (viaCsv) return maybeExpandDelimitedTable(viaCsv);
    var range = expandSheetRange(sheet);
    if (!range) return [];
    var rows = [];
    for (var R = range.s.r; R <= range.e.r; R++) {
      var row = [];
      for (var C = range.s.c; C <= range.e.c; C++) {
        var ref = XLSX.utils.encode_cell({ r: R, c: C });
        var cell = sheet[ref];
        if (!cell) row.push('');
        else if (cell.w != null) row.push(String(cell.w).trim());
        else if (cell.v != null) row.push(String(cell.v).trim());
        else row.push('');
      }
      rows.push(row);
    }
    return maybeExpandDelimitedTable(rows);
  }

  function padTableRows(arr) {
    var maxCol = 0;
    (arr || []).forEach(function (row) {
      if (!row) return;
      for (var c = row.length - 1; c >= 0; c--) {
        if (row[c] !== undefined && row[c] !== null && String(row[c]).trim() !== '') {
          maxCol = Math.max(maxCol, c);
          break;
        }
      }
    });
    return (arr || []).map(function (row) {
      var out = [];
      for (var c = 0; c <= maxCol; c++) {
        var v = row && row[c];
        out.push(v === undefined || v === null ? '' : String(v));
      }
      return out;
    });
  }

  var HEADER_EXACT = ['tag', 'label', 'package label', 'location', 'item', 'quantity', 'qty', 'sku', 'batch', 'product'];

  function scoreHeaderRow(row) {
    if (!row || !row.length) return 0;
    if (isMetrcTagValue(row[0])) return 0;
    var norms = row.map(normHeader).filter(function (h, i) {
      return h && !looksLikeDataCell(row[i]);
    });
    if (norms.length < 2) return norms.indexOf('tag') >= 0 || norms.indexOf('label') >= 0 ? 2 : 0;
    var score = 0;
    var exactHits = 0;
    norms.forEach(function (h) {
      if (HEADER_EXACT.indexOf(h) >= 0) exactHits++;
      HEADER_HINTS.forEach(function (hint) {
        if (h === hint || headerColumnMatch(h, hint)) score++;
      });
    });
    if (!exactHits) score = Math.max(0, score - 6);
    return score + Math.min(norms.length, 12);
  }

  function findHeaderRowIndex(table) {
    var best = { idx: 0, score: 0 };
    var limit = Math.min(table.length, 25);
    for (var i = 0; i < limit; i++) {
      var s = scoreHeaderRow(table[i]);
      if (s > best.score) best = { idx: i, score: s };
    }
    return best.score >= 3 ? best.idx : 0;
  }

  function labelImportHeaders(headers, rows) {
    var maxLen = headers.length;
    (rows || []).forEach(function (r) { maxLen = Math.max(maxLen, (r || []).length); });
    var out = [];
    for (var i = 0; i < maxLen; i++) {
      var h = (headers[i] != null) ? String(headers[i]).trim() : '';
      if (!h || looksLikeDataCell(h)) h = 'Column ' + (i + 1);
      out.push(h);
    }
    return out;
  }

  function normalizeImportTable(arr) {
    var table = maybeExpandDelimitedTable(padTableRows(arr));
    if (!table.length) return { headers: [], rows: [], headerIndex: 0 };
    var headerIndex = findHeaderRowIndex(table);
    var rawHeaders = table[headerIndex].map(function (h) { return String(h || '').trim(); });
    var rows = table.slice(headerIndex + 1).filter(function (row) {
      return row && row.some(function (c) { return String(c || '').trim(); });
    });
    var headers = labelImportHeaders(rawHeaders, rows);
    return { headers: headers, rows: rows, headerIndex: headerIndex };
  }

  function buildImportPreview(norm, schemaKey, mapping) {
    var cols = norm.headers.filter(function (h) { return h && !looksLikeDataCell(h); }).length;
    var preview = norm.rows.length + ' row' + (norm.rows.length === 1 ? '' : 's') + ' · ' + cols + ' column' + (cols === 1 ? '' : 's');
    if (cols) preview += ': ' + norm.headers.filter(function (h) { return h && !looksLikeDataCell(h); }).slice(0, 8).join(', ');
    if (norm.headers.length > 8) preview += '…';
    if (norm.headerIndex > 0) preview += ' · header on row ' + (norm.headerIndex + 1);
    if (norm.headers.length <= 1) {
      preview += '\n⚠ Only 1 column detected — enable Location, Item, Quantity, etc. in Metrc\'s column picker before exporting, or re-export as CSV.';
    }
    if (norm.rows.length && schemaKey) {
      var useMapped = schemaKey === 'metrc' ? !metrcMapConfidence(norm.headers, mapping) : false;
      var sample = mapRow(norm.rows[0], norm.headers, schemaKey, 'preview', {
        sourceType: schemaKey,
        mapping: useMapped ? mapping : null
      });
      if (sample) {
        preview += '\nSample: ' + [
          sample.tag ? ('tag ' + sample.tag.slice(0, 14) + (sample.tag.length > 14 ? '…' : '')) : '',
          sample.address ? ('loc ' + sample.address.slice(0, 20)) : '',
          sample.desc ? ('item ' + sample.desc.slice(0, 28) + (sample.desc.length > 28 ? '…' : '')) : '',
          sample.qty != null ? ('qty ' + sample.qty) : ''
        ].filter(Boolean).join(' · ');
      }
    }
    return preview;
  }

  function detectSchema(headers, sourceType) {
    if (sourceType && sourceType !== 'auto' && SCHEMA_MAP[sourceType]) return sourceType;
    var h = headers.filter(function (hdr) { return hdr && !looksLikeDataCell(hdr); }).map(normHeader).filter(Boolean);
    if (h.indexOf('invetsigation notes') >= 0 || h.indexOf('outstanding pick quantity') >= 0) return 'picc';
    if (h.some(function (x) { return x === 'label' || x === 'package label' || x === 'tag'; })) return 'metrc';
    if (h.indexOf('item receipt location id') >= 0) return 'acreage';
    if (h.indexOf('warehouse') >= 0 && h.indexOf('warehouse location') >= 0 && h.indexOf('lob') < 0) return 'bloom';
    return 'standard';
  }
  function parseNum(v) {
    if (v == null || v === '') return null;
    var text = String(v).replace(/,/g, '').trim();
    if (isMetrcTagValue(text)) return null;
    var qtyUnit = text.match(/^(-?\d+(?:\.\d+)?)\s*(?:ea|each|units?|g|grams?|oz|lb|mg|ml|pc|pcs)?\b/i);
    if (qtyUnit) {
      var qn = parseFloat(qtyUnit[1]);
      return isNaN(qn) ? null : qn;
    }
    var m = text.match(/-?\d+(?:\.\d+)?/);
    if (!m) return null;
    var n = parseFloat(m[0]);
    return isNaN(n) ? null : n;
  }
  function parseMetrc(v) {
    if (!v) return null;
    var text = String(v).replace(/,/g, '').trim();
    if (isMetrcTagValue(text)) return null;
    var nums = text.match(/-?\d+(?:\.\d+)?/g);
    if (!nums || !nums.length) return null;
    if (text.indexOf('+') >= 0) return nums.reduce(function (s, n) { return s + parseFloat(n); }, 0);
    return parseFloat(nums[0]);
  }
  function parseNotes(notes) {
    var out = { locations: [], tags: [], qtys: [] };
    if (!notes) return out;
    var locRe = /\b[A-Z]{2}\d{2}-\d{2}-\d{2}-\d{2}\b/g;
    var tagRe = /\b1A\d{18,}\b/g;
    var qtyRe = /(\d+)\s*units?\b/gi;
    var m;
    while ((m = locRe.exec(notes))) if (out.locations.indexOf(m[0]) < 0) out.locations.push(m[0]);
    while ((m = tagRe.exec(notes))) if (out.tags.indexOf(m[0]) < 0) out.tags.push(m[0]);
    while ((m = qtyRe.exec(notes))) if (out.qtys.indexOf(m[1]) < 0) out.qtys.push(m[1]);
    return out;
  }
  function stableKey(r) { return [r.sheet, r.address, r.sku, r.batch, r.tag, r.date].join('|'); }

  function mapRow(raw, headers, schemaKey, sheetName, meta) {
    if (meta && meta.mapping) return mapRowWithMapping(raw, headers, meta.mapping, sheetName, meta);
    var hmap = {};
    headers.forEach(function (hdr, i) { hmap[normHeader(hdr)] = i; });
    var schema = SCHEMA_MAP[schemaKey] || SCHEMA_MAP.standard;
    function get(keys) {
      for (var i = 0; i < keys.length; i++) {
        var idx = hmap[keys[i]];
        if (idx !== undefined && raw[idx] !== undefined && String(raw[idx]).trim() !== '') return String(raw[idx]).trim();
      }
      return '';
    }
    var qty = parseNum(get(schema.qty || ['current quantity']));
    var metrcRaw = get(schema.metrc || []);
    if (!metrcRaw && qty !== null && schemaKey === 'metrc') metrcRaw = String(qty);
    var sku = get(schema.sku || ['sku']);
    if (!sku) {
      var tagOnly = get(schema.tag || ['product id tag', 'tag', 'label']);
      if (!tagOnly) return null;
      sku = tagOnly.length > 12 ? tagOnly.slice(0, 12) : tagOnly;
    }
    var address = get(schema.address || []);
    var subloc = get(['sublocation']);
    if (subloc && address) address = address + ' / ' + subloc;
    else if (subloc) address = subloc;
    return attachImportMeta({
      sheet: sheetName, lob: get(schema.lob || []) || sheetName, qty: qty,
      pick: get(schema.pick || []), address: address, sku: sku,
      date: get(schema.date || []), tag: get(schema.tag || []), desc: get(schema.desc || []),
      metrcRaw: metrcRaw, metrc: parseMetrc(metrcRaw), batch: get(schema.batch || []),
      notes: get(schema.notes || []), asn: get(schema.asn || []), warehouse: get(schema.warehouse || []),
      receiptId: get(schema.receiptId || []), key: ''
    }, meta);
  }

  function mapRowWithMapping(raw, headers, mapping, sheetName, meta) {
    var idxOf = {};
    headers.forEach(function (h, i) { idxOf[h] = i; });
    var schemaKey = meta && meta.sourceType;
    function val(field) {
      var col = mapping[field];
      if (!col || idxOf[col] === undefined) return '';
      var v = raw[idxOf[col]];
      return v == null ? '' : String(v).trim();
    }
    var qtyRaw = val('qty');
    var qty = parseNum(qtyRaw);
    var metrcRaw = val('metrc');
    if (!metrcRaw && qty !== null && schemaKey === 'metrc') metrcRaw = qtyRaw;
    var address = val('address');
    var subloc = '';
    headers.forEach(function (h, i) {
      if (normHeader(h) === 'sublocation') {
        var v = raw[i];
        subloc = v == null ? '' : String(v).trim();
      }
    });
    if (subloc && address) address = address + ' / ' + subloc;
    else if (subloc) address = subloc;
    var tag = val('tag');
    var sku = val('sku');
    if (!sku) {
      if (!tag) return null;
      sku = tag.length > 12 ? tag.slice(0, 12) : tag;
    }
    return attachImportMeta({
      sheet: sheetName, lob: val('lob') || sheetName, qty: qty,
      pick: val('pick'), address: address, sku: sku, date: val('date'),
      tag: tag, desc: val('desc'), metrcRaw: metrcRaw, metrc: parseMetrc(metrcRaw),
      batch: val('batch'), notes: val('notes'), asn: '', warehouse: '', receiptId: '', key: ''
    }, meta);
  }

  function attachImportMeta(row, meta) {
    if (meta) {
      row.importFile = meta.file;
      row.importType = meta.sourceType;
      row.importedAt = meta.importedAt;
    }
    return row;
  }

  function inferMappingFromSample(headers, rows, schemaKey) {
    if (!rows || !rows.length || schemaKey !== 'metrc') return {};
    var sample = rows[0] || [];
    var mapping = {};
    headers.forEach(function (h, i) {
      var v = String(sample[i] == null ? '' : sample[i]).trim();
      if (!v || !h) return;
      var n = normHeader(h);
      if (HEADER_EXACT.indexOf(n) >= 0 || n.indexOf('column ') !== 0) return;
      if (isMetrcTagValue(v) && !mapping.tag) mapping.tag = h;
      else if (/^\d+(\.\d+)?\s*(ea|each|units?|g|grams?)?$/i.test(v) && !mapping.qty) mapping.qty = h;
      else if (/metrc location|warehouse/i.test(v) && !mapping.address) mapping.address = h;
      else if (/\d{1,2}\/\d{1,2}\/\d{2,4}/.test(v) && !mapping.date) mapping.date = h;
      else if (v.length > 12 && !isMetrcTagValue(v) && !/^\d+(\.\d+)?/.test(v) && !mapping.desc) mapping.desc = h;
    });
    return mapping;
  }

  function autoColumnMap(headers, schemaKey, sampleRows) {
    var schema = SCHEMA_MAP[schemaKey] || SCHEMA_MAP.stakeholder;
    var hmap = {};
    var normList = [];
    headers.forEach(function (hdr) {
      if (!hdr || looksLikeDataCell(hdr)) return;
      var n = normHeader(hdr);
      if (n) { hmap[n] = hdr; normList.push(n); }
    });
    var used = {};
    function findCol(key) {
      if (hmap[key] && !used[hmap[key]]) return hmap[key];
      var best = null, bestLen = 0;
      for (var i = 0; i < normList.length; i++) {
        var h = normList[i];
        var col = hmap[h];
        if (used[col]) continue;
        if (headerColumnMatch(h, key) && h.length > bestLen) {
          best = col;
          bestLen = h.length;
        }
      }
      return best;
    }
    var mapping = {};
    CANONICAL_FIELDS.forEach(function (field) {
      var keys = schema[field.id] || [];
      for (var i = 0; i < keys.length; i++) {
        var col = findCol(keys[i]);
        if (col) {
          mapping[field.id] = col;
          used[col] = true;
          break;
        }
      }
    });
    var inferred = inferMappingFromSample(headers, sampleRows, schemaKey);
    CANONICAL_FIELDS.forEach(function (field) {
      if (mapping[field.id] || !inferred[field.id] || used[inferred[field.id]]) return;
      mapping[field.id] = inferred[field.id];
      used[inferred[field.id]] = true;
    });
    return mapping;
  }

  function metrcMapConfidence(headers, mapping) {
    var named = headers.filter(function (h) { return h && !looksLikeDataCell(h); });
    if (named.length < 3) return false;
    var hasTag = mapping.tag || named.some(function (h) {
      var n = normHeader(h);
      return n === 'tag' || n === 'label' || n === 'package label';
    });
    var hasQty = mapping.qty || named.some(function (h) {
      return headerColumnMatch(normHeader(h), 'quantity') || normHeader(h) === 'qty';
    });
    var hasLocOrItem = mapping.address || mapping.desc || named.some(function (h) {
      var n = normHeader(h);
      return n === 'location' || n === 'item' || n === 'product';
    });
    return hasTag && hasQty && hasLocOrItem;
  }

  function cleanupEmptySheets() {
    var changed = false;
    workbook.sheetNames.slice().forEach(function (name) {
      if (name === ALL_SHEET) return;
      if ((workbook.sheets[name] || []).length) return;
      delete workbook.sheets[name];
      workbook.sheetNames = workbook.sheetNames.filter(function (n) { return n !== name; });
      changed = true;
    });
    if (changed) {
      rebuildAllSourcesSheet();
      saveWorkbook();
    }
  }

  function uniqueSheetName(base) {
    var name = base.replace(/\.[^.]+$/, '').slice(0, 40) || 'Import';
    if (!workbook.sheets[name]) return name;
    var n = 2;
    while (workbook.sheets[name + ' (' + n + ')']) n++;
    return name + ' (' + n + ')';
  }

  function mergeKeyFor(row, mode) {
    if (mode === 'tag' && row.tag) return 'tag:' + row.tag;
    if (mode === 'sku_loc_batch') return 'slb:' + row.sku + '|' + row.address + '|' + row.batch;
    if (mode === 'sku_loc') return 'sl:' + row.sku + '|' + row.address;
    return 'sku:' + row.sku;
  }

  function findMergeTarget(row, mode) {
    if (mode === 'tag' && !row.tag) return null;
    var key = mergeKeyFor(row, mode);
    var rows = allRows().filter(function (r) { return r.sheet !== ALL_SHEET; });
    for (var i = 0; i < rows.length; i++) {
      if (mergeKeyFor(rows[i], mode) === key) return rows[i];
    }
    return null;
  }

  function mergeRowInto(target, src, label) {
    ['qty', 'metrc', 'metrcRaw', 'address', 'batch', 'desc', 'pick', 'date', 'tag'].forEach(function (f) {
      var sv = src[f], tv = target[f];
      if (sv == null || sv === '') return;
      if (tv == null || tv === '') target[f] = sv;
      else if (f === 'qty' && tv !== sv) {
        target.mergeConflicts = target.mergeConflicts || [];
        target.mergeConflicts.push('On-hand ' + tv + ' vs ' + sv + ' (' + label + ')');
      } else if ((f === 'metrc' || f === 'metrcRaw') && String(tv) !== String(sv)) {
        target.mergeConflicts = target.mergeConflicts || [];
        target.mergeConflicts.push('METRC ' + tv + ' vs ' + sv + ' (' + label + ')');
      }
    });
    if (src.notes) {
      var prefix = '[' + label + '] ';
      if (!target.notes) target.notes = prefix + src.notes;
      else if (target.notes.indexOf(src.notes) < 0) target.notes += '\n' + prefix + src.notes;
    }
    target.importLayers = target.importLayers || [];
    target.importLayers.push({ file: src.importFile, type: src.importType, at: src.importedAt });
  }

  function buildSkuMap() {
    skuAddressMap = {};
    allRows().forEach(function (r) {
      if (!skuAddressMap[r.sku]) skuAddressMap[r.sku] = {};
      if (r.address) skuAddressMap[r.sku][r.address] = 1;
    });
  }

  function zoneFromAddress(addr) {
    if (!addr) return 'Other';
    var a = addr.toUpperCase();
    if (a.indexOf('ROC MIGRATION') >= 0 || a.indexOf('ROC INVESTIGATION') >= 0) return 'ROC Migration';
    if (a.indexOf('RF CART') === 0) return 'RF Cart';
    if (a.indexOf('13-01') === 0) return 'Quarantine';
    if (a.indexOf('12-') === 0) return 'Aisle 12';
    if (a.indexOf('13-') === 0) return 'Aisle 13';
    if (a.indexOf('05-') === 0 || a.indexOf('11-') === 0) return 'Aisle 05/11';
    if (a.indexOf('01-') === 0 || a.indexOf('02-') === 0) return 'Overstock';
    return 'Other';
  }

  function calcPriority(r) {
    var p = 0;
    if (r.varianceMismatch) p += Math.min(50, Math.abs(r.variance || 0) / 10);
    if (r.noteDiscrepancy) p += 25;
    if (r.isGhost) p += 30;
    if (r.isQuarantine) p += 20;
    if (r.isMigration) p += 15;
    if (r.isRFIssue) p += 15;
    if (r.skuDup) p += 10;
    if (r.metrcConfidence === 'low' && r.varianceMismatch) p += 10;
    return Math.round(p);
  }

  function defaultChecklist(r) {
    var items = [
      { id: 'verified_location', text: 'Verified location in WMS / floor', done: false },
      { id: 'verified_qty', text: 'Verified on-hand quantity in InfoPlus', done: false },
      { id: 'verified_metrc', text: 'Verified METRC amount (or documented N/A)', done: false }
    ];
    if (r.varianceMismatch) items.push({ id: 'explained_variance', text: 'Variance explained or escalated', done: false });
    if (r.hasNotes) items.push({ id: 'reviewed_notes', text: 'Investigation notes reviewed', done: false });
    if (r.isMigration || r.isQuarantine) items.push({ id: 'special_handling', text: 'Special location handling confirmed', done: false });
    if (r.noteInsights.locations.length) items.push({ id: 'traced_locations', text: 'Referenced locations in notes traced', done: false });
    if (r.isGhost) items.push({ id: 'physical_search', text: 'Physical search completed for ghost inventory', done: false });
    items.push({ id: 'photo_evidence', text: 'Photo evidence captured (if applicable)', done: false });
    return items;
  }

  function isActiveInvestigation(c) {
    return c && c.status !== 'dismissed' && c.status !== 'clear';
  }

  function resolveRowStatus(r) {
    var c = cases[r.key];
    if (c) {
      if (c.status === 'dismissed') return 'dismissed';
      if (isActiveInvestigation(c)) return c.status;
    }
    if (r.autoInvestigate) return 'flagged';
    return 'clear';
  }

  function applyRowStatus(r) {
    var c = cases[r.key];
    r.status = resolveRowStatus(r);
    r.hasCase = isActiveInvestigation(c);
    if (r.hasCase) {
      r.findings = c.findings || '';
      r.physical = c.physical;
      r.checklist = c.checklist;
      r.closedAt = c.closedAt;
      r.checkDone = c.checklist.filter(function (x) { return x.done; }).length;
      r.checkTotal = c.checklist.length;
      r.readyToClose = canClose(c, r);
      r.physicalDelta = (r.physical !== null && r.physical !== '' && r.qty !== null) ? r.physical - r.qty : null;
      return;
    }
    r.findings = '';
    r.physical = null;
    r.checklist = [];
    r.closedAt = null;
    r.checkDone = 0;
    r.checkTotal = 0;
    r.readyToClose = false;
    r.physicalDelta = (r.physical !== null && r.physical !== '' && r.qty !== null) ? r.physical - r.qty : null;
  }

  function startInvestigation(r) {
    var prev = cases[r.key];
    cases[r.key] = {
      status: 'open', findings: '', physical: prev && prev.physical != null ? prev.physical : null,
      photoIds: (prev && prev.photoIds) ? prev.photoIds.slice() : [],
      checklist: defaultChecklist(r),
      history: [{ at: new Date().toISOString(), action: 'Investigation started', by: auditor() }],
      closedAt: null
    };
    saveCases();
    applyRowStatus(r);
    applyQueue();
    renderTabs();
    renderSheetProgress();
    openDetail(r.key);
    toast('Investigation started');
  }

  function dismissFlag(r) {
    if (!r.autoInvestigate) return;
    cases[r.key] = {
      status: 'dismissed',
      dismissedAt: new Date().toISOString(),
      history: [{ at: new Date().toISOString(), action: 'Dismissed — not pursuing', by: auditor() }]
    };
    saveCases();
    applyRowStatus(r);
    applyQueue();
    openDetail(r.key);
    toast('Flag dismissed — you can reconsider later');
  }

  function reconsiderFlag(r) {
    delete cases[r.key];
    saveCases();
    applyRowStatus(r);
    applyQueue();
    openDetail(r.key);
    toast('Back in the flagged queue');
  }

  function abandonInvestigation(r) {
    var c = cases[r.key];
    if (!isActiveInvestigation(c) || c.status === 'closed' || c.status === 'pending_approval') return;
    if (!confirm('Abandon this investigation? Checklist, findings, and notes will be discarded.')) return;
    delete cases[r.key];
    saveCases();
    applyRowStatus(r);
    applyQueue();
    renderTabs();
    renderSheetProgress();
    openDetail(r.key);
    toast('Investigation abandoned');
  }

  function handleReimportCase(r) {
    var prev = lastSnapshot[r.key];
    var c = cases[r.key];
    if (!isActiveInvestigation(c) || !prev) return;
    if ((c.status === 'closed' || c.status === 'pending_approval') && (prev.qty !== r.qty || prev.metrc !== r.metrc)) {
      c.status = 'open';
      logAction(c, 'Reopened — quantities changed on re-import', auditor());
    }
  }

  function isIdleCase(c) {
    if (!c) return false;
    var untouched = !c.findings && !(c.photoIds && c.photoIds.length) && c.physical == null &&
      (!c.checklist || c.checklist.every(function (x) { return !x.done; }));
    if (!untouched) return false;
    if (!c.history || !c.history.length) return true;
    return c.history.every(function (h) {
      return /Case opened|No investigation flags|auto-flagged/i.test(h.action);
    });
  }

  function migrateTrivialCases() {
    var changed = false;
    Object.keys(cases).forEach(function (key) {
      var c = cases[key];
      if (c.status === 'clear' || (c.status === 'open' && isIdleCase(c))) {
        delete cases[key];
        changed = true;
      }
    });
    if (changed) saveCases();
  }

  function applyCaseToRow(r) { applyRowStatus(r); }

  function canClose(c) {
    if (!c.findings || c.findings.trim().length < 12) return false;
    return c.checklist.every(function (x) { return x.done; });
  }

  function logAction(c, action, by) {
    c.history = c.history || [];
    c.history.push({ at: new Date().toISOString(), action: action, by: by || '' });
  }

  function enrichRow(r) {
    r.key = stableKey(r);
    var addrU = (r.address || '').toUpperCase();
    var nlow = (r.notes || '').toLowerCase();
    r.variance = (r.qty !== null && r.metrc !== null) ? r.qty - r.metrc : null;
    r.varianceMismatch = r.variance !== null && Math.abs(r.variance) > 0;
    r.metrcConfidence = r.metrc !== null ? (r.metrcRaw && /[a-zA-Z(]/.test(r.metrcRaw) ? 'low' : 'high') : 'none';
    r.isQuarantine = addrU.indexOf('13-01-02-01') >= 0 || /quar?intine/.test((r.pick || '').toLowerCase());
    r.isMigration = r.address === 'ROC MIGRATION' || addrU.indexOf('ROC INVESTIGATION') >= 0 || addrU.indexOf('ROC MIGRATION') >= 0;
    r.isRFIssue = addrU.indexOf('METRIC ISSUES') >= 0;
    r.isRFCart = addrU.indexOf('RF CART') === 0 && !r.isRFIssue;
    r.hasNotes = (r.notes || '').length > 0;
    r.noteDiscrepancy = /over|unable to locate|missing|investigation|on hand|holds|relocated|shares same src|ghost|not physical|undercount/.test(nlow);
    r.isGhost = r.noteDiscrepancy && /unable to locate|missing|not physical|ghost|can't find|cannot find/.test(nlow);
    r.isOrphan = /found at|relocated from|moved to|physical at/.test(nlow);
    r.noteInsights = parseNotes(r.notes);
    r.product = (r.desc || '').split('|')[0].trim() || '—';
    r.skuDup = skuAddressMap[r.sku] && Object.keys(skuAddressMap[r.sku]).length > 1;
    r.flags = [];
    if (r.varianceMismatch) r.flags.push('variance');
    if (r.isQuarantine) r.flags.push('quarantine');
    if (r.isMigration) r.flags.push('migration');
    if (r.isRFIssue) r.flags.push('metrc_issue');
    if (r.isRFCart) r.flags.push('rf_cart');
    if (r.hasNotes) r.flags.push('notes');
    if (r.noteDiscrepancy) r.flags.push('note_alert');
    if (r.isGhost) r.flags.push('ghost');
    if (r.isOrphan) r.flags.push('orphan');
    if (r.skuDup) r.flags.push('sku_dup');
    if (r.metrcConfidence === 'low') r.flags.push('lowconf');
    if (r.mergeConflicts && r.mergeConflicts.length) r.flags.push('merge_conflict');
    r.autoInvestigate = r.flags.some(function (f) { return f !== 'notes'; }) || r.varianceMismatch;
    r.priority = calcPriority(r);
    r.zone = zoneFromAddress(r.address);
    handleReimportCase(r);
    applyRowStatus(r);
  }

  function allRows() {
    var out = [];
    workbook.sheetNames.forEach(function (s) {
      if (s === ALL_SHEET) return;
      (workbook.sheets[s] || []).forEach(function (r) { out.push(r); });
    });
    return out;
  }
  function activeRows() {
    if (!activeSheet || activeSheet === ALL_SHEET) {
      var all = workbook.sheets[ALL_SHEET];
      if (all && all.length) return all;
      return allRows();
    }
    var sheet = workbook.sheets[activeSheet];
    if (sheet && sheet.length) return sheet;
    if (workbook.sheets[ALL_SHEET] && workbook.sheets[ALL_SHEET].length) return workbook.sheets[ALL_SHEET];
    return sheet || [];
  }

  function ensureActiveSheet() {
    if (activeSheet && workbook.sheets[activeSheet]) return;
    if (workbook.sheetNames.indexOf(ALL_SHEET) >= 0) activeSheet = ALL_SHEET;
    else activeSheet = workbook.sheetNames.filter(function (s) { return s !== ALL_SHEET; })[0] || '';
  }

  function loadSnapshot() {
    try { lastSnapshot = JSON.parse(localStorage.getItem(SESSION_KEY + '_snap') || '{}'); } catch (e) { lastSnapshot = {}; }
  }
  function snapshotWorkbook() {
    var snap = {};
    allRows().forEach(function (r) { snap[r.key] = { qty: r.qty, metrc: r.metrc, variance: r.variance }; });
    try { localStorage.setItem(SESSION_KEY + '_snap', JSON.stringify(snap)); } catch (e) {}
    lastSnapshot = snap;
  }
  function computeImportDiff() {
    var newFlags = 0, changed = 0, reopened = 0;
    allRows().forEach(function (r) {
      var prev = lastSnapshot[r.key];
      if (!prev && r.autoInvestigate) newFlags++;
      if (prev && (prev.qty !== r.qty || prev.metrc !== r.metrc)) changed++;
    });
    var banner = $('diffBanner');
    if (newFlags || changed) {
      banner.style.display = '';
      banner.textContent = 'Re-import: ' + newFlags + ' new flagged rows · ' + changed + ' quantity changes detected';
    } else banner.style.display = 'none';
  }

  function parseRawTable(arr, sheetName, opts) {
    if (!arr || !arr.length) return { headers: [], rows: [], mapping: {} };
    var norm = normalizeImportTable(arr);
    var headers = norm.headers;
    if (!headers.length) return { headers: [], rows: [], mapping: {} };
    var schema = detectSchema(headers, opts.sourceType);
    var mapping = opts.mapping || autoColumnMap(headers, schema, norm.rows);
    var meta = {
      file: opts.file, sourceType: opts.sourceType || schema,
      importedAt: opts.importedAt, mapping: opts.useMapping ? mapping : null
    };
    var rows = [];
    for (var i = 0; i < norm.rows.length; i++) {
      var mapped = mapRow(norm.rows[i], headers, schema, sheetName, meta);
      if (mapped) rows.push(mapped);
    }
    return { headers: headers, schema: schema, mapping: mapping, rows: rows, skipped: norm.rows.length - rows.length };
  }

  function rebuildAllSourcesSheet() {
    var combined = [];
    workbook.sheetNames.forEach(function (sname) {
      if (sname === ALL_SHEET) return;
      (workbook.sheets[sname] || []).forEach(function (r) {
        var copy = Object.assign({}, r);
        copy.sheet = sname;
        copy.key = stableKey(copy);
        combined.push(copy);
      });
    });
    workbook.sheets[ALL_SHEET] = combined;
    if (combined.length && workbook.sheetNames.indexOf(ALL_SHEET) < 0) workbook.sheetNames.unshift(ALL_SHEET);
  }

  function updateLoadLabel() {
    var n = allRows().filter(function (r) { return r.sheet !== ALL_SHEET; }).length;
    var tabs = workbook.sheetNames.filter(function (s) { return s !== ALL_SHEET; }).length;
    $('loadZone').classList.toggle('loaded', n > 0);
    $('loadLabel').textContent = n ? (tabs + ' source' + (tabs === 1 ? '' : 's') + ' · ' + n + ' records') : 'Add file · .xlsx / .csv (one or many)';
  }

  function finalizeWorkbook(activeName) {
    buildSkuMap();
    workbook.sheetNames.forEach(function (s) {
      if (s !== ALL_SHEET) (workbook.sheets[s] || []).forEach(enrichRow);
    });
    rebuildAllSourcesSheet();
    (workbook.sheets[ALL_SHEET] || []).forEach(enrichRow);
    saveWorkbook();
    saveCases();
    computeImportDiff();
    snapshotWorkbook();
    if (activeName) activeSheet = activeName;
    else ensureActiveSheet();
    updateLoadLabel();
    renderTabs();
    var rows = allRows();
    var flagged = rows.filter(function (r) { return r.status === 'flagged'; }).length;
    setActiveQueue(flagged ? 'needs' : 'all');
    applyQueue();
    renderSheetProgress();
    renderSourceList();
    refreshActiveView();
    if (rows.length) {
      toast(flagged
        ? (rows.length + ' record' + (rows.length === 1 ? '' : 's') + ' · ' + flagged + ' flagged for review')
        : (rows.length + ' record' + (rows.length === 1 ? '' : 's') + ' loaded — no flags, showing all'));
    }
  }

  function applyImport(opts) {
    loadSnapshot();
    var importedAt = opts.importedAt || new Date().toISOString();
    var totalAdded = 0, totalMerged = 0;

    if (opts.mode === 'replace') {
      workbook = { sheets: {}, sheetNames: [], fileName: opts.file };
      importSources = [];
    }

    function ingestRows(sheetName, parsed) {
      var rows = parsed.rows || parsed;
      if (!rows.length) return null;
      if (opts.mode === 'add') {
        var tab = uniqueSheetName(opts.sheetName || sheetName);
        workbook.sheets[tab] = rows;
        if (workbook.sheetNames.indexOf(tab) < 0) workbook.sheetNames.push(tab);
        importSources.push({ file: opts.file, sheet: tab, type: opts.sourceType, rows: rows.length, at: importedAt, mode: 'add' });
        totalAdded += rows.length;
        return tab;
      }
      if (opts.mode === 'merge') {
        rows.forEach(function (row) {
          var target = findMergeTarget(row, opts.mergeKey);
          if (target) {
            mergeRowInto(target, row, opts.sourceType + ':' + opts.file);
            totalMerged++;
          } else {
            var tab2 = uniqueSheetName('Unmatched');
            if (!workbook.sheets[tab2]) {
              workbook.sheets[tab2] = [];
              if (workbook.sheetNames.indexOf(tab2) < 0) workbook.sheetNames.push(tab2);
            }
            row.sheet = tab2;
            workbook.sheets[tab2].push(row);
            totalAdded++;
          }
        });
        importSources.push({ file: opts.file, sheet: sheetName, type: opts.sourceType, rows: rows.length, at: importedAt, mode: 'merge' });
        return activeSheet;
      }
      workbook.sheets[sheetName] = rows;
      if (workbook.sheetNames.indexOf(sheetName) < 0) workbook.sheetNames.push(sheetName);
      totalAdded += rows.length;
      return sheetName;
    }

    var lastTab = activeSheet;
    if (opts.workbookSheets) {
      Object.keys(opts.workbookSheets).forEach(function (sname) {
        var tab = ingestRows(sname, opts.workbookSheets[sname]);
        if (tab) lastTab = tab;
      });
    } else {
      var tab = ingestRows(opts.sheetName, { rows: opts.rows });
      if (tab) lastTab = tab;
    }

    if (!totalAdded && !totalMerged) {
      toast('No records imported — check the preview shows all columns, or map columns manually.');
      return;
    }

    saveImportSources();
    finalizeWorkbook(opts.mode === 'merge' ? activeSheet : lastTab);
    toast(opts.mode === 'merge' ? ('Merged ' + totalMerged + ' · added ' + totalAdded + ' new') : ('Added ' + totalAdded + ' records'));
  }

  function openImportModal(payload) {
    pendingImport = payload;
    $('importFileName').textContent = payload.file;
    $('importSheetName').value = uniqueSheetName(payload.file);
    $('importMode').value = workbook.sheetNames.length ? (payload.isCsv ? 'add' : 'add') : (payload.isWorkbook ? 'replace' : 'add');
    $('importSourceType').value = payload.detectedType === 'metrc' ? 'metrc' : (payload.detectedType === 'picc' ? 'picc' : 'auto');
    $('importPreview').textContent = payload.preview;
    updateImportModeUI();
    var src = $('importSourceType').value;
    if (src === 'metrc' || src === 'stakeholder' || payload.detectedType === 'metrc') applyAutoMapAll();
    else renderColumnMapper();
    $('importModal').classList.add('show');
  }

  function updateImportModeUI() {
    var mode = $('importMode').value;
    $('sheetNameWrap').style.display = mode === 'add' ? '' : 'none';
    $('mergeKeyWrap').style.display = mode === 'merge' ? '' : 'none';
    var hints = {
      add: 'Adds this file as its own tab. Import InfoPlus, METRC, and stakeholder CSVs one at a time to build the picture.',
      merge: 'Matches rows in existing data and fills in missing fields. Conflicts are flagged, not overwritten.',
      replace: 'Clears all sources and loads only this file. Use for a fresh full workbook export.'
    };
    $('importModeHint').textContent = hints[mode] || '';
    var src = $('importSourceType').value;
    $('columnMapSection').style.display = (src === 'stakeholder' || src === 'metrc' || mode === 'merge') ? '' : 'none';
    if ($('columnMapHint')) {
      $('columnMapHint').textContent = src === 'metrc'
        ? 'METRC export detected — verify column mapping below if fields look empty after import.'
        : (pendingImport && pendingImport.headers && pendingImport.headers.length < 4
          ? 'Few columns detected — check mapping or re-export from Metrc as CSV.'
          : '');
    }
  }

  function applyAutoMapAll() {
    if (!pendingImport || !pendingImport.headers) return;
    var schema = detectSchema(pendingImport.headers, $('importSourceType').value);
    pendingImport.mapping = autoColumnMap(pendingImport.headers, schema, pendingImport.norm.rows);
    renderColumnMapper({ replace: true });
  }

  function clearMapAll() {
    if (!pendingImport) return;
    pendingImport.mapping = {};
    CANONICAL_FIELDS.forEach(function (f) { pendingImport.mapping[f.id] = ''; });
    renderColumnMapper({ replace: true });
  }

  function refreshImportPreview() {
    if (!pendingImport || !pendingImport.norm) return;
    var schema = detectSchema(pendingImport.headers, $('importSourceType').value);
    var mapping = pendingImport.mapping || autoColumnMap(pendingImport.headers, schema, pendingImport.norm.rows);
    $('importPreview').textContent = (pendingImport.previewPrefix || '') +
      buildImportPreview(pendingImport.norm, schema, mapping);
  }

  function renderColumnMapper(opts) {
    opts = opts || {};
    if (!pendingImport || !pendingImport.headers) return;
    var schema = detectSchema(pendingImport.headers, $('importSourceType').value);
    var auto = autoColumnMap(pendingImport.headers, schema, pendingImport.norm.rows);
    var mapping;
    if (opts.replace) {
      mapping = pendingImport.mapping || {};
    } else {
      mapping = pendingImport.mapping || {};
      CANONICAL_FIELDS.forEach(function (field) {
        if (!mapping[field.id] && auto[field.id]) mapping[field.id] = auto[field.id];
      });
      pendingImport.mapping = mapping;
    }
    var headerOpts = pendingImport.headers.map(function (h, i) {
      var label = h || ('Column ' + (i + 1));
      return { value: h, label: label };
    }).filter(function (o, i, arr) {
      return o.value || pendingImport.norm.rows.some(function (row) {
        return row && row[i] != null && String(row[i]).trim() !== '';
      });
    });
    $('columnMapBody').innerHTML = CANONICAL_FIELDS.map(function (field) {
      var optsHtml = '<option value="">— skip —</option>' + headerOpts.map(function (o) {
        return '<option value="' + esc(o.value) + '"' + (mapping[field.id] === o.value ? ' selected' : '') + '>' + esc(o.label) + '</option>';
      }).join('');
      return '<tr><th>' + field.label + (field.required ? ' *' : '') + '</th><td><select data-field="' + field.id + '">' + optsHtml + '</select></td></tr>';
    }).join('');
    $('columnMapBody').querySelectorAll('select').forEach(function (sel) {
      sel.onchange = function () {
        pendingImport.mapping[sel.getAttribute('data-field')] = sel.value;
        refreshImportPreview();
      };
    });
    refreshImportPreview();
  }

  function confirmImport() {
    if (!pendingImport) return;
    var mode = $('importMode').value;
    var sourcePick = $('importSourceType').value;
    var schema = sourcePick === 'auto' ? pendingImport.detectedType : sourcePick;
    var mapping = pendingImport.mapping || autoColumnMap(pendingImport.headers, detectSchema(pendingImport.headers, schema), pendingImport.norm.rows);
    var detected = detectSchema(pendingImport.headers, schema);
    var confidentMetrc = detected === 'metrc' && metrcMapConfidence(pendingImport.headers, mapping);
    var opts = {
      file: pendingImport.file,
      mode: mode,
      sourceType: detected,
      sheetName: $('importSheetName').value.trim() || uniqueSheetName(pendingImport.file),
      mergeKey: $('importMergeKey').value,
      mapping: mapping,
      useMapping: sourcePick === 'stakeholder' || mode === 'merge' ||
        (sourcePick === 'metrc' && !confidentMetrc) ||
        (pendingImport.headers.filter(function (h) { return h && !looksLikeDataCell(h); }).length < 3 && !confidentMetrc),
      importedAt: new Date().toISOString()
    };

    var parsed;
    if (pendingImport.workbookSheets) {
      opts.workbookSheets = {};
      Object.keys(pendingImport.workbookSheets).forEach(function (sname) {
        opts.workbookSheets[sname] = parseRawTable(pendingImport.workbookSheets[sname], sname, opts);
      });
      parsed = opts.workbookSheets[Object.keys(opts.workbookSheets)[0]];
    } else {
      parsed = parseRawTable(pendingImport.raw, opts.sheetName, opts);
      opts.rows = parsed.rows;
    }

    if (!parsed || !parsed.rows.length) {
      var hint = parsed && parsed.headers.length
        ? ('Found ' + parsed.headers.length + ' column(s) but 0 importable rows' + (parsed.skipped ? ' (' + parsed.skipped + ' skipped)' : '') + '.')
        : 'No columns detected.';
      toast(hint + ' Set source type to METRC and verify column mapping.');
      renderColumnMapper();
      updateImportModeUI();
      return;
    }

    $('importModal').classList.remove('show');
    pendingImport = null;
    applyImport(opts);
  }

  function prepareImportPayload(arr, sourceType) {
    var norm = normalizeImportTable(arr);
    var schema = detectSchema(norm.headers, sourceType || 'auto');
    var mapping = autoColumnMap(norm.headers, schema, norm.rows);
    return {
      raw: norm.rows.length ? [norm.headers].concat(norm.rows) : [norm.headers],
      headers: norm.headers,
      norm: norm,
      schema: schema,
      mapping: mapping,
      preview: buildImportPreview(norm, schema, mapping)
    };
  }

  function parseFileToPending(file, content, isBinary) {
    var wb;
    try {
      wb = XLSX.read(content, { type: isBinary ? 'array' : 'string', cellDates: true, cellText: true });
    } catch (e) {
      toast('Could not parse file — try File → Download → CSV from Google Sheets');
      return;
    }
    var isCsv = fileKind(file) === 'csv';
    var payload = { file: file.name, isCsv: isCsv, isWorkbook: !isCsv && wb.SheetNames.length > 1 };

    if (!isCsv && wb.SheetNames.length > 1) {
      payload.workbookSheets = {};
      wb.SheetNames.forEach(function (sname) {
        payload.workbookSheets[sname] = sheetToTable(wb.Sheets[sname]);
      });
      var first = prepareImportPayload(payload.workbookSheets[wb.SheetNames[0]]);
      payload.raw = first.raw;
      payload.headers = first.headers;
      payload.norm = first.norm;
      payload.mapping = first.mapping;
      payload.previewPrefix = wb.SheetNames.length + ' sheets: ' + wb.SheetNames.join(', ') + ' · ';
      payload.preview = payload.previewPrefix + first.preview;
    } else {
      var arr = sheetToTable(wb.Sheets[wb.SheetNames[0]]);
      var prep = prepareImportPayload(arr);
      payload.raw = prep.raw;
      payload.headers = prep.headers;
      payload.norm = prep.norm;
      payload.mapping = prep.mapping;
      payload.preview = prep.preview;
    }
    payload.detectedType = detectSchema(payload.headers, 'auto');
    openImportModal(payload);
  }

  function fileKind(file) {
    if (!file) return null;
    var name = (file.name || '').toLowerCase();
    var type = (file.type || '').toLowerCase();
    if (name.endsWith('.csv') || name.endsWith('.tsv') || type.indexOf('csv') >= 0 ||
        type === 'text/plain' || type === 'text/comma-separated-values' || type === 'text/tab-separated-values') return 'csv';
    if (name.endsWith('.xlsx') || name.endsWith('.xls') || name.endsWith('.xlsm') ||
        type.indexOf('spreadsheet') >= 0 || type.indexOf('excel') >= 0 ||
        type === 'application/vnd.ms-excel' ||
        type === 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet') return 'xlsx';
    return null;
  }

  function handleFiles(fileList) {
    if (!fileList || !fileList.length) return;
    var files = Array.prototype.slice.call(fileList);
    var supported = files.filter(function (f) { return fileKind(f); });
    if (!supported.length) {
      toast('Unsupported file — use .xlsx, .xls, or .csv');
      return;
    }
    if (files.length > supported.length) {
      toast('Skipped ' + (files.length - supported.length) + ' unsupported file(s)');
    }
    supported.forEach(function (file, i) {
      setTimeout(function () { handleFile(file); }, i * 50);
    });
  }

  function handleFile(file) {
    if (!file) return;
    var kind = fileKind(file);
    if (!kind) {
      toast('Unsupported file type: ' + (file.name || 'unknown') + ' — use .xlsx or .csv');
      return;
    }
    var reader = new FileReader();
    reader.onerror = function () { toast('Could not read file — try again or re-export as CSV'); };
    if (kind === 'csv') {
      reader.onload = function (e) { parseFileToPending(file, e.target.result, false); };
      reader.readAsText(file);
    } else {
      reader.onload = function (e) { parseFileToPending(file, e.target.result, true); };
      reader.readAsArrayBuffer(file);
    }
  }

  function setActiveQueue(queue) {
    activeQueue = queue;
    document.querySelectorAll('.queue-btn').forEach(function (b) {
      b.classList.toggle('active', b.getAttribute('data-queue') === queue);
    });
  }

  function clearAllData() {
    if (!confirm('Clear imported inventory data and investigation cases?\n\nImpact archive is separate — use Clear wins archive on the Impact tab if you want to remove that too.')) return;
    workbook = { sheets: {}, sheetNames: [], fileName: '' };
    cases = {};
    importSources = [];
    saveWorkbook();
    saveCases();
    saveImportSources();
    selectedKey = null;
    updateLoadLabel();
    renderTabs();
    applyQueue();
    renderSourceList();
    toast('All data cleared');
  }

  function statusLabel(s) {
    return {
      open: 'Open', in_progress: 'In progress', blocked: 'Blocked', ready: 'Ready',
      pending_approval: 'Awaiting approval', closed: 'Closed', clear: 'No flags',
      flagged: 'Flagged', dismissed: 'Dismissed'
    }[s] || s;
  }
  function statusClass(s) {
    if (s === 'closed') return 'st-closed';
    if (s === 'clear') return 'st-clear';
    if (s === 'flagged') return 'st-flagged';
    if (s === 'dismissed') return 'st-dismissed';
    if (s === 'pending_approval') return 'st-pending';
    if (s === 'in_progress') return 'st-progress';
    if (s === 'blocked') return 'st-blocked';
    if (s === 'ready') return 'st-ready';
    return 'st-open';
  }
  function pickBadge(pick) {
    if (!pick) return '<span style="color:var(--muted);font-size:.68rem">—</span>';
    var v = String(pick).toLowerCase().trim();
    if (v === 'quarintine' || v === 'quarantine') return '<span class="pick-q">QUAR</span>';
    var n = parseInt(v, 10);
    if (!isNaN(n)) return '<span class="pick-n">⚑ ' + n + '</span>';
    return '<span style="font-size:.68rem;color:var(--warn)">' + esc(pick) + '</span>';
  }
  function fmtVar(v) {
    if (v === null) return '—';
    return (v > 0 ? '+' : '') + v.toLocaleString();
  }

  function renderTabs() {
    var el = $('sheetTabs');
    el.innerHTML = workbook.sheetNames.map(function (name) {
      var rows = workbook.sheets[name] || [];
      var label = name === ALL_SHEET ? 'All sources' : name;
      var cnt = rows.length;
      var flagged = rows.filter(function (r) { return r.autoInvestigate && r.status !== 'dismissed'; }).length;
      var closed = rows.filter(function (r) { return r.autoInvestigate && r.status === 'closed'; }).length;
      return '<button class="stab' + (name === activeSheet ? ' active' : '') + '" data-sheet="' + esc(name) + '">' +
        esc(label) + ' <span style="opacity:.7">(' + (name === ALL_SHEET ? cnt : (flagged ? closed + '/' + flagged : cnt)) + ')</span></button>';
    }).join('');
    el.querySelectorAll('.stab').forEach(function (btn) {
      btn.onclick = function () {
        activeSheet = btn.getAttribute('data-sheet');
        renderTabs();
        applyQueue();
        renderSheetProgress();
      };
    });
  }

  function renderSheetProgress() {
    $('sheetProgress').innerHTML = workbook.sheetNames.map(function (name) {
      var rows = workbook.sheets[name] || [];
      var flagged = rows.filter(function (r) { return r.autoInvestigate && r.status !== 'dismissed'; });
      var closed = flagged.filter(function (r) { return r.status === 'closed'; }).length;
      if (!flagged.length) return '<div><strong>' + esc(name) + '</strong>: no flagged rows</div>';
      var pct = Math.round(closed / flagged.length * 100);
      return '<div><strong>' + esc(name) + '</strong>: ' + closed + '/' + flagged.length + ' closed (' + pct + '%)</div>';
    }).join('');
  }

  function applyQueue() {
    var rows = activeRows().slice();
    rows.forEach(applyRowStatus);
    if (activeQueue === 'needs') filtered = rows.filter(function (r) { return r.status === 'flagged' || r.status === 'open'; });
    else if (activeQueue === 'progress') filtered = rows.filter(function (r) { return r.status === 'in_progress'; });
    else if (activeQueue === 'blocked') filtered = rows.filter(function (r) { return r.status === 'blocked'; });
    else if (activeQueue === 'ready') filtered = rows.filter(function (r) { return r.readyToClose && r.status !== 'closed' && r.status !== 'pending_approval'; });
    else if (activeQueue === 'pending') filtered = rows.filter(function (r) { return r.status === 'pending_approval'; });
    else if (activeQueue === 'closed') filtered = rows.filter(function (r) { return r.status === 'closed' && r.closedAt; });
    else filtered = rows;

    var q = $('search').value.trim().toLowerCase();
    var flagF = $('filterFlag').value;
    var locF = $('filterLocation').value;
    var prodF = $('filterProduct').value;
    if (flagF) filtered = filtered.filter(function (r) { return r.flags.indexOf(flagF) >= 0; });
    if (locF) filtered = filtered.filter(function (r) { return r.address === locF; });
    if (prodF) filtered = filtered.filter(function (r) { return r.product === prodF; });

    var modes = Object.keys(investigatorModes).filter(function (m) { return investigatorModes[m]; });
    if (modes.length) {
      filtered = filtered.filter(function (r) {
        return modes.every(function (m) {
          if (m === 'variance') return r.varianceMismatch;
          if (m === 'quarantine') return r.isQuarantine;
          if (m === 'migration') return r.isMigration;
          if (m === 'metrc_issue') return r.isRFIssue;
          if (m === 'ghost') return r.isGhost;
          if (m === 'notes') return r.hasNotes;
          if (m === 'note_locations') return r.noteInsights.locations.length > 0;
          if (m === 'lowconf') return r.metrcConfidence === 'low';
          if (m === 'sku_dup') return r.skuDup;
          return true;
        });
      });
    }
    if (q) {
      filtered = filtered.filter(function (r) {
        return [r.address, r.sku, r.tag, r.desc, r.notes, r.batch, r.findings, r.metrcRaw, r.date].join(' ').toLowerCase().indexOf(q) >= 0;
      });
    }

    filtered.sort(function (a, b) {
      if (groupBySku && a.sku !== b.sku) return a.sku < b.sku ? -1 : 1;
      var av, bv;
      if (sortCol === 'priority') { av = a.priority; bv = b.priority; }
      else if (sortCol === 'status') { av = a.status; bv = b.status; }
      else if (sortCol === 'variance') { av = a.variance == null ? -1e9 : a.variance; bv = b.variance == null ? -1e9 : b.variance; }
      else if (sortCol === 'physical') { av = a.physical == null ? -1e9 : a.physical; bv = b.physical == null ? -1e9 : b.physical; }
      else if (sortCol === 'qty' || sortCol === 'metrc') { av = a[sortCol] || 0; bv = b[sortCol] || 0; }
      else { av = String(a[sortCol] || '').toLowerCase(); bv = String(b[sortCol] || '').toLowerCase(); }
      if (av < bv) return -sortDir;
      if (av > bv) return sortDir;
      return 0;
    });

    currentPage = 1;
    updateQueueCounts(rows);
    renderKpis(rows);
    populateFilters(rows);
    renderTable();
  }

  function populateFilters(rows) {
    var locSel = $('filterLocation');
    var prodSel = $('filterProduct');
    var curLoc = locSel.value, curProd = prodSel.value;
    var locs = {}, prods = {}, flags = {};
    activeRows().forEach(function (r) {
      if (r.address) locs[r.address] = 1;
      if (r.product) prods[r.product] = 1;
      r.flags.forEach(function (f) { flags[f] = 1; });
    });
    locSel.innerHTML = '<option value="">All locations</option>' + Object.keys(locs).sort().map(function (l) {
      return '<option value="' + esc(l) + '">' + esc(l) + '</option>';
    }).join('');
    prodSel.innerHTML = '<option value="">All products</option>' + Object.keys(prods).sort().map(function (p) {
      return '<option value="' + esc(p) + '">' + esc(p) + '</option>';
    }).join('');
    $('filterFlag').innerHTML = '<option value="">All flags</option>' + Object.keys(flags).sort().map(function (f) {
      return '<option value="' + f + '">' + f + '</option>';
    }).join('');
    locSel.value = curLoc;
    prodSel.value = curProd;
  }

  function updateQueueCounts(rows) {
    $('qNeeds').textContent = rows.filter(function (r) { return r.status === 'flagged' || r.status === 'open'; }).length;
    $('qProgress').textContent = rows.filter(function (r) { return r.status === 'in_progress'; }).length;
    $('qBlocked').textContent = rows.filter(function (r) { return r.status === 'blocked'; }).length;
    $('qReady').textContent = rows.filter(function (r) { return r.readyToClose && r.status !== 'closed' && r.status !== 'pending_approval'; }).length;
    $('qPending').textContent = rows.filter(function (r) { return r.status === 'pending_approval'; }).length;
    $('qClosed').textContent = rows.filter(function (r) { return r.status === 'closed' && r.closedAt; }).length;
    $('qAll').textContent = rows.length;
  }

  function renderKpis(rows) {
    var flagged = rows.filter(function (r) { return r.autoInvestigate && r.status !== 'dismissed'; });
    var closed = flagged.filter(function (r) { return r.status === 'closed'; }).length;
    var open = flagged.length - closed;
    var varM = rows.filter(function (r) { return r.varianceMismatch; }).length;
    var ghost = rows.filter(function (r) { return r.isGhost; }).length;
    $('kpiRow').innerHTML =
      '<div class="kpi"><div class="l">Flagged</div><div class="v">' + flagged.length + '</div></div>' +
      '<div class="kpi"><div class="l">Open</div><div class="v" style="color:var(--warn)">' + open + '</div></div>' +
      '<div class="kpi"><div class="l">Closed</div><div class="v" style="color:var(--ok)">' + closed + '</div></div>' +
      '<div class="kpi"><div class="l">Closure</div><div class="v">' + (flagged.length ? Math.round(closed / flagged.length * 100) : 0) + '%</div></div>' +
      '<div class="kpi"><div class="l">Variance</div><div class="v">' + varM + '</div></div>' +
      '<div class="kpi"><div class="l">Ghost signals</div><div class="v" style="color:var(--danger)">' + ghost + '</div></div>' +
      '<div class="kpi"><div class="l">Showing</div><div class="v" style="font-size:.9rem">' + filtered.length + '</div></div>';
  }

  function renderTable() {
    var empty = $('emptyState');
    var table = $('mainTable');
    var pager = $('pager');
    if (!workbook.sheetNames.length) {
      empty.style.display = '';
      table.style.display = 'none';
      pager.style.display = 'none';
      return;
    }
    empty.style.display = 'none';
    table.style.display = '';
    pager.style.display = '';
    var pages = Math.max(1, Math.ceil(filtered.length / pageSize));
    if (currentPage > pages) currentPage = pages;
    pageRows = filtered.slice((currentPage - 1) * pageSize, currentPage * pageSize);
    $('pageInfo').textContent = 'Page ' + currentPage + ' of ' + pages + ' · ' + filtered.length + ' rows';
    var q = $('search').value.trim();
    var prevSku = null;
    var tbody = $('tbody');
    tbody.innerHTML = pageRows.map(function (r) {
      var pri = r.priority >= 40 ? 'pri-high' : (r.priority >= 20 ? 'pri-med' : '');
      var vcls = r.variance > 0 ? 'var-pos' : (r.variance < 0 ? 'var-neg' : 'var-zero');
      var groupBorder = (groupBySku && r.sku !== prevSku) ? 'border-top:2px solid var(--accent2);' : '';
      prevSku = r.sku;
      var flagPills = r.flags.map(function (f) { return '<span class="pill pill-' + f + '">' + f.replace(/_/g, ' ') + '</span>'; }).join('');
      var phys = r.physical !== null && r.physical !== '' ? r.physical : '—';
      return '<tr class="' + (r.key === selectedKey ? 'sel' : '') + (r.status === 'closed' ? ' closed' : '') + (r.status === 'pending_approval' ? ' pending' : '') + '" style="' + groupBorder + '" data-key="' + esc(r.key) + '">' +
        '<td class="' + pri + '" style="text-align:right;font-weight:700">' + r.priority + '</td>' +
        '<td><span class="st ' + statusClass(r.status) + '">' + statusLabel(r.status) + '</span></td>' +
        '<td class="mono" style="font-size:.7rem">' + hilite(r.address, q) + '</td>' +
        '<td title="' + esc(r.desc) + '">' + hilite(r.product, q) + '</td>' +
        '<td class="mono" style="font-size:.68rem">' + hilite(r.batch || '—', q) + '</td>' +
        '<td style="text-align:right;font-weight:700">' + (r.qty != null ? r.qty.toLocaleString() : '—') + '</td>' +
        '<td style="text-align:right;color:var(--cyan)">' + phys + '</td>' +
        '<td>' + pickBadge(r.pick) + '</td>' +
        '<td class="mono" style="font-size:.7rem" title="' + esc(r.metrcRaw) + '">' + (r.metrcRaw ? hilite(r.metrcRaw, q) : '—') + '</td>' +
        '<td class="' + vcls + '" style="text-align:right">' + fmtVar(r.variance) + '</td>' +
        '<td style="font-size:.68rem">' + esc(r.date || '—') + '</td>' +
        '<td class="mono" style="font-size:.65rem">' + (r.tag ? hilite(r.tag, q) : '—') + '</td>' +
        '<td class="mono" style="font-size:.65rem">' + hilite(r.sku, q) + '</td>' +
        '<td>' + (flagPills || '—') + '</td>' +
        '<td style="max-width:200px;font-size:.7rem;color:var(--note)">' + (r.notes ? '<span title="' + esc(r.notes) + '">' + hilite(r.notes.slice(0, 80), q) + (r.notes.length > 80 ? '…' : '') + '</span>' : '—') + '</td></tr>';
    }).join('');
    tbody.querySelectorAll('tr').forEach(function (tr) {
      tr.onclick = function () { openDetail(tr.getAttribute('data-key')); };
    });
  }

  function findRow(key) {
    var rows = activeRows();
    for (var i = 0; i < rows.length; i++) if (rows[i].key === key) return rows[i];
    return null;
  }

  function findRelated(r) {
    return activeRows().filter(function (x) {
      if (x.key === r.key) return false;
      if (x.sku === r.sku) return true;
      if (r.batch && x.batch === r.batch) return true;
      if (r.tag && x.tag === r.tag) return true;
      return false;
    }).slice(0, 8);
  }

  function openDetail(key) {
    selectedKey = key;
    var r = findRow(key);
    if (!r) return;
    var c = cases[r.key];
    $('detailPanel').classList.add('open');
    $('detailTitle').textContent = r.product;
    $('detailSub').textContent = r.sheet + ' · ' + r.address + (r.batch ? ' · ' + r.batch : '');
    $('closureBar').style.display = r.hasCase ? '' : 'none';

    var related = findRelated(r);
    var relatedHtml = related.length ? '<div class="section"><div class="section-title">Related records</div>' +
      related.map(function (x) {
        return '<div class="related-item" data-key="' + esc(x.key) + '"><strong>' + esc(x.address) + '</strong> · ' + esc(x.product) +
          '<div class="meta">Qty ' + (x.qty != null ? x.qty : '—') + ' · Var ' + fmtVar(x.variance) + ' · ' + statusLabel(x.status) + '</div></div>';
      }).join('') + '</div>' : '';

    var insightHtml = '';
    if (r.noteInsights.locations.length || r.noteInsights.tags.length) {
      insightHtml = '<div class="section"><div class="section-title">Note intelligence</div>';
      if (r.noteInsights.locations.length) insightHtml += '<div style="font-size:.76rem;margin-bottom:4px">Locations: ' + r.noteInsights.locations.map(function (l) {
        return '<span class="link jump-loc" data-loc="' + esc(l) + '">' + esc(l) + '</span>';
      }).join(', ') + '</div>';
      if (r.noteInsights.tags.length) insightHtml += '<div style="font-size:.76rem">Tags: ' + r.noteInsights.tags.map(function (t) {
        return '<span class="mono">' + esc(t) + '</span>';
      }).join(', ') + '</div></div>';
    }

    var checklistHtml = (c && c.checklist) ? c.checklist.map(function (item, idx) {
      return '<label><input type="checkbox" data-ci="' + idx + '"' + (item.done ? ' checked' : '') + '> ' + esc(item.text) + '</label>';
    }).join('') : '';

    var physicalField = r.hasCase ?
      '<div class="fld" style="margin-top:8px"><div class="fl">Physical count (floor)</div>' +
      '<input type="number" id="physicalInput" class="inp" style="width:100%" placeholder="Enter physical count" value="' + (r.physical != null && r.physical !== '' ? r.physical : '') + '">' +
      (r.physicalDelta != null ? '<div style="font-size:.72rem;color:var(--muted);margin-top:4px">Physical vs on-hand: ' + (r.physicalDelta > 0 ? '+' : '') + r.physicalDelta + '</div>' : '') +
      '</div>' : '';

    var recon =
      '<div class="section"><div class="section-title">Reconciliation</div><div class="grid3">' +
      '<div class="fld"><div class="fl">On-hand (InfoPlus)</div><div class="fv big">' + (r.qty != null ? r.qty.toLocaleString() : 'n/a') + '</div></div>' +
      '<div class="fld"><div class="fl">METRC</div><div class="fv big" style="color:var(--metrc)">' + (r.metrc != null ? r.metrc.toLocaleString() : 'n/a') + '</div></div>' +
      '<div class="fld"><div class="fl">Variance</div><div class="fv big">' + fmtVar(r.variance) + '</div></div></div>' +
      physicalField + '</div>';

    var reviewActions = '';
    if (r.status === 'flagged') {
      reviewActions = '<div class="section"><div class="section-title">Review</div>' +
        '<p style="font-size:.76rem;color:var(--muted);margin-bottom:8px">This row is flagged but no investigation has been started. Browse freely — nothing is recorded until you choose.</p>' +
        '<button class="btn primary" id="btnStartInvestigation" style="width:100%;margin-bottom:6px">Start investigation</button>' +
        '<button class="btn" id="btnDismissFlag" style="width:100%">Not pursuing</button></div>';
    } else if (r.status === 'dismissed') {
      reviewActions = '<div class="section"><div class="section-title">Dismissed</div>' +
        '<p style="font-size:.76rem;color:var(--muted);margin-bottom:8px">You chose not to pursue this flag. No archive record was created.</p>' +
        '<button class="btn" id="btnReconsiderFlag" style="width:100%">Reconsider</button></div>';
    } else if (r.status === 'clear') {
      reviewActions = '<div class="section"><p style="font-size:.76rem;color:var(--muted)">No investigation flags on this row — browse only.</p></div>';
    }

    var investigationSection = r.hasCase ?
      '<div class="section"><div class="section-title">Investigation</div>' +
      '<select class="status-sel" id="statusSel">' +
      investigatorStatusOptions(r.status).map(function (s) {
        return '<option value="' + s + '"' + (r.status === s ? ' selected' : '') + '>' + statusLabel(s) + '</option>';
      }).join('') + '</select>' +
      '<div class="section-title">Closure checklist</div><div class="checklist" id="checklist">' + checklistHtml + '</div>' +
      '<div class="section-title" style="margin-top:10px">Findings</div>' +
      '<textarea class="findings" id="findingsBox" placeholder="Document what you verified, root cause, and resolution…">' + esc((c && c.findings) || '') + '</textarea>' +
      '<button class="btn" id="btnMarkReady" style="margin-top:8px;width:100%">Mark checklist complete</button>' +
      (r.status !== 'closed' && r.status !== 'pending_approval' ?
        '<button class="btn" id="btnAbandonCase" style="margin-top:6px;width:100%">Abandon investigation</button>' : '') +
      '</div>' : '';

    var photoSection = r.hasCase ?
      '<div class="section"><div class="section-title">Photo evidence</div>' +
      '<label class="btn" style="cursor:pointer;margin-bottom:6px">Add photo<input type="file" id="photoInput" accept="image/*" capture="environment" multiple hidden></label>' +
      '<div class="photo-grid" id="photoGrid"></div>' +
      '<div class="photo-drop" id="photoDrop">Or drop images here (bin labels, floor photos, METRC screens)</div></div>' : '';

    var historySection = (c && c.history && c.history.length) ?
      '<div class="section"><div class="section-title">History</div><ul class="history" style="padding:0">' +
      c.history.slice().reverse().slice(0, 12).map(function (h) {
        return '<li>' + new Date(h.at).toLocaleString() + ' — ' + esc(h.action) + (h.by ? ' <em>(' + esc(h.by) + ')</em>' : '') + '</li>';
      }).join('') + '</ul></div>' : '';

    $('detailBody').innerHTML =
      '<div class="section">' + (r.flags.length ? r.flags.map(function (f) { return '<span class="pill pill-' + f + '">' + f + '</span>'; }).join(' ') : '<span style="font-size:.76rem;color:var(--muted)">No flags</span>') + '</div>' +
      recon +
      '<div class="section"><div class="section-title">Identity</div>' +
      '<div class="fld"><div class="fl">METRC Tag</div><div class="fv mono">' + (r.tag ? esc(r.tag) + copyBtn(r.tag) : '—') + ' <button class="btn" id="btnLineage" style="margin-top:6px">Trace in METRC</button></div></div>' +
      '<div class="fld"><div class="fl">SKU</div><div class="fv mono">' + esc(r.sku) + copyBtn(r.sku) + '</div></div>' +
      '<div class="fld"><div class="fl">Batch</div><div class="fv mono">' + esc(r.batch || '—') + '</div></div>' +
      '<div class="fld"><div class="fl">Notes</div><div class="fv" style="font-size:.76rem;color:var(--note)">' + esc(r.notes || '—') + '</div></div></div>' +
      insightHtml + relatedHtml + reviewActions + photoSection + investigationSection + historySection;

    bindDetailEvents(r, c);
    if (!r.hasCase) {
      renderTable();
      return;
    }
    if (r.status === 'pending_approval' && !isLeader()) {
      var fb = $('findingsBox');
      if (fb) fb.readOnly = true;
      document.querySelectorAll('#checklist input').forEach(function (cb) { cb.disabled = true; });
      var pi = $('physicalInput');
      if (pi) pi.readOnly = true;
      var ss = $('statusSel');
      if (ss) ss.disabled = true;
      var mr = $('btnMarkReady');
      if (mr) mr.style.display = 'none';
    }
    renderPhotoSection(r, c);
    updateClosureUI(r);
    renderTable();
  }

  function bindDetailEvents(r, c) {
    var physicalInput = $('physicalInput');
    if (physicalInput) physicalInput.onchange = function () {
      var v = this.value.trim();
      c.physical = v === '' ? null : parseNum(v);
      logAction(c, 'Physical count set to ' + (c.physical != null ? c.physical : 'cleared'), auditor());
      saveCases();
      applyCaseToRow(r);
      openDetail(r.key);
    };
    var statusSel = $('statusSel');
    if (statusSel) statusSel.onchange = function () {
      var v = this.value;
      if (v === 'closed' && !isLeader()) {
        alert('Only a signed-in leader can close investigations. Submit for approval when your work is complete.');
        this.value = r.status;
        return;
      }
      if (v === 'closed' && !canClose(c)) { alert('Complete checklist and findings (12+ chars) before closing.'); this.value = r.status; return; }
      if (v === 'pending_approval' && v !== r.status) { this.value = r.status; return; }
      c.status = v;
      if (v === 'closed') {
        c.closedAt = new Date().toISOString();
        c.approvedBy = leaderDisplayName();
        sealCase(r, c);
      }
      logAction(c, 'Status → ' + statusLabel(v), auditor());
      saveCases();
      applyCaseToRow(r);
      applyQueue();
      updateClosureUI(r);
      renderTabs();
      renderSheetProgress();
    };
    var findingsBox = $('findingsBox');
    if (findingsBox) findingsBox.oninput = function () {
      c.findings = this.value;
      saveCases();
      applyCaseToRow(r);
      updateClosureUI(r);
    };
    document.querySelectorAll('#checklist input').forEach(function (cb) {
      cb.onchange = function () {
        var idx = parseInt(this.getAttribute('data-ci'), 10);
        c.checklist[idx].done = this.checked;
        logAction(c, (this.checked ? 'Checked: ' : 'Unchecked: ') + c.checklist[idx].text, auditor());
        saveCases();
        applyCaseToRow(r);
        updateClosureUI(r);
        renderTable();
      };
    });
    var btnMarkReady = $('btnMarkReady');
    if (btnMarkReady) btnMarkReady.onclick = function () {
      c.checklist.forEach(function (x) { x.done = true; });
      logAction(c, 'Checklist marked complete', auditor());
      saveCases();
      applyCaseToRow(r);
      updateClosureUI(r);
      openDetail(r.key);
    };
    var btnSubmitCase = $('btnSubmitCase');
    if (btnSubmitCase) btnSubmitCase.onclick = function () { submitForApproval(r, c); };
    var btnWithdrawCase = $('btnWithdrawCase');
    if (btnWithdrawCase) btnWithdrawCase.onclick = function () { withdrawSubmission(r, c); };
    var btnApproveCase = $('btnApproveCase');
    if (btnApproveCase) btnApproveCase.onclick = function () { approveAndClose(r, c); };
    var btnReturnCase = $('btnReturnCase');
    if (btnReturnCase) btnReturnCase.onclick = function () { returnForRevision(r, c); };
    var btnStart = $('btnStartInvestigation');
    if (btnStart) btnStart.onclick = function () { startInvestigation(r); };
    var btnDismiss = $('btnDismissFlag');
    if (btnDismiss) btnDismiss.onclick = function () { dismissFlag(r); };
    var btnReconsider = $('btnReconsiderFlag');
    if (btnReconsider) btnReconsider.onclick = function () { reconsiderFlag(r); };
    var btnAbandon = $('btnAbandonCase');
    if (btnAbandon) btnAbandon.onclick = function () { abandonInvestigation(r); };
    var btnRecordImpact = $('btnRecordImpact');
    if (btnRecordImpact) btnRecordImpact.onclick = function () { recordClosedCaseToImpact(r, c); };
    var bl = $('btnLineage');
    if (bl) bl.onclick = function () { openLineageModal(r); };
    document.querySelectorAll('.related-item').forEach(function (el) {
      el.onclick = function () { openDetail(el.getAttribute('data-key')); };
    });
    document.querySelectorAll('.jump-loc').forEach(function (el) {
      el.onclick = function (e) {
        e.stopPropagation();
        $('filterLocation').value = el.getAttribute('data-loc');
        applyQueue();
        toast('Filtered to ' + el.getAttribute('data-loc'));
      };
    });
    document.querySelectorAll('.copy-btn').forEach(function (b) {
      b.onclick = function (e) { e.stopPropagation(); copyText(b, b.getAttribute('data-copy')); };
    });
    var pi = $('photoInput');
    if (pi) pi.onchange = function () { handlePhotoFiles(r.key, this.files); this.value = ''; };
    var pd = $('photoDrop');
    if (pd) {
      pd.ondragover = function (e) { e.preventDefault(); pd.style.borderColor = 'var(--accent)'; };
      pd.ondragleave = function () { pd.style.borderColor = ''; };
      pd.ondrop = function (e) {
        e.preventDefault();
        pd.style.borderColor = '';
        handlePhotoFiles(r.key, e.dataTransfer.files);
      };
    }
  }

  function updateClosureUI(r) {
    var c = cases[r.key];
    if (!isActiveInvestigation(c) || !c.checklist) return;
    var done = c.checklist.filter(function (x) { return x.done; }).length;
    var total = c.checklist.length;
    $('checkProgress').style.width = (total ? Math.round(done / total * 100) : 0) + '%';
    var submitBtn = $('btnSubmitCase');
    var withdrawBtn = $('btnWithdrawCase');
    var approveBtn = $('btnApproveCase');
    var returnBtn = $('btnReturnCase');
    var recordWrap = $('recordImpactWrap');
    var recordBtn = $('btnRecordImpact');
    var canSubmit = canClose(c);
    var pending = r.status === 'pending_approval';
    var closed = r.status === 'closed';
    var clear = r.status === 'clear';
    var leader = isLeader();

    submitBtn.style.display = 'none';
    withdrawBtn.style.display = 'none';
    approveBtn.style.display = 'none';
    returnBtn.style.display = 'none';
    if (recordWrap) recordWrap.style.display = 'none';
    if (recordBtn) recordBtn.style.display = 'none';

    if (clear) {
      $('closureHint').textContent = 'No investigation flags — this row does not need review.';
      submitBtn.disabled = true;
      return;
    }
    if (r.status === 'flagged' || r.status === 'dismissed') {
      $('closureHint').textContent = r.status === 'flagged'
        ? 'Flagged for review — start an investigation when you are ready.'
        : 'Dismissed — no archive record was created.';
      submitBtn.disabled = true;
      return;
    }
    if (closed) {
      $('closureHint').textContent = 'Investigation closed' + (c.approvedBy ? ' · Approved by ' + c.approvedBy : '') +
        (c.archivedWinId ? ' · Recorded in Impact' : ' · Not archived to Impact');
      submitBtn.disabled = true;
      if (!c.archivedWinId && recordBtn) recordBtn.style.display = '';
      return;
    }
    if (pending) {
      var submitted = 'Submitted' + (c.submittedBy ? ' by ' + c.submittedBy : '') +
        (c.submittedAt ? ' · ' + new Date(c.submittedAt).toLocaleString() : '');
      if (leader) {
        $('closureHint').textContent = submitted + ' — review and approve or return for revision.';
        approveBtn.style.display = '';
        returnBtn.style.display = '';
        if (recordWrap) recordWrap.style.display = '';
      } else {
        $('closureHint').textContent = submitted + ' — awaiting leader approval.';
        withdrawBtn.style.display = '';
      }
      return;
    }
    var hints = [];
    if ((c.findings || '').trim().length < 12) hints.push('Findings need at least 12 characters.');
    if (done < total) hints.push((total - done) + ' checklist item(s) remaining.');
    $('closureHint').textContent = hints.length
      ? hints.join(' ')
      : 'Ready to submit — your leader will review and approve closure.';
    submitBtn.style.display = '';
    submitBtn.disabled = !canSubmit;
  }

  function refreshActiveView() {
    if (activeView === 'dashboard') renderDashboard();
    else if (activeView === 'impact') renderImpact();
    else if (activeView === 'locations') renderLocationView();
    else if (activeView === 'skus') renderSkuView();
  }

  function cssVar(name) { return getComputedStyle(document.documentElement).getPropertyValue(name).trim(); }

  function renderDashboard() {
    var el = $('dashContent');
    var rows = allRows();
    if (!rows.length) { el.innerHTML = '<div class="empty"><h2>Dashboard</h2><p>Load a workbook first.</p></div>'; return; }
    var flagged = rows.filter(function (r) { return r.autoInvestigate && r.status !== 'dismissed'; });
    var closed = flagged.filter(function (r) { return r.status === 'closed'; }).length;
    var variance = rows.filter(function (r) { return r.varianceMismatch; }).length;
    var ghost = rows.filter(function (r) { return r.isGhost; }).length;
    var migration = rows.filter(function (r) { return r.isMigration; }).length;
    var nz = rows.filter(function (r) { return (r.qty || 0) > 0; });
    var totalQty = nz.reduce(function (s, r) { return s + (r.qty || 0); }, 0);

    el.innerHTML =
      '<div class="dash-grid">' +
      '<div class="dash-card"><div class="l">Total on-hand units</div><div class="v">' + totalQty.toLocaleString() + '</div></div>' +
      '<div class="dash-card"><div class="l">Flagged investigations</div><div class="v" style="color:var(--warn)">' + flagged.length + '</div></div>' +
      '<div class="dash-card"><div class="l">Closure rate</div><div class="v" style="color:var(--ok)">' + (flagged.length ? Math.round(closed / flagged.length * 100) : 0) + '%</div></div>' +
      '<div class="dash-card"><div class="l">Variance rows</div><div class="v">' + variance + '</div></div>' +
      '<div class="dash-card"><div class="l">Ghost signals</div><div class="v" style="color:var(--danger)">' + ghost + '</div></div>' +
      '<div class="dash-card"><div class="l">Migration rows</div><div class="v" style="color:var(--cyan)">' + migration + '</div></div>' +
      '</div>' +
      '<div class="chart-row">' +
      '<div class="chart-box"><h3>Inventory by zone</h3><div class="chart-wrap"><canvas id="chartZone"></canvas></div></div>' +
      '<div class="chart-box"><h3>Investigations by status</h3><div class="chart-wrap"><canvas id="chartStatus"></canvas></div></div>' +
      '<div class="chart-box wide"><h3>Variance distribution (top 15)</h3><div class="chart-wrap"><canvas id="chartVariance"></canvas></div></div>' +
      '</div>';

    var zones = {};
    nz.forEach(function (r) { zones[r.zone] = (zones[r.zone] || 0) + (r.qty || 0); });
    var statusCounts = { open: 0, in_progress: 0, blocked: 0, ready: 0, pending_approval: 0, closed: 0 };
    flagged.forEach(function (r) { if (statusCounts[r.status] !== undefined) statusCounts[r.status]++; });
    var topVar = rows.filter(function (r) { return r.varianceMismatch; })
      .sort(function (a, b) { return Math.abs(b.variance) - Math.abs(a.variance); }).slice(0, 15);

    destroyCharts();
    var pal = [cssVar('--accent'), cssVar('--metrc'), cssVar('--warn'), cssVar('--danger'), cssVar('--purple'), cssVar('--cyan')];
    var tx = cssVar('--text'), mt = cssVar('--muted'), bd = cssVar('--border');

    charts.zone = new Chart($('chartZone'), {
      type: 'doughnut',
      data: {
        labels: Object.keys(zones),
        datasets: [{ data: Object.values(zones), backgroundColor: pal, borderColor: bd, borderWidth: 1 }]
      },
      options: { plugins: { legend: { labels: { color: tx } } }, maintainAspectRatio: false }
    });
    charts.status = new Chart($('chartStatus'), {
      type: 'bar',
      data: {
        labels: Object.keys(statusCounts).map(statusLabel),
        datasets: [{ data: Object.values(statusCounts), backgroundColor: pal[0], borderRadius: 6 }]
      },
      options: {
        plugins: { legend: { display: false } },
        scales: { x: { ticks: { color: mt }, grid: { color: bd } }, y: { ticks: { color: mt }, grid: { color: bd } } },
        maintainAspectRatio: false
      }
    });
    charts.variance = new Chart($('chartVariance'), {
      type: 'bar',
      data: {
        labels: topVar.map(function (r) { return (r.address || '').slice(0, 12); }),
        datasets: [{ label: 'Variance', data: topVar.map(function (r) { return r.variance; }), backgroundColor: topVar.map(function (r) {
          return r.variance > 0 ? cssVar('--warn') : cssVar('--danger');
        }), borderRadius: 4 }]
      },
      options: {
        indexAxis: 'y',
        plugins: { legend: { display: false } },
        scales: { x: { ticks: { color: mt }, grid: { color: bd } }, y: { ticks: { color: mt }, grid: { display: false } } },
        maintainAspectRatio: false
      }
    });
  }

  function destroyCharts() {
    Object.keys(charts).forEach(function (k) { if (charts[k]) charts[k].destroy(); });
    charts = {};
  }

  function renderLocationView() {
    var el = $('locContent');
    var rows = allRows();
    if (!rows.length) { el.innerHTML = '<div class="empty"><h2>By Location</h2><p>Load a workbook first.</p></div>'; return; }
    var groups = {};
    rows.forEach(function (r) {
      var k = r.address || '(no location)';
      if (!groups[k]) groups[k] = { rows: [], qty: 0, flagged: 0, variance: 0 };
      groups[k].rows.push(r);
      groups[k].qty += r.qty || 0;
      if (r.autoInvestigate) groups[k].flagged++;
      if (r.varianceMismatch) groups[k].variance++;
    });
    var sorted = Object.keys(groups).sort(function (a, b) { return groups[b].flagged - groups[a].flagged; });
    el.innerHTML = '<div class="section-header" style="padding:0 4px 12px"><div><div class="section-title">Locations</div><div class="section-subtitle">' + sorted.length + ' locations · sorted by open investigations</div></div></div>' +
      sorted.map(function (loc) {
        var g = groups[loc];
        return '<div class="group-card" data-loc="' + esc(loc) + '"><h4 class="mono">' + esc(loc) + '</h4>' +
          '<div class="meta">' + g.rows.length + ' records · ' + g.qty.toLocaleString() + ' units · ' +
          '<span style="color:var(--warn)">' + g.flagged + ' flagged</span> · ' +
          '<span style="color:var(--danger)">' + g.variance + ' variance</span></div></div>';
      }).join('');
    el.querySelectorAll('.group-card').forEach(function (card) {
      card.onclick = function () {
        setView('investigate');
        $('filterLocation').value = card.getAttribute('data-loc');
        applyQueue();
      };
    });
  }

  function renderSkuView() {
    var el = $('skuContent');
    var rows = allRows();
    if (!rows.length) { el.innerHTML = '<div class="empty"><h2>By SKU</h2><p>Load a workbook first.</p></div>'; return; }
    var groups = {};
    rows.forEach(function (r) {
      if (!groups[r.sku]) groups[r.sku] = { product: r.product, rows: [], qty: 0, locs: {}, flagged: 0 };
      var g = groups[r.sku];
      g.rows.push(r);
      g.qty += r.qty || 0;
      if (r.address) g.locs[r.address] = 1;
      if (r.autoInvestigate) g.flagged++;
    });
    var sorted = Object.keys(groups).sort(function (a, b) { return groups[b].flagged - groups[a].flagged; });
    el.innerHTML = '<div style="padding:0 4px 12px;font-size:.82rem;color:var(--muted)">' + sorted.length + ' SKUs · sorted by flagged count</div>' +
      sorted.slice(0, 200).map(function (sku) {
        var g = groups[sku];
        var locCount = Object.keys(g.locs).length;
        return '<div class="group-card" data-sku="' + esc(sku) + '"><h4>' + esc(g.product) + '</h4>' +
          '<div class="meta mono">' + esc(sku.slice(0, 18)) + '… · ' + g.rows.length + ' rows · ' + locCount + ' locs · ' +
          g.qty.toLocaleString() + ' units · <span style="color:var(--warn)">' + g.flagged + ' flagged</span>' +
          (locCount > 1 ? ' · <span style="color:var(--purple)">SKU split</span>' : '') + '</div></div>';
      }).join('');
    el.querySelectorAll('.group-card').forEach(function (card) {
      card.onclick = function () {
        setView('investigate');
        $('search').value = card.getAttribute('data-sku');
        applyQueue();
      };
    });
  }

  function setView(view) {
    activeView = view;
    document.querySelectorAll('.vtab').forEach(function (t) { t.classList.toggle('active', t.getAttribute('data-view') === view); });
    document.querySelectorAll('.view-panel').forEach(function (p) { p.classList.remove('active'); });
    $('view' + view.charAt(0).toUpperCase() + view.slice(1)).classList.add('active');
    if (view === 'dashboard') renderDashboard();
    if (view === 'impact') renderImpact();
    if (view === 'locations') renderLocationView();
    if (view === 'skus') renderSkuView();
  }

  /* METRC Lineage (simplified) */
  function openLineageModal(r) {
    $('lTag').value = r.tag || '';
    $('lItem').value = r.product || '';
    $('lQty').value = r.qty != null ? r.qty : '';
    $('lHistory').value = cases[r.key] && cases[r.key].lineageHistory ? cases[r.key].lineageHistory : '';
    $('lineageModal').classList.add('show');
    if ($('lHistory').value) buildLineage();
  }

  function buildLineage() {
    var tag = $('lTag').value.trim();
    var item = $('lItem').value.trim();
    var qty = parseNum($('lQty').value);
    var history = $('lHistory').value;
    if (!tag || !history) { toast('Tag and history required'); return; }
    if (selectedKey && cases[selectedKey]) cases[selectedKey].lineageHistory = history;

    var nodes = {}, edges = [], events = [];
    nodes[tag] = { tag: tag, item: item || 'Focus package', qty: qty, role: 'Focus' };
    var lines = history.split(/\n+/);
    var reUsed = /Used\s+([\d,]+)\s+Each\s+for\s+Package\s+(\S+)/i;
    var reAdjust = /adjusted by\s+(-?[\d,]+)\s+Each/i;
    var rePack = /Packaged\s+([\d,]+)\s+Each/i;
    var reDate = /(\d{1,2}\/\d{1,2}\/\d{4})/;
    lines.forEach(function (line) {
      var dateM = line.match(reDate);
      var date = dateM ? dateM[1] : '';
      var m;
      if ((m = line.match(reUsed))) {
        var child = m[2], cq = parseInt(m[1].replace(/,/g, ''), 10);
        if (!nodes[child]) nodes[child] = { tag: child, item: 'Child package', qty: cq, role: 'Child' };
        edges.push({ from: tag, to: child, qty: cq, date: date });
        events.push({ date: date, desc: 'Split ' + cq + ' → ' + child.slice(-8) });
      }
      if ((m = line.match(reAdjust))) events.push({ date: date, desc: 'Adjusted ' + m[1] + ' ea' });
      if ((m = line.match(rePack)) && !nodes[tag].packaged) nodes[tag].packaged = parseInt(m[1].replace(/,/g, ''), 10);
    });

    lineage.model = { focus: tag, nodes: nodes, edges: edges, events: events };
    lineage.selected = tag;
    renderLineageGraph();
    $('lineageSide').innerHTML = '<div class="section-title">Timeline</div>' +
      events.map(function (e) { return '<div style="margin-bottom:6px;font-size:.74rem"><strong>' + esc(e.date || '—') + '</strong> ' + esc(e.desc) + '</div>'; }).join('') +
      '<div style="margin-top:12px;font-size:.72rem;color:var(--muted)">' + Object.keys(nodes).length + ' packages · ' + edges.length + ' splits</div>';
    saveCases();
    toast('Lineage built');
  }

  function renderLineageGraph() {
    var svg = $('lineageGraph');
    var m = lineage.model;
    if (!m) return;
    var NODE_W = 180, NODE_H = 56, GAP = 70;
    var tags = Object.keys(m.nodes);
    var w = Math.max(600, tags.length * (NODE_W + 20));
    var h = 200 + m.edges.length * 20;
    svg.setAttribute('viewBox', '0 0 ' + w + ' ' + h);
    svg.innerHTML = '';
    var positions = {};
    tags.forEach(function (t, i) {
      positions[t] = { x: 40 + i * (NODE_W + 24), y: m.focus === t ? 30 : 120 };
    });
    m.edges.forEach(function (e) {
      var a = positions[e.from], b = positions[e.to];
      if (!a || !b) return;
      var path = document.createElementNS('http://www.w3.org/2000/svg', 'path');
      path.setAttribute('d', 'M' + (a.x + NODE_W / 2) + ',' + (a.y + NODE_H) + ' L' + (b.x + NODE_W / 2) + ',' + b.y);
      path.setAttribute('stroke', cssVar('--accent'));
      path.setAttribute('fill', 'none');
      path.setAttribute('stroke-width', '2');
      svg.appendChild(path);
    });
    tags.forEach(function (t) {
      var n = m.nodes[t], p = positions[t];
      var g = document.createElementNS('http://www.w3.org/2000/svg', 'g');
      var rect = document.createElementNS('http://www.w3.org/2000/svg', 'rect');
      rect.setAttribute('x', p.x); rect.setAttribute('y', p.y);
      rect.setAttribute('width', NODE_W); rect.setAttribute('height', NODE_H);
      rect.setAttribute('rx', '8');
      rect.setAttribute('fill', t === m.focus ? 'rgba(34,201,122,.15)' : cssVar('--surface2'));
      rect.setAttribute('stroke', t === m.focus ? cssVar('--metrc') : cssVar('--border'));
      g.appendChild(rect);
      var text = document.createElementNS('http://www.w3.org/2000/svg', 'text');
      text.setAttribute('x', p.x + 10); text.setAttribute('y', p.y + 22);
      text.setAttribute('fill', cssVar('--text')); text.setAttribute('font-size', '11');
      text.textContent = (n.item || '').slice(0, 22);
      g.appendChild(text);
      var tagT = document.createElementNS('http://www.w3.org/2000/svg', 'text');
      tagT.setAttribute('x', p.x + 10); tagT.setAttribute('y', p.y + 42);
      tagT.setAttribute('fill', cssVar('--muted')); tagT.setAttribute('font-size', '9');
      tagT.textContent = '…' + t.slice(-12) + (n.qty ? ' · ' + n.qty + 'ea' : '');
      g.appendChild(tagT);
      svg.appendChild(g);
    });
  }

  function exportCSV() {
    var headers = ['Priority', 'Status', 'Location', 'Product', 'Batch', 'OnHand', 'Physical', 'METRC', 'Variance', 'Tag', 'SKU', 'Flags', 'Findings', 'Notes'];
    var lines = [headers.join(',')];
    filtered.forEach(function (r) {
      var c = cases[r.key] || {};
      lines.push([
        r.priority, r.status, r.address, '"' + (r.product || '').replace(/"/g, '""') + '"', r.batch,
        r.qty, r.physical, r.metrcRaw, r.variance, r.tag, r.sku,
        '"' + r.flags.join(';') + '"', '"' + (c.findings || '').replace(/"/g, '""') + '"',
        '"' + (r.notes || '').replace(/"/g, '""') + '"'
      ].join(','));
    });
    var a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([lines.join('\n')], { type: 'text/csv' }));
    a.download = 'investigation_export_' + new Date().toISOString().slice(0, 10) + '.csv';
    a.click();
    toast('CSV exported');
  }

  function exportOpenCases() {
    var lines = [];
    allRows().forEach(function (r) {
      var c = cases[r.key];
      if (!isActiveInvestigation(c) || c.status === 'closed' || c.status === 'pending_approval') return;
      lines.push('[' + r.sheet + '] ' + r.address + ' | ' + r.sku + ' | ' + statusLabel(r.status) +
        ' | var:' + (r.variance != null ? r.variance : 'n/a') + ' | ' + ((c && c.findings) || '(no findings)'));
    });
    var text = lines.join('\n') || 'No open investigations.';
    navigator.clipboard.writeText(text).then(function () { toast('Copied ' + lines.length + ' open cases'); });
  }

  function bulkBlockVisible() {
    var n = 0;
    pageRows.forEach(function (r) {
      if (r.status === 'open' || r.status === 'in_progress') {
        cases[r.key].status = 'blocked';
        logAction(cases[r.key], 'Bulk blocked from queue view', auditor());
        n++;
      }
    });
    saveCases();
    applyQueue();
    toast('Blocked ' + n + ' visible rows');
  }

  function isTyping() {
    var t = document.activeElement && document.activeElement.tagName;
    return t === 'INPUT' || t === 'TEXTAREA' || t === 'SELECT';
  }

  function bindEvents() {
    document.querySelectorAll('.queue-btn').forEach(function (btn) {
      btn.onclick = function () {
        setActiveQueue(btn.getAttribute('data-queue'));
        applyQueue();
      };
    });
    document.querySelectorAll('.vtab').forEach(function (t) {
      t.onclick = function () { setView(t.getAttribute('data-view')); };
    });
    $('search').oninput = applyQueue;
    $('filterFlag').onchange = applyQueue;
    $('filterLocation').onchange = applyQueue;
    $('filterProduct').onchange = applyQueue;
    $('btnGroupSku').onclick = function () {
      groupBySku = !groupBySku;
      this.classList.toggle('on', groupBySku);
      applyQueue();
    };
    $('btnDensity').onclick = function () {
      var c = document.body.classList.toggle('compact');
      this.textContent = c ? 'Comfortable' : 'Compact';
    };
    $('btnBulkBlock').onclick = bulkBlockVisible;
    $('btnClearFilters').onclick = function () {
      $('search').value = '';
      $('filterFlag').value = '';
      $('filterLocation').value = '';
      $('filterProduct').value = '';
      investigatorModes = {};
      document.querySelectorAll('.toggle[data-mode]').forEach(function (t) { t.classList.remove('on'); });
      applyQueue();
    };
    document.querySelectorAll('.toggle[data-mode]').forEach(function (t) {
      t.onclick = function () {
        var m = t.getAttribute('data-mode');
        investigatorModes[m] = !investigatorModes[m];
        t.classList.toggle('on', investigatorModes[m]);
        applyQueue();
      };
    });
    document.querySelectorAll('th[data-sort]').forEach(function (th) {
      th.onclick = function () {
        var col = th.getAttribute('data-sort');
        if (sortCol === col) sortDir = -sortDir; else { sortCol = col; sortDir = -1; }
        applyQueue();
      };
    });
    $('pagePrev').onclick = function () { if (currentPage > 1) { currentPage--; renderTable(); } };
    $('pageNext').onclick = function () {
      var pages = Math.max(1, Math.ceil(filtered.length / pageSize));
      if (currentPage < pages) { currentPage++; renderTable(); }
    };
    $('pageSize').onchange = function () { pageSize = parseInt(this.value, 10); currentPage = 1; saveSettings(); renderTable(); };
    $('auditorName').onchange = saveSettings;

    var lz = $('loadZone'), fi = $('fileInput'), btnChoose = $('btnChooseFile');
    if (btnChoose) btnChoose.onclick = function () { fi.click(); };
    fi.onchange = function () {
      handleFiles(fi.files);
      fi.value = '';
    };
    lz.ondragover = function (e) { e.preventDefault(); e.stopPropagation(); lz.classList.add('drag'); };
    lz.ondragleave = function (e) { e.preventDefault(); lz.classList.remove('drag'); };
    lz.ondrop = function (e) {
      e.preventDefault();
      e.stopPropagation();
      lz.classList.remove('drag');
      if (e.dataTransfer.files && e.dataTransfer.files.length) handleFiles(e.dataTransfer.files);
    };

    $('importCancel').onclick = function () { $('importModal').classList.remove('show'); pendingImport = null; };
    $('importConfirm').onclick = confirmImport;
    $('importMapAll').onclick = applyAutoMapAll;
    $('importMapClear').onclick = clearMapAll;
    $('importMode').onchange = updateImportModeUI;
    $('importSourceType').onchange = function () { updateImportModeUI(); applyAutoMapAll(); };
    $('btnClearData').onclick = clearAllData;

    $('btnExportSession').onclick = function () {
      var blob = new Blob([JSON.stringify({ cases: cases, wins: wins, exportedAt: new Date().toISOString(), auditor: auditor() }, null, 2)], { type: 'application/json' });
      var a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = 'investigation_session_' + new Date().toISOString().slice(0, 10) + '.json';
      a.click();
    };
    $('btnImportSession').onclick = function () { $('sessionInput').click(); };
    $('sessionInput').onchange = function () {
      var f = $('sessionInput').files[0];
      if (!f) return;
      var reader = new FileReader();
      reader.onload = function (e) {
        try {
          var data = JSON.parse(e.target.result);
          cases = data.cases || data;
          if (data.wins && data.wins.length) {
            data.wins.forEach(function (w) {
              if (!wins.some(function (x) { return x.id === w.id; })) wins.push(w);
            });
            saveWins();
          }
          saveCases();
          applyQueue();
          toast('Session imported');
        } catch (err) { toast('Invalid session file'); }
      };
      reader.readAsText(f);
    };
    $('btnExportCSV').onclick = exportCSV;
    $('btnExportOpen').onclick = exportOpenCases;
    $('btnExportImpact').onclick = exportImpactReport;
    $('btnExportEvidence').onclick = exportEvidencePackage;
    $('btnImportEvidence').onclick = function () { $('evidenceInput').click(); };
    $('evidenceInput').onchange = function () {
      if ($('evidenceInput').files[0]) importEvidencePackage($('evidenceInput').files[0]);
      $('evidenceInput').value = '';
    };
    $('lightboxClose').onclick = function () { $('photoLightbox').classList.remove('show'); };
    $('lightboxDownload').onclick = function () {
      if (!lightboxPhoto) return;
      var a = document.createElement('a');
      a.href = photoObjectUrl(lightboxPhoto.blob);
      a.download = lightboxPhoto.fileName || 'evidence.jpg';
      a.click();
    };
    $('btnTheme').onclick = function () {
      var next = document.documentElement.getAttribute('data-theme') === 'dark' ? 'light' : 'dark';
      document.documentElement.setAttribute('data-theme', next);
      saveSettings();
      if (activeView === 'dashboard') renderDashboard();
    };
    $('btnLeader').onclick = openLeaderModal;
    $('leaderModalClose').onclick = function () { $('leaderModal').classList.remove('show'); };
    $('leaderSignIn').onclick = function () {
      var name = $('leaderNameInput') ? $('leaderNameInput').value : '';
      if (tryLeaderSignIn($('leaderPinInput').value, name)) {
        $('leaderModal').classList.remove('show');
        updateLeaderButton();
        if (selectedKey) openDetail(selectedKey);
      }
    };
    $('leaderSignOut').onclick = function () {
      clearLeaderSession();
      updateLeaderButton();
      $('leaderModal').classList.remove('show');
      toast('Signed out');
      if (selectedKey) openDetail(selectedKey);
    };
    $('leaderPinInput').onkeydown = function (e) {
      if (e.key === 'Enter') $('leaderSignIn').click();
    };
    $('btnShortcuts').onclick = function () { $('shortcutsModal').classList.add('show'); };
    $('shortcutsClose').onclick = function () { $('shortcutsModal').classList.remove('show'); };
    $('lineageClose').onclick = function () { $('lineageModal').classList.remove('show'); };
    $('lineageBuild').onclick = buildLineage;
    $('lineageSample').onclick = function () {
      $('lTag').value = '1A41203000020DF000000724';
      $('lItem').value = 'Sample — Live Reserve AIO';
      $('lQty').value = '1085';
      $('lHistory').value = 'Packaged 2,003 Each of Sample Product   04/21/2026\nadjusted by -50 Each Reason: Employee Trade Sample   05/15/2026\nUsed 40 Each for Package 1A4120300000641000205707   06/03/2026';
    };

    document.addEventListener('keydown', function (e) {
      if (e.key === 'Escape') {
        $('lineageModal').classList.remove('show');
        $('shortcutsModal').classList.remove('show');
        $('importModal').classList.remove('show');
        $('leaderModal').classList.remove('show');
        $('photoLightbox').classList.remove('show');
        return;
      }
      if (e.key === '?' && !isTyping()) { e.preventDefault(); $('shortcutsModal').classList.toggle('show'); return; }
      if (e.key === '/' && !isTyping()) { e.preventDefault(); $('search').focus(); return; }
      if (!isTyping() && selectedKey && (e.key === 'j' || e.key === 'ArrowDown')) {
        e.preventDefault();
        var idx = pageRows.findIndex(function (r) { return r.key === selectedKey; });
        if (idx < 0) idx = filtered.findIndex(function (r) { return r.key === selectedKey; });
        var list = idx >= 0 && pageRows.length ? pageRows : filtered;
        var i2 = list.findIndex(function (r) { return r.key === selectedKey; });
        if (i2 >= 0 && i2 < list.length - 1) openDetail(list[i2 + 1].key);
      }
      if (!isTyping() && selectedKey && (e.key === 'k' || e.key === 'ArrowUp')) {
        e.preventDefault();
        var idx3 = pageRows.findIndex(function (r) { return r.key === selectedKey; });
        var list2 = idx3 >= 0 && pageRows.length ? pageRows : filtered;
        var i3 = list2.findIndex(function (r) { return r.key === selectedKey; });
        if (i3 > 0) openDetail(list2[i3 - 1].key);
      }
      if (!isTyping() && e.key === 'l' && selectedKey) {
        var r = findRow(selectedKey);
        if (r) openLineageModal(r);
      }
      if (!isTyping() && e.key === 'c' && selectedKey) {
        var row = findRow(selectedKey);
        if (row && row.tag) copyText(null, row.tag);
      }
    });
  }

  migrateTrivialCases();
  cleanupEmptySheets();
  if (workbook.sheetNames.length) {
    buildSkuMap();
    workbook.sheetNames.forEach(function (s) {
      if (s !== ALL_SHEET) (workbook.sheets[s] || []).forEach(enrichRow);
    });
    rebuildAllSourcesSheet();
    (workbook.sheets[ALL_SHEET] || []).forEach(enrichRow);
    ensureActiveSheet();
    reconcileImportSources();
    saveCases();
    updateLoadLabel();
    renderTabs();
    renderSheetProgress();
  }
  renderSourceList();
  bindEvents();
  updateLeaderButton();
  applyQueue();
})();
