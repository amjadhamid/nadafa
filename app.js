/* Rif Damascus Employee Dashboard - Main Application Controller */
(function () {
  'use strict';

  const C = window.DashCharts;
  const IO = window.XlsxIO;
  const STORAGE_PATCH_KEY = 'rif_dash_patch_v1';
  const STORAGE_THEME_KEY = 'rif_dash_theme_v1';
  const IDB_NAME = 'rif_dash_imported_db';
  const IDB_STORE = 'datasets';

  const PRESETS = {
    core: [0, 1, 2, 4, 8, 9, 10, 16, 18, 48, 49, 51],
    job: [0, 8, 9, 12, 13, 14, 15, 16, 17, 18, 19, 20],
    health: [0, 3, 4, 8, 9, 43, 44, 45, 46, 47, 48, 51],
    committee: [0, 8, 9, 18, 48, 49, 50, 51, 54],
    skills: [0, 8, 9, 14, 18, 40, 41, 42, 48],
    exam: [0, 9, 18, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 38, 39],
    all: null
  };

  const MODAL_GROUPS = {
    personal: [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11],
    job: [12, 13, 14, 15, 16, 17, 18, 19, 20, 21],
    skills: [40, 41, 42, 43, 44, 45, 46, 47],
    committee: [48, 49, 50, 51],
    exam: [22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 38, 39],
    system: [52, 53, 54, 55, 56, 57, 58, 59, 60]
  };

  const VIEW_META = {
    overview: ['لوحة التحكم التنفيذية', 'عرض وتحليل وإدارة بيانات موظفي الوحدات الإدارية'],
    table: ['جدول السجلات التفاعلي', 'تصفح وبحث وتعديل جماعي وتخصيص الأعمدة والتنزيل'],
    regions: ['المناطق والوحدات الإدارية', 'مقارنة التوزيع والجاهزية ونسب الإنجاز حسب كل وحدة'],
    health: ['الجاهزية والصحة والسلامة', 'تحليل القدرة الجسدية والأمراض المزمنة والإعاقات وأسباب الرفض'],
    skills: ['المهارات والكوادر الوظيفية', 'مستويات الحاسوب واللغة والبرامج وسنوات التعيين والاختصاصات'],
    playground: ['ملعب البيانات الديناميكي', 'صمّم أي مخطط بياني أو مصفوفة تقاطع وحمّل النتيجة فوراً'],
    quality: ['التكرارات وجودة البيانات', 'مراجعة السجلات المكررة والمسترجعة وكشف الشذوذات تلقائياً'],
    exports: ['مركز التنزيل والاستيراد', 'تصدير Excel/CSV/JSON أو رفع ملف محدّث بالكامل']
  };

  const state = {
    headers: [],
    rows: [], // { uid, rowNum, dupFlag, recFlag, values }
    notesHeaders: [],
    notesRows: [],
    meta: {},
    isImported: false,
    dirty: false,
    view: 'overview',
    filters: {
      search: '', region: '', unit: '', readiness: '', decision: '', flag: '',
      contract: '', gender: '', marital: '', computer: '', language: '', physical: ''
    },
    filtered: [],
    selectedUids: new Set(),
    visibleCols: [...PRESETS.core],
    sortCol: null,
    sortDir: 1,
    page: 1,
    pageSize: 50,
    jobNormMode: true,
    qTab: 'dups',
    activeAnomaly: null,
    modalUid: null,
    modalIsNew: false,
    modalTab: 'personal',
    modalDraft: null,
    dynamicDupUids: new Set(),
    lastPlayResult: null,
    lastPatch: { edits: {}, deleted: [], added: [] }
  };

  const $ = (id) => document.getElementById(id);
  const esc = C.esc;
  const fmt = C.fmt;

  function toast(msg, type) {
    const wrap = $('toastWrap');
    const el = document.createElement('div');
    el.className = 'toast' + (type ? ' ' + type : '');
    el.textContent = msg;
    wrap.appendChild(el);
    setTimeout(() => {
      el.style.opacity = '0';
      el.style.transition = 'opacity 0.25s';
      setTimeout(() => el.remove(), 260);
    }, 3200);
  }

  function normAr(str) {
    return String(str == null ? '' : str)
      .trim()
      .replace(/\s+/g, ' ')
      .replace(/[أإآ]/g, 'ا')
      .replace(/ة/g, 'ه')
      .replace(/ى/g, 'ي')
      .replace(/[\u064B-\u0652]/g, '');
  }

  function normalizeJob(raw) {
    const s = normAr(raw);
    if (!s) return 'غير محدد';
    if (/نظاف|تنظيف|زظاف|نظف/.test(s)) return 'عامل/ة نظافة';
    if (/سا[ئي]ق|ساثق/.test(s)) return 'سائق';
    if (/شرط/.test(s)) return 'شرطي بلدية';
    if (/محاسب/.test(s)) return 'محاسب';
    if (/جاب|جبايه/.test(s)) return 'جابي';
    if (/كاتب|ديوان|ال[هة] كاتب/.test(s)) return 'كاتب/ة ديوان';
    if (/مستخدم/.test(s)) return 'مستخدم/ة';
    if (/حارس/.test(s)) return 'حارس';
    if (/رئيس مجلس/.test(s)) return 'رئيس مجلس بلدية/مدينة';
    if (/رئيس وحد/.test(s)) return 'رئيس وحدة إدارية';
    if (/مساعد.*مهندس|مهندس/.test(s)) return 'مهندس / مساعد مهندس';
    if (/مراقب/.test(s)) return 'مراقب دوام/عمال/فني';
    if (/مساعد فني/.test(s)) return 'مساعد فني';
    if (/اطفا/.test(s)) return 'إطفائي';
    if (/امين صندوق/.test(s)) return 'أمين صندوق';
    if (/امين مستودع/.test(s)) return 'أمين مستودع';
    if (/عامل صيان|صيان|كهربا/.test(s)) return 'عامل صيانة / كهرباء';
    if (/معاون رئيس شعب/.test(s)) return 'معاون رئيس شعبة';
    if (s === 'عامل' || s === 'عمال') return 'عامل';
    if (/اداري|نافذه/.test(s)) return 'إداري';
    return raw.trim();
  }

  function shortHeader(h, idx) {
    const s = String(h || `عمود ${idx + 1}`).trim();
    if (s.length <= 26) return s;
    const map = {
      13: 'المؤهل العلمي',
      18: 'المسمى الوظيفي',
      20: 'العمل المكلف به (تفصيل)',
      21: 'المهام الإدارية',
      22: 'س1: رخص البناء',
      23: 'س2: أنواع الرخص',
      24: 'س3: مخالفات البناء',
      25: 'س: مستندات أمر الصرف',
      26: 'س: المعقودة والمصروفة',
      27: 'س: المحاسبة الحكومية',
      28: 'س: استلام مواد',
      29: 'س: شروط الصرف',
      30: 'س: سجل المستودع',
      31: 'س: عملة مزورة',
      32: 'س: سلفة مؤقتة',
      33: 'س: فكة/هدية',
      34: 'س: جرد المحروقات',
      35: 'س: بطاقات الوقود',
      36: 'س: وقود إضافي',
      37: 'س: هروب المكلفين',
      38: 'س: حماية النقدية',
      39: 'س: مواطن غاضب'
    };
    return map[idx] || s.slice(0, 24) + '…';
  }

  function val(row, idx) {
    return (row.values[idx] == null ? '' : String(row.values[idx])).trim();
  }

  function readinessNorm(row) {
    const v = val(row, 48);
    if (v === 'جاهز تماما') return 'جاهز تماما';
    if (v === 'جاهز جزئيا') return 'جاهز جزئيا';
    if (v === 'غير جاهز') return 'غير جاهز';
    return 'غير محدد';
  }

  function decisionNorm(row) {
    const v = val(row, 49);
    if (!v) return 'بلا قرار';
    if (v === 'مرفوض' || v.toLowerCase() === 'unaccepted') return 'مرفوض';
    return v;
  }

  // IndexedDB helpers for imported datasets
  function openIdb() {
    return new Promise((resolve, reject) => {
      const req = indexedDB.open(IDB_NAME, 1);
      req.onupgradeneeded = () => req.result.createObjectStore(IDB_STORE);
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }

  async function saveImportedToIdb(payload) {
    try {
      const db = await openIdb();
      await new Promise((resolve, reject) => {
        const tx = db.transaction(IDB_STORE, 'readwrite');
        tx.objectStore(IDB_STORE).put(payload, 'current');
        tx.oncomplete = resolve;
        tx.onerror = () => reject(tx.error);
      });
    } catch (_) {}
  }

  async function loadImportedFromIdb() {
    try {
      const db = await openIdb();
      return await new Promise((resolve) => {
        const tx = db.transaction(IDB_STORE, 'readonly');
        const req = tx.objectStore(IDB_STORE).get('current');
        req.onsuccess = () => resolve(req.result || null);
        req.onerror = () => resolve(null);
      });
    } catch (_) {
      return null;
    }
  }

  async function clearImportedIdb() {
    try {
      const db = await openIdb();
      await new Promise((resolve) => {
        const tx = db.transaction(IDB_STORE, 'readwrite');
        tx.objectStore(IDB_STORE).delete('current');
        tx.oncomplete = resolve;
        tx.onerror = resolve;
      });
    } catch (_) {}
  }

  function savePatch() {
    if (state.isImported) {
      saveImportedToIdb({
        meta: state.meta,
        headers: state.headers,
        rows: state.rows.map(r => [r.rowNum, r.dupFlag ? 1 : 0, r.recFlag ? 1 : 0, r.values]),
        notesHeaders: state.notesHeaders,
        notesRows: state.notesRows
      });
      state.dirty = true;
      updateDirtyUi();
      return;
    }
    try {
      localStorage.setItem(STORAGE_PATCH_KEY, JSON.stringify(state.lastPatch));
      state.dirty = Object.keys(state.lastPatch.edits).length > 0 ||
        state.lastPatch.deleted.length > 0 ||
        state.lastPatch.added.length > 0;
      updateDirtyUi();
    } catch (_) {
      toast('تعذر الحفظ المحلي بسبب امتلاء مساحة المتصفح', 'warn');
    }
  }

  function updateDirtyUi() {
    const pill = $('dirtyPill');
    if (pill) pill.classList.toggle('show', state.dirty);
  }

  function buildRowsFromPayload(payload) {
    state.headers = payload.headers.slice();
    state.notesHeaders = (payload.notesHeaders || []).slice();
    state.notesRows = (payload.notesRows || []).map(r => r.slice());
    state.meta = Object.assign({}, payload.meta || {});
    const colLen = state.headers.length;
    state.rows = payload.rows.map((raw, i) => {
      const vals = (raw[3] || []).slice(0, colLen);
      while (vals.length < colLen) vals.push('');
      return {
        uid: 'r_' + raw[0] + '_' + i,
        rowNum: raw[0],
        dupFlag: Boolean(raw[1]),
        recFlag: Boolean(raw[2]),
        values: vals
      };
    });
  }

  async function initData() {
    const imported = await loadImportedFromIdb();
    if (imported && imported.rows && imported.headers) {
      buildRowsFromPayload(imported);
      state.isImported = true;
      state.dirty = true;
      toast('تم تحميل البيانات المستوردة المحفوظة مسبقاً');
    } else if (window.INITIAL_DASHBOARD_DATA) {
      buildRowsFromPayload(window.INITIAL_DASHBOARD_DATA);
      state.isImported = false;
      try {
        const rawPatch = localStorage.getItem(STORAGE_PATCH_KEY);
        if (rawPatch) {
          const p = JSON.parse(rawPatch);
          const delSet = new Set(p.deleted || []);
          state.rows = state.rows.filter(r => !delSet.has(r.rowNum));
          if (p.edits) {
            state.rows.forEach(r => {
              if (p.edits[r.rowNum]) r.values = p.edits[r.rowNum].slice();
            });
          }
          if (p.added && p.added.length) {
            p.added.forEach((addRow, idx) => {
              state.rows.unshift({
                uid: 'new_' + (addRow.id || idx),
                rowNum: addRow.rowNum || (9000 + idx),
                dupFlag: false,
                recFlag: false,
                values: addRow.values.slice()
              });
            });
          }
          state.lastPatch = { edits: p.edits || {}, deleted: p.deleted || [], added: p.added || [] };
          state.dirty = Object.keys(state.lastPatch.edits).length > 0 ||
            state.lastPatch.deleted.length > 0 ||
            state.lastPatch.added.length > 0;
        }
      } catch (_) {}
    }
    updateDirtyUi();
    recomputeDynamicDups();
    populateFilterOptions();
    populatePlaygroundCols();
    applyFilters();
  }

  function recomputeDynamicDups() {
    const byName = new Map();
    const byNid = new Map();
    state.rows.forEach(r => {
      const nm = normAr(val(r, 0));
      if (nm && nm.length > 4) {
        if (!byName.has(nm)) byName.set(nm, []);
        byName.get(nm).push(r.uid);
      }
      const nid = val(r, 2).replace(/\D/g, '');
      if (nid.length === 11 && !/^0+$/.test(nid)) {
        if (!byNid.has(nid)) byNid.set(nid, []);
        byNid.get(nid).push(r.uid);
      }
    });
    const dups = new Set();
    byName.forEach(list => { if (list.length > 1) list.forEach(u => dups.add(u)); });
    byNid.forEach(list => { if (list.length > 1) list.forEach(u => dups.add(u)); });
    state.rows.forEach(r => { if (r.dupFlag) dups.add(r.uid); });
    state.dynamicDupUids = dups;
    $('navTotalBadge').textContent = fmt(state.rows.length);
    $('navDupBadge').textContent = fmt(dups.size);
  }

  function uniqueSorted(colIdx, subset) {
    const set = new Set();
    (subset || state.rows).forEach(r => {
      const v = val(r, colIdx);
      if (v) set.add(v);
    });
    return Array.from(set).sort((a, b) => a.localeCompare(b, 'ar'));
  }

  function fillSelect(id, options, placeholder) {
    const sel = $(id);
    if (!sel) return;
    const prev = sel.value;
    sel.innerHTML = `<option value="">${esc(placeholder)}</option>` +
      options.map(o => `<option value="${esc(o)}">${esc(o)}</option>`).join('');
    if (options.includes(prev)) sel.value = prev;
  }

  function populateFilterOptions() {
    fillSelect('fRegion', uniqueSorted(8), 'كل المناطق');
    updateUnitOptions();
    fillSelect('fContract', uniqueSorted(16), 'كل أنواع التعاقد');
    fillSelect('fMarital', uniqueSorted(5), 'الحالة الاجتماعية');
    fillSelect('fComputer', uniqueSorted(41), 'مستوى الحاسوب');
    fillSelect('fLanguage', uniqueSorted(40), 'مستوى اللغة');
  }

  function updateUnitOptions() {
    const reg = state.filters.region;
    const pool = reg ? state.rows.filter(r => val(r, 8) === reg) : state.rows;
    fillSelect('fUnit', uniqueSorted(9, pool), 'كل الوحدات');
  }

  function populatePlaygroundCols() {
    const xSel = $('pgColX');
    const gSel = $('pgColG');
    const opts = state.headers.map((h, i) => `<option value="${i}">${i + 1}. ${esc(shortHeader(h, i))}</option>`).join('');
    const smartOpts = `<option value="__jobnorm__">★ المسمى الوظيفي (مجمّع ذكي)</option><option value="__agegrp__">★ الفئة العمرية</option><option value="__hireyr__">★ سنة التعيين</option>` + opts;
    xSel.innerHTML = smartOpts;
    gSel.innerHTML = '<option value="">— بدون تقسيم ثانوي —</option>' + smartOpts;
    xSel.value = '8';
    gSel.value = '48';
  }

  function hasExamAnswer(row) {
    for (let i = 22; i <= 39; i++) {
      if (val(row, i)) return true;
    }
    return false;
  }

  function applyFilters() {
    const f = state.filters;
    const q = normAr(f.search);

    state.filtered = state.rows.filter(r => {
      if (f.region && val(r, 8) !== f.region) return false;
      if (f.unit && val(r, 9) !== f.unit) return false;
      if (f.readiness) {
        if (f.readiness === '__EMPTY__' ? val(r, 48) !== '' : val(r, 48) !== f.readiness) return false;
      }
      if (f.decision) {
        const d = decisionNorm(r);
        if (f.decision === '__EMPTY__' ? d !== 'بلا قرار' : d !== f.decision) return false;
      }
      if (f.contract && val(r, 16) !== f.contract) return false;
      if (f.gender && val(r, 4) !== f.gender) return false;
      if (f.marital && val(r, 5) !== f.marital) return false;
      if (f.computer && val(r, 41) !== f.computer) return false;
      if (f.language && val(r, 40) !== f.language) return false;
      if (f.physical && val(r, 43) !== f.physical) return false;

      if (f.flag === 'dup' && !state.dynamicDupUids.has(r.uid)) return false;
      if (f.flag === 'nodup' && state.dynamicDupUids.has(r.uid)) return false;
      if (f.flag === 'recovered' && !r.recFlag) return false;
      if (f.flag === 'chronic' && !(val(r, 44) === 'نعم' || val(r, 45) !== '')) return false;
      if (f.flag === 'disability' && !(val(r, 46) === 'نعم' || val(r, 47) !== '')) return false;
      if (f.flag === 'rejected_reason' && !val(r, 50)) return false;
      if (f.flag === 'has_exam' && !hasExamAnswer(r)) return false;

      if (q) {
        const hay = normAr([
          val(r, 0), val(r, 1), val(r, 2), val(r, 8), val(r, 9), val(r, 11),
          val(r, 12), val(r, 14), val(r, 16), val(r, 18), val(r, 20),
          val(r, 42), val(r, 45), val(r, 47), val(r, 50), val(r, 51)
        ].join(' '));
        if (!hay.includes(q)) return false;
      }
      return true;
    });

    if (state.sortCol !== null) {
      const col = state.sortCol;
      const dir = state.sortDir;
      state.filtered.sort((a, b) => {
        const va = val(a, col);
        const vb = val(b, col);
        const na = Number(va), nb = Number(vb);
        if (va !== '' && vb !== '' && !isNaN(na) && !isNaN(nb)) return (na - nb) * dir;
        return va.localeCompare(vb, 'ar') * dir;
      });
    }

    state.page = 1;
    renderChips();
    const expCnt = $('expFilteredCount');
    if (expCnt) expCnt.textContent = fmt(state.filtered.length);
    renderActiveView();
  }

  function renderChips() {
    const labels = {
      search: 'بحث', region: 'المنطقة', unit: 'الوحدة', readiness: 'الجاهزية',
      decision: 'قرار اللجنة', flag: 'وسم', contract: 'التعاقد', gender: 'الجنس',
      marital: 'الحالة الاجتماعية', computer: 'الحاسوب', language: 'اللغة', physical: 'القدرة الجسدية'
    };
    const chips = [];
    Object.keys(state.filters).forEach(k => {
      const v = state.filters[k];
      if (!v) return;
      const txt = v === '__EMPTY__' ? 'غير محدد' : v;
      chips.push(`<span class="chip">${esc(labels[k])}: ${esc(txt)} <button data-chip="${k}" title="إزالة">×</button></span>`);
    });
    if (chips.length) {
      chips.push(`<span style="font-size:12px;color:var(--text-soft);margin-right:4px">المطابق: <strong>${fmt(state.filtered.length)}</strong> من ${fmt(state.rows.length)}</span>`);
    }
    $('activeChips').innerHTML = chips.join('');
    $('activeChips').querySelectorAll('[data-chip]').forEach(btn => {
      btn.addEventListener('click', () => {
        const k = btn.getAttribute('data-chip');
        state.filters[k] = '';
        syncFilterInputs();
        if (k === 'region') updateUnitOptions();
        applyFilters();
      });
    });
  }

  function syncFilterInputs() {
    const map = {
      search: 'fSearch', region: 'fRegion', unit: 'fUnit', readiness: 'fReadiness',
      decision: 'fDecision', flag: 'fFlag', contract: 'fContract', gender: 'fGender',
      marital: 'fMarital', computer: 'fComputer', language: 'fLanguage', physical: 'fPhysical'
    };
    Object.keys(map).forEach(k => {
      const el = $(map[k]);
      if (el) el.value = state.filters[k];
    });
  }

  function countBy(rows, fn) {
    const map = new Map();
    rows.forEach(r => {
      const k = fn(r);
      map.set(k, (map.get(k) || 0) + 1);
    });
    return map;
  }

  function mapToSorted(map, limit, skipEmpty) {
    let arr = Array.from(map.entries()).map(([label, value]) => ({ label, value }));
    if (skipEmpty) arr = arr.filter(it => it.label && it.label !== 'غير محدد');
    arr.sort((a, b) => b.value - a.value);
    if (limit && arr.length > limit) arr = arr.slice(0, limit);
    return arr;
  }

  function calcAge(dobStr) {
    const m = String(dobStr || '').match(/^(\d{4})-/);
    if (!m) return null;
    const y = Number(m[1]);
    if (y < 1935 || y > 2026) return null;
    return 2026 - y;
  }

  function ageBucket(row) {
    const age = calcAge(val(row, 3));
    if (age === null) return 'غير محدد';
    if (age < 25) return 'أقل من 25';
    if (age <= 34) return '25 - 34';
    if (age <= 44) return '35 - 44';
    if (age <= 54) return '45 - 54';
    if (age <= 64) return '55 - 64';
    return '65+';
  }

  function hireYear(row) {
    const m = val(row, 17).match(/^(\d{4})-/);
    if (!m) return 'غير محدد';
    const y = Number(m[1]);
    if (y < 1970 || y > 2026) return 'غير محدد';
    return String(y);
  }

  function renderActiveView() {
    switch (state.view) {
      case 'overview': renderOverview(); break;
      case 'table': renderTable(); break;
      case 'regions': renderRegions(); break;
      case 'health': renderHealth(); break;
      case 'skills': renderSkills(); break;
      case 'playground': renderPlayground(); break;
      case 'quality': renderQuality(); break;
      case 'exports':
        $('expFilteredCount').textContent = fmt(state.filtered.length);
        break;
    }
  }

  // 1. OVERVIEW
  function renderOverview() {
    const rows = state.filtered;
    const total = rows.length;
    const ready = rows.filter(r => readinessNorm(r) === 'جاهز تماما').length;
    const partial = rows.filter(r => readinessNorm(r) === 'جاهز جزئيا').length;
    const notReady = rows.filter(r => readinessNorm(r) === 'غير جاهز').length;
    const accepted = rows.filter(r => decisionNorm(r) === 'مقبول').length;
    const rejected = rows.filter(r => decisionNorm(r) === 'مرفوض').length;
    const dups = rows.filter(r => state.dynamicDupUids.has(r.uid)).length;
    const rec = rows.filter(r => r.recFlag).length;
    const units = new Set(rows.map(r => val(r, 9)).filter(Boolean)).size;
    const readyPct = total ? ((ready / total) * 100).toFixed(1) : '0.0';

    const kpis = [
      { label: 'إجمالي العاملين', val: fmt(total), sub: `من أصل ${fmt(state.rows.length)} سجل • ${fmt(units)} وحدة`, accent: '#0f766e', click: () => switchView('table') },
      { label: 'جاهز تماماً', val: fmt(ready), sub: `${readyPct}% من المعروض`, accent: '#16a34a', click: () => quickFilter('readiness', 'جاهز تماما') },
      { label: 'جاهز جزئياً', val: fmt(partial), sub: `${total ? ((partial / total) * 100).toFixed(1) : '0'}% من المعروض`, accent: '#d97706', click: () => quickFilter('readiness', 'جاهز جزئيا') },
      { label: 'غير جاهز', val: fmt(notReady), sub: `${total ? ((notReady / total) * 100).toFixed(1) : '0'}% من المعروض`, accent: '#dc2626', click: () => quickFilter('readiness', 'غير جاهز') },
      { label: 'مقبول / مرفوض', val: `${fmt(accepted)} / ${fmt(rejected)}`, sub: `${fmt(total - accepted - rejected)} بلا قرار بعد`, accent: '#2563eb', click: () => quickFilter('decision', 'مقبول') },
      { label: 'المكررة / المسترجعة', val: `${fmt(dups)} / ${fmt(rec)}`, sub: 'انقر لمراجعة الجودة', accent: '#7c3aed', click: () => switchView('quality') }
    ];

    $('kpiGrid').innerHTML = kpis.map((k, i) => `
      <div class="kpi-card clickable" style="--kpi-accent:${k.accent}" data-kpi="${i}">
        <div class="kpi-label">${esc(k.label)}</div>
        <div class="kpi-val">${esc(k.val)}</div>
        <div class="kpi-sub">${esc(k.sub)}</div>
      </div>`).join('');
    $('kpiGrid').querySelectorAll('[data-kpi]').forEach(el => {
      el.addEventListener('click', () => kpis[Number(el.getAttribute('data-kpi'))].click());
    });

    // Regions stacked horizontal bars
    const regMap = new Map();
    rows.forEach(r => {
      const reg = val(r, 8) || 'غير محدد';
      if (!regMap.has(reg)) regMap.set(reg, { label: reg, value: 0, r1: 0, r2: 0, r3: 0, r0: 0 });
      const o = regMap.get(reg);
      o.value++;
      const rn = readinessNorm(r);
      if (rn === 'جاهز تماما') o.r1++;
      else if (rn === 'جاهز جزئيا') o.r2++;
      else if (rn === 'غير جاهز') o.r3++;
      else o.r0++;
    });
    const regItems = Array.from(regMap.values())
      .sort((a, b) => b.value - a.value)
      .map(o => ({
        label: o.label,
        value: o.value,
        segments: [
          { label: 'جاهز تماماً', value: o.r1, color: '#16a34a' },
          { label: 'جاهز جزئياً', value: o.r2, color: '#d97706' },
          { label: 'غير جاهز', value: o.r3, color: '#dc2626' },
          { label: 'غير محدد', value: o.r0, color: '#94a3b8' }
        ]
      }));
    C.renderHorizontalBars($('chartRegionsOverview'), regItems, {
      showPct: true,
      onClick: (it) => quickFilter('region', it.label)
    });

    // Readiness Donut
    C.renderDonut($('chartReadinessDonut'), [
      { label: 'جاهز تماما', value: ready, color: '#16a34a' },
      { label: 'جاهز جزئيا', value: partial, color: '#d97706' },
      { label: 'غير جاهز', value: notReady, color: '#dc2626' },
      { label: 'غير محدد', value: total - ready - partial - notReady, color: '#94a3b8' }
    ].filter(x => x.value > 0), {
      centerLabel: 'موظف',
      onClick: (it) => quickFilter('readiness', it.label === 'غير محدد' ? '__EMPTY__' : it.label)
    });

    // Contracts
    const cItems = mapToSorted(countBy(rows, r => val(r, 16) || 'غير محدد'), 8);
    C.renderHorizontalBars($('chartContracts'), cItems, {
      showPct: true,
      onClick: (it) => quickFilter('contract', it.label === 'غير محدد' ? '' : it.label)
    });

    // Jobs
    const jItems = mapToSorted(countBy(rows, r => state.jobNormMode ? normalizeJob(val(r, 18)) : (val(r, 18) || 'غير محدد')), 10);
    C.renderHorizontalBars($('chartJobs'), jItems, { showPct: true });

    // Decisions Donut
    const dMap = countBy(rows, decisionNorm);
    const dItems = [
      { label: 'مقبول', value: dMap.get('مقبول') || 0, color: '#16a34a' },
      { label: 'مرفوض', value: dMap.get('مرفوض') || 0, color: '#dc2626' },
      { label: 'بلا قرار', value: dMap.get('بلا قرار') || 0, color: '#94a3b8' }
    ].filter(x => x.value > 0);
    C.renderDonut($('chartDecisions'), dItems, {
      centerLabel: 'قرار',
      onClick: (it) => quickFilter('decision', it.label === 'بلا قرار' ? '__EMPTY__' : it.label)
    });

    // Gender Donut
    const gMap = countBy(rows, r => val(r, 4) || 'غير محدد');
    C.renderDonut($('chartGender'), [
      { label: 'ذكر', value: gMap.get('ذكر') || 0, color: '#2563eb' },
      { label: 'أنثى', value: gMap.get('أنثى') || 0, color: '#e11d48' }
    ].filter(x => x.value > 0), {
      centerLabel: 'الجنس',
      onClick: (it) => quickFilter('gender', it.label)
    });

    // Ages
    const order = ['أقل من 25', '25 - 34', '35 - 44', '45 - 54', '55 - 64', '65+', 'غير محدد'];
    const aMap = countBy(rows, ageBucket);
    const aItems = order.map(k => ({ label: k, value: aMap.get(k) || 0, color: '#0f766e' })).filter(x => x.value > 0);
    C.renderVerticalBars($('chartAges'), aItems, { color: '#0f766e' });

    // Timeline
    const tMap = countBy(rows, r => {
      const s = val(r, 54);
      return s ? s.slice(0, 10) : '';
    });
    const tItems = Array.from(tMap.entries())
      .filter(([k]) => /^\d{4}-\d{2}-\d{2}$/.test(k))
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(([k, v]) => ({ label: k, shortLabel: k.slice(5), value: v, color: '#2563eb' }));
    C.renderVerticalBars($('chartTimeline'), tItems, { color: '#2563eb' });
  }

  function quickFilter(key, value) {
    state.filters[key] = state.filters[key] === value ? '' : value;
    if (key === 'region') updateUnitOptions();
    syncFilterInputs();
    applyFilters();
  }

  // 2. DATA TABLE
  function renderTable() {
    const cols = state.visibleCols;
    $('tableCountText').textContent = `${fmt(state.filtered.length)} سجل مطابق`;

    // Head
    const ths = ['<th style="width:36px;cursor:default"><input type="checkbox" id="chkAllPage" /></th>', '<th style="width:48px;cursor:default">#</th>'];
    cols.forEach(ci => {
      const arrow = state.sortCol === ci ? (state.sortDir === 1 ? '▲' : '▼') : '';
      const cls = (ci === 8 || ci === 9 || ci === 10) ? 'col-recovered' : '';
      ths.push(`<th class="${cls}" data-sort="${ci}" title="${esc(state.headers[ci])}">${esc(shortHeader(state.headers[ci], ci))} <span class="sort-arrow">${arrow}</span></th>`);
    });
    ths.push('<th style="cursor:default">إجراءات</th>');
    $('mainTableHead').innerHTML = `<tr>${ths.join('')}</tr>`;

    $('mainTableHead').querySelectorAll('[data-sort]').forEach(th => {
      th.addEventListener('click', () => {
        const ci = Number(th.getAttribute('data-sort'));
        if (state.sortCol === ci) state.sortDir *= -1;
        else { state.sortCol = ci; state.sortDir = 1; }
        applyFilters();
      });
    });

    // Pagination slice
    const totalPages = Math.max(1, Math.ceil(state.filtered.length / state.pageSize));
    if (state.page > totalPages) state.page = totalPages;
    const start = (state.page - 1) * state.pageSize;
    const pageRows = state.filtered.slice(start, start + state.pageSize);

    const tbodyHtml = pageRows.map((r, idx) => {
      const isDup = state.dynamicDupUids.has(r.uid);
      const isSel = state.selectedUids.has(r.uid);
      const trCls = [isDup ? 'row-dup' : '', r.recFlag ? 'row-rec' : '', isSel ? 'row-selected' : ''].filter(Boolean).join(' ');
      const tds = [
        `<td><input type="checkbox" class="row-chk" data-uid="${esc(r.uid)}" ${isSel ? 'checked' : ''} /></td>`,
        `<td style="color:var(--text-soft);font-variant-numeric:tabular-nums">${r.rowNum}</td>`
      ];
      cols.forEach(ci => {
        const v = val(r, ci);
        let cellHtml = esc(v);
        let cls = '';
        if (ci === 0) {
          cls = 'cell-name';
          cellHtml = `${esc(v || 'بدون اسم')}${isDup ? ' <span class="badge badge-red">مكرر</span>' : ''}`;
        } else if (ci === 8 || ci === 9 || ci === 10) {
          cls = 'col-recovered-cell';
          if (ci === 10 && r.recFlag) cellHtml = `<span class="badge badge-teal">${esc(v)}</span>`;
        } else if (ci === 48) {
          const bCls = v === 'جاهز تماما' ? 'badge-green' : v === 'جاهز جزئيا' ? 'badge-amber' : v === 'غير جاهز' ? 'badge-red' : 'badge-gray';
          cellHtml = `<span class="badge ${bCls}">${esc(v || 'غير محدد')}</span>`;
        } else if (ci === 49) {
          const d = decisionNorm(r);
          const bCls = d === 'مقبول' ? 'badge-green' : d === 'مرفوض' ? 'badge-red' : 'badge-gray';
          cellHtml = `<span class="badge ${bCls}">${esc(d)}</span>`;
        } else if (ci >= 22 && ci <= 39 || ci === 50 || ci === 51) {
          cls = 'cell-wrap';
          cellHtml = esc(v.length > 90 ? v.slice(0, 90) + '…' : v);
        }
        tds.push(`<td class="${cls}" data-uid="${esc(r.uid)}" data-col="${ci}" title="${esc(v)}">${cellHtml}</td>`);
      });
      tds.push(`<td style="white-space:nowrap">
        <button class="btn btn-sm" data-view-uid="${esc(r.uid)}" title="عرض وتعديل">عرض</button>
      </td>`);
      return `<tr class="${trCls}">${tds.join('')}</tr>`;
    }).join('');

    $('mainTableBody').innerHTML = tbodyHtml || `<tr><td colspan="${cols.length + 3}" class="empty-state">لا توجد سجلات مطابقة</td></tr>`;

    $('pageInfo').textContent = `صفحة ${fmt(state.page)} من ${fmt(totalPages)} (عرض ${fmt(pageRows.length)} من ${fmt(state.filtered.length)})`;
    $('btnPageFirst').disabled = state.page <= 1;
    $('btnPagePrev').disabled = state.page <= 1;
    $('btnPageNext').disabled = state.page >= totalPages;
    $('btnPageLast').disabled = state.page >= totalPages;

    const chkAll = $('chkAllPage');
    if (chkAll) {
      chkAll.checked = pageRows.length > 0 && pageRows.every(r => state.selectedUids.has(r.uid));
      chkAll.addEventListener('change', () => {
        pageRows.forEach(r => chkAll.checked ? state.selectedUids.add(r.uid) : state.selectedUids.delete(r.uid));
        updateBulkBar();
        renderTable();
      });
    }

    $('mainTableBody').querySelectorAll('.row-chk').forEach(chk => {
      chk.addEventListener('change', () => {
        const uid = chk.getAttribute('data-uid');
        chk.checked ? state.selectedUids.add(uid) : state.selectedUids.delete(uid);
        updateBulkBar();
        chk.closest('tr').classList.toggle('row-selected', chk.checked);
      });
    });

    $('mainTableBody').querySelectorAll('.cell-name, [data-view-uid]').forEach(el => {
      el.addEventListener('click', () => {
        const uid = el.getAttribute('data-uid') || el.getAttribute('data-view-uid');
        openEmployeeModal(uid);
      });
    });

    updateBulkBar();
  }

  function updateBulkBar() {
    const cnt = state.selectedUids.size;
    $('bulkCount').textContent = fmt(cnt);
    $('bulkBar').classList.toggle('show', cnt > 0);
  }

  // 3. REGIONS & UNITS
  function getRegionUnitSummary(rows) {
    const map = new Map();
    rows.forEach(r => {
      const reg = val(r, 8) || 'غير محدد';
      const unit = val(r, 9) || 'غير محدد';
      const key = reg + '|||' + unit;
      if (!map.has(key)) map.set(key, { reg, unit, total: 0, male: 0, female: 0, ready: 0, partial: 0, notReady: 0, acc: 0, rej: 0 });
      const o = map.get(key);
      o.total++;
      if (val(r, 4) === 'ذكر') o.male++;
      else if (val(r, 4) === 'أنثى') o.female++;
      const rn = readinessNorm(r);
      if (rn === 'جاهز تماما') o.ready++;
      else if (rn === 'جاهز جزئيا') o.partial++;
      else if (rn === 'غير جاهز') o.notReady++;
      const d = decisionNorm(r);
      if (d === 'مقبول') o.acc++;
      else if (d === 'مرفوض') o.rej++;
    });
    return Array.from(map.values()).sort((a, b) => b.total - a.total);
  }

  function renderRegions() {
    const rows = state.filtered;
    const uSearch = normAr($('unitSearchBox').value);
    const uLimit = Number($('unitLimitSelect').value) || 15;

    const uMap = countBy(rows, r => val(r, 9) || 'غير محدد');
    let uItems = Array.from(uMap.entries()).map(([label, value]) => ({ label, value, color: '#0f766e' }));
    if (uSearch) uItems = uItems.filter(it => normAr(it.label).includes(uSearch));
    uItems.sort((a, b) => b.value - a.value);
    uItems = uItems.slice(0, uLimit);
    C.renderHorizontalBars($('chartUnits'), uItems, {
      showPct: true,
      onClick: (it) => quickFilter('unit', it.label)
    });

    const sMap = countBy(rows, r => val(r, 10) || 'غير محدد');
    C.renderDonut($('chartSourceDonut'), mapToSorted(sMap), { centerLabel: 'سجل' });

    const summary = getRegionUnitSummary(rows);
    $('regionsSummaryBody').innerHTML = summary.map(s => {
      const pct = s.total ? ((s.ready / s.total) * 100).toFixed(1) + '%' : '0%';
      const badgeCls = s.total && s.ready / s.total >= 0.8 ? 'badge-green' : s.total && s.ready / s.total >= 0.5 ? 'badge-amber' : 'badge-red';
      return `<tr style="cursor:pointer" data-u="${esc(s.unit)}" data-r="${esc(s.reg)}">
        <td>${esc(s.reg)}</td>
        <td><strong>${esc(s.unit)}</strong></td>
        <td><strong>${fmt(s.total)}</strong></td>
        <td>${fmt(s.male)}</td>
        <td>${fmt(s.female)}</td>
        <td><span class="badge badge-green">${fmt(s.ready)}</span></td>
        <td><span class="badge badge-amber">${fmt(s.partial)}</span></td>
        <td><span class="badge badge-red">${fmt(s.notReady)}</span></td>
        <td>${fmt(s.acc)}</td>
        <td>${fmt(s.rej)}</td>
        <td><span class="badge ${badgeCls}">${pct}</span></td>
      </tr>`;
    }).join('') || '<tr><td colspan="11" class="empty-state">لا توجد بيانات</td></tr>';

    $('regionsSummaryBody').querySelectorAll('tr[data-u]').forEach(tr => {
      tr.addEventListener('click', () => {
        state.filters.region = tr.getAttribute('data-r') === 'غير محدد' ? '' : tr.getAttribute('data-r');
        updateUnitOptions();
        state.filters.unit = tr.getAttribute('data-u') === 'غير محدد' ? '' : tr.getAttribute('data-u');
        syncFilterInputs();
        applyFilters();
      });
    });
  }

  // 4. HEALTH & READINESS
  function renderHealth() {
    const rows = state.filtered;
    const chronic = rows.filter(r => val(r, 44) === 'نعم' || val(r, 45) !== '').length;
    const disability = rows.filter(r => val(r, 46) === 'نعم' || val(r, 47) !== '').length;
    const lowPhys = rows.filter(r => val(r, 43) === 'منخفضة').length;
    const rejReasons = rows.filter(r => val(r, 50) !== '').length;

    $('healthKpiGrid').innerHTML = [
      { l: 'حالات مرضية / مزمنة مسجلة', v: fmt(chronic), s: 'انقر للتصفية', a: '#dc2626', f: () => quickFilter('flag', 'chronic') },
      { l: 'إعاقات مسجلة', v: fmt(disability), s: 'انقر للتصفية', a: '#7c3aed', f: () => quickFilter('flag', 'disability') },
      { l: 'قدرة جسدية منخفضة', v: fmt(lowPhys), s: 'انقر للتصفية', a: '#d97706', f: () => quickFilter('physical', 'منخفضة') },
      { l: 'مذكور لهم سبب رفض/تدوير', v: fmt(rejReasons), s: 'انقر للتصفية', a: '#0f766e', f: () => quickFilter('flag', 'rejected_reason') }
    ].map((k, i) => `<div class="kpi-card clickable" style="--kpi-accent:${k.a}" data-hk="${i}">
      <div class="kpi-label">${esc(k.l)}</div><div class="kpi-val">${esc(k.v)}</div><div class="kpi-sub">${esc(k.s)}</div>
    </div>`).join('');
    $('healthKpiGrid').querySelectorAll('[data-hk]').forEach(el => {
      const idx = Number(el.getAttribute('data-hk'));
      const fns = [
        () => quickFilter('flag', 'chronic'),
        () => quickFilter('flag', 'disability'),
        () => quickFilter('physical', 'منخفضة'),
        () => quickFilter('flag', 'rejected_reason')
      ];
      el.addEventListener('click', fns[idx]);
    });

    const pMap = countBy(rows, r => {
      const p = val(r, 43);
      return ['عالية', 'متوسطة', 'منخفضة'].includes(p) ? p : 'غير محدد';
    });
    C.renderDonut($('chartPhysical'), [
      { label: 'عالية', value: pMap.get('عالية') || 0, color: '#16a34a' },
      { label: 'متوسطة', value: pMap.get('متوسطة') || 0, color: '#d97706' },
      { label: 'منخفضة', value: pMap.get('منخفضة') || 0, color: '#dc2626' },
      { label: 'غير محدد', value: pMap.get('غير محدد') || 0, color: '#94a3b8' }
    ].filter(x => x.value > 0), {
      centerLabel: 'القدرة',
      onClick: (it) => { if (it.label !== 'غير محدد') quickFilter('physical', it.label); }
    });

    // Region x Readiness Matrix
    const regions = Array.from(new Set(rows.map(r => val(r, 8) || 'غير محدد'))).sort();
    const cols = ['جاهز تماما', 'جاهز جزئيا', 'غير جاهز', 'غير محدد'];
    const matrix = {};
    rows.forEach(r => {
      const reg = val(r, 8) || 'غير محدد';
      const rn = readinessNorm(r);
      if (!matrix[reg]) matrix[reg] = {};
      matrix[reg][rn] = (matrix[reg][rn] || 0) + 1;
    });
    C.renderMatrix($('healthRegionMatrix'), regions, cols, matrix, (reg, rn) => {
      state.filters.region = reg === 'غير محدد' ? '' : reg;
      state.filters.readiness = rn === 'غير محدد' ? '__EMPTY__' : rn;
      updateUnitOptions();
      syncFilterInputs();
      applyFilters();
    });

    const diseaseKw = (txt) => {
      const s = normAr(txt);
      if (!s) return [];
      const hits = [];
      if (/ضغط/.test(s)) hits.push('ضغط الدم');
      if (/سكر/.test(s)) hits.push('سكري');
      if (/د[ي]?سك|فقرات|انقراص|عمود فقري|ظهر/.test(s)) hits.push('ديسك / مشاكل ظهر');
      if (/قلب|قثطر|شبك|احتشا|تروي/.test(s)) hits.push('أمراض قلب وشبكات');
      if (/ربو|صدر|تنفس/.test(s)) hits.push('ربو / أمراض صدرية');
      if (/كل[يو]|غسيل/.test(s)) hits.push('أمراض كلى');
      if (/جلط/.test(s)) hits.push('جلطة دماغية');
      if (/صرع|عصب|انفصام|نفس/.test(s)) hits.push('أمراض عصبية/نفسية');
      if (/سرطان/.test(s)) hits.push('سرطان');
      if (/سمع/.test(s)) hits.push('ضعف/نقص سمع');
      if (/بصر|عين|نظر/.test(s)) hits.push('مشاكل نظر');
      return hits.length ? hits : ['حالات أخرى'];
    };
    const dCounts = new Map();
    rows.forEach(r => {
      const txt = val(r, 45);
      if (!txt) return;
      diseaseKw(txt).forEach(h => dCounts.set(h, (dCounts.get(h) || 0) + 1));
    });
    C.renderHorizontalBars($('chartDiseases'), mapToSorted(dCounts, 12), { showPct: true });

    const disCounts = new Map();
    rows.forEach(r => {
      const txt = val(r, 47);
      if (!txt) return;
      const s = normAr(txt);
      let k = 'إعاقة أخرى';
      if (/حرك|قدم|ساق|شلل|طرف|بتر|مفصل|خلع/.test(s)) k = 'إعاقة حركية / طرفية';
      else if (/ذهن|عقل|تاخر/.test(s)) k = 'إعاقة ذهنية / عقلية';
      else if (/سمع|اصم|صم/.test(s)) k = 'إعاقة سمعية';
      else if (/نطق|ابكم|كلام|تلعثم/.test(s)) k = 'إعاقة نطق وكلام';
      else if (/بصر|عين|كفيف|نظر/.test(s)) k = 'إعاقة بصرية';
      disCounts.set(k, (disCounts.get(k) || 0) + 1);
    });
    C.renderHorizontalBars($('chartDisabilities'), mapToSorted(disCounts, 10), { showPct: true });

    C.renderHorizontalBars($('chartRejectReasons'), mapToSorted(countBy(rows, r => val(r, 50)), 10, true), { showPct: true });
  }

  // 5. SKILLS & STAFF
  function renderSkills() {
    const rows = state.filtered;
    const compMap = countBy(rows, r => val(r, 41) || 'غير محدد');
    C.renderHorizontalBars($('chartComputer'), mapToSorted(compMap, 10), {
      showPct: true,
      onClick: (it) => { if (it.label !== 'غير محدد') quickFilter('computer', it.label); }
    });

    const langMap = countBy(rows, r => val(r, 40) || 'غير محدد');
    C.renderHorizontalBars($('chartLanguage'), mapToSorted(langMap, 10), {
      showPct: true,
      onClick: (it) => { if (it.label !== 'غير محدد') quickFilter('language', it.label); }
    });

    const swMap = new Map();
    rows.forEach(r => {
      const s = val(r, 42).toLowerCase();
      if (!s || /لا يوجد|لايوجد|لا يجيد/.test(s)) return;
      if (/office|اوفيس|اوفس|أوفس|أوفيس|سطح المكتب/.test(s)) swMap.set('Microsoft Office / سطح المكتب', (swMap.get('Microsoft Office / سطح المكتب') || 0) + 1);
      if (/word|وورد|ورد/.test(s)) swMap.set('Word', (swMap.get('Word') || 0) + 1);
      if (/excel|اكسل|إكسل|كسل/.test(s)) swMap.set('Excel', (swMap.get('Excel') || 0) + 1);
      if (/autocad|اوتوكاد|اتوكاد|أوتوكاد|هندس/.test(s)) swMap.set('AutoCAD / برامج هندسية', (swMap.get('AutoCAD / برامج هندسية') || 0) + 1);
      if (/photoshop|فوتوشوب|تصميم/.test(s)) swMap.set('Photoshop / تصميم', (swMap.get('Photoshop / تصميم') || 0) + 1);
      if (/powerpoint|بوربوينت/.test(s)) swMap.set('PowerPoint', (swMap.get('PowerPoint') || 0) + 1);
      if (/الامين|الأمين|محاسب/.test(s)) swMap.set('برنامج الأمين / محاسبة', (swMap.get('برنامج الأمين / محاسبة') || 0) + 1);
      if (/icdl/.test(s)) swMap.set('ICDL', (swMap.get('ICDL') || 0) + 1);
      if (/access/.test(s)) swMap.set('Access', (swMap.get('Access') || 0) + 1);
    });
    C.renderHorizontalBars($('chartSoftware'), mapToSorted(swMap, 12), { showPct: true });

    const hyMap = countBy(rows, hireYear);
    const hyItems = Array.from(hyMap.entries())
      .filter(([k]) => /^\d{4}$/.test(k))
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(([label, value]) => ({ label, value, color: '#0f766e' }));
    C.renderVerticalBars($('chartHireYears'), hyItems, { color: '#0f766e' });

    C.renderHorizontalBars($('chartSpecialties'), mapToSorted(countBy(rows, r => val(r, 14)), 14, true), { showPct: true });
  }

  // 6. PLAYGROUND
  function extractPgKey(row, spec) {
    if (spec === '__jobnorm__') return normalizeJob(val(row, 18));
    if (spec === '__agegrp__') return ageBucket(row);
    if (spec === '__hireyr__') return hireYear(row);
    return val(row, Number(spec));
  }

  function renderPlayground() {
    const xSpec = $('pgColX').value;
    const gSpec = $('pgColG').value;
    const type = $('pgChartType').value;
    const topN = Number($('pgTopN').value);
    const incEmpty = $('pgIncludeEmpty').value === '1';
    const sortMode = $('pgSort').value;
    $('pgTopNLabel').textContent = topN;

    const rows = state.filtered;
    const xCounts = new Map();
    const gCountsTotal = new Map();
    const cross = {};

    rows.forEach(r => {
      let xk = extractPgKey(r, xSpec);
      if (!xk) { if (!incEmpty) return; xk = 'غير محدد'; }
      xCounts.set(xk, (xCounts.get(xk) || 0) + 1);
      if (gSpec) {
        let gk = extractPgKey(r, gSpec) || 'غير محدد';
        gCountsTotal.set(gk, (gCountsTotal.get(gk) || 0) + 1);
        if (!cross[xk]) cross[xk] = {};
        cross[xk][gk] = (cross[xk][gk] || 0) + 1;
      }
    });

    let xEntries = Array.from(xCounts.entries()).map(([label, value]) => ({ label, value }));
    if (sortMode === 'desc') xEntries.sort((a, b) => b.value - a.value);
    else if (sortMode === 'asc') xEntries.sort((a, b) => a.value - b.value);
    else xEntries.sort((a, b) => a.label.localeCompare(b.label, 'ar'));
    xEntries = xEntries.slice(0, topN);

    const gKeys = gSpec ? Array.from(gCountsTotal.entries()).sort((a, b) => b[1] - a[1]).slice(0, 6).map(x => x[0]) : [];
    const gColors = gKeys.map((gk, i) => C.colorFor(gk, i));
    const legendEl = $('pgLegend');
    const canvas = $('pgCanvas');

    if (gKeys.length && (type === 'hbar' || type === 'vbar')) {
      legendEl.innerHTML = gKeys.map((gk, i) => `<span><b style="color:${gColors[i]}">■</b> ${esc(gk)}</span>`).join('');
    } else {
      legendEl.innerHTML = '';
    }

    if (type === 'matrix' && gKeys.length) {
      C.renderMatrix(canvas, xEntries.map(x => x.label), gKeys, cross);
    } else if (type === 'donut') {
      C.renderDonut(canvas, xEntries.map((x, i) => ({ label: x.label, value: x.value, color: C.colorFor(x.label, i) })), { centerLabel: 'سجل' });
    } else if (type === 'vbar') {
      if (gKeys.length) {
        const stackedItems = xEntries.map(x => ({
          label: x.label,
          total: x.value,
          stacks: cross[x.label] || {}
        }));
        canvas.innerHTML = `<div style="overflow-x:auto">${C.renderStackedVerticalSvg(stackedItems, gKeys, gColors, 740, 350)}</div>`;
        C.bindTooltip(canvas);
      } else {
        C.renderVerticalBars(canvas, xEntries.map((x, i) => ({ label: x.label, value: x.value, color: C.colorFor(x.label, i) })), {});
      }
    } else {
      if (gKeys.length) {
        const stackedH = xEntries.map(x => ({
          label: x.label,
          value: x.value,
          segments: gKeys.map((gk, gi) => ({
            label: gk,
            value: (cross[x.label] && cross[x.label][gk]) || 0,
            color: gColors[gi]
          }))
        }));
        C.renderHorizontalBars(canvas, stackedH, { showPct: true });
      } else {
        C.renderHorizontalBars(canvas, xEntries.map((x, i) => ({ label: x.label, value: x.value, color: C.colorFor(x.label, i) })), { showPct: true });
      }
    }

    // Resulting table
    let tblHeaders, tblRows;
    if (gKeys.length) {
      tblHeaders = ['الفئة الأساسية', ...gKeys, 'الإجمالي'];
      tblRows = xEntries.map(x => {
        const vals = gKeys.map(gk => (cross[x.label] && cross[x.label][gk]) || 0);
        return [x.label, ...vals, x.value];
      });
    } else {
      const sum = xEntries.reduce((s, x) => s + x.value, 0) || 1;
      tblHeaders = ['الفئة', 'العدد', 'النسبة %'];
      tblRows = xEntries.map(x => [x.label, x.value, ((x.value / sum) * 100).toFixed(1) + '%']);
    }

    $('pgTable').innerHTML = `<thead><tr>${tblHeaders.map(h => `<th>${esc(h)}</th>`).join('')}</tr></thead>
      <tbody>${tblRows.map(r => `<tr>${r.map(c => `<td>${esc(c)}</td>`).join('')}</tr>`).join('')}</tbody>`;
    state.lastPlayResult = { headers: tblHeaders, rows: tblRows };
  }

  // 7. DATA QUALITY & DUPLICATES
  function scanAnomalies() {
    const res = {
      phone: [],
      nid: [],
      dob: [],
      wivesNeg: [],
      engDecision: [],
      missingCore: []
    };
    state.rows.forEach(r => {
      const ph = val(r, 1).replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d));
      const digits = ph.replace(/\D/g, '');
      if (!digits || digits.length < 9 || /^0+$/.test(digits) || /[^\d\s\/+\-\*]/.test(ph) || /\*/.test(ph)) {
        res.phone.push({ r, detail: val(r, 1) || 'فارغ' });
      }
      const nid = val(r, 2).replace(/\D/g, '');
      if (nid.length !== 11 || /^0+$/.test(nid)) {
        res.nid.push({ r, detail: val(r, 2) || 'فارغ' });
      }
      const dob = val(r, 3);
      const y = Number((dob.match(/^(\d{4})/) || [])[1] || 0);
      if (!y || y < 1955 || y > 2008) {
        res.dob.push({ r, detail: dob || 'فارغ' });
      }
      const wv = Number(val(r, 6));
      if (!isNaN(wv) && wv < 0) {
        res.wivesNeg.push({ r, detail: val(r, 6) });
      }
      if (/[a-zA-Z]/.test(val(r, 49))) {
        res.engDecision.push({ r, detail: val(r, 49) });
      }
      if (!val(r, 8) || !val(r, 9) || !val(r, 48)) {
        res.missingCore.push({ r, detail: [!val(r, 8) ? 'المنطقة' : '', !val(r, 9) ? 'الوحدة' : '', !val(r, 48) ? 'الجاهزية' : ''].filter(Boolean).join('، ') });
      }
    });
    return res;
  }

  function renderQuality() {
    const anomalies = scanAnomalies();
    const recCount = state.rows.filter(r => r.recFlag).length;
    const boxes = [
      { k: 'dups', t: 'سجلات مكررة (مظللة / بالاسم)', c: state.dynamicDupUids.size, go: () => { state.qTab = 'dups'; renderQuality(); } },
      { k: 'rec', t: 'استمارات مسترجعة تلقائياً', c: recCount, go: () => { quickFilter('flag', 'recovered'); switchView('table'); } },
      { k: 'phone', t: 'هواتف ناقصة أو غير صالحة', c: anomalies.phone.length, go: () => { state.qTab = 'anomalies'; state.activeAnomaly = 'phone'; renderQuality(); } },
      { k: 'nid', t: 'أرقام وطنية غير مكتملة', c: anomalies.nid.length, go: () => { state.qTab = 'anomalies'; state.activeAnomaly = 'nid'; renderQuality(); } },
      { k: 'dob', t: 'تواريخ ميلاد شاذة / مفقودة', c: anomalies.dob.length, go: () => { state.qTab = 'anomalies'; state.activeAnomaly = 'dob'; renderQuality(); } },
      { k: 'other', t: 'قيم سالبة / إنجليزية / ناقصة', c: anomalies.wivesNeg.length + anomalies.engDecision.length + anomalies.missingCore.length, go: () => { state.qTab = 'anomalies'; state.activeAnomaly = 'missingCore'; renderQuality(); } }
    ];
    $('anomalyBoxes').innerHTML = boxes.map((b, i) => `
      <div class="anomaly-box" data-ab="${i}">
        <div class="a-count">${fmt(b.c)}</div>
        <div class="a-title">${esc(b.t)}</div>
      </div>`).join('');
    $('anomalyBoxes').querySelectorAll('[data-ab]').forEach(el => {
      el.addEventListener('click', () => boxes[Number(el.getAttribute('data-ab'))].go());
    });

    $('qualityTabs').querySelectorAll('.tab-pill').forEach(b => {
      b.classList.toggle('active', b.getAttribute('data-qtab') === state.qTab);
    });

    const body = $('qualityBody');
    if (state.qTab === 'dups') {
      $('qualityPanelTitle').textContent = '⚠️ مجموعات السجلات المكررة للمقارنة والمعالجة';
      const groups = new Map();
      state.rows.forEach(r => {
        if (!state.dynamicDupUids.has(r.uid)) return;
        const key = normAr(val(r, 0)) || ('NID:' + val(r, 2));
        if (!groups.has(key)) groups.set(key, []);
        groups.get(key).push(r);
      });
      if (!groups.size) {
        body.innerHTML = '<div class="empty-state">🎉 ممتاز! لا توجد سجلات مكررة حالياً</div>';
        return;
      }
      body.innerHTML = Array.from(groups.entries()).map(([k, list]) => `
        <div class="dup-group">
          <div class="dup-group-hdr">
            <span>👤 ${esc(val(list[0], 0))} — ${list.length} سجلات</span>
            <span class="badge badge-red">${esc(val(list[0], 8))}</span>
          </div>
          <div class="dup-records-grid">
            ${list.map(r => `
              <div class="dup-rec-card">
                <div class="meta-row"><span class="meta-k">صف الملف / _id</span><span class="meta-v">${r.rowNum} / ${esc(val(r, 52))}</span></div>
                <div class="meta-row"><span class="meta-k">الرقم الوطني</span><span class="meta-v">${esc(val(r, 2))}</span></div>
                <div class="meta-row"><span class="meta-k">الهاتف</span><span class="meta-v">${esc(val(r, 1))}</span></div>
                <div class="meta-row"><span class="meta-k">الوحدة الإدارية</span><span class="meta-v">${esc(val(r, 9))}</span></div>
                <div class="meta-row"><span class="meta-k">المسمى</span><span class="meta-v">${esc(val(r, 18))}</span></div>
                <div class="meta-row"><span class="meta-k">الجاهزية / القرار</span><span class="meta-v">${esc(readinessNorm(r))} / ${esc(decisionNorm(r))}</span></div>
                <div class="meta-row"><span class="meta-k">وقت الإرسال</span><span class="meta-v">${esc(val(r, 54))}</span></div>
                <div style="display:flex;gap:6px;margin-top:8px">
                  <button class="btn btn-sm" style="flex:1" data-dup-edit="${esc(r.uid)}">فتح/تعديل</button>
                  <button class="btn btn-danger btn-sm" style="flex:1" data-dup-del="${esc(r.uid)}">حذف هذا السجل</button>
                </div>
              </div>`).join('')}
          </div>
        </div>`).join('');

      body.querySelectorAll('[data-dup-edit]').forEach(b => b.addEventListener('click', () => openEmployeeModal(b.getAttribute('data-dup-edit'))));
      body.querySelectorAll('[data-dup-del]').forEach(b => b.addEventListener('click', () => deleteRowByUid(b.getAttribute('data-dup-del'))));
    } else if (state.qTab === 'notes') {
      $('qualityPanelTitle').textContent = '📝 ورقة الملاحظات والتكرارات الأصلية';
      if (!state.notesRows.length) {
        body.innerHTML = '<div class="empty-state">لا توجد ملاحظات مسجلة</div>';
        return;
      }
      body.innerHTML = `<div class="table-scroll" style="max-height:520px"><table class="data-table">
        <thead><tr>${state.notesHeaders.map(h => `<th>${esc(h)}</th>`).join('')}</tr></thead>
        <tbody>${state.notesRows.map(nr => `<tr class="${String(nr[1]).includes('تكرار') ? 'row-dup' : ''}">${nr.map(c => `<td>${esc(c)}</td>`).join('')}</tr>`).join('')}</tbody>
      </table></div>`;
    } else {
      const key = state.activeAnomaly || 'phone';
      const titles = {
        phone: 'أرقام هواتف ناقصة أو غير صالحة',
        nid: 'أرقام وطنية غير مكونة من 11 رقماً أو أصفار',
        dob: 'تواريخ ميلاد مفقودة أو غير منطقية (<1955 أو >2008)',
        wivesNeg: 'عدد زوجات سالب',
        engDecision: 'قرارات لجنة مكتوبة بالإنجليزية',
        missingCore: 'سجلات تنقصها المنطقة أو الوحدة أو الجاهزية'
      };
      $('qualityPanelTitle').textContent = `🔎 كاشف الشذوذات — ${titles[key]}`;
      const list = anomalies[key] || [];
      body.innerHTML = `
        <div class="tab-pills" style="margin-bottom:12px">
          ${Object.keys(titles).map(tk => `<button class="tab-pill ${tk === key ? 'active' : ''}" data-ak="${tk}">${esc(titles[tk].split(' ')[0] + ' ' + (titles[tk].split(' ')[1] || ''))} (${fmt(anomalies[tk].length)})</button>`).join('')}
        </div>
        <div class="table-scroll" style="max-height:460px">
          <table class="data-table">
            <thead><tr><th>صف</th><th>الاسم الثلاثي</th><th>المنطقة</th><th>الوحدة الإدارية</th><th>القيمة المكتشفة</th><th>إجراء</th></tr></thead>
            <tbody>${list.slice(0, 300).map(item => `<tr>
              <td>${item.r.rowNum}</td>
              <td class="cell-name" data-ae="${esc(item.r.uid)}">${esc(val(item.r, 0))}</td>
              <td>${esc(val(item.r, 8))}</td>
              <td>${esc(val(item.r, 9))}</td>
              <td><span class="badge badge-amber">${esc(item.detail)}</span></td>
              <td><button class="btn btn-sm" data-ae="${esc(item.r.uid)}">تعديل</button></td>
            </tr>`).join('') || '<tr><td colspan="6" class="empty-state">لا توجد شذوذات من هذا النوع ✓</td></tr>'}</tbody>
          </table>
        </div>`;
      body.querySelectorAll('[data-ak]').forEach(b => b.addEventListener('click', () => { state.activeAnomaly = b.getAttribute('data-ak'); renderQuality(); }));
      body.querySelectorAll('[data-ae]').forEach(b => b.addEventListener('click', () => openEmployeeModal(b.getAttribute('data-ae'))));
    }
  }

  // 8. MODAL (VIEW / EDIT / ADD)
  function openEmployeeModal(uid, isNew) {
    state.modalIsNew = Boolean(isNew);
    state.modalTab = 'personal';
    if (isNew) {
      state.modalUid = null;
      state.modalDraft = new Array(state.headers.length).fill('');
      state.modalDraft[10] = 'مباشر';
      state.modalDraft[48] = 'جاهز تماما';
      state.modalDraft[54] = new Date().toISOString().slice(0, 19).replace('T', ' ');
      $('empModalTitle').textContent = '➕ إضافة موظف جديد';
      $('btnModalDelete').style.display = 'none';
      $('btnModalPrintCard').style.display = 'none';
    } else {
      const r = state.rows.find(x => x.uid === uid);
      if (!r) return;
      state.modalUid = uid;
      state.modalDraft = r.values.slice();
      $('empModalTitle').textContent = `👤 ${val(r, 0) || 'موظف'} (صف ${r.rowNum})`;
      $('btnModalDelete').style.display = 'inline-flex';
      $('btnModalPrintCard').style.display = 'inline-flex';
    }
    renderModalTab();
    $('empModal').classList.add('open');
  }

  function renderModalTab() {
    $('empModalTabs').querySelectorAll('.modal-tab').forEach(b => {
      b.classList.toggle('active', b.getAttribute('data-mtab') === state.modalTab);
    });
    const cols = MODAL_GROUPS[state.modalTab] || [];
    const html = cols.filter(ci => ci < state.headers.length).map(ci => {
      const h = state.headers[ci];
      const v = state.modalDraft[ci] || '';
      const isLong = ci >= 22 && ci <= 39 || ci === 50 || ci === 51 || ci === 20;
      const cls = isLong ? 'field-group span-full' : 'field-group';
      if (ci === 48) {
        return `<div class="${cls}"><label>${esc(h)}</label>
          <select class="select modal-field" data-ci="${ci}">
            <option value="">غير محدد</option>
            <option value="جاهز تماما" ${v === 'جاهز تماما' ? 'selected' : ''}>جاهز تماما</option>
            <option value="جاهز جزئيا" ${v === 'جاهز جزئيا' ? 'selected' : ''}>جاهز جزئيا</option>
            <option value="غير جاهز" ${v === 'غير جاهز' ? 'selected' : ''}>غير جاهز</option>
          </select></div>`;
      }
      if (ci === 49) {
        return `<div class="${cls}"><label>${esc(h)}</label>
          <select class="select modal-field" data-ci="${ci}">
            <option value="">بلا قرار</option>
            <option value="مقبول" ${v === 'مقبول' ? 'selected' : ''}>مقبول</option>
            <option value="مرفوض" ${v === 'مرفوض' || v.toLowerCase() === 'unaccepted' ? 'selected' : ''}>مرفوض</option>
          </select></div>`;
      }
      if (ci === 4) {
        return `<div class="${cls}"><label>${esc(h)}</label>
          <select class="select modal-field" data-ci="${ci}">
            <option value="">غير محدد</option>
            <option value="ذكر" ${v === 'ذكر' ? 'selected' : ''}>ذكر</option>
            <option value="أنثى" ${v === 'أنثى' ? 'selected' : ''}>أنثى</option>
          </select></div>`;
      }
      if (isLong) {
        return `<div class="${cls}"><label>${esc(h)}</label>
          <textarea class="textarea modal-field" rows="2" data-ci="${ci}">${esc(v)}</textarea></div>`;
      }
      return `<div class="${cls}"><label>${esc(h)}</label>
        <input class="input modal-field" data-ci="${ci}" value="${esc(v)}" /></div>`;
    }).join('');
    $('empModalBody').innerHTML = `<div class="form-grid">${html}</div>`;
    $('empModalBody').querySelectorAll('.modal-field').forEach(el => {
      el.addEventListener('input', () => {
        state.modalDraft[Number(el.getAttribute('data-ci'))] = el.value;
      });
    });
  }

  function saveModal() {
    if (state.modalIsNew) {
      if (!String(state.modalDraft[0] || '').trim()) {
        toast('يرجى إدخال الاسم الثلاثي على الأقل', 'error');
        return;
      }
      const nextNum = state.rows.reduce((m, r) => Math.max(m, r.rowNum), 0) + 1;
      const newObj = {
        uid: 'new_' + Date.now(),
        rowNum: nextNum,
        dupFlag: false,
        recFlag: false,
        values: state.modalDraft.slice()
      };
      state.rows.unshift(newObj);
      if (!state.isImported) {
        state.lastPatch.added.push({ id: newObj.uid, rowNum: nextNum, values: newObj.values.slice() });
      }
      savePatch();
      toast('تمت إضافة الموظف بنجاح');
    } else {
      const r = state.rows.find(x => x.uid === state.modalUid);
      if (!r) return;
      r.values = state.modalDraft.slice();
      if (!state.isImported) {
        const addIdx = state.lastPatch.added.findIndex(a => a.id === r.uid);
        if (addIdx >= 0) state.lastPatch.added[addIdx].values = r.values.slice();
        else state.lastPatch.edits[r.rowNum] = r.values.slice();
      }
      savePatch();
      toast('تم حفظ التعديلات');
    }
    $('empModal').classList.remove('open');
    recomputeDynamicDups();
    populateFilterOptions();
    applyFilters();
  }

  function deleteRowByUid(uid) {
    const r = state.rows.find(x => x.uid === uid);
    if (!r) return;
    if (!confirm(`هل أنت متأكد من حذف سجل "${val(r, 0) || 'بدون اسم'}" (صف ${r.rowNum})؟`)) return;
    state.rows = state.rows.filter(x => x.uid !== uid);
    state.selectedUids.delete(uid);
    if (!state.isImported) {
      const addIdx = state.lastPatch.added.findIndex(a => a.id === uid);
      if (addIdx >= 0) state.lastPatch.added.splice(addIdx, 1);
      else if (!state.lastPatch.deleted.includes(r.rowNum)) state.lastPatch.deleted.push(r.rowNum);
    }
    savePatch();
    recomputeDynamicDups();
    applyFilters();
    toast('تم حذف السجل');
  }

  // Column Picker
  function openColModal() {
    $('colSearch').value = '';
    renderColPicker('');
    $('colModal').classList.add('open');
  }

  function renderColPicker(q) {
    const nq = normAr(q);
    $('colPickerGrid').innerHTML = state.headers.map((h, i) => {
      if (nq && !normAr(h).includes(nq)) return '';
      const chk = state.visibleCols.includes(i) ? 'checked' : '';
      return `<label class="col-check"><input type="checkbox" class="col-chk" value="${i}" ${chk} /><span>${i + 1}. ${esc(shortHeader(h, i))}</span></label>`;
    }).join('');
    updateColCount();
    $('colPickerGrid').querySelectorAll('.col-chk').forEach(el => el.addEventListener('change', updateColCount));
  }

  function updateColCount() {
    const n = $('colPickerGrid').querySelectorAll('.col-chk:checked').length;
    $('colPickerCount').textContent = `${n} عمود محدد`;
  }

  // Exports
  function runExport(kind) {
    const dateTag = new Date().toISOString().slice(0, 10);
    const makeSheetRows = (list) => list.map(r => ({
      values: r.values,
      style: state.dynamicDupUids.has(r.uid) ? 3 : 0
    }));
    const mainOpts = {
      rtl: true,
      headerStyleFn: (c) => (c === 8 || c === 9 || c === 10) ? 2 : 1,
      cellStyleFn: (rIdx, cIdx, rowObj) => rowObj.style === 3 ? 3 : ((cIdx === 8 || cIdx === 9 || cIdx === 10) ? 4 : 0)
    };

    if (kind === 'full-xlsx') {
      const sheets = [{ name: 'البيانات الموحدة', headers: state.headers, rows: makeSheetRows(state.rows), opts: mainOpts }];
      if (state.notesRows.length) sheets.push({ name: 'الملاحظات والتكرارات', headers: state.notesHeaders, rows: state.notesRows, opts: { rtl: true } });
      IO.exportXlsx(sheets, `بيانات_العاملين_ريف_دمشق_${dateTag}.xlsx`);
      toast('تم تنزيل مصنّف Excel الكامل');
    } else if (kind === 'filtered-xlsx') {
      IO.exportXlsx([{ name: 'البيانات المفلترة', headers: state.headers, rows: makeSheetRows(state.filtered), opts: mainOpts }], `بيانات_مفلترة_${dateTag}.xlsx`);
      toast(`تم تنزيل ${fmt(state.filtered.length)} سجل بصيغة Excel`);
    } else if (kind === 'visible-xlsx' || kind === 'visible-csv') {
      const hdrs = state.visibleCols.map(ci => state.headers[ci]);
      const rws = state.filtered.map(r => state.visibleCols.map(ci => r.values[ci]));
      if (kind === 'visible-xlsx') IO.exportXlsx([{ name: 'العرض الحالي', headers: hdrs, rows: rws, opts: { rtl: true } }], `عرض_مخصص_${dateTag}.xlsx`);
      else IO.exportCsv(hdrs, rws, `عرض_مخصص_${dateTag}.csv`);
      toast('تم تنزيل الأعمدة المعروضة');
    } else if (kind === 'filtered-csv') {
      IO.exportCsv(state.headers, state.filtered.map(r => r.values), `بيانات_مفلترة_${dateTag}.csv`);
      toast('تم تنزيل CSV المفلتر');
    } else if (kind === 'full-csv') {
      IO.exportCsv(state.headers, state.rows.map(r => r.values), `بيانات_العاملين_الكاملة_${dateTag}.csv`);
      toast('تم تنزيل CSV الكامل');
    } else if (kind === 'regions-xlsx') {
      const sum = getRegionUnitSummary(state.filtered);
      const hdrs = ['المنطقة', 'الوحدة الإدارية', 'العدد', 'ذكور', 'إناث', 'جاهز تماما', 'جاهز جزئيا', 'غير جاهز', 'مقبول', 'مرفوض', 'نسبة الجاهزية %'];
      const rws = sum.map(s => [s.reg, s.unit, s.total, s.male, s.female, s.ready, s.partial, s.notReady, s.acc, s.rej, s.total ? ((s.ready / s.total) * 100).toFixed(1) + '%' : '0%']);
      IO.exportXlsx([{ name: 'ملخص المناطق والوحدات', headers: hdrs, rows: rws, opts: { rtl: true } }], `ملخص_المناطق_${dateTag}.xlsx`);
      toast('تم تنزيل ملخص المناطق');
    } else if (kind === 'audit-xlsx') {
      const an = scanAnomalies();
      const dupList = state.rows.filter(r => state.dynamicDupUids.has(r.uid)).map(r => ({
        values: [r.rowNum, val(r, 0), val(r, 2), val(r, 1), val(r, 8), val(r, 9), val(r, 18), readinessNorm(r), val(r, 54)],
        style: 3
      }));
      const anRows = [];
      Object.entries(an).forEach(([k, arr]) => arr.forEach(item => anRows.push([k, item.r.rowNum, val(item.r, 0), val(item.r, 8), val(item.r, 9), item.detail])));
      IO.exportXlsx([
        { name: 'التكرارات', headers: ['صف', 'الاسم', 'الرقم الوطني', 'الهاتف', 'المنطقة', 'الوحدة', 'المسمى', 'الجاهزية', 'وقت الإرسال'], rows: dupList, opts: { rtl: true } },
        { name: 'الشذوذات', headers: ['نوع الشذوذ', 'صف', 'الاسم', 'المنطقة', 'الوحدة', 'التفاصيل'], rows: anRows, opts: { rtl: true } },
        { name: 'الملاحظات الأصلية', headers: state.notesHeaders, rows: state.notesRows, opts: { rtl: true } }
      ], `تقرير_التدقيق_${dateTag}.xlsx`);
      toast('تم تنزيل تقرير التدقيق');
    } else if (kind === 'full-json') {
      IO.exportJson({
        meta: state.meta,
        headers: state.headers,
        rows: state.rows.map(r => [r.rowNum, r.dupFlag ? 1 : 0, r.recFlag ? 1 : 0, r.values]),
        notesHeaders: state.notesHeaders,
        notesRows: state.notesRows
      }, `نسخة_احتياطية_${dateTag}.json`);
      toast('تم تنزيل النسخة الاحتياطية JSON');
    } else if (kind === 'print') {
      window.print();
    }
  }

  // Import file
  async function handleImportFile(file) {
    if (!file) return;
    const mode = (document.querySelector('input[name="importMode"]:checked') || {}).value || 'replace';
    try {
      let headers = [];
      let dataRows = [];
      let importedJson = null;

      if (file.name.toLowerCase().endsWith('.json')) {
        importedJson = JSON.parse(await file.text());
        if (importedJson.headers && importedJson.rows) {
          headers = importedJson.headers;
          dataRows = importedJson.rows.map(r => Array.isArray(r) && Array.isArray(r[3]) ? r[3] : r);
        } else throw new Error('تنسيق JSON غير معروف');
      } else if (file.name.toLowerCase().endsWith('.csv')) {
        const parsed = IO.parseCsv(await file.text());
        if (parsed.length < 2) throw new Error('ملف CSV فارغ');
        headers = parsed[0];
        dataRows = parsed.slice(1);
      } else if (file.name.toLowerCase().endsWith('.xlsx')) {
        const parsed = await IO.importXlsx(await file.arrayBuffer());
        if (parsed.length < 2) throw new Error('ملف Excel فارغ');
        headers = parsed[0];
        dataRows = parsed.slice(1);
      } else {
        throw new Error('صيغة الملف غير مدعومة (اختر .xlsx أو .csv أو .json)');
      }

      if (mode === 'replace') {
        const payload = {
          meta: Object.assign({}, state.meta, { sourceFile: file.name, totalRows: dataRows.length }),
          headers,
          rows: dataRows.map((vals, i) => [i + 2, 0, String(vals[10] || '').includes('مسترجع') ? 1 : 0, vals]),
          notesHeaders: (importedJson && importedJson.notesHeaders) || state.notesHeaders,
          notesRows: (importedJson && importedJson.notesRows) || []
        };
        buildRowsFromPayload(payload);
        state.isImported = true;
        savePatch();
        toast(`تم استيراد ${fmt(dataRows.length)} سجل بنجاح`);
      } else {
        const base = state.rows.reduce((m, r) => Math.max(m, r.rowNum), 0);
        dataRows.forEach((vals, i) => {
          const fixed = new Array(state.headers.length).fill('');
          for (let c = 0; c < Math.min(fixed.length, vals.length); c++) fixed[c] = String(vals[c] || '');
          state.rows.push({
            uid: 'imp_' + Date.now() + '_' + i,
            rowNum: base + i + 1,
            dupFlag: false,
            recFlag: String(fixed[10] || '').includes('مسترجع'),
            values: fixed
          });
        });
        state.isImported = true;
        savePatch();
        toast(`تم دمج ${fmt(dataRows.length)} سجل جديد`);
      }
      recomputeDynamicDups();
      populateFilterOptions();
      populatePlaygroundCols();
      applyFilters();
    } catch (err) {
      toast('خطأ أثناء الاستيراد: ' + err.message, 'error');
    }
  }

  async function resetToOriginal() {
    if (!confirm('هل تريد استعادة النسخة الأصلية المرفقة ومسح جميع التعديلات المحلية؟')) return;
    localStorage.removeItem(STORAGE_PATCH_KEY);
    await clearImportedIdb();
    state.lastPatch = { edits: {}, deleted: [], added: [] };
    state.isImported = false;
    state.dirty = false;
    state.selectedUids.clear();
    buildRowsFromPayload(window.INITIAL_DASHBOARD_DATA);
    updateDirtyUi();
    recomputeDynamicDups();
    populateFilterOptions();
    populatePlaygroundCols();
    applyFilters();
    toast('تمت استعادة البيانات الأصلية بنجاح');
  }

  function switchView(view) {
    state.view = view;
    document.querySelectorAll('.nav-item').forEach(b => b.classList.toggle('active', b.getAttribute('data-view') === view));
    document.querySelectorAll('.view-panel').forEach(p => p.classList.toggle('active', p.id === 'view-' + view));
    const [h, s] = VIEW_META[view] || ['', ''];
    $('viewHeading').textContent = h;
    $('viewSubtitle').textContent = s;
    $('sidebar').classList.remove('open');
    renderActiveView();
  }

  function bindEvents() {
    // Nav
    document.querySelectorAll('.nav-item').forEach(b => b.addEventListener('click', () => switchView(b.getAttribute('data-view'))));
    $('mobileMenuBtn').addEventListener('click', () => $('sidebar').classList.toggle('open'));

    // Theme
    const savedTheme = localStorage.getItem(STORAGE_THEME_KEY);
    if (savedTheme === 'dark') {
      document.documentElement.setAttribute('data-theme', 'dark');
      $('btnThemeToggle').textContent = '☀️';
    }
    $('btnThemeToggle').addEventListener('click', () => {
      const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
      if (isDark) {
        document.documentElement.removeAttribute('data-theme');
        localStorage.setItem(STORAGE_THEME_KEY, 'light');
        $('btnThemeToggle').textContent = '🌙';
      } else {
        document.documentElement.setAttribute('data-theme', 'dark');
        localStorage.setItem(STORAGE_THEME_KEY, 'dark');
        $('btnThemeToggle').textContent = '☀️';
      }
    });

    // Top actions
    $('btnAddEmployee').addEventListener('click', () => openEmployeeModal(null, true));
    $('btnQuickXlsx').addEventListener('click', () => runExport(state.filtered.length < state.rows.length ? 'filtered-xlsx' : 'full-xlsx'));
    $('btnQuickCsv').addEventListener('click', () => runExport(state.filtered.length < state.rows.length ? 'filtered-csv' : 'full-csv'));
    $('btnPrint').addEventListener('click', () => window.print());
    $('btnResetOriginal').addEventListener('click', resetToOriginal);
    $('btnResetOriginal2').addEventListener('click', resetToOriginal);

    // Filter inputs
    let searchTimer = null;
    $('fSearch').addEventListener('input', (e) => {
      clearTimeout(searchTimer);
      searchTimer = setTimeout(() => { state.filters.search = e.target.value; applyFilters(); }, 180);
    });
    const filterMap = {
      fRegion: 'region', fUnit: 'unit', fReadiness: 'readiness', fDecision: 'decision', fFlag: 'flag',
      fContract: 'contract', fGender: 'gender', fMarital: 'marital', fComputer: 'computer', fLanguage: 'language', fPhysical: 'physical'
    };
    Object.keys(filterMap).forEach(id => {
      $(id).addEventListener('change', (e) => {
        const k = filterMap[id];
        state.filters[k] = e.target.value;
        if (k === 'region') { state.filters.unit = ''; updateUnitOptions(); }
        applyFilters();
      });
    });

    $('btnMoreFilters').addEventListener('click', () => {
      const ex = $('filterExtra');
      ex.classList.toggle('hidden');
      $('btnMoreFilters').textContent = ex.classList.contains('hidden') ? 'فلاتر إضافية ▾' : 'إخفاء الفلاتر ▴';
    });

    $('btnClearFilters').addEventListener('click', () => {
      Object.keys(state.filters).forEach(k => state.filters[k] = '');
      updateUnitOptions();
      syncFilterInputs();
      applyFilters();
    });

    // Overview job toggle
    $('btnJobNorm').addEventListener('click', () => {
      state.jobNormMode = true;
      $('btnJobNorm').classList.add('active');
      $('btnJobRaw').classList.remove('active');
      renderOverview();
    });
    $('btnJobRaw').addEventListener('click', () => {
      state.jobNormMode = false;
      $('btnJobRaw').classList.add('active');
      $('btnJobNorm').classList.remove('active');
      renderOverview();
    });

    // Table presets & pagination
    $('presetViewPills').querySelectorAll('[data-preset]').forEach(b => {
      b.addEventListener('click', () => {
        const p = b.getAttribute('data-preset');
        $('presetViewPills').querySelectorAll('.tab-pill').forEach(x => x.classList.remove('active'));
        b.classList.add('active');
        state.visibleCols = p === 'all' ? state.headers.map((_, i) => i) : [...PRESETS[p]];
        renderTable();
      });
    });
    $('pageSize').addEventListener('change', (e) => { state.pageSize = Number(e.target.value); state.page = 1; renderTable(); });
    $('btnPageFirst').addEventListener('click', () => { state.page = 1; renderTable(); });
    $('btnPagePrev').addEventListener('click', () => { if (state.page > 1) { state.page--; renderTable(); } });
    $('btnPageNext').addEventListener('click', () => { state.page++; renderTable(); });
    $('btnPageLast').addEventListener('click', () => { state.page = Math.max(1, Math.ceil(state.filtered.length / state.pageSize)); renderTable(); });
    $('btnExportTableCsv').addEventListener('click', () => runExport('visible-csv'));
    $('btnExportTableXlsx').addEventListener('click', () => runExport('visible-xlsx'));
    $('btnPickColumns').addEventListener('click', openColModal);

    // Bulk bar
    $('btnApplyBulk').addEventListener('click', () => {
      const rd = $('bulkReadiness').value;
      const dc = $('bulkDecision').value;
      if (!rd && !dc) { toast('اختر إجراءً للتطبيق', 'warn'); return; }
      let count = 0;
      state.rows.forEach(r => {
        if (!state.selectedUids.has(r.uid)) return;
        if (rd) r.values[48] = rd;
        if (dc) r.values[49] = dc === '__EMPTY__' ? '' : dc;
        if (!state.isImported) state.lastPatch.edits[r.rowNum] = r.values.slice();
        count++;
      });
      savePatch();
      $('bulkReadiness').value = '';
      $('bulkDecision').value = '';
      applyFilters();
      toast(`تم تحديث ${fmt(count)} سجل`);
    });
    $('btnBulkExport').addEventListener('click', () => {
      const list = state.rows.filter(r => state.selectedUids.has(r.uid)).map(r => r.values);
      IO.exportXlsx([{ name: 'السجلات المحددة', headers: state.headers, rows: list, opts: { rtl: true } }], 'السجلات_المحددة.xlsx');
      toast(`تم تنزيل ${fmt(list.length)} سجل محدد`);
    });
    $('btnBulkDelete').addEventListener('click', () => {
      const n = state.selectedUids.size;
      if (!n || !confirm(`حذف ${n} سجل محدد؟`)) return;
      state.rows = state.rows.filter(r => {
        if (!state.selectedUids.has(r.uid)) return true;
        if (!state.isImported && !state.lastPatch.deleted.includes(r.rowNum)) state.lastPatch.deleted.push(r.rowNum);
        return false;
      });
      state.selectedUids.clear();
      savePatch();
      recomputeDynamicDups();
      applyFilters();
      toast(`تم حذف ${fmt(n)} سجل`);
    });
    $('btnBulkClear').addEventListener('click', () => { state.selectedUids.clear(); renderTable(); });

    // Regions view
    $('unitSearchBox').addEventListener('input', renderRegions);
    $('unitLimitSelect').addEventListener('change', renderRegions);
    $('btnExportRegionsXlsx').addEventListener('click', () => runExport('regions-xlsx'));

    // Playground
    ['pgColX', 'pgColG', 'pgChartType', 'pgTopN', 'pgIncludeEmpty', 'pgSort'].forEach(id => {
      $(id).addEventListener('input', renderPlayground);
      $(id).addEventListener('change', renderPlayground);
    });
    $('btnPlaySvg').addEventListener('click', () => {
      const svg = $('pgCanvas').querySelector('svg');
      if (svg) C.downloadSvg(svg, 'مخطط_ملعب_البيانات.svg');
      else toast('اختر نوع عرض يحتوي رسم SVG (دائري أو أعمدة عمودية مكدّسة)', 'warn');
    });
    $('btnPlayCsv').addEventListener('click', () => {
      if (state.lastPlayResult) IO.exportCsv(state.lastPlayResult.headers, state.lastPlayResult.rows, 'جدول_ملعب_البيانات.csv');
    });
    $('btnPlayXlsx').addEventListener('click', () => {
      if (state.lastPlayResult) IO.exportXlsx([{ name: 'ملعب البيانات', headers: state.lastPlayResult.headers, rows: state.lastPlayResult.rows, opts: { rtl: true } }], 'جدول_ملعب_البيانات.xlsx');
    });

    // Quality tabs
    $('qualityTabs').querySelectorAll('[data-qtab]').forEach(b => {
      b.addEventListener('click', () => { state.qTab = b.getAttribute('data-qtab'); renderQuality(); });
    });
    $('btnExportAuditXlsx').addEventListener('click', () => runExport('audit-xlsx'));

    // Exports cards
    document.querySelectorAll('[data-exp]').forEach(b => b.addEventListener('click', () => runExport(b.getAttribute('data-exp'))));

    // Import dropzone
    const dz = $('importDropzone');
    const fi = $('importFileInput');
    dz.addEventListener('click', () => fi.click());
    dz.addEventListener('dragover', (e) => { e.preventDefault(); dz.classList.add('dragover'); });
    dz.addEventListener('dragleave', () => dz.classList.remove('dragover'));
    dz.addEventListener('drop', (e) => {
      e.preventDefault();
      dz.classList.remove('dragover');
      if (e.dataTransfer.files[0]) handleImportFile(e.dataTransfer.files[0]);
    });
    fi.addEventListener('change', () => { if (fi.files[0]) handleImportFile(fi.files[0]); fi.value = ''; });

    // Employee modal
    $('empModalTabs').querySelectorAll('.modal-tab').forEach(b => {
      b.addEventListener('click', () => { state.modalTab = b.getAttribute('data-mtab'); renderModalTab(); });
    });
    $('btnModalSave').addEventListener('click', saveModal);
    $('btnModalDelete').addEventListener('click', () => {
      if (state.modalUid) { $('empModal').classList.remove('open'); deleteRowByUid(state.modalUid); }
    });
    $('btnModalPrintCard').addEventListener('click', () => {
      const d = state.modalDraft;
      const w = window.open('', '_blank', 'width=800,height=700');
      if (!w) return;
      const rowsHtml = state.headers.map((h, i) => d[i] ? `<tr><th style="text-align:right;background:#f1f5f9;padding:6px;border:1px solid #cbd5e1">${esc(h)}</th><td style="padding:6px;border:1px solid #cbd5e1">${esc(d[i])}</td></tr>` : '').join('');
      w.document.write(`<html dir="rtl" lang="ar"><head><meta charset="utf-8"><title>${esc(d[0] || 'بطاقة موظف')}</title></head><body style="font-family:Arial,sans-serif;padding:24px"><h2>بطاقة موظف — ${esc(d[0])}</h2><table style="width:100%;border-collapse:collapse;font-size:13px">${rowsHtml}</table><script>window.print();<\/script></body></html>`);
      w.document.close();
    });

    // Column modal
    $('colSearch').addEventListener('input', (e) => renderColPicker(e.target.value));
    $('btnColAll').addEventListener('click', () => {
      $('colPickerGrid').querySelectorAll('.col-chk').forEach(c => c.checked = true);
      updateColCount();
    });
    $('btnColDefault').addEventListener('click', () => {
      state.visibleCols = [...PRESETS.core];
      renderColPicker($('colSearch').value);
    });
    $('btnApplyColumns').addEventListener('click', () => {
      const sel = Array.from($('colPickerGrid').querySelectorAll('.col-chk:checked')).map(c => Number(c.value));
      if (!sel.length) { toast('اختر عموداً واحداً على الأقل', 'warn'); return; }
      state.visibleCols = sel;
      $('colModal').classList.remove('open');
      renderTable();
    });

    // Modal close buttons
    document.querySelectorAll('[data-close]').forEach(b => {
      b.addEventListener('click', () => $(b.getAttribute('data-close')).classList.remove('open'));
    });
    document.querySelectorAll('.modal-backdrop').forEach(mb => {
      mb.addEventListener('click', (e) => { if (e.target === mb) mb.classList.remove('open'); });
    });
  }

  bindEvents();
  initData();
})();
