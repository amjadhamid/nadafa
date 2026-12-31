(function () {
  "use strict";

  const state = {
    records: window.EMPLOYEE_DATA?.records || [],
    headers: window.EMPLOYEE_DATA?.headers || [],
    notes: window.EMPLOYEE_DATA?.notes || [],
    sourceName: "الاستمارة المرفقة",
    query: "",
    region: "",
    unit: "",
    status: "",
    page: 1,
    pageSize: 25
  };

  const $ = (selector) => document.querySelector(selector);
  const $$ = (selector) => [...document.querySelectorAll(selector)];
  const text = (value) => value == null ? "" : String(value).trim();
  const get = (record, name) => text(record[name]);
  const nameKey = "الاسم الثلاثي";
  const regionKey = "اسم المنطقة";
  const unitKey = "اسم الوحدة الإدارية";
  const nationalKey = "الرقم الوطني";
  const phoneKey = "رقم الهاتف";
  const jobKey = "المسمى الوظيفي حسب قرار التعيين";
  const typeKey = "نوع التعاقد";

  function toast(message) {
    const el = $("#toast");
    el.textContent = message;
    el.classList.add("show");
    clearTimeout(toast.timer);
    toast.timer = setTimeout(() => el.classList.remove("show"), 2600);
  }

  function duplicateNames() {
    const set = new Set();
    state.notes.forEach(note => {
      if (text(note.type).includes("تكرار") && text(note.name)) set.add(text(note.name));
    });
    return set;
  }

  function duplicateRows() {
    const names = duplicateNames();
    return new Set(state.records.filter(record => names.has(get(record, nameKey))).map(record => record._row));
  }

  function recoveredRows() {
    const rows = new Set();
    state.notes.forEach(note => {
      if (text(note.type).includes("استرجاع") && text(note.row)) rows.add(Number(note.row));
    });
    return rows;
  }

  function filteredRecords() {
    const query = state.query.toLocaleLowerCase("ar");
    return state.records.filter(record => {
      if (state.region && get(record, regionKey) !== state.region) return false;
      if (state.unit && get(record, unitKey) !== state.unit) return false;
      if (query) {
        const haystack = [get(record, nameKey), get(record, nationalKey), get(record, phoneKey), get(record, regionKey), get(record, unitKey), get(record, jobKey)]
          .join(" ").toLocaleLowerCase("ar");
        if (!haystack.includes(query)) return false;
      }
      if (state.status === "duplicate" && !duplicateRows().has(record._row)) return false;
      if (state.status === "recovered" && !recoveredRows().has(record._row)) return false;
      if (state.status === "review") {
        const missing = [nameKey, nationalKey, regionKey, unitKey, jobKey].filter(key => !get(record, key)).length;
        if (missing < 2) return false;
      }
      return true;
    });
  }

  function escapeHtml(value) {
    return text(value).replace(/[&<>"']/g, char => ({
      "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#039;"
    })[char]);
  }

  function table(records, options = {}) {
    if (!records.length) return '<div class="empty-state">لا توجد نتائج مطابقة</div>';
    const compact = options.compact;
    const dups = duplicateRows();
    const rows = records.map(record => {
      const duplicate = dups.has(record._row);
      const missing = [nameKey, nationalKey, regionKey, unitKey, jobKey].filter(key => !get(record, key)).length;
      const badge = duplicate
        ? '<span class="badge duplicate">تكرار</span>'
        : missing >= 2
          ? '<span class="badge review">مراجعة</span>'
          : '<span class="badge">مكتمل</span>';
      return `<tr class="clickable" data-row="${record._row}">
        <td class="row-number">${escapeHtml(record._row - 1)}</td>
        <td class="person-cell"><strong>${escapeHtml(get(record, nameKey) || "بدون اسم")}</strong></td>
        <td>${escapeHtml(get(record, nationalKey) || "—")}</td>
        ${compact ? "" : `<td>${escapeHtml(get(record, regionKey) || "—")}</td><td>${escapeHtml(get(record, unitKey) || "—")}</td><td>${escapeHtml(get(record, jobKey) || "—")}</td>`}
        <td>${badge}</td>
      </tr>`;
    }).join("");
    return `<table>
      <thead><tr>
        <th>#</th><th>الاسم الثلاثي</th><th>الرقم الوطني</th>
        ${compact ? "" : "<th>المنطقة</th><th>الوحدة الإدارية</th><th>المسمى الوظيفي</th>"}
        <th>الحالة</th>
      </tr></thead><tbody>${rows}</tbody>
    </table>`;
  }

  function renderOverview() {
    $("#totalRecords").textContent = state.records.length.toLocaleString("ar");
    $("#navCount").textContent = state.records.length.toLocaleString("ar");
    const dups = duplicateRows();
    $("#duplicateCount").textContent = duplicateNames().size.toLocaleString("ar");
    $("#duplicateRecords").textContent = dups.size.toLocaleString("ar");
    $("#duplicateNames").textContent = `${duplicateNames().size.toLocaleString("ar")} اسم مكرر`;
    $("#recoveredRecords").textContent = state.notes.filter(note => text(note.type).includes("استرجاع")).length.toLocaleString("ar");
    $("#healthDuplicates").textContent = dups.size.toLocaleString("ar");

    const regionCounts = {};
    state.records.forEach(record => {
      const region = get(record, regionKey) || "غير محدد";
      regionCounts[region] = (regionCounts[region] || 0) + 1;
    });
    $("#regionsCount").textContent = Object.keys(regionCounts).length.toLocaleString("ar");
    const topRegions = Object.entries(regionCounts).sort((a,b) => b[1]-a[1]).slice(0, 8);
    const maxRegion = topRegions[0]?.[1] || 1;
    $("#regionBars").innerHTML = topRegions.map(([region,count]) =>
      `<div class="region-row">
        <label title="${escapeHtml(region)}">${escapeHtml(region)}</label>
        <div class="bar-track"><div class="bar-fill" style="width:${(count/maxRegion)*100}%"></div></div>
        <strong>${count.toLocaleString("ar")}</strong>
      </div>`
    ).join("");

    const baseComplete = state.records.filter(record =>
      [nameKey, nationalKey, regionKey, unitKey, jobKey].every(key => get(record, key))
    ).length;
    const reviewCount = state.records.length - baseComplete;
    $("#baseComplete").textContent = baseComplete.toLocaleString("ar");
    $("#reviewCount").textContent = reviewCount.toLocaleString("ar");
    const health = state.records.length ? Math.round((baseComplete / state.records.length) * 100) : 0;
    $("#healthPercent").textContent = `${health}%`;
    $("#healthRing").style.setProperty("--ring-value", `${health}%`);
    $("#overviewTable").innerHTML = table(state.records.slice(0, 8), { compact: true });
  }

  function populateFilters() {
    const regions = [...new Set(state.records.map(record => get(record, regionKey)).filter(Boolean))].sort((a,b) => a.localeCompare(b, "ar"));
    const units = [...new Set(state.records.map(record => get(record, unitKey)).filter(Boolean))].sort((a,b) => a.localeCompare(b, "ar"));
    $("#regionFilter").innerHTML = '<option value="">جميع المناطق</option>' + regions.map(value => `<option>${escapeHtml(value)}</option>`).join("");
    $("#unitFilter").innerHTML = '<option value="">جميع الوحدات</option>' + units.map(value => `<option>${escapeHtml(value)}</option>`).join("");
  }

  function renderEmployees() {
    const results = filteredRecords();
    const pages = Math.max(1, Math.ceil(results.length / state.pageSize));
    state.page = Math.min(state.page, pages);
    const start = (state.page - 1) * state.pageSize;
    const pageRows = results.slice(start, start + state.pageSize);
    $("#resultCount").textContent = `${results.length.toLocaleString("ar")} نتيجة`;
    $("#pageInfo").textContent = `الصفحة ${state.page.toLocaleString("ar")} من ${pages.toLocaleString("ar")}`;
    $("#employeesTable").innerHTML = table(pageRows);

    const visiblePages = [];
    const windowSize = 5;
    let first = Math.max(1, state.page - 2);
    let last = Math.min(pages, first + windowSize - 1);
    first = Math.max(1, last - windowSize + 1);
    for (let page = first; page <= last; page++) visiblePages.push(page);
    $("#pagination").innerHTML =
      `<button class="page-button" data-page="${Math.max(1, state.page-1)}" ${state.page === 1 ? "disabled" : ""}>‹</button>` +
      visiblePages.map(page => `<button class="page-button ${page === state.page ? "active" : ""}" data-page="${page}">${page}</button>`).join("") +
      `<button class="page-button" data-page="${Math.min(pages, state.page+1)}" ${state.page === pages ? "disabled" : ""}>›</button>`;
  }

  function renderNotes() {
    const duplicateNotes = state.notes.filter(note => text(note.type).includes("تكرار"));
    const recoveredNotes = state.notes.filter(note => text(note.type).includes("استرجاع"));
    const otherNotes = state.notes.filter(note => !text(note.type).includes("تكرار") && !text(note.type).includes("استرجاع"));
    $("#notesTable").innerHTML = `<table>
      <thead><tr><th>الصف</th><th>النوع</th><th>الاسم</th><th>المنطقة</th><th>الوحدة</th><th>التفاصيل</th></tr></thead>
      <tbody>${state.notes.slice(0, 100).map(note => `<tr>
        <td class="row-number">${escapeHtml(note.row)}</td>
        <td>${escapeHtml(note.type)}</td>
        <td><strong>${escapeHtml(note.name)}</strong></td>
        <td>${escapeHtml(note.region)}</td>
        <td>${escapeHtml(note.unit)}</td>
        <td>${escapeHtml(note.details)}</td>
      </tr>`).join("")}</tbody>
    </table>`;
    $("#notesDocument").innerHTML =
      `<article class="note-card red"><span>تكرارات الأسماء</span><strong>${duplicateNotes.length}</strong><p>سجلات تحتاج التدقيق ومنع إدخال الاسم نفسه مرتين.</p></article>
       <article class="note-card amber"><span>استمارات مسترجعة</span><strong>${recoveredNotes.length}</strong><p>صفوف تم استرجاعها من أعمدة مزاحة ضمن ملف الاستمارة.</p></article>
       <article class="note-card"><span>ملاحظات إضافية</span><strong>${otherNotes.length}</strong><p>ملاحظات ومعالجة خاصة تتطلب مراجعة من المسؤول.</p></article>`;
  }

  function openDrawer(rowNumber) {
    const record = state.records.find(item => item._row === Number(rowNumber));
    if (!record) return;
    $("#drawerName").textContent = get(record, nameKey) || "سجل بدون اسم";
    const items = state.headers.map(header => {
      const value = get(record, header);
      if (!value) return "";
      return `<div class="detail-item ${header === "اسم المنطقة" || header === "اسم الوحدة الإدارية" ? "" : ""}">
        <span>${escapeHtml(header)}</span>
        <strong>${escapeHtml(value)}</strong>
      </div>`;
    }).join("");
    $("#drawerContent").innerHTML = `<div class="detail-grid">${items}</div>`;
    $("#drawerBackdrop").classList.add("open");
    $("#detailDrawer").classList.add("open");
    $("#detailDrawer").setAttribute("aria-hidden", "false");
  }

  function closeDrawer() {
    $("#drawerBackdrop").classList.remove("open");
    $("#detailDrawer").classList.remove("open");
    $("#detailDrawer").setAttribute("aria-hidden", "true");
  }

  function switchView(view) {
    $$(".view").forEach(el => el.classList.remove("active"));
    $$(".nav-item").forEach(el => el.classList.toggle("active", el.dataset.view === view));
    const section = { overview: "overviewView", employees: "employeesView", duplicates: "duplicatesView", notes: "notesView" }[view];
    $(`#${section}`)?.classList.add("active");
    $("#sidebar").classList.remove("open");
  }

  function exportData(format) {
    const records = filteredRecords();
    if (format === "json") {
      const blob = new Blob([JSON.stringify(records, null, 2)], { type: "application/json;charset=utf-8" });
      downloadBlob(blob, "employee-records.json");
      toast(`تم تصدير ${records.length} سجل كملف JSON`);
      return;
    }
    const headers = state.headers;
    const csvRows = [headers.map(csvCell).join(",")];
    records.forEach(record => csvRows.push(headers.map(header => csvCell(get(record, header))).join(",")));
    const blob = new Blob(["\ufeff" + csvRows.join("\n")], { type: "text/csv;charset=utf-8" });
    downloadBlob(blob, "employee-records.csv");
    toast(`تم تصدير ${records.length} سجل كملف CSV`);
  }

  function csvCell(value) {
    const escaped = text(value).replace(/"/g, '""');
    return `"${escaped}"`;
  }

  function downloadBlob(blob, name) {
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = name;
    link.click();
    setTimeout(() => URL.revokeObjectURL(url), 500);
  }

  function colToIndex(ref) {
    let index = 0;
    for (const char of ref.toUpperCase()) index = index * 26 + char.charCodeAt(0) - 64;
    return index - 1;
  }

  async function importXlsx(file) {
    if (!window.JSZip) {
      toast("تعذر تحميل مكتبة قراءة ملفات Excel");
      return;
    }
    try {
      toast("جارٍ قراءة ملف الاستمارة...");
      const zip = await JSZip.loadAsync(file);
      const shared = [];
      const sharedFile = zip.file("xl/sharedStrings.xml");
      if (sharedFile) {
        const doc = new DOMParser().parseFromString(await sharedFile.async("string"), "application/xml");
        [...doc.getElementsByTagName("si")].forEach(si => shared.push([...si.getElementsByTagName("t")].map(t => t.textContent || "").join("")));
      }
      const sheetName = Object.keys(zip.files).find(name => /^xl\/worksheets\/sheet\d+\.xml$/.test(name));
      if (!sheetName) throw new Error("لم يتم العثور على ورقة عمل");
      const doc = new DOMParser().parseFromString(await zip.file(sheetName).async("string"), "application/xml");
      const rows = [];
      let maxCols = 0;
      [...doc.getElementsByTagName("row")].forEach(row => {
        const arr = [];
        [...row.getElementsByTagName("c")].forEach(cell => {
          const ref = cell.getAttribute("r") || "";
          const match = ref.match(/^([A-Z]+)/);
          const index = match ? colToIndex(match[1]) : arr.length;
          const type = cell.getAttribute("t") || "";
          let value = "";
          if (type === "s") {
            const v = cell.getElementsByTagName("v")[0];
            if (v) value = shared[Number(v.textContent)] || "";
          } else if (type === "inlineStr") {
            value = [...cell.getElementsByTagName("t")].map(t => t.textContent || "").join("");
          } else {
            const v = cell.getElementsByTagName("v")[0];
            if (v) value = v.textContent || "";
          }
          arr[index] = value;
          maxCols = Math.max(maxCols, index + 1);
        });
        rows.push(arr);
      });
      const fixed = rows.map(row => {
        const result = new Array(maxCols).fill("");
        row.forEach((value, index) => result[index] = value == null ? "" : String(value));
        return result;
      });
      if (fixed.length < 2) throw new Error("الملف لا يحتوي على بيانات");
      const headers = fixed[0].map((header, index) => header || `عمود ${index + 1}`);
      const records = fixed.slice(1).filter(row => row.some(text)).map((row, index) => {
        const record = { _row: index + 2 };
        headers.forEach((header, index) => record[header] = text(row[index]));
        return record;
      });
      state.records = records;
      state.headers = headers;
      state.sourceName = file.name;
      state.notes = [];
      state.page = 1;
      state.query = "";
      state.region = "";
      state.unit = "";
      state.status = "";
      $("#globalSearch").value = "";
      populateFilters();
      renderOverview();
      renderEmployees();
      renderNotes();
      switchView("overview");
      toast(`تم استيراد ${records.length} سجل من ${file.name}`);
    } catch (error) {
      toast(error.message || "تعذر قراءة ملف Excel");
    }
  }

  $$(".nav-item").forEach(button => button.addEventListener("click", () => switchView(button.dataset.view)));
  $$("[data-view-target]").forEach(button => button.addEventListener("click", () => switchView(button.dataset.viewTarget)));
  $("#menuButton").addEventListener("click", () => $("#sidebar").classList.toggle("open"));
  $("#uploadButton").addEventListener("click", () => $("#fileInput").click());
  $("#fileInput").addEventListener("change", event => {
    const file = event.target.files[0];
    if (file) importXlsx(file);
    event.target.value = "";
  });
  $("#exportButton").addEventListener("click", () => {
    const menu = confirm("اضغط موافق لتصدير CSV، أو إلغاء لتصدير JSON");
    exportData(menu ? "csv" : "json");
  });
  $("#themeButton").addEventListener("click", () => document.body.classList.toggle("dark"));
  $("#globalSearch").addEventListener("input", event => {
    state.query = text(event.target.value);
    state.page = 1;
    renderEmployees();
  });
  $("#regionFilter").addEventListener("change", event => { state.region = event.target.value; state.page = 1; renderEmployees(); });
  $("#unitFilter").addEventListener("change", event => { state.unit = event.target.value; state.page = 1; renderEmployees(); });
  $("#statusFilter").addEventListener("change", event => { state.status = event.target.value; state.page = 1; renderEmployees(); });
  $("#clearFilters").addEventListener("click", () => {
    state.region = ""; state.unit = ""; state.status = ""; state.query = ""; state.page = 1;
    $("#regionFilter").value = ""; $("#unitFilter").value = ""; $("#statusFilter").value = ""; $("#globalSearch").value = "";
    renderEmployees();
  });
  document.addEventListener("click", event => {
    const pageButton = event.target.closest("[data-page]");
    if (pageButton && !pageButton.disabled) { state.page = Number(pageButton.dataset.page); renderEmployees(); }
    const row = event.target.closest("tr[data-row]");
    if (row) openDrawer(row.dataset.row);
  });
  $("#closeDrawer").addEventListener("click", closeDrawer);
  $("#drawerBackdrop").addEventListener("click", closeDrawer);
  document.addEventListener("keydown", event => {
    if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === "k") {
      event.preventDefault();
      $("#globalSearch").focus();
    }
    if (event.key === "Escape") closeDrawer();
  });

  populateFilters();
  renderOverview();
  renderEmployees();
  renderNotes();
})();
