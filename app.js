(function () {
  'use strict';

  const $ = (id) => document.getElementById(id);
  const ADMIN_DEFS = window.SmartReportsCore.ADMIN_DEFS;
  const MONTH_NAMES = window.SmartReportsCore.MONTH_NAMES;
  let selectedFiles = [];
  let records = [];
  let fileErrors = [];
  let filteredRecords = [];

  const numberFmt = new Intl.NumberFormat('en-US', { maximumFractionDigits: 2 });

  function formatNumber(value) {
    return value == null ? '—' : numberFmt.format(value);
  }

  function formatCurrency(value) {
    return value == null ? '—' : numberFmt.format(value);
  }

  function safeText(value) {
    return String(value == null ? '' : value).replace(/[&<>"']/g, (ch) => ({
      '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
    })[ch]);
  }

  function setStatus(message) {
    $('processStatus').textContent = message;
  }

  function checkLibrary() {
    const ok = !!(window.XLSX && window.XLSX.version && window.XLSX.utils && window.XLSX.read);
    $('libraryStatus').textContent = ok ? `مكتبة Excel جاهزة — الإصدار ${window.XLSX.version}` : 'مكتبة Excel غير محملة؛ ضعي xlsx.full.min.js بجوار index.html';
    $('libraryStatus').style.color = ok ? '#2f6f58' : '#a9433c';
    $('processBtn').disabled = !ok || selectedFiles.length === 0;
    return ok;
  }

  function handleFiles(fileList) {
    selectedFiles = Array.from(fileList || []).filter(file => /\.(xlsx|xls)$/i.test(file.name));
    $('dashboard').style.display = 'none';
    $('fileCount').textContent = selectedFiles.length ? `${selectedFiles.length} ملف Excel مختار` : 'لم يتم اختيار ملفات';
    const preview = selectedFiles.slice(0, 3).map(file => file.name).join('، ');
    $('fileNamesHint').textContent = selectedFiles.length > 3 ? `${preview} ... و${selectedFiles.length - 3} ملفات أخرى` : (preview || 'اختاري الملفات بعد فك ضغط الأرشيف');
    setStatus(selectedFiles.length ? 'جاهزة للتحليل. اضغطي «تحليل الملفات وإعداد التقرير».' : 'لم يتم اختيار ملفات.');
    $('errorBox').style.display = 'none';
    checkLibrary();
  }

  function clearAll() {
    selectedFiles = [];
    records = [];
    fileErrors = [];
    $('excelFiles').value = '';
    $('fileCount').textContent = 'لم يتم اختيار ملفات';
    $('fileNamesHint').textContent = 'اختاري الملفات بعد فك ضغط الأرشيف';
    $('dashboard').style.display = 'none';
    $('errorBox').style.display = 'none';
    setStatus('تم مسح الاختيار والنتائج من الصفحة.');
    checkLibrary();
  }

  async function parseOneFile(file) {
    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: 'array', cellStyles: false, dense: false });
    return window.SmartReportsCore.parseWorkbook(workbook, file.name);
  }

  async function processFiles() {
    if (!checkLibrary()) {
      showError('مكتبة Excel غير محملة. تأكدي من وجود xlsx.full.min.js بجوار index.html.');
      return;
    }
    if (!selectedFiles.length) return;

    $('processBtn').disabled = true;
    $('dashboard').style.display = 'none';
    $('errorBox').style.display = 'none';
    records = [];
    fileErrors = [];

    for (let i = 0; i < selectedFiles.length; i++) {
      const file = selectedFiles[i];
      setStatus(`جارٍ تحليل الملف ${i + 1} من ${selectedFiles.length}: ${file.name}`);
      try {
        const parsed = await parseOneFile(file);
        records.push(parsed);
      } catch (error) {
        fileErrors.push({ fileName: file.name, message: error && error.message ? error.message : 'تعذر قراءة الملف' });
      }
    }

    const unique = getUniqueRecords();
    setStatus(`انتهى التحليل: تمت قراءة ${records.length} ملفًا بنجاح، وتم ربط ${unique.length} إدارة من أصل 32.`);
    if (fileErrors.length) {
      showError(fileErrors.map(e => `${e.fileName}: ${e.message}`).join('\n'));
    }
    $('dashboard').style.display = records.length ? 'block' : 'none';
    if (records.length) renderDashboard();
    $('processBtn').disabled = false;
  }

  function showError(message) {
    const box = $('errorBox');
    box.textContent = message;
    box.style.whiteSpace = 'pre-line';
    box.style.display = 'block';
  }

  function getUniqueRecords() {
    const groups = new Map();
    records.forEach(record => {
      record.duplicate = false;
      record.duplicateOf = null;
      if (!record.adminId) return;
      if (!groups.has(record.adminId)) groups.set(record.adminId, []);
      groups.get(record.adminId).push(record);
    });
    const result = [];
    groups.forEach(group => {
      if (group.length === 1) result.push(group[0]);
      else group.forEach(record => {
        record.duplicate = true;
        record.duplicateOf = group.filter(other => other !== record).map(other => other.fileName).join('، ');
      });
    });
    result.sort((a, b) => ADMIN_DEFS.findIndex(x => x.id === a.adminId) - ADMIN_DEFS.findIndex(x => x.id === b.adminId));
    return result;
  }

  function getMetrics() {
    const unique = getUniqueRecords();
    const sumField = (field, child) => {
      const values = unique.map(record => record[field] && record[field][child]).filter(value => value != null && Number.isFinite(value));
      return { value: values.reduce((sum, value) => sum + value, 0), covered: values.length };
    };
    const garbage = sumField('cumulative', 'garbage');
    const sewage = sumField('cumulative', 'sewage');
    const collectionsGarbage = sumField('collections', 'garbage');
    const collectionsSewage = sumField('collections', 'sewage');
    // Empty collection cells/amounts are zero by the user's approved reporting rule.
    const collectionCovered = unique.length;
    const collectionPartial = 0;
    const collectionAvailable = unique.length;
    const collectionMissing = 0;
    const collectionTotal = collectionsGarbage.value + collectionsSewage.value;
    const collectionFullTotal = collectionTotal;
    const months = Array.from(new Set(unique.flatMap(record => Object.keys(record.monthly || {}).map(Number)))).sort((a, b) => a - b);
    const monthly = months.map(month => {
      let g = 0, s = 0, gc = 0, sc = 0;
      unique.forEach(record => {
        const item = record.monthly && record.monthly[month];
        if (!item) return;
        if (item.garbage != null) { g += item.garbage; gc++; }
        if (item.sewage != null) { s += item.sewage; sc++; }
      });
      const covered = unique.filter(record => record.monthly && record.monthly[month] &&
        (record.monthly[month].garbage != null || record.monthly[month].sewage != null)).length;
      return { month, garbage: gc ? g : null, sewage: sc ? s : null, total: (gc || sc) ? g + s : null, covered, garbageCovered: gc, sewageCovered: sc };
    });
    return {
      unique,
      adminCount: unique.length,
      garbage,
      sewage,
      pollution: garbage.value + sewage.value,
      pollutionCovered: Math.min(garbage.covered, sewage.covered),
      collectionsGarbage,
      collectionsSewage,
      collections: { value: collectionTotal, covered: collectionCovered, partial: collectionPartial, missing: collectionMissing, available: collectionAvailable, fullTotal: collectionCovered ? collectionFullTotal : null },
      months,
      monthly
    };
  }

  function recordStatus(record) {
    const hasCumulative = record.cumulative && record.cumulative.garbage != null && record.cumulative.sewage != null;
    const duplicate = !!record.duplicate;
    if (duplicate) return { text: 'ملف مكرر للإدارة', className: 'pill-missing' };
    if (!hasCumulative || record.warnings.length) return { text: 'بيانات جزئية', className: 'pill-review' };
    return { text: 'مكتمل', className: 'pill-ok' };
  }

  function renderDashboard() {
    const metrics = getMetrics();
    const period = $('periodDate').value;
    $('reportPeriodLabel').textContent = period ? `التقرير حتى ${new Date(`${period}T12:00:00`).toLocaleDateString('ar-EG', { day: 'numeric', month: 'long', year: 'numeric' })}` : 'الفترة غير محددة';
    $('kpiAdmins').textContent = `${metrics.adminCount} / 32`;
    $('kpiAdminsFoot').textContent = `${Math.max(0, 32 - metrics.adminCount)} إدارة غير ممثلة بملف مطابق`;
    $('kpiGarbage').textContent = formatNumber(metrics.garbage.covered ? metrics.garbage.value : null);
    $('kpiGarbageFoot').textContent = `متاح من ${metrics.garbage.covered} إدارة`;
    $('kpiSewage').textContent = formatNumber(metrics.sewage.covered ? metrics.sewage.value : null);
    $('kpiSewageFoot').textContent = `متاح من ${metrics.sewage.covered} إدارة`;
    $('kpiCollections').textContent = formatCurrency(metrics.collections.value);
    $('kpiCollectionsFoot').textContent = 'جنيه مصري — الخانات الخالية في المتحصلات محسوبة صفرًا';

    renderMonthlyCharts(metrics);
    renderAdminTable(metrics);
    renderQuality(metrics);
    renderInfographic(metrics);
  }

  function renderMonthlyCharts(metrics) {
    const monthly = metrics.monthly;
    const monthLabels = monthly.map(item => MONTH_NAMES[item.month] || String(item.month));
    const totalData = monthly.map(item => ({ label: item.month, value: item.total, covered: item.covered }));
    $('monthlyTotalChart').innerHTML = drawColumnChart(totalData, '#4c8068', 'إجمالي المحاضر');
    $('monthlyComparisonChart').innerHTML = drawGroupedChart(monthly);
    $('monthlyTotalNote').textContent = monthly.map(item => `${MONTH_NAMES[item.month] || item.month}: مخلفات ${item.garbageCovered} إدارة / صرف صحي ${item.sewageCovered} إدارة`).join(' • ');
    $('monthlyComparisonNote').textContent = 'كل سلسلة تجمع الإدارات التي يتوفر لها بيانها فقط؛ العمود أو القيمة غير المتاحة لا تُعامل كصفر.';
  }

  function drawColumnChart(data, color, label) {
    const w = 640, h = 215, left = 42, right = 14, top = 16, bottom = 178;
    const vals = data.map(d => d.value).filter(v => v != null);
    if (!vals.length) return '<div class="subtle">لا توجد بيانات شهرية قابلة للرسم.</div>';
    const max = Math.max(1, ...vals) * 1.13;
    const chartW = w - left - right, chartH = bottom - top;
    const group = chartW / data.length;
    let svg = `<svg viewBox="0 0 ${w} ${h}" role="img" aria-label="${label}">`;
    for (let i = 0; i <= 4; i++) {
      const y = top + chartH * i / 4;
      svg += `<line x1="${left}" y1="${y}" x2="${w - right}" y2="${y}" stroke="#e7ece8" stroke-width="1"/>`;
    }
    data.forEach((d, i) => {
      const barW = Math.min(44, group * .46);
      const x = left + i * group + (group - barW) / 2;
      if (d.value != null) {
        const bh = d.value / max * chartH;
        const y = bottom - bh;
        svg += `<rect x="${x}" y="${y}" width="${barW}" height="${Math.max(1,bh)}" rx="5" fill="${color}"/>`;
        svg += `<text x="${x + barW/2}" y="${Math.max(12,y-6)}" text-anchor="middle" font-size="10" fill="#43554b">${safeText(formatNumber(d.value))}</text>`;
      } else {
        svg += `<text x="${x + barW/2}" y="${bottom - 10}" text-anchor="middle" font-size="10" fill="#98a39d">—</text>`;
      }
      svg += `<text x="${left + i*group + group/2}" y="199" text-anchor="middle" font-size="11" fill="#5f6d65">${safeText(MONTH_NAMES[d.label] || d.label)}</text>`;
    });
    svg += '</svg>';
    return svg;
  }

  function drawGroupedChart(monthly) {
    const w = 640, h = 215, left = 28, right = 14, top = 18, bottom = 178;
    const values = monthly.flatMap(item => [item.garbage, item.sewage]).filter(v => v != null);
    if (!values.length) return '<div class="subtle">لا توجد بيانات شهرية قابلة للرسم.</div>';
    const max = Math.max(1, ...values) * 1.14;
    const chartW = w - left - right, chartH = bottom - top;
    const group = chartW / monthly.length;
    let svg = `<svg viewBox="0 0 ${w} ${h}" role="img" aria-label="مقارنة شهرية بين المخلفات والصرف الصحي">`;
    for (let i = 0; i <= 4; i++) {
      const y = top + chartH * i / 4;
      svg += `<line x1="${left}" y1="${y}" x2="${w-right}" y2="${y}" stroke="#e7ece8"/>`;
    }
    monthly.forEach((d, i) => {
      const bw = Math.min(21, group * .24);
      const start = left + i * group + group / 2 - bw - 2;
      [[d.garbage, '#3d8065', start], [d.sewage, '#d1a24a', start + bw + 4]].forEach(([val, color, x]) => {
        if (val == null) return;
        const bh = val / max * chartH;
        svg += `<rect x="${x}" y="${bottom - bh}" width="${bw}" height="${Math.max(1,bh)}" rx="3" fill="${color}"/>`;
      });
      svg += `<text x="${left + i*group + group/2}" y="199" text-anchor="middle" font-size="11" fill="#5f6d65">${safeText(MONTH_NAMES[d.month] || d.month)}</text>`;
    });
    svg += '</svg>';
    return svg;
  }

  function renderAdminTable(metrics) {
    const search = normalizeForSearch($('adminSearch').value);
    const rankedRows = [...metrics.unique].sort((a, b) => {
      const totalA = (a.cumulative.garbage ?? 0) + (a.cumulative.sewage ?? 0);
      const totalB = (b.cumulative.garbage ?? 0) + (b.cumulative.sewage ?? 0);
      return totalB - totalA || (b.cumulative.garbage ?? -1) - (a.cumulative.garbage ?? -1);
    });
    const rows = rankedRows.filter(record => !search || normalizeForSearch(record.adminName).includes(search));
    filteredRecords = rows;
    const body = $('adminTableBody');
    body.innerHTML = '';
    rows.forEach((record, index) => {
      const status = recordStatus(record);
      const g = record.cumulative.garbage;
      const s = record.cumulative.sewage;
      const c = (record.collections.garbage || 0) + (record.collections.sewage || 0);
      const tr = document.createElement('tr');
      tr.innerHTML = `<td class="num">${index + 1}</td>
        <td>${safeText(record.adminName)}</td><td class="num">${formatNumber(g)}</td><td class="num">${formatNumber(s)}</td>
        <td class="num total-chip">${g != null && s != null ? formatNumber(g + s) : formatNumber((g ?? 0) + (s ?? 0)) + '*'}</td><td class="num">${formatCurrency(c)}</td>
        <td><span class="status-pill ${status.className}">${status.text}</span></td>`;
      body.appendChild(tr);
    });
    const totalG = metrics.garbage.value;
    const totalS = metrics.sewage.value;
    const totalPollution = metrics.garbage.covered && metrics.sewage.covered ? totalG + totalS : null;
    $('adminTableFoot').innerHTML = `<tr><th colspan="2">إجمالي القيم المتاحة</th><th class="num">${metrics.garbage.covered ? formatNumber(totalG) : '—'}</th><th class="num">${metrics.sewage.covered ? formatNumber(totalS) : '—'}</th><th class="num">${formatNumber(totalPollution)}</th><th class="num">${formatCurrency(metrics.collections.value)}</th><th></th></tr>`;
  }

  function normalizeForSearch(value) {
    return window.SmartReportsCore.normalizeText(value);
  }

  function renderQuality(metrics) {
    const matched = metrics.unique.length;
    const missingNames = ADMIN_DEFS.filter(admin => !metrics.unique.some(record => record.adminId === admin.id)).map(admin => admin.name);
    const reviewRecords = records.filter(record => record.warnings.length || record.duplicate || !record.adminId);
    const completeCount = metrics.unique.filter(record => recordStatus(record).text === 'مكتمل').length;
    $('qualityComplete').textContent = completeCount;
    $('qualityReview').textContent = reviewRecords.length + fileErrors.length;
    $('qualityMissing').textContent = 32 - matched;

    const list = [];
    if (missingNames.length) list.push(`الإدارات غير المحملة أو غير المطابقة: ${missingNames.join('، ')}`);
    if (records.some(r => r.duplicate)) list.push('توجد ملفات مكررة لإدارة واحدة؛ لم يتم احتساب أي ملف من مجموعة التكرار حتى لا تُحتسب الأرقام مرتين.');
    if (records.some(r => r.reconciliation && (Math.abs(r.reconciliation.garbageDifference) > 0.000001 || Math.abs(r.reconciliation.sewageDifference) > 0.000001))) {
      list.push('بعض الإدارات بها فرق بين مجموع الأشهر والإجمالي التراكمي. هذا مؤشر مراجعة وليس حكمًا تلقائيًا بوجود خطأ؛ لأن تاريخ بداية التراكمي قد يختلف عن بداية شهر يونيو.');
    }
    if (records.some(r => r.monthsPresent.length < 6)) list.push('بعض ملفات الإدارات لا تحتوي على أعمدة جميع الأشهر؛ تظل الإدارة ضمن التقرير، وتُعرض المقارنة الشهرية وفق الأعمدة الموجودة فعليًا فقط.');
    if (records.some(r => r.collections && (r.collections.garbageSource.includes('blank-collection-as-zero') || r.collections.sewageSource.includes('blank-collection-as-zero') || r.collections.garbageSource.includes('missing-collection-column-as-zero') || r.collections.sewageSource.includes('missing-collection-column-as-zero')))) list.push('تم احتساب خانات المتحصلات الخالية أو غير المسجلة بصفر وفق قاعدة العمل المعتمدة.');
    if (fileErrors.length) list.push(`تعذر تحليل ${fileErrors.length} ملفًا؛ راجعي رسالة الخطأ أعلى الصفحة.`);
    $('qualityList').innerHTML = list.length ? list.map(item => `<li>${safeText(item)}</li>`).join('') : '<li>لم تظهر ملاحظات بنيوية أساسية في الملفات التي تم تحليلها.</li>';

    const audit = $('auditTableBody');
    audit.innerHTML = '';
    records.forEach(record => {
      const tr = document.createElement('tr');
      const adminCell = record.adminId
        ? safeText(record.adminName) + (record.duplicate ? ' — مكرر' : '')
        : `<select data-map-file="${safeText(record.fileName)}"><option value="">اختاري الإدارة</option>${ADMIN_DEFS.map(a => `<option value="${a.id}">${safeText(a.name)}</option>`).join('')}</select>`;
      const source = [record.cumulative.garbageSource, record.cumulative.sewageSource].filter(Boolean).join(' / ');
      const sourceText = source.includes('detail-sum') ? 'جمع صفوف التفاصيل' : (source.includes('total-row') ? 'صف الإجمالي' : 'غير متاح');
      const notes = record.warnings.length ? record.warnings.join('؛ ') : (record.duplicate ? `مكرر من ${record.duplicateOf}` : 'لا توجد ملاحظات');
      tr.innerHTML = `<td>${safeText(record.fileName)}</td><td>${adminCell}</td><td class="num">${record.headerRow}</td><td>${record.monthsPresent.join('، ') || '—'}</td><td>${sourceText}</td><td>${safeText(notes)}</td>`;
      audit.appendChild(tr);
    });
  }

  function getPeriodText() {
    const value = $('periodDate').value;
    if (!value) return 'الفترة غير محددة';
    const date = new Date(`${value}T12:00:00`);
    return date.toLocaleDateString('ar-EG', { day: 'numeric', month: 'long', year: 'numeric' });
  }

  function svgText(x, y, content, size, color, anchor = 'end', weight = 400) {
    // SVG start/end are relative to the writing direction; swap them so callers
    // can use the familiar visual meaning: end = right aligned, start = left aligned.
    const visualAnchor = anchor === 'end' ? 'start' : (anchor === 'start' ? 'end' : 'middle');
    return `<text x="${x}" y="${y}" text-anchor="${visualAnchor}" direction="rtl" unicode-bidi="plaintext" font-family="Segoe UI,Tahoma,Arial,Noto Sans Arabic,sans-serif" font-size="${size}" font-weight="${weight}" fill="${color}">${safeText(content)}</text>`;
  }

  function shortAdminName(value) {
    return String(value || '')
      .replace(/^الإدارة العامة لرى\s*/, '')
      .replace(/^الإدارة العامة لري\s*/, '')
      .replace(/^الإدارة العامة\s*/, '')
      .trim();
  }

  function renderInfographic(metrics) {
    // 16:9 executive infographic. SVG remains vector; PNG export renders at 2x.
    const w = 2560, h = 1440;
    const c = {
      navy: '#143B5D', navyDeep: '#102F4A', blue: '#1E6AA8', blue2: '#3B8BC4',
      teal: '#079E91', teal2: '#3DB8A8', amber: '#D8902F', ink: '#1D3447',
      muted: '#607585', line: '#D8E3EA', paper: '#F2F6F8', white: '#FFFFFF',
      paleBlue: '#EAF3FA', paleTeal: '#E8F6F3', paleAmber: '#FFF4E4', paleNavy: '#EDF1F7'
    };
    const unique = metrics.unique || [];
    const ranked = unique.map(record => {
      const garbage = record.cumulative?.garbage ?? null;
      const sewage = record.cumulative?.sewage ?? null;
      const known = (garbage == null ? 0 : garbage) + (sewage == null ? 0 : sewage);
      return {
        record, garbage, sewage, known,
        partial: garbage == null || sewage == null,
        total: garbage != null && sewage != null ? garbage + sewage : null
      };
    }).sort((a, b) =>
      b.known - a.known ||
      (b.garbage ?? -1) - (a.garbage ?? -1) ||
      (b.sewage ?? -1) - (a.sewage ?? -1) ||
      shortAdminName(a.record.adminName).localeCompare(shortAdminName(b.record.adminName), 'ar')
    );

    const active = ranked.filter(x => x.known > 0).length;
    const noCases = ranked.filter(x => x.garbage === 0 && x.sewage === 0).length;
    const incomplete = ranked.filter(x => x.partial).length;
    const topFive = ranked.slice(0, 5);
    const leader = ranked.find(x => x.known > 0) || null;
    const totalKnownCases = (metrics.garbage?.value || 0) + (metrics.sewage?.value || 0);
    const leaderShare = leader && totalKnownCases > 0 ? leader.known / totalKnownCases * 100 : 0;
    const maxTotal = Math.max(1, ...ranked.map(x => x.known));

    const pieces = [
      `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}" role="img" aria-label="الإنفوجرافيك التنفيذي لمحاضر المخلفات والصرف الصحي">`,
      `<defs>
        <linearGradient id="mwriHeader" x1="0" y1="0" x2="1" y2="0"><stop offset="0" stop-color="#123B61"/><stop offset="1" stop-color="#087F83"/></linearGradient>
        <linearGradient id="mwriGarbage" x1="0" y1="0" x2="1" y2="0"><stop offset="0" stop-color="#155B93"/><stop offset="1" stop-color="#388BC2"/></linearGradient>
        <linearGradient id="mwriSewage" x1="0" y1="0" x2="1" y2="0"><stop offset="0" stop-color="#078A80"/><stop offset="1" stop-color="#31B7A5"/></linearGradient>
        <filter id="mwriShadow" x="-10%" y="-10%" width="120%" height="130%"><feDropShadow dx="0" dy="3" stdDeviation="6" flood-color="#153B55" flood-opacity=".08"/></filter>
      </defs>`,
      `<rect width="${w}" height="${h}" fill="${c.paper}"/>`,
      `<rect x="0" y="0" width="${w}" height="150" fill="url(#mwriHeader)"/>`,
      `<circle cx="112" cy="75" r="46" fill="#FFFFFF" opacity=".12"/>`,
      `<path d="M112 34 C92 61 80 77 80 94a32 32 0 0 0 64 0c0-17-12-33-32-60Z" fill="none" stroke="#FFFFFF" stroke-width="5"/>`,
      `<path d="M93 96c8 10 20 14 34 9" fill="none" stroke="#8CE1D0" stroke-width="4" stroke-linecap="round"/>`,
      svgText(2490, 48, 'وزارة الموارد المائية والري', 20, '#D9EEF0'),
      svgText(2490, 94, 'تقرير المحاضر المحررة بإلقاء القمامة والمخلفات والصرف الصحي', 37, '#FFFFFF', 'end', 800),
      svgText(2490, 128, 'داخل المجاري المائية أو على الجسور — منذ صدور المنشور الوزاري حتى ' + getPeriodText(), 18, '#E2F2F1'),
      svgText(205, 66, 'لوحة المؤشرات التنفيذية', 18, '#E5F4F4', 'start', 700),
      svgText(205, 104, `${metrics.adminCount} / 32`, 31, '#FFFFFF', 'start', 800),
      svgText(205, 129, 'إدارة تم تحليلها', 15, '#E5F4F4', 'start')
    ];

    // Four executive indicators, in the same order as the official summary.
    const cards = [
      { label: 'عدد الإدارات', value: `${metrics.adminCount} / 32`, note: 'إدارة تم تحليل ملفاتها', fill: c.paleNavy, accent: c.navy },
      { label: 'إجمالي محاضر إلقاء المخلفات', value: `${formatNumber(metrics.garbage.value)}${metrics.garbage.covered < metrics.adminCount ? '*' : ''}`, note: `القيمة متاحة من ${metrics.garbage.covered} إدارة`, fill: c.paleBlue, accent: c.blue },
      { label: 'إجمالي محاضر الصرف الصحي', value: `${formatNumber(metrics.sewage.value)}${metrics.sewage.covered < metrics.adminCount ? '*' : ''}`, note: `القيمة متاحة من ${metrics.sewage.covered} إدارة`, fill: c.paleTeal, accent: c.teal },
      { label: 'إجمالي المتحصلات', value: formatCurrency(metrics.collections.value), note: 'جنيه مصري — الخانات الخالية محسوبة صفرًا', fill: c.paleAmber, accent: c.amber }
    ];
    const cardX = 45, cardY = 170, cardW = 600, cardH = 135, cardGap = 20;
    cards.forEach((card, i) => {
      const x = cardX + i * (cardW + cardGap);
      pieces.push(`<rect x="${x}" y="${cardY}" width="${cardW}" height="${cardH}" rx="16" fill="${card.fill}" stroke="#DCE6EC" filter="url(#mwriShadow)"/>`);
      pieces.push(`<rect x="${x + cardW - 8}" y="${cardY + 17}" width="6" height="${cardH - 34}" rx="3" fill="${card.accent}"/>`);
      pieces.push(svgText(x + cardW - 25, cardY + 33, card.label, 19, c.muted, 'end', 700));
      pieces.push(svgText(x + cardW - 25, cardY + 83, card.value, card.value.length > 13 ? 31 : 38, card.accent, 'end', 800));
      pieces.push(svgText(x + cardW - 25, cardY + 113, card.note, 13, c.muted));
    });

    // Main chart: every administration is ranked high-to-low by available cumulative total.
    const chart = { x: 45, y: 330, w: 1710, h: 1060 };
    pieces.push(`<rect x="${chart.x}" y="${chart.y}" width="${chart.w}" height="${chart.h}" rx="18" fill="${c.white}" stroke="${c.line}" filter="url(#mwriShadow)"/>`);
    pieces.push(svgText(chart.x + chart.w - 28, chart.y + 43, 'ترتيب الإدارات تنازليًا حسب إجمالي المحاضر', 25, c.ink, 'end', 800));
    pieces.push(svgText(chart.x + chart.w - 28, chart.y + 72, 'المجموع = المخلفات + الصرف الصحي؛ الترتيب وفق القيم التراكمية المتاحة', 14, c.muted));

    // Legend
    const legendY = chart.y + 103;
    pieces.push(`<rect x="${chart.x + chart.w - 218}" y="${legendY - 13}" width="14" height="14" rx="3" fill="${c.blue}"/>`);
    pieces.push(svgText(chart.x + chart.w - 230, legendY, 'المخلفات', 14, c.muted));
    pieces.push(`<rect x="${chart.x + chart.w - 350}" y="${legendY - 13}" width="14" height="14" rx="3" fill="${c.teal}"/>`);
    pieces.push(svgText(chart.x + chart.w - 362, legendY, 'الصرف الصحي', 14, c.muted));

    const labelX = chart.x + 380;
    const barX = chart.x + 405;
    const barW = 1055;
    const rowTop = chart.y + 145;
    const rowH = 27;
    const barH = 17;
    const gridBottom = rowTop + rowH * ranked.length - 3;
    for (let i = 0; i <= 4; i++) {
      const x = barX + barW * i / 4;
      pieces.push(`<line x1="${x}" y1="${rowTop - 20}" x2="${x}" y2="${gridBottom}" stroke="#E3EAF0" stroke-width="1.5"/>`);
      pieces.push(svgText(x, rowTop - 27, formatNumber(maxTotal * i / 4), 12, '#7B8D9A', 'middle'));
    }

    ranked.forEach((item, i) => {
      const y = rowTop + i * rowH;
      if (i % 2 === 0) pieces.push(`<rect x="${chart.x + 12}" y="${y - 2}" width="${chart.w - 24}" height="${rowH}" rx="4" fill="#F6F9FB"/>`);
      const name = shortAdminName(item.record.adminName);
      pieces.push(svgText(labelX, y + 18, `${i + 1}. ${name}`, 17, i < 5 ? '#173F62' : '#405868', 'end', i < 5 ? 750 : 500));
      const garbageWidth = item.garbage == null ? 0 : (item.garbage / maxTotal) * barW;
      const sewageWidth = item.sewage == null ? 0 : (item.sewage / maxTotal) * barW;
      let cursor = barX;
      if (garbageWidth > 0) {
        pieces.push(`<rect x="${cursor}" y="${y + 3}" width="${Math.max(1.5, garbageWidth)}" height="${barH}" rx="3" fill="url(#mwriGarbage)"/>`);
        cursor += garbageWidth;
      }
      if (sewageWidth > 0) {
        pieces.push(`<rect x="${cursor}" y="${y + 3}" width="${Math.max(1.5, sewageWidth)}" height="${barH}" rx="3" fill="url(#mwriSewage)"/>`);
        cursor += sewageWidth;
      }
      const totalLabel = item.partial ? `${formatNumber(item.known)}*` : formatNumber(item.known);
      pieces.push(svgText(Math.min(barX + barW + 68, cursor + 12), y + 18, totalLabel, 16, item.partial ? '#A96B18' : c.ink, 'start', i < 5 ? 750 : 550));
    });
    pieces.push(svgText(chart.x + chart.w - 28, chart.y + chart.h - 18, '* أحد رقمي التراكمي غير مسجل؛ الرقم المعروض هو مجموع القيم المتاحة فقط.', 13, '#9A6B24'));

    // Right panel: the activity split, ranked top five, and leading administration.
    const side = { x: 1780, y: 330, w: 735, h: 1060 };
    pieces.push(`<rect x="${side.x}" y="${side.y}" width="${side.w}" height="${side.h}" rx="18" fill="${c.white}" stroke="${c.line}" filter="url(#mwriShadow)"/>`);
    pieces.push(svgText(side.x + side.w - 28, side.y + 43, 'موقف الإدارات', 25, c.ink, 'end', 800));
    pieces.push(svgText(side.x + side.w - 28, side.y + 72, 'من واقع إجمالي المحاضر التراكمي', 14, c.muted));

    const cx = side.x + 145, cy = side.y + 215, radius = 83, stroke = 27;
    const circumference = 2 * Math.PI * radius;
    const denominator = Math.max(1, unique.length);
    const activeLength = active / denominator * circumference;
    const zeroLength = noCases / denominator * circumference;
    pieces.push(`<circle cx="${cx}" cy="${cy}" r="${radius}" fill="none" stroke="#E0E8ED" stroke-width="${stroke}"/>`);
    if (activeLength > 0) pieces.push(`<circle cx="${cx}" cy="${cy}" r="${radius}" fill="none" stroke="${c.teal}" stroke-width="${stroke}" stroke-dasharray="${activeLength} ${circumference-activeLength}" stroke-dashoffset="0" transform="rotate(-90 ${cx} ${cy})"/>`);
    if (zeroLength > 0) pieces.push(`<circle cx="${cx}" cy="${cy}" r="${radius}" fill="none" stroke="#C8D4DC" stroke-width="${stroke}" stroke-dasharray="${zeroLength} ${circumference-zeroLength}" stroke-dashoffset="${-activeLength}" transform="rotate(-90 ${cx} ${cy})"/>`);
    pieces.push(svgText(cx, cy - 3, `${active}`, 31, c.navy, 'middle', 800));
    pieces.push(svgText(cx, cy + 24, `من ${unique.length}`, 14, c.muted, 'middle', 600));

    const infoX = side.x + side.w - 28;
    pieces.push(`<rect x="${side.x + 295}" y="${side.y + 145}" width="15" height="15" rx="3" fill="${c.teal}"/>`);
    pieces.push(svgText(infoX, side.y + 159, `إدارات بها محاضر: ${active} (${(active/denominator*100).toFixed(1)} بالمائة)`, 16, c.ink));
    pieces.push(`<rect x="${side.x + 295}" y="${side.y + 190}" width="15" height="15" rx="3" fill="#C8D4DC"/>`);
    pieces.push(svgText(infoX, side.y + 204, `دون محاضر مسجلة: ${noCases} (${(noCases/denominator*100).toFixed(1)} بالمائة)`, 16, c.ink));
    pieces.push(`<rect x="${side.x + 295}" y="${side.y + 235}" width="15" height="15" rx="3" fill="${c.amber}"/>`);
    pieces.push(svgText(infoX, side.y + 249, `قيم تراكمي جزئية: ${incomplete} إدارة`, 16, c.ink));

    pieces.push(`<line x1="${side.x + 24}" y1="${side.y + 315}" x2="${side.x + side.w - 24}" y2="${side.y + 315}" stroke="${c.line}" stroke-width="1.5"/>`);
    pieces.push(svgText(infoX, side.y + 362, 'أعلى خمس إدارات', 23, c.ink, 'end', 800));
    pieces.push(svgText(infoX, side.y + 389, 'مرتبة تنازليًا حسب القيم المتاحة', 13, c.muted));
    topFive.forEach((item, i) => {
      const y = side.y + 435 + i * 55;
      const fill = i === 0 ? '#E8F3F9' : (i % 2 === 0 ? '#F7FAFC' : '#FFFFFF');
      pieces.push(`<rect x="${side.x + 22}" y="${y - 27}" width="${side.w - 44}" height="45" rx="8" fill="${fill}"/>`);
      pieces.push(`<circle cx="${side.x + side.w - 52}" cy="${y - 5}" r="14" fill="${i === 0 ? c.navy : '#DCE7ED'}"/>`);
      pieces.push(svgText(side.x + side.w - 52, y, String(i + 1), 13, i === 0 ? '#FFFFFF' : c.navy, 'middle', 800));
      pieces.push(svgText(side.x + side.w - 78, y, shortAdminName(item.record.adminName), 16, c.ink, 'end', i === 0 ? 750 : 550));
      pieces.push(svgText(side.x + 75, y, `${formatNumber(item.known)}${item.partial ? '*' : ''}`, 16, item.partial ? '#A96B18' : (i === 0 ? c.blue : c.navy), 'start', 800));
    });

    const leaderY = side.y + 735;
    pieces.push(`<rect x="${side.x + 22}" y="${leaderY}" width="${side.w - 44}" height="245" rx="14" fill="#F0F6F9" stroke="#DDE8EE"/>`);
    pieces.push(svgText(infoX - 8, leaderY + 42, 'الإدارة الأعلى في عدد المحاضر', 17, c.muted));
    pieces.push(svgText(infoX - 8, leaderY + 91, leader ? shortAdminName(leader.record.adminName) : '—', 27, c.navy, 'end', 800));
    pieces.push(svgText(infoX - 8, leaderY + 151, leader ? formatNumber(leader.known) : '—', 39, c.teal, 'end', 800));
    pieces.push(svgText(infoX - 8, leaderY + 186, leader ? `${leaderShare.toFixed(1)}٪ من إجمالي القيم التراكمية المتاحة` : '', 13, c.muted));

    pieces.push(`<line x1="45" y1="1410" x2="2515" y2="1410" stroke="${c.line}" stroke-width="1.5"/>`);
    pieces.push(svgText(2490, 1432, 'ملاحظة: الخانات الخالية في المتحصلات تُحتسب صفرًا. القيم التراكمية غير المسجلة تُعرض بعلامة النجمة ولا تُحسب صفرًا.', 13, c.muted));
    pieces.push(svgText(70, 1432, 'تقرير تنفيذي مولّد من ملفات الإدارات', 12, '#8393A0', 'start'));
    pieces.push('</svg>');
    $('infographicPreview').innerHTML = pieces.join('');
  }
  function setCell(sheet, address, value) {
    if (value == null || !Number.isFinite(Number(value))) {
      if (sheet[address]) { delete sheet[address].v; delete sheet[address].f; }
      return;
    }
    const cell = sheet[address] || {};
    cell.t = 'n';
    cell.v = Number(value);
    delete cell.f;
    sheet[address] = cell;
  }

  function reportDateText() {
    const value = $('periodDate').value;
    if (!value) return '';
    const [year, month, day] = value.split('-');
    return `${day}/${month}/${year}`;
  }

  function exportExcel() {
    if (!records.length) return;
    if (!window.MWRI_TEMPLATE_B64) {
      showError('قالب التقرير النهائي غير موجود داخل حزمة المنظومة.');
      return;
    }
    const metrics = getMetrics();
    const binary = atob(window.MWRI_TEMPLATE_B64);
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
    const wb = XLSX.read(bytes, { type: 'array', cellStyles: true });
    const totalSheet = wb.Sheets.Total || wb.Sheets[wb.SheetNames[0]];
    const map = new Map(metrics.unique.map(record => [record.adminId, record]));

    ADMIN_DEFS.forEach((admin, index) => {
      const record = map.get(admin.id);
      const row = index + 5;
      if (!record) {
        ['C','D','E','F'].forEach(col => setCell(totalSheet, `${col}${row}`, null));
        return;
      }
      const g = record.cumulative.garbage;
      const s = record.cumulative.sewage;
      const c = (record.collections.garbage || 0) + (record.collections.sewage || 0);
      setCell(totalSheet, `C${row}`, g);
      setCell(totalSheet, `D${row}`, s);
      setCell(totalSheet, `E${row}`, g != null && s != null ? g + s : null);
      setCell(totalSheet, `F${row}`, c);
    });

    const totalGarbage = metrics.garbage.covered ? metrics.garbage.value : null;
    const totalSewage = metrics.sewage.covered ? metrics.sewage.value : null;
    setCell(totalSheet, 'C37', totalGarbage);
    setCell(totalSheet, 'D37', totalSewage);
    setCell(totalSheet, 'E37', totalGarbage != null && totalSewage != null ? totalGarbage + totalSewage : null);
    setCell(totalSheet, 'F37', metrics.collections.value);

    if (totalSheet.A3 && totalSheet.A3.v) {
      totalSheet.A3.v = String(totalSheet.A3.v).replace(/حتى\s*\d{1,2}\s*\/\s*\d{1,2}\s*\/\s*\d{4}/, `حتى ${reportDateText()}`);
    }

    const summaryRows = [
      ['المؤشر', 'القيمة', 'التغطية'],
      ['عدد الإدارات التي تم تحليلها', metrics.adminCount, 'من أصل 32'],
      ['إجمالي محاضر إلقاء المخلفات', totalGarbage, `${metrics.garbage.covered} إدارة`],
      ['إجمالي محاضر الصرف الصحي', totalSewage, `${metrics.sewage.covered} إدارة`],
      ['إجمالي محاضر التلوث', totalGarbage != null && totalSewage != null ? totalGarbage + totalSewage : null, 'قمامة + صرف صحي'],
      ['إجمالي المتحصلات (الخانات الفارغة محسوبة صفرًا)', metrics.collections.value, `${metrics.adminCount} إدارة مقروءة`],
      ['قاعدة المتحصلات', 'الخانة الفارغة = صفر', 'جنيه مصري'],
      ['تاريخ التقرير', reportDateText(), '']
    ];
    appendSheet(wb, 'ملخص تنفيذي', summaryRows, [34, 20, 28]);

    const adminRows = [[
      'م', 'الإدارة', 'محاضر المخلفات التراكمي', 'محاضر الصرف الصحي التراكمي', 'إجمالي التلوث',
      'متحصلات المخلفات', 'متحصلات الصرف الصحي', 'إجمالي المتحصلات', 'الملف المصدر', 'صف العناوين', 'صف الإجمالي', 'حالة القراءة'
    ]];
    ADMIN_DEFS.forEach((admin, index) => {
      const record = map.get(admin.id);
      const g = record ? record.cumulative.garbage : null;
      const s = record ? record.cumulative.sewage : null;
      const cg = record ? record.collections.garbage : null;
      const cs = record ? record.collections.sewage : null;
      adminRows.push([
        index + 1, admin.name, g, s, g != null && s != null ? g + s : null,
        cg, cs, cg != null && cs != null ? cg + cs : null,
        record ? record.fileName : 'غير محمل', record ? record.headerRow : null,
        record ? record.totalRow : null, record ? recordStatus(record).text : 'غير محمل'
      ]);
    });
    appendSheet(wb, 'بيانات الإدارات', adminRows, [6, 34, 17, 18, 16, 17, 18, 17, 42, 12, 12, 18]);

    const monthlyRows = [['الشهر', 'محاضر المخلفات', 'محاضر الصرف الصحي', 'الإجمالي الشهري', 'الإدارات التي يتوفر لها بيان', 'من أصل']];
    metrics.monthly.forEach(item => monthlyRows.push([
      MONTH_NAMES[item.month] || item.month, item.garbage, item.sewage, item.total, item.covered, metrics.adminCount
    ]));
    appendSheet(wb, 'التفاصيل الشهرية', monthlyRows, [18, 20, 20, 18, 24, 14]);

    const qaRows = [['اسم الملف', 'الإدارة', 'صف العناوين', 'الأشهر المتاحة', 'مصدر التراكمي', 'مصدر المتحصلات', 'فرق قمامة (الأشهر - التراكمي)', 'فرق صرف صحي (الأشهر - التراكمي)', 'ملاحظات']];
    records.forEach(record => {
      qaRows.push([
        record.fileName, record.adminName || 'غير محددة', record.headerRow, record.monthsPresent.join(', '),
        `${record.cumulative.garbageSource}/${record.cumulative.sewageSource}`,
        `${record.collections.garbageSource}/${record.collections.sewageSource}`,
        record.reconciliation ? record.reconciliation.garbageDifference : null,
        record.reconciliation ? record.reconciliation.sewageDifference : null,
        record.warnings.join('؛ ') || (record.duplicate ? `ملف مكرر من ${record.duplicateOf}` : '')
      ]);
    });
    fileErrors.forEach(error => qaRows.push([error.fileName, 'تعذر التحليل', null, null, null, null, null, null, error.message]));
    appendSheet(wb, 'مراجعة البيانات', qaRows, [44, 32, 12, 20, 28, 28, 24, 24, 72]);

    const datePart = $('periodDate').value || 'بدون-تاريخ';
    XLSX.writeFile(wb, `التقرير_التنفيذي_للمحاضر_${datePart}.xlsx`, { compression: true });
  }

  function appendSheet(wb, name, rows, widths) {
    if (wb.SheetNames.includes(name)) {
      const index = wb.SheetNames.indexOf(name);
      delete wb.Sheets[name];
      wb.SheetNames.splice(index, 1);
    }
    const ws = XLSX.utils.aoa_to_sheet(rows);
    ws['!cols'] = widths.map(width => ({ wch: width }));
    ws['!views'] = [{ state: 'frozen', ySplit: 1 }];
    XLSX.utils.book_append_sheet(wb, ws, name);
  }

  async function exportInfographicPng() {
    const svg = $('infographicPreview').querySelector('svg');
    if (!svg) return;
    const serializer = new XMLSerializer();
    const source = serializer.serializeToString(svg);
    const blob = new Blob([source], { type: 'image/svg+xml;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    try {
      const image = new Image();
      await new Promise((resolve, reject) => {
        image.onload = resolve;
        image.onerror = reject;
        image.src = url;
      });
      const canvas = document.createElement('canvas');
      const viewBox = svg.viewBox && svg.viewBox.baseVal;
      const exportScale = 2;
      canvas.width = viewBox && viewBox.width ? Math.round(viewBox.width * exportScale) : 5120;
      canvas.height = viewBox && viewBox.height ? Math.round(viewBox.height * exportScale) : 2880;
      const context = canvas.getContext('2d');
      context.fillStyle = '#f5f8f6';
      context.fillRect(0, 0, canvas.width, canvas.height);
      context.drawImage(image, 0, 0, canvas.width, canvas.height);
      const png = await new Promise(resolve => canvas.toBlob(resolve, 'image/png'));
      if (!png) throw new Error('تعذر إنشاء صورة PNG');
      const link = document.createElement('a');
      link.href = URL.createObjectURL(png);
      link.download = `الإنفوجرافيك_التنفيذي_${$('periodDate').value || 'التقرير'}.png`;
      link.click();
      setTimeout(() => URL.revokeObjectURL(link.href), 1500);
    } catch (error) {
      showError('تعذر تصدير الإنفوجرافيك كصورة: ' + (error.message || error));
    } finally {
      URL.revokeObjectURL(url);
    }
  }

  $('excelFiles').addEventListener('change', event => handleFiles(event.target.files));
  $('processBtn').addEventListener('click', processFiles);
  $('clearBtn').addEventListener('click', clearAll);
  $('adminSearch').addEventListener('input', () => renderAdminTable(getMetrics()));
  $('showAllRowsBtn').addEventListener('click', () => { $('adminSearch').value = ''; renderAdminTable(getMetrics()); });
  $('exportExcelBtn').addEventListener('click', exportExcel);
  $('exportPngBtn').addEventListener('click', exportInfographicPng);
  $('printBtn').addEventListener('click', () => window.print());
  $('periodDate').addEventListener('change', () => { if (records.length) renderDashboard(); });
  $('loadSampleBtn').addEventListener('click', () => alert('بعد اختيار ملفات الإدارات وتحليلها ستظهر أربعة مؤشرات تنفيذية، ورسم إجمالي المحاضر حسب الشهر، ومقارنة المخلفات والصرف الصحي، وجدول الإدارات، ومراجعة جودة البيانات والإنفوجرافيك. لا تُحمّل المنظومة بيانات تجريبية أو تفترض أرقامًا غير موجودة في ملفاتك.'));

  $('auditTableBody').addEventListener('change', event => {
    const select = event.target.closest('select[data-map-file]');
    if (!select) return;
    const record = records.find(item => item.fileName === select.dataset.mapFile);
    const admin = ADMIN_DEFS.find(item => item.id === select.value);
    if (record && admin) {
      record.adminId = admin.id;
      record.adminName = admin.name;
      record.warnings = record.warnings.filter(w => w !== 'تعذر تحديد اسم الإدارة من اسم الملف وبيانات الورقة');
      renderDashboard();
    }
  });

  const dropzone = $('dropzone');
  ['dragenter', 'dragover'].forEach(type => dropzone.addEventListener(type, event => {
    event.preventDefault(); dropzone.classList.add('drag');
  }));
  ['dragleave', 'drop'].forEach(type => dropzone.addEventListener(type, event => {
    event.preventDefault(); dropzone.classList.remove('drag');
  }));
  dropzone.addEventListener('drop', event => handleFiles(event.dataTransfer.files));

  checkLibrary();
})();
