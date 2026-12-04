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
    const logoExportReady = !!(window.JSZip && window.MWRI_MINISTRY_LOGO_PNG_BASE64);
    $('libraryStatus').textContent = ok
      ? `مكتبة Excel جاهزة — الإصدار ${window.XLSX.version}${logoExportReady ? ' — شعار الإنفوجرافيك وExcel جاهز' : ' — تنبيه: تضمين الشعار في Excel غير جاهز'}`
      : 'مكتبة Excel غير محملة؛ ضعي xlsx.full.min.js بجوار index.html';
    $('libraryStatus').style.color = ok && logoExportReady ? '#2f6f58' : '#a9433c';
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
      // For each detected month, every administration contributes a value:
      // a blank cell or a missing month pair is zero under the approved rule.
      let g = 0, s = 0;
      unique.forEach(record => {
        const item = record.monthly && record.monthly[month];
        g += item && Number.isFinite(item.garbage) ? item.garbage : 0;
        s += item && Number.isFinite(item.sewage) ? item.sewage : 0;
      });
      return {
        month,
        garbage: g,
        sewage: s,
        total: g + s,
        covered: unique.length,
        garbageCovered: unique.length,
        sewageCovered: unique.length
      };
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
    $('monthlyComparisonNote').textContent = 'القيم مأخوذة من صف الإجمالي أسفل الأعمدة. الخانات الفارغة، وكذلك الشهر غير الموجود في ملف إدارة، تُحتسب صفرًا.';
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
      [[d.garbage, '#075B9A', start], [d.sewage, '#7A173E', start + bw + 4]].forEach(([val, color, x]) => {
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
    const allDetectedMonths = [...new Set(records.flatMap(r => r.monthsPresent || []))].sort((a, b) => a - b);
    if (records.some(r => allDetectedMonths.some(month => !(r.monthsPresent || []).includes(month)))) {
      list.push('بعض الملفات لا تحتوي على جميع الأشهر الموجودة في بقية الملفات؛ المنظومة تعرض كل شهر تلقائيًا عند وجود عنوانه، وتحتسب الخانات الفارغة بصفر.');
    }
    const noTotalRowCount = records.filter(r => r.totalRowSource === 'missing-total-row').length;
    if (noTotalRowCount) {
      list.push(noTotalRowCount + ' ملفًا لا يحتوي على صف إجمالي واضح أسفل البيانات؛ لم تجمع المنظومة صفوف التفاصيل بدلًا منه، واحتسبت الخانات الإجمالية غير المتاحة بصفر وفق القاعدة المعتمدة. يُرجى مراجعة هذه الملفات عند اعتماد التقرير.');
    }
    const inferredTotalCount = records.filter(r => r.totalRowSource === 'unlabelled-bottom-total-row').length;
    if (inferredTotalCount) list.push(inferredTotalCount + ' ملفًا تم التعرف على صف الإجمالي فيه من موضعه أسفل البيانات رغم عدم وجود كلمة «الإجمالي».');
    if (records.some(r => r.collections && (r.collections.garbageSource.includes('blank-total-as-zero') || r.collections.sewageSource.includes('blank-total-as-zero') || r.collections.garbageSource.includes('missing-column-as-zero') || r.collections.sewageSource.includes('missing-column-as-zero')))) {
      list.push('تم احتساب خانات المتحصلات الفارغة أو أعمدتها غير الموجودة بصفر وفق قاعدة العمل المعتمدة.');
    }
    list.push('قاعدة القراءة: تستخدم المنظومة القيم المكتوبة في صف الإجمالي أسفل الأعمدة؛ ولا تجمع صفوف المحاضر التفصيلية بدلًا من الإجمالي. أي خانة فارغة في صف الإجمالي تُحتسب صفرًا.');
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
      const sourceText = source.includes('explicit-total-row') ? 'صف الإجمالي' :
        (source.includes('unlabelled-bottom-total-row') ? 'صف ختامي رقمي' :
        (source.includes('single-data-row') ? 'صف البيانات الوحيد' : 'لا يوجد صف إجمالي'));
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
    // Landscape A3 executive infographic: high contrast and readable labels at print size.
    const w = 3200, h = 2263;
    const c = {
      navy: '#123B5D', navyDeep: '#0C2D49',
      blue: '#075B9A', wine: '#7A173E', teal: '#007C72',
      ink: '#172E40', muted: '#506477', line: '#D4DEE7',
      paper: '#F3F6F9', white: '#FFFFFF',
      paleBlue: '#E1EFFB', paleWine: '#F5E7ED',
      paleTeal: '#E1F2EF', paleNavy: '#E4EBF3'
    };
    const unique = metrics.unique || [];
    const ranked = unique.map(record => {
      const garbage = Number(record.cumulative && record.cumulative.garbage) || 0;
      const sewage = Number(record.cumulative && record.cumulative.sewage) || 0;
      return { record, garbage, sewage, total: garbage + sewage };
    }).sort((a, b) =>
      b.total - a.total ||
      b.garbage - a.garbage ||
      b.sewage - a.sewage ||
      shortAdminName(a.record.adminName).localeCompare(shortAdminName(b.record.adminName), 'ar')
    );

    const active = ranked.filter(item => item.total > 0).length;
    const noCases = ranked.length - active;
    const topFive = ranked.slice(0, 5);
    const leader = ranked.find(item => item.total > 0) || null;
    const totalCases = ranked.reduce((sum, item) => sum + item.total, 0);
    const leaderShare = leader && totalCases ? leader.total / totalCases * 100 : 0;
    const maxTotal = Math.max(1, ...ranked.map(item => item.total));

    const pieces = [
      '<svg xmlns="http://www.w3.org/2000/svg" width="' + w + '" height="' + h + '" viewBox="0 0 ' + w + ' ' + h + '" role="img" aria-label="إنفوجرافيك تنفيذي لمحاضر المخلفات والصرف الصحي">',
      '<defs>',
      '<linearGradient id="mwriHeader" x1="0" y1="0" x2="1" y2="0"><stop offset="0" stop-color="#0C3151"/><stop offset="1" stop-color="#087F78"/></linearGradient>',
      '<filter id="mwriShadow" x="-10%" y="-10%" width="120%" height="130%"><feDropShadow dx="0" dy="5" stdDeviation="8" flood-color="#173D59" flood-opacity=".09"/></filter>',
      '</defs>',
      '<rect width="' + w + '" height="' + h + '" fill="' + c.paper + '"/>',
      '<rect x="0" y="0" width="' + w + '" height="175" fill="url(#mwriHeader)"/>',
      '<image href="' + (window.MWRI_MINISTRY_LOGO_DATA_URL || '') + '" x="34" y="7" width="164" height="160" preserveAspectRatio="xMidYMid meet"/>',
      svgText(3135, 52, 'وزارة الموارد المائية والري', 34, '#DCECF1', 'end', 650),
      svgText(3135, 108, 'تقرير محاضر إلقاء القمامة والمخلفات والصرف الصحي', 66, '#FFFFFF', 'end', 800),
      svgText(3135, 148, 'داخل المجاري المائية أو على الجسور — منذ صدور المنشور الوزاري حتى ' + getPeriodText(), 30, '#E2F2F1', 'end', 500),
      svgText(220, 72, 'لوحة المؤشرات التنفيذية', 32, '#E5F4F4', 'start', 700),
      svgText(220, 118, metrics.adminCount + ' / 32', 50, '#FFFFFF', 'start', 800),
      svgText(220, 150, 'إدارة تم تحليل ملفاتها', 24, '#E5F4F4', 'start', 600)
    ];

    // Four large executive KPI cards.
    const cards = [
      { label: 'عدد الإدارات', value: metrics.adminCount + ' / 32', note: 'إدارة تم تحليل ملفاتها', fill: c.paleNavy, accent: c.navy },
      { label: 'إجمالي محاضر إلقاء المخلفات', value: formatNumber(metrics.garbage.value), note: 'من صفوف الإجمالي في ملفات الإدارات', fill: c.paleBlue, accent: c.blue },
      { label: 'إجمالي محاضر الصرف الصحي', value: formatNumber(metrics.sewage.value), note: 'من صفوف الإجمالي في ملفات الإدارات', fill: c.paleTeal, accent: c.teal },
      { label: 'إجمالي المتحصلات', value: formatCurrency(metrics.collections.value), note: 'جنيه مصري — الخانات الفارغة = صفر', fill: c.paleWine, accent: c.wine }
    ];
    const cardX = 50, cardY = 205, cardW = 755, cardH = 155, cardGap = 20;
    cards.forEach((card, i) => {
      const x = cardX + i * (cardW + cardGap);
      pieces.push('<rect x="' + x + '" y="' + cardY + '" width="' + cardW + '" height="' + cardH + '" rx="20" fill="' + card.fill + '" stroke="' + c.line + '" stroke-width="2" filter="url(#mwriShadow)"/>');
      pieces.push('<rect x="' + (x + cardW - 10) + '" y="' + (cardY + 19) + '" width="8" height="' + (cardH - 38) + '" rx="4" fill="' + card.accent + '"/>');
      pieces.push(svgText(x + cardW - 34, cardY + 44, card.label, 38, c.muted, 'end', 700));
      pieces.push(svgText(x + cardW - 34, cardY + 108, card.value, card.value.length > 14 ? 52 : 66, card.accent, 'end', 800));
      pieces.push(svgText(x + cardW - 34, cardY + 142, card.note, 24, c.muted, 'end', 500));
    });

    // Main chart: 32 administrations, sorted strictly high-to-low by total cumulative cases.
    const chart = { x: 50, y: 400, w: 2070, h: 1800 };
    pieces.push('<rect x="' + chart.x + '" y="' + chart.y + '" width="' + chart.w + '" height="' + chart.h + '" rx="22" fill="' + c.white + '" stroke="' + c.line + '" stroke-width="2" filter="url(#mwriShadow)"/>');
    pieces.push(svgText(chart.x + chart.w - 35, chart.y + 66, 'ترتيب الإدارات تنازليًا حسب إجمالي المحاضر', 56, c.ink, 'end', 800));
    pieces.push(svgText(chart.x + chart.w - 35, chart.y + 109, 'إجمالي كل إدارة = محاضر المخلفات + محاضر الصرف الصحي', 32, c.muted, 'end', 500));

    const legendY = chart.y + 145;
    pieces.push('<rect x="' + (chart.x + chart.w - 240) + '" y="' + (legendY - 17) + '" width="22" height="22" rx="5" fill="' + c.blue + '"/>');
    pieces.push(svgText(chart.x + chart.w - 258, legendY + 4, 'المخلفات', 34, c.muted, 'end', 650));
    pieces.push('<rect x="' + (chart.x + chart.w - 435) + '" y="' + (legendY - 17) + '" width="22" height="22" rx="5" fill="' + c.wine + '"/>');
    pieces.push(svgText(chart.x + chart.w - 453, legendY + 4, 'الصرف الصحي', 34, c.muted, 'end', 650));

    const labelX = chart.x + 465;
    const barX = chart.x + 505;
    const barW = 1180;
    const rowTop = chart.y + 205;
    const rowH = 49;
    const barH = 29;
    const gridBottom = rowTop + rowH * Math.max(1, ranked.length) - 5;

    for (let i = 0; i <= 4; i++) {
      const x = barX + barW * i / 4;
      pieces.push('<line x1="' + x + '" y1="' + (rowTop - 25) + '" x2="' + x + '" y2="' + gridBottom + '" stroke="#DCE5EC" stroke-width="2"/>');
      pieces.push(svgText(x, rowTop - 38, formatNumber(maxTotal * i / 4), 26, '#607789', 'middle', 600));
    }

    ranked.forEach((item, i) => {
      const y = rowTop + i * rowH;
      if (i % 2 === 0) pieces.push('<rect x="' + (chart.x + 18) + '" y="' + (y - 4) + '" width="' + (chart.w - 36) + '" height="' + rowH + '" rx="6" fill="#F5F8FA"/>');
      pieces.push(svgText(labelX, y + 32, (i + 1) + '. ' + shortAdminName(item.record.adminName), 44, i < 5 ? '#133F63' : '#334C60', 'end', i < 5 ? 800 : 600));

      const garbageWidth = item.garbage / maxTotal * barW;
      const sewageWidth = item.sewage / maxTotal * barW;
      let cursor = barX;
      if (garbageWidth > 0) {
        pieces.push('<rect x="' + cursor + '" y="' + (y + 7) + '" width="' + Math.max(2, garbageWidth) + '" height="' + barH + '" rx="5" fill="' + c.blue + '"/>');
        cursor += garbageWidth;
      }
      if (sewageWidth > 0) {
        pieces.push('<rect x="' + cursor + '" y="' + (y + 7) + '" width="' + Math.max(2, sewageWidth) + '" height="' + barH + '" rx="5" fill="' + c.wine + '"/>');
        cursor += sewageWidth;
      }
      pieces.push(svgText(Math.min(barX + barW + 95, cursor + 18), y + 32, formatNumber(item.total), 38, c.ink, 'start', i < 5 ? 800 : 650));
    });

    if (!ranked.length) pieces.push(svgText(chart.x + chart.w / 2, chart.y + chart.h / 2, 'لا توجد إدارات لعرضها', 28, c.muted, 'middle', 600));

    // Right-hand executive summary.
    const side = { x: 2150, y: 400, w: 1000, h: 1800 };
    pieces.push('<rect x="' + side.x + '" y="' + side.y + '" width="' + side.w + '" height="' + side.h + '" rx="22" fill="' + c.white + '" stroke="' + c.line + '" stroke-width="2" filter="url(#mwriShadow)"/>');
    pieces.push(svgText(side.x + side.w - 35, side.y + 68, 'موقف الإدارات', 56, c.ink, 'end', 800));
    pieces.push(svgText(side.x + side.w - 35, side.y + 112, 'وفق القيم التراكمية المسجلة في صفوف الإجمالي', 32, c.muted, 'end', 500));

    const cx = side.x + 220, cy = side.y + 300, radius = 132, stroke = 40;
    const circumference = 2 * Math.PI * radius;
    const denominator = Math.max(1, ranked.length);
    const activeLength = active / denominator * circumference;
    pieces.push('<circle cx="' + cx + '" cy="' + cy + '" r="' + radius + '" fill="none" stroke="#DCE5EC" stroke-width="' + stroke + '"/>');
    if (activeLength > 0) {
      pieces.push('<circle cx="' + cx + '" cy="' + cy + '" r="' + radius + '" fill="none" stroke="' + c.teal + '" stroke-width="' + stroke + '" stroke-dasharray="' + activeLength + ' ' + (circumference - activeLength) + '" transform="rotate(-90 ' + cx + ' ' + cy + ')"/>');
    }
    pieces.push(svgText(cx, cy - 4, String(active), 64, c.navy, 'middle', 800));
    pieces.push(svgText(cx, cy + 34, 'من ' + ranked.length, 30, c.muted, 'middle', 650));

    const infoX = side.x + side.w - 40;
    const infoItems = [
      { y: side.y + 225, color: c.teal, text: 'إدارات بها محاضر: ' + active + ' (' + (active / denominator * 100).toFixed(1) + '٪)' },
      { y: side.y + 305, color: '#8798A7', text: 'إدارات دون محاضر مسجلة: ' + noCases + ' (' + (noCases / denominator * 100).toFixed(1) + '٪)' },
      { y: side.y + 385, color: c.blue, text: 'إجمالي الإدارات المدرجة: ' + ranked.length }
    ];
    infoItems.forEach(item => {
      pieces.push('<rect x="' + (side.x + 505) + '" y="' + (item.y - 18) + '" width="20" height="20" rx="4" fill="' + item.color + '"/>');
      pieces.push(svgText(infoX, item.y, item.text, 34, c.ink, 'end', 650));
    });

    pieces.push('<line x1="' + (side.x + 30) + '" y1="' + (side.y + 495) + '" x2="' + (side.x + side.w - 30) + '" y2="' + (side.y + 495) + '" stroke="' + c.line + '" stroke-width="2"/>');
    pieces.push(svgText(infoX, side.y + 575, 'أعلى خمس إدارات', 50, c.ink, 'end', 800));
    pieces.push(svgText(infoX, side.y + 620, 'مرتبة من الأكبر إلى الأصغر', 32, c.muted, 'end', 500));

    topFive.forEach((item, i) => {
      const y = side.y + 715 + i * 84;
      const fill = i === 0 ? '#E6F0F8' : (i % 2 === 0 ? '#F5F8FA' : '#FFFFFF');
      pieces.push('<rect x="' + (side.x + 28) + '" y="' + (y - 35) + '" width="' + (side.w - 56) + '" height="64" rx="12" fill="' + fill + '" stroke="#E3EAF0"/>');
      pieces.push('<circle cx="' + (side.x + side.w - 62) + '" cy="' + (y - 3) + '" r="22" fill="' + (i === 0 ? c.navy : '#DCE6EF') + '"/>');
      pieces.push(svgText(side.x + side.w - 62, y + 7, String(i + 1), 30, i === 0 ? '#FFFFFF' : c.navy, 'middle', 800));
      pieces.push(svgText(side.x + side.w - 104, y + 7, shortAdminName(item.record.adminName), 40, c.ink, 'end', i === 0 ? 800 : 650));
      pieces.push(svgText(side.x + 55, y + 7, formatNumber(item.total), 40, i === 0 ? c.blue : c.navy, 'start', 800));
    });

    const leaderY = side.y + 1195;
    pieces.push('<rect x="' + (side.x + 28) + '" y="' + leaderY + '" width="' + (side.w - 56) + '" height="480" rx="18" fill="#EAF2F7" stroke="#D8E5ED" stroke-width="2"/>');
    pieces.push(svgText(infoX - 5, leaderY + 78, 'الإدارة الأعلى في عدد المحاضر', 38, c.muted, 'end', 650));
    pieces.push(svgText(infoX - 5, leaderY + 165, leader ? shortAdminName(leader.record.adminName) : '—', 58, c.navy, 'end', 800));
    pieces.push(svgText(infoX - 5, leaderY + 260, leader ? formatNumber(leader.total) : '—', 88, c.teal, 'end', 800));
    pieces.push(svgText(infoX - 5, leaderY + 320, leader ? leaderShare.toFixed(1) + '٪ من إجمالي المحاضر' : '', 34, c.muted, 'end', 500));
    pieces.push(svgText(infoX - 5, leaderY + 415, 'القيم الفارغة في صفوف الإجمالي تُحسب صفرًا', 32, c.ink, 'end', 600));

    pieces.push('<line x1="55" y1="2225" x2="3145" y2="2225" stroke="' + c.line + '" stroke-width="2"/>');
    pieces.push(svgText(3135, 2250, 'المصدر: صفوف الإجمالي في ملفات الإدارات. الخانات الفارغة تُحتسب صفرًا. الملفات التي لا تحتوي على صف إجمالي واضح تظهر في مراجعة جودة البيانات.', 25, c.muted, 'end', 500));
    pieces.push(svgText(70, 2250, 'تقرير تنفيذي مولّد آليًا', 22, '#718494', 'start', 500));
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


  async function embedMinistryLogoInXlsx(xlsxArray, sheetIndex = 0) {
    if (!window.JSZip) throw new Error('مكتبة JSZip غير محملة؛ تعذّر تضمين شعار الوزارة في Excel.');
    if (!window.MWRI_MINISTRY_LOGO_PNG_BASE64) throw new Error('ملف شعار الوزارة غير محمّل.');

    const zip = await window.JSZip.loadAsync(xlsxArray);
    const sheetNumber = Math.max(1, Number(sheetIndex) + 1);
    const sheetPath = 'xl/worksheets/sheet' + sheetNumber + '.xml';
    const sheetFile = zip.file(sheetPath);
    if (!sheetFile) throw new Error('لم يتم العثور على ورقة التقرير الرئيسية داخل ملف Excel.');

    let sheetXml = await sheetFile.async('string');
    if (!sheetXml.includes('xmlns:r=')) {
      sheetXml = sheetXml.replace(/<([A-Za-z0-9]+:)?worksheet\b/, (tag) =>
        tag.replace(/>$/, '') + ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
      );
    }
    if (!/(?:<\w+:)?drawing\b/.test(sheetXml)) {
      sheetXml = sheetXml.replace(/<\/((?:[A-Za-z0-9]+:)?worksheet)>/,
        (_match, closingTag) => {
          const tagPrefix = closingTag.includes(':') ? closingTag.split(':')[0] + ':' : '';
          return '<' + tagPrefix + 'drawing r:id="rIdMWRILogo"/></' + closingTag + '>';
        }
      );
    }
    zip.file(sheetPath, sheetXml);

    const sheetRelsPath = 'xl/worksheets/_rels/sheet' + sheetNumber + '.xml.rels';
    let sheetRels = zip.file(sheetRelsPath)
      ? await zip.file(sheetRelsPath).async('string')
      : '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
    if (!sheetRels.includes('Id="rIdMWRILogo"')) {
      sheetRels = sheetRels.replace('</Relationships>',
        '<Relationship Id="rIdMWRILogo" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>'
      );
    }
    zip.file(sheetRelsPath, sheetRels);

    const cx = 952500; // 100 px
    const cy = 952500;
    const drawingXml = [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">',
      '<xdr:oneCellAnchor>',
      '<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>',
      '<xdr:ext cx="' + cx + '" cy="' + cy + '"/>',
      '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="1" name="شعار وزارة الموارد المائية والري"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>',
      '<xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>',
      '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>',
      '</xdr:pic><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>'
    ].join('');
    zip.file('xl/drawings/drawing1.xml', drawingXml);

    const drawingRels =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/ministry_logo.png"/>' +
      '</Relationships>';
    zip.file('xl/drawings/_rels/drawing1.xml.rels', drawingRels);
    zip.file('xl/media/ministry_logo.png', window.MWRI_MINISTRY_LOGO_PNG_BASE64, { base64: true });

    const contentTypesPath = '[Content_Types].xml';
    let contentTypes = await zip.file(contentTypesPath).async('string');
    if (!contentTypes.includes('Extension="png"')) {
      contentTypes = contentTypes.replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>');
    }
    if (!contentTypes.includes('PartName="/xl/drawings/drawing1.xml"')) {
      contentTypes = contentTypes.replace('</Types>',
        '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>'
      );
    }
    zip.file(contentTypesPath, contentTypes);

    return zip.generateAsync({
      type: 'blob',
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 }
    });
  }

  async function exportExcel() {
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
    const totalSheetName = wb.SheetNames.includes('Total') ? 'Total' : wb.SheetNames[0];
    const totalSheet = wb.Sheets[totalSheetName];
    const totalSheetIndex = Math.max(0, wb.SheetNames.indexOf(totalSheetName));
    totalSheet['!rows'] = totalSheet['!rows'] || [];
    totalSheet['!rows'][0] = Object.assign({}, totalSheet['!rows'][0] || {}, { hpt: 39, hpx: 52 });
    totalSheet['!rows'][1] = Object.assign({}, totalSheet['!rows'][1] || {}, { hpt: 33, hpx: 44 });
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
    try {
      const xlsxArray = XLSX.write(wb, {
        bookType: 'xlsx',
        type: 'array',
        cellStyles: true,
        compression: true
      });
      const finalBlob = await embedMinistryLogoInXlsx(xlsxArray, totalSheetIndex);
      const url = URL.createObjectURL(finalBlob);
      const link = document.createElement('a');
      link.href = url;
      link.download = `التقرير_التنفيذي_للمحاضر_${datePart}.xlsx`;
      link.click();
      setTimeout(() => URL.revokeObjectURL(url), 2000);
    } catch (error) {
      showError('تعذر إنشاء ملف Excel مع شعار الوزارة: ' + (error.message || error));
    }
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
