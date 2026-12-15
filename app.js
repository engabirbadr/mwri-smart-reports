(function () {
  'use strict';

  const $ = (id) => document.getElementById(id);
  const ADMIN_DEFS = window.SmartReportsCore.ADMIN_DEFS;
  const MONTH_NAMES = window.SmartReportsCore.MONTH_NAMES;

  function monthLabel(key) {
    const value = String(key);
    const match = value.match(/^(20[0-9]{2})-(0[1-9]|1[0-2])$/);
    if (match) return (MONTH_NAMES[Number(match[2])] || match[2]) + ' ' + match[1];
    return MONTH_NAMES[Number(value)] || value;
  }
  let selectedFiles = [];
  let records = [];
  let fileErrors = [];
  let filteredRecords = [];

  const numberFmt = new Intl.NumberFormat('ar-EG', { maximumFractionDigits: 2 });

  function formatNumber(value) {
    return value == null ? '—' : toArabicDigits(numberFmt.format(value));
  }

  function formatCurrency(value) {
    return value == null ? '—' : toArabicDigits(numberFmt.format(value));
  }

  function toArabicDigits(value) {
    return String(value == null ? '' : value).replace(/[0-9]/g, digit => '٠١٢٣٤٥٦٧٨٩'[Number(digit)]);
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
    $('fileCount').textContent = selectedFiles.length ? `${toArabicDigits(selectedFiles.length)} ملف Excel مختار` : 'لم يتم اختيار ملفات';
    const preview = selectedFiles.slice(0, 3).map(file => file.name).join('، ');
    $('fileNamesHint').textContent = selectedFiles.length > 3 ? `${preview} ... و${toArabicDigits(selectedFiles.length - 3)} ملفات أخرى` : (preview || 'اختاري الملفات بعد فك ضغط الأرشيف');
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
      setStatus(`جارٍ تحليل الملف ${toArabicDigits(i + 1)} من ${toArabicDigits(selectedFiles.length)}: ${file.name}`);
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
    const months = Array.from(new Set(unique.flatMap(record => Object.keys(record.monthly || {})))).sort(window.SmartReportsCore.compareMonthKeys);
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
    $('kpiAdmins').textContent = `${toArabicDigits(metrics.adminCount)} / ${toArabicDigits(32)}`;
    $('kpiAdminsFoot').textContent = `${toArabicDigits(Math.max(0, 32 - metrics.adminCount))} إدارة غير ممثلة بملف مطابق`;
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
    const monthLabels = monthly.map(item => monthLabel(item.month));
    const totalData = monthly.map(item => ({ label: monthLabel(item.month), value: item.total, covered: item.covered }));
    $('monthlyTotalChart').innerHTML = drawColumnChart(totalData, '#4c8068', 'إجمالي المحاضر');
    $('monthlyComparisonChart').innerHTML = drawGroupedChart(monthly);
    $('monthlyTotalNote').textContent = monthly.map(item => `${monthLabel(item.month)}: مخلفات ${item.garbageCovered} إدارة / صرف صحي ${item.sewageCovered} إدارة`).join(' • ');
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
      svg += `<text x="${left + i*group + group/2}" y="199" text-anchor="middle" font-size="11" fill="#5f6d65">${safeText(toArabicDigits(d.label))}</text>`;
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
      [[d.garbage, '#167A73', start], [d.sewage, '#7A173E', start + bw + 4]].forEach(([val, color, x], seriesIndex) => {
        if (val == null) return;
        const bh = val / max * chartH;
        const barY = bottom - bh;
        svg += `<rect x="${x}" y="${barY}" width="${bw}" height="${Math.max(1,bh)}" rx="3" fill="${color}"/>`;
        const labelY = Math.max(top + 10, barY - (seriesIndex === 1 ? 14 : 4));
        svg += `<text x="${x + bw/2}" y="${labelY}" text-anchor="middle" font-size="9" font-weight="700" fill="${color}">${safeText(formatNumber(val))}</text>`;
      });
      svg += `<text x="${left + i*group + group/2}" y="199" text-anchor="middle" font-size="11" fill="#5f6d65">${safeText(toArabicDigits(monthLabel(d.month)))}</text>`;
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
      tr.innerHTML = `<td class="num">${toArabicDigits(index + 1)}</td>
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
    $('qualityComplete').textContent = toArabicDigits(completeCount);
    $('qualityReview').textContent = toArabicDigits(reviewRecords.length + fileErrors.length);
    $('qualityMissing').textContent = toArabicDigits(32 - matched);

    const list = [];
    if (missingNames.length) list.push(`الإدارات غير المحملة أو غير المطابقة: ${missingNames.join('، ')}`);
    if (records.some(r => r.duplicate)) list.push('توجد ملفات مكررة لإدارة واحدة؛ لم يتم احتساب أي ملف من مجموعة التكرار حتى لا تُحتسب الأرقام مرتين.');
    if (records.some(r => r.reconciliation && (Math.abs(r.reconciliation.garbageDifference) > 0.000001 || Math.abs(r.reconciliation.sewageDifference) > 0.000001))) {
      list.push('بعض الإدارات بها فرق بين مجموع الأشهر والإجمالي التراكمي. هذا مؤشر مراجعة وليس حكمًا تلقائيًا بوجود خطأ؛ لأن تاريخ بداية التراكمي قد يختلف عن بداية شهر يونيو.');
    }
    const allDetectedMonths = [...new Set(records.flatMap(r => r.monthsPresent || []))].sort(window.SmartReportsCore.compareMonthKeys);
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
    $('qualityList').innerHTML = list.length ? list.map(item => `<li>${safeText(toArabicDigits(item))}</li>`).join('') : '<li>لم تظهر ملاحظات بنيوية أساسية في الملفات التي تم تحليلها.</li>';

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
    content = toArabicDigits(content);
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
    const w = 3200, h = 2310;
    const c = {
      navy: '#123B5D', navyDeep: '#0C2D49',
      blue: '#167A73', wine: '#7A173E', teal: '#0B8A78',
      ink: '#172E40', muted: '#506477', line: '#D4DEE7',
      paper: '#F3F6F9', white: '#FFFFFF',
      paleBlue: '#E5F2EF', paleWine: '#F5E7ED',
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
      '<linearGradient id="mwriHeader" x1="0" y1="0" x2="1" y2="0"><stop offset="0" stop-color="#0C514E"/><stop offset="1" stop-color="#087F78"/></linearGradient>',
      '<filter id="mwriShadow" x="-10%" y="-10%" width="120%" height="130%"><feDropShadow dx="0" dy="5" stdDeviation="8" flood-color="#173D59" flood-opacity=".09"/></filter>',
      '</defs>',
      '<rect width="' + w + '" height="' + h + '" fill="' + c.paper + '"/>',
      '<rect x="0" y="0" width="' + w + '" height="230" fill="url(#mwriHeader)"/>',
      svgText(3135, 55, 'وزارة الموارد المائية والري', 34, '#DCECF1', 'end', 650),
      svgText(3135, 125, 'تقرير محاضر التلوث والمخلفات', 66, '#FFFFFF', 'end', 800),
      svgText(3135, 175, 'داخل المجاري المائية أو على الجسور — منذ صدور المنشور الوزاري حتى ' + getPeriodText(), 36, '#E2F2F1', 'end', 500),
      svgText(275, 70, 'إجمالي عدد الإدارات', 30, '#E5F4F4', 'start', 700),
      svgText(275, 132, '32 إدارة عامة', 48, '#FFFFFF', 'start', 800)
    ];

    // Four large executive KPI cards.
    const cards = [
      { label: 'إجمالي عدد الإدارات', value: '32 إدارة عامة', note: '', fill: c.paleNavy, accent: c.navy },
      { label: 'إجمالي محاضر إلقاء المخلفات', value: formatNumber(metrics.garbage.value), note: '', fill: c.paleBlue, accent: c.blue },
      { label: 'إجمالي محاضر الصرف الصحي', value: formatNumber(metrics.sewage.value), note: '', fill: c.paleTeal, accent: c.teal },
      { label: 'إجمالي المتحصلات', value: formatCurrency(metrics.collections.value), note: 'جنيه مصري', fill: c.paleWine, accent: c.wine }
    ];
    const cardX = 50, cardY = 250, cardW = 755, cardH = 155, cardGap = 20;
    cards.forEach((card, i) => {
      const x = cardX + i * (cardW + cardGap);
      pieces.push('<rect x="' + x + '" y="' + cardY + '" width="' + cardW + '" height="' + cardH + '" rx="20" fill="' + card.fill + '" stroke="' + c.line + '" stroke-width="2" filter="url(#mwriShadow)"/>');
      pieces.push('<rect x="' + (x + cardW - 10) + '" y="' + (cardY + 19) + '" width="8" height="' + (cardH - 38) + '" rx="4" fill="' + card.accent + '"/>');
      pieces.push(svgText(x + cardW - 34, cardY + 44, card.label, 38, c.muted, 'end', 700));
      pieces.push(svgText(x + cardW - 34, cardY + 108, card.value, card.value.length > 14 ? 52 : 66, card.accent, 'end', 800));
      if (card.note) pieces.push(svgText(x + cardW - 34, cardY + 142, card.note, 24, c.muted, 'end', 500));
    });

    // Main chart: 32 administrations, sorted strictly high-to-low by total cumulative cases.
    const chart = { x: 50, y: 445, w: 2070, h: 1800 };
    pieces.push('<rect x="' + chart.x + '" y="' + chart.y + '" width="' + chart.w + '" height="' + chart.h + '" rx="22" fill="' + c.white + '" stroke="' + c.line + '" stroke-width="2" filter="url(#mwriShadow)"/>');
    pieces.push(svgText(chart.x + chart.w - 35, chart.y + 66, 'ترتيب الإدارات تنازليًا حسب إجمالي المحاضر', 56, c.ink, 'end', 800));
    pieces.push(svgText(chart.x + chart.w - 35, chart.y + 132, 'ترتيب تنازلي وفق إجمالي محاضر المخلفات والصرف الصحي', 30, c.muted, 'end', 500));

    const labelX = chart.x + 465;
    const barX = chart.x + 505;
    const barW = 1180;
    const rowTop = chart.y + 240;
    const rowH = 45;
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
      pieces.push(svgText(labelX, y + 32, (i + 1) + '. ' + shortAdminName(item.record.adminName), 34, i < 5 ? '#133F63' : '#334C60', 'end', i < 5 ? 800 : 600));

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

    const legendY = chart.y + 1738;
    pieces.push('<rect x="' + (chart.x + chart.w - 300) + '" y="' + (legendY - 28) + '" width="48" height="48" rx="9" fill="' + c.blue + '"/>');
    pieces.push(svgText(chart.x + chart.w - 324, legendY + 12, 'المخلفات', 60, c.ink, 'end', 800));
    pieces.push('<rect x="' + (chart.x + chart.w - 710) + '" y="' + (legendY - 28) + '" width="48" height="48" rx="9" fill="' + c.wine + '"/>');
    pieces.push(svgText(chart.x + chart.w - 734, legendY + 12, 'الصرف الصحي', 60, c.ink, 'end', 800));

    if (!ranked.length) pieces.push(svgText(chart.x + chart.w / 2, chart.y + chart.h / 2, 'لا توجد إدارات لعرضها', 28, c.muted, 'middle', 600));

    // Right-hand executive summary.
    const side = { x: 2150, y: 445, w: 1000, h: 1800 };
    pieces.push('<rect x="' + side.x + '" y="' + side.y + '" width="' + side.w + '" height="' + side.h + '" rx="22" fill="' + c.white + '" stroke="' + c.line + '" stroke-width="2" filter="url(#mwriShadow)"/>');
    pieces.push(svgText(side.x + side.w - 35, side.y + 68, 'موقف الإدارات', 60, c.ink, 'end', 800));
    pieces.push(svgText(side.x + side.w - 35, side.y + 112, 'توزيع الإدارات حسب المحاضر المسجلة', 34, c.muted, 'end', 500));

    const cx = side.x + 220, cy = side.y + 300, radius = 132, stroke = 40;
    const circumference = 2 * Math.PI * radius;
    const denominator = Math.max(1, ranked.length);
    const activeLength = active / denominator * circumference;
    pieces.push('<circle cx="' + cx + '" cy="' + cy + '" r="' + radius + '" fill="none" stroke="#DCE5EC" stroke-width="' + stroke + '"/>');
    if (activeLength > 0) {
      pieces.push('<circle cx="' + cx + '" cy="' + cy + '" r="' + radius + '" fill="none" stroke="' + c.teal + '" stroke-width="' + stroke + '" stroke-dasharray="' + activeLength + ' ' + (circumference - activeLength) + '" transform="rotate(-90 ' + cx + ' ' + cy + ')"/>');
    }
    pieces.push(svgText(cx, cy - 4, String(active), 68, c.navy, 'middle', 800));
    pieces.push(svgText(cx, cy + 34, 'من ' + ranked.length, 34, c.muted, 'middle', 650));

    const infoX = side.x + side.w - 40;
    const infoItems = [
      {
        y: side.y + 215,
        color: c.teal,
        label: 'إدارات بها محاضر',
        value: formatNumber(active) + ' إدارة — ' + toArabicDigits((active / denominator * 100).toFixed(1)) + '٪'
      },
      {
        y: side.y + 310,
        color: '#8798A7',
        label: 'إدارات دون محاضر مسجلة',
        value: formatNumber(noCases) + ' إدارة — ' + toArabicDigits((noCases / denominator * 100).toFixed(1)) + '٪'
      },
      {
        y: side.y + 405,
        color: c.blue,
        label: 'إجمالي الإدارات المدرجة',
        value: formatNumber(ranked.length) + ' إدارة عامة'
      }
    ];
    infoItems.forEach(item => {
      pieces.push('<rect x="' + (side.x + 938) + '" y="' + (item.y - 18) + '" width="20" height="20" rx="4" fill="' + item.color + '"/>');
      pieces.push(svgText(side.x + 910, item.y, item.label, 32, c.ink, 'end', 700));
      pieces.push(svgText(side.x + 505, item.y + 38, item.value, 28, c.muted, 'start', 700));
    });

    pieces.push('<line x1="' + (side.x + 30) + '" y1="' + (side.y + 495) + '" x2="' + (side.x + side.w - 30) + '" y2="' + (side.y + 495) + '" stroke="' + c.line + '" stroke-width="2"/>');
    pieces.push(svgText(infoX, side.y + 575, 'أعلى خمس إدارات', 54, c.ink, 'end', 800));
    pieces.push(svgText(infoX, side.y + 620, 'مرتبة من الأكبر إلى الأصغر', 36, c.muted, 'end', 500));

    topFive.forEach((item, i) => {
      const y = side.y + 715 + i * 84;
      const fill = i === 0 ? '#E6F0F8' : (i % 2 === 0 ? '#F5F8FA' : '#FFFFFF');
      pieces.push('<rect x="' + (side.x + 28) + '" y="' + (y - 35) + '" width="' + (side.w - 56) + '" height="64" rx="12" fill="' + fill + '" stroke="#E3EAF0"/>');
      pieces.push('<circle cx="' + (side.x + side.w - 62) + '" cy="' + (y - 3) + '" r="22" fill="' + (i === 0 ? c.navy : '#DCE6EF') + '"/>');
      pieces.push(svgText(side.x + side.w - 62, y + 7, String(i + 1), 34, i === 0 ? '#FFFFFF' : c.navy, 'middle', 800));
      pieces.push(svgText(side.x + side.w - 104, y + 7, shortAdminName(item.record.adminName), 44, c.ink, 'end', i === 0 ? 800 : 650));
      pieces.push(svgText(side.x + 55, y + 7, formatNumber(item.total), 44, i === 0 ? c.blue : c.navy, 'start', 800));
    });

    const leaderY = side.y + 1195;
    pieces.push('<rect x="' + (side.x + 28) + '" y="' + leaderY + '" width="' + (side.w - 56) + '" height="480" rx="18" fill="#EAF2F7" stroke="#D8E5ED" stroke-width="2"/>');
    pieces.push(svgText(infoX - 5, leaderY + 78, 'الإدارة الأعلى في عدد المحاضر', 42, c.muted, 'end', 650));
    pieces.push(svgText(infoX - 5, leaderY + 165, leader ? shortAdminName(leader.record.adminName) : '—', 62, c.navy, 'end', 800));
    pieces.push(svgText(infoX - 5, leaderY + 260, leader ? formatNumber(leader.total) : '—', 92, c.teal, 'end', 800));
    pieces.push(svgText(infoX - 5, leaderY + 320, leader ? leaderShare.toFixed(1) + '٪ من إجمالي المحاضر' : '', 38, c.muted, 'end', 500));
    // Keep internal calculation rules out of the executive infographic.

    pieces.push('<line x1="55" y1="2270" x2="3145" y2="2270" stroke="' + c.line + '" stroke-width="2"/>');
    pieces.push(svgText(3135, 2290, 'وزارة الموارد المائية والري — تقرير تنفيذي حتى ' + getPeriodText(), 24, c.muted, 'end', 500));
    pieces.push('</svg>');
    const preview = $('infographicPreview');
    preview.innerHTML = '<div class="infographic-render">' + pieces.join('') + '</div>';
    const logo = document.createElement('img');
    logo.className = 'ministry-logo-overlay';
    logo.alt = 'شعار وزارة الموارد المائية والري';
    logo.src = './assets/ministry_logo.png?v=20261204-07';
    logo.draggable = false;
    logo.addEventListener('error', () => {
      console.error('تعذر تحميل ملف شعار الوزارة من assets/ministry_logo.png');
      logo.style.display = 'none';
    });
    preview.querySelector('.infographic-render').appendChild(logo);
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

    const cx = 1238250; // 130 px
    const cy = 1238250;
    const drawingXml = [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">',
      '<xdr:oneCellAnchor>',
      '<xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>',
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


  async function svgContainerToPngBase64(container, outputWidth = 1500, addComparisonLegend = false) {
    const sourceSvg = container ? container.querySelector('svg') : null;
    if (!sourceSvg) return null;

    const clone = sourceSvg.cloneNode(true);
    clone.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
    const viewBox = sourceSvg.viewBox && sourceSvg.viewBox.baseVal;
    const sourceWidth = viewBox && viewBox.width ? viewBox.width : 640;
    const sourceHeight = viewBox && viewBox.height ? viewBox.height : 215;
    const extraHeight = addComparisonLegend ? 44 : 0;
    const outputHeight = Math.round(outputWidth * (sourceHeight + extraHeight) / sourceWidth);

    if (addComparisonLegend) {
      clone.setAttribute('viewBox', '0 0 ' + sourceWidth + ' ' + (sourceHeight + extraHeight));
      const ns = 'http://www.w3.org/2000/svg';
      const group = document.createElementNS(ns, 'g');
      const makeRect = (x, color) => {
        const rect = document.createElementNS(ns, 'rect');
        rect.setAttribute('x', String(x));
        rect.setAttribute('y', String(sourceHeight + 13));
        rect.setAttribute('width', '15');
        rect.setAttribute('height', '15');
        rect.setAttribute('rx', '3');
        rect.setAttribute('fill', color);
        group.appendChild(rect);
      };
      const makeText = (x, text) => {
        const node = document.createElementNS(ns, 'text');
        node.setAttribute('x', String(x));
        node.setAttribute('y', String(sourceHeight + 27));
        node.setAttribute('text-anchor', 'end');
        node.setAttribute('direction', 'rtl');
        node.setAttribute('font-family', 'Segoe UI,Tahoma,Arial,sans-serif');
        node.setAttribute('font-size', '15');
        node.setAttribute('font-weight', '600');
        node.setAttribute('fill', '#263B49');
        node.textContent = text;
        group.appendChild(node);
      };
      makeRect(sourceWidth - 250, '#167A73');
      makeText(sourceWidth - 260, 'محاضر المخلفات');
      makeRect(sourceWidth - 80, '#7A173E');
      makeText(sourceWidth - 90, 'محاضر الصرف الصحي');
      clone.appendChild(group);
    }

    clone.setAttribute('width', String(outputWidth));
    clone.setAttribute('height', String(outputHeight));
    const markup = new XMLSerializer().serializeToString(clone);
    const svgBlob = new Blob([markup], { type: 'image/svg+xml;charset=utf-8' });
    const objectUrl = URL.createObjectURL(svgBlob);
    try {
      const image = new Image();
      await new Promise((resolve, reject) => {
        image.onload = resolve;
        image.onerror = () => reject(new Error('تعذر تحويل الرسم الشهري إلى صورة.'));
        image.src = objectUrl;
      });
      const canvas = document.createElement('canvas');
      canvas.width = outputWidth;
      canvas.height = outputHeight;
      const context = canvas.getContext('2d');
      context.fillStyle = '#FFFFFF';
      context.fillRect(0, 0, canvas.width, canvas.height);
      context.drawImage(image, 0, 0, outputWidth, outputHeight);
      return canvas.toDataURL('image/png').split(',')[1];
    } finally {
      URL.revokeObjectURL(objectUrl);
    }
  }

  async function embedMonthlyChartImagesInXlsx(xlsxBlob, sheetIndex, chartImages) {
    if (!window.JSZip) throw new Error('مكتبة JSZip غير محملة لإضافة الرسوم الشهرية إلى Excel.');
    const images = (chartImages || []).filter(item => item && item.base64);
    if (!images.length) return xlsxBlob;

    const zip = await window.JSZip.loadAsync(xlsxBlob);
    const sheetNumber = Math.max(1, Number(sheetIndex) + 1);
    const sheetPath = 'xl/worksheets/sheet' + sheetNumber + '.xml';
    const sheetFile = zip.file(sheetPath);
    if (!sheetFile) throw new Error('لم يتم العثور على ورقة الرسوم الشهرية داخل ملف Excel.');

    let sheetXml = await sheetFile.async('string');
    if (!sheetXml.includes('xmlns:r=')) {
      sheetXml = sheetXml.replace(/<([A-Za-z0-9]+:)?worksheet\b/, tag =>
        tag.replace(/>$/, '') + ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
      );
    }
    if (!/(?:<\w+:)?drawing\b/.test(sheetXml)) {
      sheetXml = sheetXml.replace(/<\/((?:[A-Za-z0-9]+:)?worksheet)>/, (_match, closingTag) => {
        const prefix = closingTag.includes(':') ? closingTag.split(':')[0] + ':' : '';
        return '<' + prefix + 'drawing r:id="rIdMonthlyCharts"/></' + closingTag + '>';
      });
    }
    zip.file(sheetPath, sheetXml);

    const relsPath = 'xl/worksheets/_rels/sheet' + sheetNumber + '.xml.rels';
    let rels = zip.file(relsPath)
      ? await zip.file(relsPath).async('string')
      : '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
    if (!rels.includes('Id="rIdMonthlyCharts"')) {
      rels = rels.replace('</Relationships>',
        '<Relationship Id="rIdMonthlyCharts" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing2.xml"/></Relationships>'
      );
    }
    zip.file(relsPath, rels);

    const drawingItems = [];
    const drawingRelationships = [];
    images.forEach((item, index) => {
      const imageRelId = 'rIdChart' + (index + 1);
      const imageName = 'monthly_chart_' + (index + 1) + '.png';
      const widthPx = item.widthPx || 900;
      const heightPx = item.heightPx || Math.round(widthPx * 215 / 640);
      const cx = widthPx * 9525;
      const cy = heightPx * 9525;
      const col = item.col == null ? index * 15 : item.col;
      const row = item.row == null ? 3 : item.row;
      drawingItems.push(
        '<xdr:oneCellAnchor>' +
        '<xdr:from><xdr:col>' + col + '</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>' + row + '</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
        '<xdr:ext cx="' + cx + '" cy="' + cy + '"/>' +
        '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="' + (index + 1) + '" name="' + imageName + '"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>' +
        '<xdr:blipFill><a:blip r:embed="' + imageRelId + '"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
        '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>' +
        '</xdr:pic><xdr:clientData/></xdr:oneCellAnchor>'
      );
      drawingRelationships.push(
        '<Relationship Id="' + imageRelId + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/' + imageName + '"/>'
      );
      zip.file('xl/media/' + imageName, item.base64, { base64: true });
    });

    const drawingXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      drawingItems.join('') + '</xdr:wsDr>';
    zip.file('xl/drawings/drawing2.xml', drawingXml);

    const drawingRels =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      drawingRelationships.join('') + '</Relationships>';
    zip.file('xl/drawings/_rels/drawing2.xml.rels', drawingRels);

    const contentTypesPath = '[Content_Types].xml';
    let contentTypes = await zip.file(contentTypesPath).async('string');
    if (!contentTypes.includes('Extension="png"')) {
      contentTypes = contentTypes.replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>');
    }
    if (!contentTypes.includes('PartName="/xl/drawings/drawing2.xml"')) {
      contentTypes = contentTypes.replace('</Types>',
        '<Override PartName="/xl/drawings/drawing2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>'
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

  function buildPublicReportData() {
    const metrics = getMetrics();
    return {
      published: true,
      title: 'متابعة محاضر التلوث بالمجارى المائية',
      subtitle: 'ملخص موحد لنتائج الإدارات العامة للري',
      period: getPeriodText(),
      metrics: {
        adminsCount: metrics.adminCount,
        garbageTotal: metrics.garbage.covered ? metrics.garbage.value : null,
        sewageTotal: metrics.sewage.covered ? metrics.sewage.value : null,
        collectionsTotal: metrics.collections.value
      },
      monthly: metrics.monthly.map(item => ({
        month: item.month,
        label: monthLabel(item.month),
        garbage: item.garbage,
        sewage: item.sewage,
        total: item.total
      })),
      administrations: metrics.unique.map(record => ({
        name: record.adminName,
        garbage: record.cumulative && record.cumulative.garbage != null ? record.cumulative.garbage : null,
        sewage: record.cumulative && record.cumulative.sewage != null ? record.cumulative.sewage : null,
        collections: (Number(record.collections && record.collections.garbage) || 0) +
          (Number(record.collections && record.collections.sewage) || 0)
      }))
    };
  }

  function exportPublicReportJson() {
    if (!records.length) {
      showError('حللي ملفات الإدارات أولًا قبل تجهيز ملف العرض.');
      return;
    }
    const periodValue = $('periodDate').value || '';
    const reportKey = periodValue ? periodValue.slice(0, 7) : 'report';
    const reportData = buildPublicReportData();
    const blob = new Blob([JSON.stringify(reportData, null, 2)], { type: 'application/json;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = reportKey + '.json';
    link.click();
    setTimeout(() => URL.revokeObjectURL(url), 2000);
    setStatus('تم تجهيز ملف بيانات العرض ' + reportKey + '.json.');
  }

  function privateReportKeyBytes() {
    const value = new URLSearchParams((location.hash || '').replace(/^#/, '')).get('key') || '';
    if (!value) throw new Error('رابط المنظومة لا يحتوي على مفتاح حماية البيانات. افتحي التطبيق من الرابط السري المخصص.');
    const normalized = value.replace(/-/g, '+').replace(/_/g, '/');
    const binary = atob(normalized + '='.repeat((4 - normalized.length % 4) % 4));
    const bytes = Uint8Array.from(binary, ch => ch.charCodeAt(0));
    if (bytes.length !== 32) throw new Error('مفتاح حماية البيانات غير صالح. استخدمي الرابط السري الكامل.');
    return bytes;
  }

  function privateBytesToBase64Url(value) {
    const bytes = value instanceof Uint8Array ? value : new Uint8Array(value);
    let binary = '';
    for (let i = 0; i < bytes.length; i += 0x8000) {
      binary += String.fromCharCode(...bytes.subarray(i, Math.min(i + 0x8000, bytes.length)));
    }
    return btoa(binary).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/g, '');
  }

  async function encryptPrivateReport(data) {
    if (!window.crypto || !crypto.subtle) throw new Error('المتصفح لا يدعم تشفير البيانات المطلوب. استخدمي إصدارًا حديثًا من Edge أو Chrome.');
    const key = await crypto.subtle.importKey('raw', privateReportKeyBytes(), { name: 'AES-GCM' }, false, ['encrypt']);
    const iv = crypto.getRandomValues(new Uint8Array(12));
    const plain = new TextEncoder().encode(JSON.stringify(data));
    const cipher = await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, key, plain);
    return {
      format: 'mwri-report-encrypted',
      version: 1,
      algorithm: 'AES-256-GCM',
      iv: privateBytesToBase64Url(iv),
      ciphertext: privateBytesToBase64Url(cipher)
    };
  }

  function attachPrivateKeyToManagerLink() {
    const link = document.querySelector('.manager-link');
    if (link && location.hash && !link.href.includes('#')) link.href += location.hash;
  }

  function decodeGithubBase64(content) {
    const binary = atob(String(content || '').replace(/\s/g, ''));
    return new TextDecoder().decode(Uint8Array.from(binary, ch => ch.charCodeAt(0)));
  }

  function encodeGithubBase64(value) {
    const bytes = new TextEncoder().encode(value);
    let binary = '';
    for (let i = 0; i < bytes.length; i += 0x8000) {
      binary += String.fromCharCode(...bytes.subarray(i, Math.min(i + 0x8000, bytes.length)));
    }
    return btoa(binary);
  }

  async function protectExistingPublishedReports() {
    const token = $('githubPublishToken').value.trim();
    if (!token) {
      showError('أدخلي مفتاح GitHub المحدود الصلاحية في الحقل المخصص أولًا.');
      $('githubPublishToken').focus();
      return;
    }
    const button = $('protectPublishedReportsBtn');
    const status = $('protectPublishedReportsStatus');
    const apiBase = 'https://api.github.com/repos/engabirbadr/mwri-shared-reports/contents/';
    const headers = {
      'Accept': 'application/vnd.github+json',
      'Authorization': 'Bearer ' + token,
      'X-GitHub-Api-Version': '2022-11-28'
    };
    button.disabled = true;
    status.textContent = 'جارٍ فحص ملفات التقارير المنشورة...';
    $('errorBox').style.display = 'none';
    $('errorBox').textContent = '';
    try {
      const paths = ['report.json'];
      const archiveResponse = await fetch(apiBase + 'reports?ref=main', { headers });
      if (archiveResponse.ok) {
        const archiveFiles = await archiveResponse.json();
        archiveFiles.filter(file => file.type === 'file' && /\.json$/i.test(file.name))
          .forEach(file => paths.push(file.path));
      } else if (archiveResponse.status !== 404) {
        const detail = await archiveResponse.json().catch(() => ({}));
        throw new Error(detail.message || 'تعذر قراءة أرشيف التقارير.');
      }

      let protectedCount = 0;
      for (const path of [...new Set(paths)]) {
        status.textContent = 'جارٍ تشفير ' + path + '...';
        const current = await fetch(apiBase + path + '?ref=main', { headers });
        if (!current.ok) {
          const detail = await current.json().catch(() => ({}));
          throw new Error('تعذر قراءة ' + path + ': ' + (detail.message || current.status));
        }
        const fileData = await current.json();
        const original = JSON.parse(decodeGithubBase64(fileData.content));
        if (original && original.format === 'mwri-report-encrypted') continue;
        const encrypted = await encryptPrivateReport(original);
        const payload = {
          message: 'Encrypt published MWRI report data',
          content: encodeGithubBase64(JSON.stringify(encrypted)),
          sha: fileData.sha,
          branch: 'main'
        };
        const saved = await fetch(apiBase + path, {
          method: 'PUT',
          headers: { ...headers, 'Content-Type': 'application/json' },
          body: JSON.stringify(payload)
        });
        const result = await saved.json().catch(() => ({}));
        if (!saved.ok) throw new Error('فشل تشفير ' + path + ': ' + (result.message || saved.status));
        protectedCount++;
      }
      status.textContent = protectedCount
        ? 'تم تشفير ' + protectedCount + ' ملف/ملفات. افتحي رابط المدير الجديد للتأكد.'
        : 'كل ملفات التقارير كانت مشفرة بالفعل.';
      alert(status.textContent + '\nرابط المدير سيعمل بمفتاح الحماية الموجود في رابط التطبيق.');
    } catch (error) {
      showError('تعذر تشفير التقارير المنشورة: ' + (error.message || error));
      status.textContent = 'لم تكتمل عملية الحماية.';
    } finally {
      button.disabled = false;
    }
  }

  async function publishPublicReport() {
    if (!records.length) {
      showError('حللي ملفات الإدارات أولًا قبل نشر التقرير.');
      return;
    }
    const periodValue = $('periodDate').value || '';
    if (!/^\d{4}-\d{2}-\d{2}$/.test(periodValue)) {
      showError('حددي تاريخ التقرير أولًا حتى يتم نشره في ملف الشهر الصحيح.');
      return;
    }
    const token = $('githubPublishToken').value.trim();
    if (!token) {
      showError('أدخلي مفتاح النشر المحدود الصلاحية في الحقل المخصص.');
      $('githubPublishToken').focus();
      return;
    }

    const reportKey = periodValue.slice(0, 7);
    const button = $('publishPublicReportBtn');
    const apiBase = 'https://api.github.com/repos/engabirbadr/mwri-shared-reports/contents/';
    button.disabled = true;
    setStatus('جارٍ تجهيز التقرير وتحديث الأرشيف الشهري والرابط الثابت...');
    try {
      const headers = {
        'Accept': 'application/vnd.github+json',
        'Authorization': 'Bearer ' + token,
        'X-GitHub-Api-Version': '2022-11-28'
      };
      const encryptedReport = await encryptPrivateReport(buildPublicReportData());
      const jsonText = JSON.stringify(encryptedReport);
      const bytes = new TextEncoder().encode(jsonText);
      let binary = '';
      bytes.forEach(byte => { binary += String.fromCharCode(byte); });
      const encodedContent = btoa(binary);

      async function saveReportFile(path, message) {
        const apiUrl = apiBase + path;
        let existingSha = null;
        const current = await fetch(apiUrl + '?ref=main', { method: 'GET', headers });
        if (current.ok) {
          const currentData = await current.json();
          existingSha = currentData.sha || null;
        } else if (current.status !== 404) {
          const detail = await current.json().catch(() => ({}));
          throw new Error('تعذر التحقق من ' + path + ': ' + (detail.message || current.status));
        }

        const payload = {
          message,
          content: encodedContent,
          branch: 'main'
        };
        if (existingSha) payload.sha = existingSha;

        const response = await fetch(apiUrl, {
          method: 'PUT',
          headers: { ...headers, 'Content-Type': 'application/json' },
          body: JSON.stringify(payload)
        });
        const result = await response.json().catch(() => ({}));
        if (!response.ok) {
          throw new Error('تعذر تحديث ' + path + ': ' + (result.message || response.status));
        }
      }

      // Keep the monthly archive and also update the stable "latest report" file.
      await saveReportFile('reports/' + reportKey + '.json', 'Publish monthly public report ' + reportKey);
      await saveReportFile('report.json', 'Update latest public pollution report ' + reportKey);

      setStatus('تم نشر تقرير ' + reportKey + ' وتحديث رابط عرض المدير الثابت. سيظهر التحديث بعد اكتمال نشر GitHub Pages.');
      const privateLinkKey = location.hash || '';
      alert('تم نشر التقرير المشفر وتحديث رابط عرض المدير الثابت بنجاح.\\nالرابط الثابت: https://engabirbadr.github.io/mwri-shared-reports/?access=Pxnp1awaO42-D0Di3S4e5dG-F_ieT3bzyjC9feyCmFU' + privateLinkKey + '\\nرابط أرشيف الشهر: https://engabirbadr.github.io/mwri-shared-reports/?access=Pxnp1awaO42-D0Di3S4e5dG-F_ieT3bzyjC9feyCmFU&report=' + reportKey + privateLinkKey);
    } catch (error) {
      showError('تعذر إكمال نشر التقرير: ' + (error.message || error) + ' — راجعي صلاحية Contents: Read and write للمفتاح. إذا تم حفظ الملف الشهري قبل ظهور الخطأ، يمكن الوصول إليه مؤقتًا من رابط الشهر.');
    } finally {
      button.disabled = false;
    }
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
    totalSheet['!rows'][0] = Object.assign({}, totalSheet['!rows'][0] || {}, { hpt: 54, hpx: 72 });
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
      ['إجمالي المتحصلات', metrics.collections.value, `${metrics.adminCount} إدارة`],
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
      monthLabel(item.month), item.garbage, item.sewage, item.total, item.covered, metrics.adminCount
    ]));
    appendSheet(wb, 'التفاصيل الشهرية', monthlyRows, [18, 20, 20, 18, 24, 14]);

    const chartSheetRows = Array.from({ length: 25 }, () => []);
    chartSheetRows[0] = ['الرسوم البيانية للمقارنة الشهرية — التقرير حتى ' + reportDateText()];
    chartSheetRows[2] = ['إجمالي المحاضر حسب الشهر'];
    chartSheetRows[2][15] = 'مقارنة محاضر المخلفات والصرف الصحي';
    chartSheetRows[24] = ['الشهر', 'محاضر المخلفات', 'محاضر الصرف الصحي', 'إجمالي المحاضر'];
    metrics.monthly.forEach(item => chartSheetRows.push([
      monthLabel(item.month), item.garbage, item.sewage, item.total
    ]));
    appendSheet(wb, 'الرسوم الشهرية', chartSheetRows, Array.from({ length: 30 }, () => 14));
    const chartSheet = wb.Sheets['الرسوم الشهرية'];
    chartSheet['!rows'] = chartSheet['!rows'] || [];
    chartSheet['!rows'][0] = { hpt: 30 };
    chartSheet['!rows'][2] = { hpt: 25 };
    chartSheet['!rows'][24] = { hpt: 22 };
    chartSheet['!merges'] = chartSheet['!merges'] || [];
    chartSheet['!merges'].push({ s: { r: 0, c: 0 }, e: { r: 0, c: 29 } });
    chartSheet['!merges'].push({ s: { r: 2, c: 0 }, e: { r: 2, c: 14 } });
    chartSheet['!merges'].push({ s: { r: 2, c: 15 }, e: { r: 2, c: 29 } });
    const monthlyChartSheetIndex = wb.SheetNames.indexOf('الرسوم الشهرية');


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
      const logoBlob = await embedMinistryLogoInXlsx(xlsxArray, totalSheetIndex);
      setStatus('جارٍ تجهيز الرسوم الشهرية داخل ملف Excel...');
      const totalChartBase64 = await svgContainerToPngBase64($('monthlyTotalChart'), 1500, false);
      const comparisonChartBase64 = await svgContainerToPngBase64($('monthlyComparisonChart'), 1500, true);
      const chartImages = [
        totalChartBase64 ? { base64: totalChartBase64, col: 0, row: 3, widthPx: 900, heightPx: 303 } : null,
        comparisonChartBase64 ? { base64: comparisonChartBase64, col: 15, row: 3, widthPx: 900, heightPx: 365 } : null
      ].filter(Boolean);
      const finalBlob = await embedMonthlyChartImagesInXlsx(logoBlob, monthlyChartSheetIndex, chartImages);
      const url = URL.createObjectURL(finalBlob);
      const link = document.createElement('a');
      link.href = url;
      link.download = `التقرير_التنفيذي_للمحاضر_${datePart}.xlsx`;
      link.click();
      setTimeout(() => URL.revokeObjectURL(url), 2000);
    } catch (error) {
      showError('تعذر إنشاء ملف Excel مع الشعار والرسوم الشهرية: ' + (error.message || error));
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
      const logoImage = $('infographicPreview').querySelector('.ministry-logo-overlay');
      if (!logoImage) throw new Error('لم يتم العثور على شعار الوزارة في الإنفوجرافيك.');
      if (!logoImage.complete || !logoImage.naturalWidth) {
        await new Promise((resolve, reject) => {
          logoImage.addEventListener('load', resolve, { once: true });
          logoImage.addEventListener('error', () => reject(new Error('تعذر تحميل شعار الوزارة لتصدير الإنفوجرافيك.')), { once: true });
        });
      }
      context.drawImage(
        logoImage,
        22 * exportScale,
        10 * exportScale,
        210 * exportScale,
        210 * exportScale
      );
      const png = await new Promise(resolve => canvas.toBlob(resolve, 'image/png'));
      if (!png) throw new Error('تعذر إنشاء صورة PNG');
      const link = document.createElement('a');
      link.href = URL.createObjectURL(png);
      link.download = 'تقرير محاضر التلوث والمخلفات.png';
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
  $('exportPublicJsonBtn').addEventListener('click', exportPublicReportJson);
  attachPrivateKeyToManagerLink();
  $('publishPublicReportBtn').addEventListener('click', publishPublicReport);
  $('protectPublishedReportsBtn').addEventListener('click', protectExistingPublishedReports);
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
