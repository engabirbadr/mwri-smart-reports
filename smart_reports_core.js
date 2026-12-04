(function (root) {
  'use strict';

  const ADMIN_DEFS = [
    { id: 'aswan', name: 'الإدارة العامة لرى أسوان', aliases: ['اسوان'] },
    { id: 'east_qena', name: 'الإدارة العامة لرى شرق قنا', aliases: ['شرق قنا'] },
    { id: 'west_qena', name: 'الإدارة العامة لرى غرب قنا', aliases: ['غرب قنا'] },
    { id: 'sohag', name: 'الإدارة العامة لرى سوهاج', aliases: ['سوهاج'] },
    { id: 'assiut', name: 'الإدارة العامة لرى أسيوط', aliases: ['اسيوط', 'أسيوط'] },
    { id: 'east_minya', name: 'الإدارة العامة لرى شرق المنيا', aliases: ['شرق المنيا'] },
    { id: 'west_minya', name: 'الإدارة العامة لرى غرب المنيا', aliases: ['غرب المنيا'] },
    { id: 'beni_suef', name: 'الإدارة العامة لرى بنى سويف', aliases: ['بنى سويف', 'بني سويف'] },
    { id: 'east_fayoum', name: 'الإدارة العامة لرى شرق الفيوم', aliases: ['شرق الفيوم'] },
    { id: 'west_fayoum', name: 'الإدارة العامة لرى غرب الفيوم', aliases: ['غرب الفيوم'] },
    { id: 'giza', name: 'الإدارة العامة لرى الجيزة', aliases: ['الجيزة'] },
    { id: 'helwan', name: 'الإدارة العامة لرى حلوان', aliases: ['حلوان'] },
    { id: 'qalyubia', name: 'الإدارة العامة لرى القليوبية', aliases: ['القليوبيه', 'القليوبية'] },
    { id: 'monufia', name: 'الإدارة العامة لرى المنوفية', aliases: ['المنوفيه', 'المنوفبه'] },
    { id: 'gharbia', name: 'الإدارة العامة لرى الغربية', aliases: ['الغربية', 'الغربيه'] },
    { id: 'zifta', name: 'الإدارة العامة لرى زفتى', aliases: ['زفتى', 'زفتي'] },
    { id: 'east_sharqia', name: 'الإدارة العامة لرى شرق الشرقية', aliases: ['شرق الشرقية'] },
    { id: 'west_sharqia', name: 'الإدارة العامة لرى غرب الشرقية', aliases: ['غرب الشرقية'] },
    { id: 'salehiya', name: 'الإدارة العامة لرى الصالحية', aliases: ['الصالحية', 'الصلاحيه'] },
    { id: 'south_dakahlia', name: 'الإدارة العامة لرى جنوب الدقهلية', aliases: ['جنوب الدقهلية', 'جنوب الدقهليه'] },
    { id: 'east_dakahlia', name: 'الإدارة العامة لرى شرق الدقهلية', aliases: ['شرق الدقهلية', 'شرق الدقهليه'] },
    { id: 'west_dakahlia', name: 'الإدارة العامة لرى غرب الدقهلية', aliases: ['غرب الدقهلية', 'غرب الدقهليه'] },
    { id: 'beheira', name: 'الإدارة العامة لرى البحيرة', aliases: ['البحيرة', 'البحيره'] },
    { id: 'west_beheira', name: 'الإدارة العامة لرى غرب البحيرة', aliases: ['غرب البحيرة', 'غرب البحيره'] },
    { id: 'east_kafr_elsheikh', name: 'الإدارة العامة لرى شرق كفر الشيخ', aliases: ['شرق كفرالشيخ', 'شرق كفر الشيخ'] },
    { id: 'west_kafr_elsheikh', name: 'الإدارة العامة لرى غرب كفر الشيخ', aliases: ['غرب كفرالشيخ', 'غرب كفر الشيخ'] },
    { id: 'ismailia', name: 'الإدارة العامة لرى الاسماعيلية', aliases: ['الاسماعيلية', 'الاسماعيليه'] },
    { id: 'nasr', name: 'الإدارة العامة لرى النصر', aliases: ['النصر'] },
    { id: 'nubaria', name: 'الإدارة العامة لرى النوبارية', aliases: ['النوبارية', 'النوباريه'] },
    { id: 'salam', name: 'الإدارة العامة لرى السلام', aliases: ['السلام'] },
    { id: 'damietta', name: 'الإدارة العامة لرى دمياط', aliases: ['دمياط'] },
    { id: 'delta_barrages', name: 'الإدارة العامة لرى قناطر الدلتا', aliases: ['قناطر الدلتا'] }
  ];

  const MONTH_NAMES = {
    1: 'يناير', 2: 'فبراير', 3: 'مارس', 4: 'أبريل', 5: 'مايو', 6: 'يونيو',
    7: 'يوليو', 8: 'أغسطس', 9: 'سبتمبر', 10: 'أكتوبر', 11: 'نوفمبر', 12: 'ديسمبر'
  };

  function normalizeText(value) {
    let s = String(value == null ? '' : value).normalize('NFKC').toLowerCase();
    s = s.replace(/[\u064B-\u065F\u0670\u0640]/g, '');
    s = s.replace(/[أإآٱ]/g, 'ا').replace(/ى/g, 'ي').replace(/ة/g, 'ه').replace(/ؤ/g, 'و').replace(/ئ/g, 'ي');
    s = s.replace(/[ـ،؛:：,.\-_/\\()[\]{}]+/g, ' ');
    return s.replace(/\s+/g, ' ').trim();
  }

  function normalizeDigits(value) {
    return String(value == null ? '' : value)
      .replace(/[٠-٩]/g, d => String('٠١٢٣٤٥٦٧٨٩'.indexOf(d)))
      .replace(/[۰-۹]/g, d => String('۰۱۲۳۴۵۶۷۸۹'.indexOf(d)));
  }

  function isGarbageLabel(value) {
    const t = normalizeText(value);
    return t.includes('قم') || t.includes('مخلفات');
  }

  function isSewageLabel(value) {
    return normalizeText(value).includes('صرف');
  }

  function parseNumeric(value) {
    if (typeof value === 'number' && Number.isFinite(value)) return value;
    if (value == null || value === '') return null;
    const raw = normalizeDigits(String(value)).trim();
    const n = normalizeText(raw);
    if (!raw) return null;
    if (/^(لا يوجد|لايوجد|لا شىء|لاشيء|صفر)$/.test(n)) return 0;
    if (/^[-–—]$/.test(raw)) return null;
    if (/^[✓✔√☑]$/.test(raw)) return 1;
    let cleaned = raw
      .replace(/[٬,]/g, '')
      .replace(/٫/g, '.')
      .replace(/جنيه|جنيهات|جم|egp/gi, '')
      .replace(/\s+/g, '')
      .replace(/[^0-9.+\-]/g, '');
    if (!cleaned || !/[0-9]/.test(cleaned)) return null;
    const parsed = Number(cleaned);
    return Number.isFinite(parsed) ? parsed : null;
  }

  function findHeader(rows) {
    let best = null;
    const scanLimit = Math.min(rows.length, 30);
    for (let r = 0; r < scanLimit; r++) {
      const row = rows[r] || [];
      const hits = [];
      let hasGarbage = false;
      let hasSewage = false;
      for (let c = 5; c < row.length; c++) {
        if (isGarbageLabel(row[c])) { hits.push({ col: c, type: 'garbage' }); hasGarbage = true; }
        else if (isSewageLabel(row[c])) { hits.push({ col: c, type: 'sewage' }); hasSewage = true; }
      }
      if (hits.length >= 4 && hasGarbage && hasSewage) {
        const score = hits.length + (r < 10 ? 2 : 0);
        if (!best || score > best.score) best = { rowIndex: r, hits, score };
      }
    }
    return best;
  }

  function extractMonth(text) {
    const n = normalizeDigits(text);
    // Parent headers such as 6/2026 are normalized to "6 2026" before parsing.
    const yearMonth = n.match(/(?:^|\D)(1[0-2]|0?[1-9])\s*[/\- ]\s*(20[0-9]{2})(?:\D|$)/);
    if (yearMonth) {
      const month = Number(yearMonth[1]);
      return yearMonth[2] + '-' + String(month).padStart(2, '0');
    }
    const m = n.match(/شهر\s*([0-9]{1,2})/);
    if (m) {
      const month = Number(m[1]);
      return month >= 1 && month <= 12 ? month : null;
    }
    const t = normalizeText(n);
    const names = [
      ['يناير', 1], ['فبراير', 2], ['مارس', 3], ['ابريل', 4], ['أبريل', 4],
      ['مايو', 5], ['يونيو', 6], ['يونيه', 6], ['يوليو', 7], ['اغسطس', 8],
      ['أغسطس', 8], ['سبتمبر', 9], ['اكتوبر', 10], ['أكتوبر', 10],
      ['نوفمبر', 11], ['ديسمبر', 12]
    ];
    const match = names.find(([name]) => t.includes(normalizeText(name)));
    return match ? match[1] : null;
  }

  function compareMonthKeys(a, b) {
    const parse = value => {
      const s = String(value);
      const m = s.match(/^(20[0-9]{2})-(0[1-9]|1[0-2])$/);
      return m ? Number(m[1]) * 100 + Number(m[2]) : Number(s);
    };
    return parse(a) - parse(b);
  }
  function locateColumns(rows, headerIndex, totalRows = []) {
    const parent = rows[headerIndex - 1] || [];
    const child = rows[headerIndex] || [];
    const candidates = { months: {}, cumulative: {}, collection: {} };
    let currentParent = '';
    const totalRowSet = new Set(totalRows);

    const numericCoverage = (columnIndex) => {
      let count = 0;
      const start = headerIndex + 1;
      const end = Math.min(rows.length, start + 1500);
      for (let r = start; r < end; r++) {
        if (totalRowSet.has(r)) continue;
        if (parseNumeric((rows[r] || [])[columnIndex]) != null) count++;
      }
      return count;
    };

    const totalCoverage = (columnIndex) => totalRows.reduce((count, rowIndex) => {
      const value = (rows[rowIndex] || [])[columnIndex];
      return count + (value != null && String(value).trim() !== '' ? 1 : 0);
    }, 0);

    for (let c = 0; c < Math.max(parent.length, child.length); c++) {
      const parentCell = parent[c];
      if (parentCell != null && String(parentCell).trim() !== '') currentParent = normalizeText(parentCell);
      const childCell = child[c];
      const type = isGarbageLabel(childCell) ? 'garbage' : (isSewageLabel(childCell) ? 'sewage' : null);
      if (!type) continue;

      const month = extractMonth(currentParent);
      if (month != null) {
        candidates.months[month] = candidates.months[month] || { garbage: [], sewage: [] };
        candidates.months[month][type].push(c);
      } else if (/منذ|تراكمي|المنشور/.test(currentParent)) {
        (candidates.cumulative[type] ||= []).push(c);
      } else if (/تحص|متحصل/.test(currentParent)) {
        (candidates.collection[type] ||= []).push(c);
      }
    }

    const chooseBest = (list) => {
      if (!list || !list.length) return null;
      // Repeated headings are ranked by values on the official total row first.
      return [...list].sort((a, b) =>
        totalCoverage(b) - totalCoverage(a) ||
        numericCoverage(b) - numericCoverage(a) ||
        a - b
      )[0];
    };

    const columns = { months: {}, cumulative: {}, collection: {} };
    Object.keys(candidates.months).forEach(month => {
      columns.months[month] = {
        garbage: chooseBest(candidates.months[month].garbage),
        sewage: chooseBest(candidates.months[month].sewage)
      };
    });
    ['garbage', 'sewage'].forEach(type => {
      columns.cumulative[type] = chooseBest(candidates.cumulative[type]);
      columns.collection[type] = chooseBest(candidates.collection[type]);
    });
    return columns;
  }

  function isTotalRow(row) {
    // Aggregate labels belong to the left-hand descriptor columns; ignore text
    // in case-description fields so an ordinary detail row is never misread as a total.
    return (row || []).slice(0, 8).some(value => /(اجمال|المجموع|total)/.test(normalizeText(value)));
  }

  function findTotalRows(rows, dataStart, lastNonEmpty) {
    const explicit = [];
    for (let r = dataStart; r <= lastNonEmpty; r++) {
      if (isTotalRow(rows[r] || [])) explicit.push(r);
    }
    if (explicit.length) return { rows: explicit, source: 'explicit-total-row' };

    // Some templates put totals in a final numeric row without writing "الإجمالي".
    const inferred = [];
    const scanStart = Math.max(dataStart, lastNonEmpty - 12);
    for (let r = lastNonEmpty; r >= scanStart; r--) {
      const row = rows[r] || [];
      const hasDetailFields = row.slice(0, 8).some(value =>
        value != null && String(value).trim() !== ''
      );
      const numericCountColumns = row.slice(8).filter(value => parseNumeric(value) != null).length;
      if (!hasDetailFields && numericCountColumns >= 3) inferred.push(r);
    }
    if (inferred.length) return { rows: inferred.sort((a, b) => a - b), source: 'unlabelled-bottom-total-row' };

    // If a sheet has only one data row, use that one row as its total source.
    if (lastNonEmpty === dataStart) return { rows: [lastNonEmpty], source: 'single-data-row' };

    return { rows: [], source: 'missing-total-row' };
  }

  function parseSummaryValue(value) {
    if (value == null) return 0;
    if (typeof value === 'number' && Number.isFinite(value)) return value;
    const raw = normalizeDigits(String(value)).trim();
    if (!raw || /^[-–—]+$/.test(raw)) return 0;
    const normalized = normalizeText(raw);
    if (/^(لا يوجد|لايوجد|لا شيء|لاشيء|صفر)$/.test(normalized)) return 0;

    // In text totals such as "إجمالي شهر 6 قمامة 71", take the final number only.
    const cleaned = raw.replace(/[٬,]/g, '').replace(/٫/g, '.');
    const matches = cleaned.match(/-?\d+(?:\.\d+)?/g);
    if (matches && matches.length) {
      const number = Number(matches[matches.length - 1]);
      return Number.isFinite(number) ? number : 0;
    }
    return 0;
  }

  function readColumnTotal(rows, totalRows, colIndex, totalSource) {
    if (colIndex == null) return { value: 0, source: 'missing-column-as-zero' };
    if (!totalRows || !totalRows.length) return { value: 0, source: 'no-total-row-as-zero' };

    for (const rowIndex of totalRows) {
      const cell = (rows[rowIndex] || [])[colIndex];
      if (cell == null || String(cell).trim() === '') continue;
      return {
        value: parseSummaryValue(cell),
        source: (totalSource || 'total-row') + '-row-' + (rowIndex + 1)
      };
    }
    return { value: 0, source: 'blank-total-as-zero' };
  }

  function matchAdministration(fileName, sheetName, rows) {
    const evidence = normalizeText(fileName + ' ' + (sheetName || '') + ' ' + ((rows[1] || [])[0] || ''));
    // Longer aliases are tested first, preventing east/west names from collapsing into the general name.
    const candidates = [];
    ADMIN_DEFS.forEach(admin => admin.aliases.forEach(alias => {
      const n = normalizeText(alias);
      if (n && evidence.includes(n)) candidates.push({ admin, length: n.length });
    }));
    candidates.sort((a, b) => b.length - a.length);
    return candidates.length ? candidates[0].admin : null;
  }

  function getRowsFromWorkbook(workbook) {
    if (!workbook || !workbook.SheetNames || !workbook.SheetNames.length) {
      throw new Error('لا توجد أوراق عمل داخل الملف');
    }
    const candidates = [];
    for (const sheetName of workbook.SheetNames) {
      const sheet = workbook.Sheets[sheetName];
      if (!sheet) continue;
      const rows = root.XLSX.utils.sheet_to_json(sheet, {
        header: 1, raw: true, defval: null, blankrows: true
      });
      const header = findHeader(rows);
      if (header) candidates.push({ sheetName, rows, header, score: header.score });
    }
    candidates.sort((a, b) => b.score - a.score);
    if (!candidates.length) throw new Error('لم يتم العثور على صف عناوين يحتوي على تصنيفي القمامة والصرف الصحي');
    return candidates[0];
  }

  function parseWorkbook(workbook, fileName) {
    const selected = getRowsFromWorkbook(workbook);
    const rows = selected.rows;
    const headerIndex = selected.header.rowIndex;
    const dataStart = headerIndex + 1;

    let lastNonEmpty = rows.length - 1;
    while (lastNonEmpty >= dataStart && !(rows[lastNonEmpty] || []).some(v => v != null && String(v).trim() !== '')) {
      lastNonEmpty--;
    }

    const totalInfo = findTotalRows(rows, dataStart, lastNonEmpty);
    const totalRows = totalInfo.rows;
    const columns = locateColumns(rows, headerIndex, totalRows);
    const admin = matchAdministration(fileName, selected.sheetName, rows);
    const warnings = [];

    if (!admin) warnings.push('تعذر تحديد اسم الإدارة من اسم الملف وبيانات الورقة');
    if (totalInfo.source === 'missing-total-row') {
      warnings.push('لم يتم العثور على صف إجمالي واضح أسفل البيانات؛ تم احتساب القيم الإجمالية غير المتاحة بصفر، ولم يتم جمع صفوف التفاصيل');
    } else if (totalInfo.source === 'single-data-row') {
      warnings.push('الملف يحتوي على صف بيانات واحد فقط ولا يوجد صف إجمالي منفصل؛ تم استخدام صف البيانات الوحيد كمصدر للقيم');
    }
    if (columns.cumulative.garbage == null) warnings.push('عمود إجمالي محاضر المخلفات التراكمي غير موجود؛ احتُسب صفرًا');
    if (columns.cumulative.sewage == null) warnings.push('عمود إجمالي محاضر الصرف الصحي التراكمي غير موجود؛ احتُسب صفرًا');
    if (columns.collection.garbage == null || columns.collection.sewage == null) {
      warnings.push('أحد عمودي المتحصلات غير موجود؛ العمود غير الموجود احتُسب صفرًا');
    }
    Object.keys(columns.months).forEach(month => {
      const pair = columns.months[month];
      if (pair.garbage == null || pair.sewage == null) {
        warnings.push('أحد عمودي المحاضر في شهر ' + month + ' غير موجود؛ احتُسب صفرًا');
      }
    });

    const readPair = pair => ({
      garbage: readColumnTotal(rows, totalRows, pair.garbage, totalInfo.source),
      sewage: readColumnTotal(rows, totalRows, pair.sewage, totalInfo.source)
    });

    const cumulativeRead = readPair(columns.cumulative);
    const collectionRead = readPair(columns.collection);

    const monthly = {};
    Object.keys(columns.months).sort(compareMonthKeys).forEach(month => {
      monthly[month] = readPair(columns.months[month]);
    });

    const monthsPresent = Object.keys(monthly).sort(compareMonthKeys);
    const monthlyGarbage = monthsPresent.reduce((sum, month) => sum + (monthly[month].garbage.value || 0), 0);
    const monthlySewage = monthsPresent.reduce((sum, month) => sum + (monthly[month].sewage.value || 0), 0);

    let reconciliation = null;
    if (monthsPresent.length) {
      reconciliation = {
        garbageDifference: monthlyGarbage - cumulativeRead.garbage.value,
        sewageDifference: monthlySewage - cumulativeRead.sewage.value
      };
      if (Math.abs(reconciliation.garbageDifference) > 0.000001 ||
          Math.abs(reconciliation.sewageDifference) > 0.000001) {
        warnings.push('يوجد فرق بين مجموع الأشهر المتاحة والإجمالي التراكمي؛ راجعي الفترة وبداية التراكمي قبل اعتبار الفرق خطأ');
      }
    }

    return {
      fileName,
      sheetName: selected.sheetName,
      adminId: admin ? admin.id : null,
      adminName: admin ? admin.name : null,
      headerRow: headerIndex + 1,
      dataStartRow: dataStart + 1,
      totalRow: totalRows.length ? totalRows[0] + 1 : null,
      totalRows: totalRows.map(index => index + 1),
      totalRowSource: totalInfo.source,
      columns,
      monthsPresent,
      cumulative: {
        garbage: cumulativeRead.garbage.value,
        sewage: cumulativeRead.sewage.value,
        garbageSource: cumulativeRead.garbage.source,
        sewageSource: cumulativeRead.sewage.source
      },
      collections: {
        garbage: collectionRead.garbage.value,
        sewage: collectionRead.sewage.value,
        garbageSource: collectionRead.garbage.source,
        sewageSource: collectionRead.sewage.source
      },
      monthly: Object.fromEntries(Object.entries(monthly).map(([month, pair]) => [month, {
        garbage: pair.garbage.value,
        sewage: pair.sewage.value,
        garbageSource: pair.garbage.source,
        sewageSource: pair.sewage.source
      }])),
      reconciliation,
      warnings
    };
  }

  const api = { ADMIN_DEFS, MONTH_NAMES, normalizeText, parseNumeric, findHeader, locateColumns, matchAdministration, parseWorkbook, compareMonthKeys };
  root.SmartReportsCore = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof window !== 'undefined' ? window : globalThis);
