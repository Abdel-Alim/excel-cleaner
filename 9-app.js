/* منضّف الإكسل — منطق التنضيف.
   كل الحساب جوه المتصفح. الملف ما بيتبعتش لأي سيرفر. */
(function (root) {
  'use strict';

  var DEFAULT_OPTIONS = {
    headerRow: true,
    trimSpaces: true,
    normalizeDates: true,
    dateFormat: 'iso',      // 'iso' => 2024-01-05   |   'dmy' => 05/01/2024
    removeDuplicates: true,
    unifyHeaders: true,
    removeEmptyRows: true,
    numbersAsText: true
  };

  /* ---------- نصوص ---------- */

  function pad2(n) { n = String(n); return n.length < 2 ? '0' + n : n; }

  function collapseSpaces(v) {
    return String(v)
      .replace(/[\s\u00A0\u2000-\u200B\u202F\u205F\u3000]+/g, ' ')
      .trim();
  }

  function isBlank(v) {
    if (v === null || v === undefined) return true;
    if (typeof v === 'string') return v.trim() === '';
    return false;
  }

  function isDateObject(v) {
    return v && typeof v === 'object' && v.__date;
  }

  /* ---------- تواريخ ---------- */

  function isDateFmt(z) {
    if (!z || typeof z !== 'string') return false;
    var s = z
      .replace(/\[[^\]]*\]/g, '')
      .replace(/"[^"]*"/g, '')
      .replace(/\\./g, '');
    if (/general/i.test(s)) return false;
    return /[yd]/i.test(s);           // لازم يكون فيها يوم أو سنة
  }

  function validParts(y, m, d, H, M) {
    if (!(y >= 1900 && y <= 2200)) return null;
    if (!(m >= 1 && m <= 12)) return null;
    if (!(d >= 1 && d <= 31)) return null;
    var dim = new Date(Date.UTC(y, m, 0)).getUTCDate();
    if (d > dim) return null;
    var hh = null, mm = null;
    if (H !== undefined && H !== null && H !== '') {
      hh = +H; mm = (M === undefined || M === null || M === '') ? 0 : +M;
      if (!(hh >= 0 && hh <= 23) || !(mm >= 0 && mm <= 59)) return null;
    }
    return { y: y, m: m, d: d, H: hh, M: mm };
  }

  function formatParts(p, fmt) {
    if (!p) return '';
    var date = fmt === 'dmy'
      ? pad2(p.d) + '/' + pad2(p.m) + '/' + p.y
      : p.y + '-' + pad2(p.m) + '-' + pad2(p.d);
    var hasTime = (p.H !== null && p.H !== undefined) && !(p.H === 0 && (!p.M || p.M === 0));
    var time = hasTime ? ' ' + pad2(p.H) + ':' + pad2(p.M || 0) : '';
    return date + time;
  }

  function looksLikeDate(text) {
    return /^\d{1,4}[-\/]\d{1,2}[-\/]\d{1,4}(?:[ T]\d{1,2}:\d{2}(?::\d{2})?)?$/.test(String(text).trim());
  }

  /* نص شكله تاريخ: 2024-01-05 أو 5/1/2024 أو 5-1-2024 (+ وقت اختياري) */
  function partsFromText(text, dayFirst) {
    var t = String(text).trim();
    var m = /^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::\d{2})?)?$/.exec(t);
    if (m) return validParts(+m[1], +m[2], +m[3], m[4], m[5]);
    m = /^(\d{1,2})[-\/](\d{1,2})[-\/](\d{2,4})(?:[ T](\d{1,2}):(\d{2})(?::\d{2})?)?$/.exec(t);
    if (m) {
      var a = +m[1], b = +m[2], y = +m[3];
      if (m[3].length === 2) y += (y < 70 ? 2000 : 1900);
      var day, mon;
      if (a > 12 && b <= 12) { day = a; mon = b; }
      else if (b > 12 && a <= 12) { day = b; mon = a; }
      else if (dayFirst) { day = a; mon = b; }
      else { mon = a; day = b; }
      return validParts(y, mon, day, m[4], m[5]);
    }
    return null;
  }

  /* ---------- أرقام مخزّنة كنص ---------- */

  function numberFromText(text) {
    var t = String(text).trim();
    if (t === '') return { skip: 'blank' };

    if (/^[-+]?\d+$/.test(t)) {
      var digits = t.replace(/^[-+]/, '');
      if (digits.length > 1 && digits.charAt(0) === '0') return { skip: 'leadingZero' };
      if (digits.length > 15) return { skip: 'tooLong' };
      return { value: Number(t) };
    }
    if (/^[-+]?\d{1,3}(,\d{3})+(\.\d+)?$/.test(t)) {
      var plain = t.replace(/,/g, '');
      if (plain.replace(/^[-+]/, '').replace('.', '').length > 15) return { skip: 'tooLong' };
      return { value: Number(plain), plain: plain };
    }
    if (/^[-+]?\d+\.\d+$/.test(t) || /^[-+]?0\.\d+$/.test(t)) {
      if (t.replace(/^[-+]/, '').replace('.', '').length > 15) return { skip: 'tooLong' };
      var n = Number(t);
      if (!isFinite(n)) return { skip: 'notNumber' };
      return { value: n };
    }
    return { skip: 'notNumber' };
  }

  /* ---------- تحويل الشيت لشبكة قيم ---------- */

  function valueFromCell(XLSX, cell) {
    if (!cell) return null;
    if (cell.t === 'n') {
      if (cell.z && isDateFmt(cell.z) && XLSX.SSF && XLSX.SSF.parse_date_code) {
        var p = XLSX.SSF.parse_date_code(cell.v);
        if (p) return { __date: { y: p.y, m: p.m, d: p.d, H: p.H, M: p.M } };
      }
      return cell.v;
    }
    if (cell.t === 'd') {
      var dt = (cell.v instanceof Date) ? cell.v : new Date(cell.v);
      if (isNaN(dt.getTime())) return cell.v;
      return { __date: { y: dt.getFullYear(), m: dt.getMonth() + 1, d: dt.getDate(), H: dt.getHours(), M: dt.getMinutes() } };
    }
    if (cell.t === 'b') return cell.v ? 'TRUE' : 'FALSE';
    if (cell.t === 'e') return cell.w || '';
    return cell.v;
  }

  function gridFromSheet(XLSX, ws) {
    if (!ws || !ws['!ref']) return [];
    var range = XLSX.utils.decode_range(ws['!ref']);
    var rows = [];
    for (var R = range.s.r; R <= range.e.r; R++) {
      var row = [];
      for (var C = range.s.c; C <= range.e.c; C++) {
        row.push(valueFromCell(XLSX, ws[XLSX.utils.encode_cell({ r: R, c: C })]));
      }
      rows.push(row);
    }
    return rows;
  }

  /* ---------- تنضيف شيت واحد ---------- */

  function cellToText(v) {
    if (v === null || v === undefined) return '';
    if (isDateObject(v)) return formatParts(v.__date, 'iso');
    return String(v);
  }

  function cleanSheet(name, grid, opts) {
    var o = Object.assign({}, DEFAULT_OPTIONS, opts || {});
    var steps = [];
    var rows = grid.map(function (r) { return r.slice(); });
    var rowsIn = rows.length;
    var width = rows.reduce(function (m, r) { return Math.max(m, r.length); }, 0);
    rows = rows.map(function (r) { var c = r.slice(); while (c.length < width) c.push(null); return c; });

    /* أعمدة فاضية في الآخر */
    var lastCol = width - 1;
    while (lastCol >= 0 && rows.every(function (r) { return isBlank(r[lastCol]); })) lastCol--;
    var droppedCols = width - 1 - lastCol;
    var cols = lastCol + 1;
    rows = rows.map(function (r) { return r.slice(0, cols); });

    if (cols <= 0) {
      return {
        name: name, rowsIn: rowsIn, rowsOut: 0, cols: 0, headers: [], rows: [],
        droppedCols: 0, steps: [], empty: true
      };
    }

    /* عناوين الأعمدة */
    var headers, body;
    if (o.headerRow && rows.length) {
      headers = rows[0].map(function (v) { return cellToText(v); });
      body = rows.slice(1);
    } else {
      headers = [];
      for (var i = 0; i < cols; i++) headers.push('عمود ' + (i + 1));
      body = rows;
    }
    var headersBefore = headers.slice();

    if (o.headerRow && o.unifyHeaders) {
      var seen = {};
      var changed = [];
      headers = headers.map(function (h, idx) {
        var before = h;
        var after = collapseSpaces(h);
        if (after === '') after = 'عمود ' + (idx + 1);
        var base = after, k = 2;
        while (Object.prototype.hasOwnProperty.call(seen, after)) { after = base + ' (' + k + ')'; k++; }
        seen[after] = true;
        if (before !== after) changed.push({ col: idx + 1, before: before, after: after });
        return after;
      });
      steps.push({
        key: 'unifyHeaders',
        label: 'توحيد عناوين الأعمدة',
        count: changed.length,
        unit: changed.length === 1 ? 'عنوان' : 'عنوان',
        items: changed.slice(0, 6),
        more: Math.max(0, changed.length - 6)
      });
    }

    /* الفراغات الزايدة */
    var trimCount = 0;
    if (o.trimSpaces) {
      body = body.map(function (r) {
        return r.map(function (v) {
          if (typeof v === 'string') {
            var after = collapseSpaces(v);
            if (after !== v) { trimCount++; return after; }
          }
          return v;
        });
      });
      steps.push({ key: 'trimSpaces', label: 'حذف الفراغات الزايدة', count: trimCount, unit: 'خلية' });
    }

    /* التواريخ */
    var dateCount = 0, dateExamples = [], badDates = 0;
    if (o.normalizeDates) {
      body = body.map(function (r) {
        return r.map(function (v) {
          var before = null, parts = null;
          if (isDateObject(v)) { parts = v.__date; before = formatParts(parts, 'iso'); }
          else if (typeof v === 'string' && v.trim() !== '') {
            parts = partsFromText(v, true);
            if (parts) before = v;
            else if (looksLikeDate(v)) badDates++;
          }
          if (!parts) return v;
          var after = formatParts(parts, o.dateFormat);
          if (after === before && typeof v === 'string') return v;
          if (typeof v === 'string' && after === v) return v;
          dateCount++;
          if (dateExamples.length < 4 && before !== after) dateExamples.push({ before: before, after: after });
          return after;
        });
      });
      steps.push({
        key: 'normalizeDates', label: 'توحيد شكل التواريخ', count: dateCount, unit: 'تاريخ', items: dateExamples,
        note: badDates ? ('سيبنا ' + badDates + ' خلية شكلها تاريخ بس مش تاريخ صحيح (زي 31/2)') : ''
      });
    }

    /* الأرقام المخزّنة كنص */
    var numCount = 0, numSkipped = 0, numExamples = [], skipReasons = { leadingZero: 0, tooLong: 0 };
    if (o.numbersAsText) {
      body = body.map(function (r) {
        return r.map(function (v) {
          if (typeof v !== 'string' || v.trim() === '') return v;
          var res = numberFromText(v);
          if (res.skip) {
            if (res.skip === 'leadingZero' || res.skip === 'tooLong') {
              numSkipped++;
              skipReasons[res.skip]++;
            }
            return v;
          }
          numCount++;
          if (numExamples.length < 4) numExamples.push({ before: v, after: String(res.value) });
          return res.value;
        });
      });
      steps.push({
        key: 'numbersAsText', label: 'تبويب الأرقام المخزّنة كنص',
        count: numCount, unit: 'خلية', items: numExamples,
        note: numSkipped ? ('سيبنا ' + numSkipped + ' خلية زي ما هي: ' +
          (skipReasons.leadingZero ? skipReasons.leadingZero + ' بادئة صفر (زي أرقام الموبايل والأكواد)' : '') +
          (skipReasons.leadingZero && skipReasons.tooLong ? ' و ' : '') +
          (skipReasons.tooLong ? skipReasons.tooLong + ' أطول من 15 رقم' : '')) : ''
      });
    }

    /* الصفوف الفاضية */
    var emptyRemoved = 0;
    if (o.removeEmptyRows) {
      var kept = [];
      body.forEach(function (r) {
        var blank = r.every(isBlank);
        if (blank) emptyRemoved++; else kept.push(r);
      });
      body = kept;
      steps.push({ key: 'removeEmptyRows', label: 'حذف الصفوف الفاضية', count: emptyRemoved, unit: 'صف' });
    }

    /* الصفوف المكررة */
    var dupRemoved = 0, dupGroups = 0;
    if (o.removeDuplicates) {
      var seenRows = {}, out = [];
      body.forEach(function (r) {
        var key = r.map(function (v) { return isBlank(v) ? '' : String(v); }).join('\u0001');
        if (Object.prototype.hasOwnProperty.call(seenRows, key)) {
          if (seenRows[key] === 1) dupGroups++;
          seenRows[key]++;
          dupRemoved++;
        } else {
          seenRows[key] = 1;
          out.push(r);
        }
      });
      body = out;
      steps.push({ key: 'removeDuplicates', label: 'حذف الصفوف المكررة', count: dupRemoved, unit: 'صف', note: dupGroups ? ('في ' + dupGroups + ' مجموعة مكررة') : '' });
    }

    return {
      name: name,
      rowsIn: rowsIn,
      rowsOut: body.length,
      cols: cols,
      headers: headers,
      headersBefore: headersBefore,
      rows: body,
      droppedCols: droppedCols,
      steps: steps,
      empty: false
    };
  }

  function cleanWorkbook(XLSX, wb, opts) {
    return wb.SheetNames.map(function (nm) {
      return cleanSheet(nm, gridFromSheet(XLSX, wb.Sheets[nm]), opts);
    });
  }

  var api = {
    DEFAULT_OPTIONS: DEFAULT_OPTIONS,
    cleanSheet: cleanSheet,
    cleanWorkbook: cleanWorkbook,
    gridFromSheet: gridFromSheet,
    collapseSpaces: collapseSpaces,
    partsFromText: partsFromText,
    formatParts: formatParts,
    numberFromText: numberFromText,
    isDateFmt: isDateFmt
  };

  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.Cleaner = api;
})(typeof window !== 'undefined' ? window : this);
