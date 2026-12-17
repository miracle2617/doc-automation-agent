/* ==========================================================================
   문서 자동화 · xlsx-pivot.js
   네이티브 피벗 테이블 — pivotTableDefinition + pivotCacheDefinition + pivotCacheRecords
   · 원본 표를 읽어 행/열/값 집계를 계산하고, 엑셀이 다시 계산하지 않아도
     화면·다른 뷰어에서 바로 읽히는 '캐시된 셀 값'까지 함께 채운다.
   · refreshOnLoad="1" — 엑셀에서 열면 원본 표 기준으로 스스로 새로 고친다.
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});
  var C = ATC.core;
  var esc = C.escXml;

  var NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

  function colLetter(n) {
    var s = '';
    while (n > 0) {
      var m = (n - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function toNum(v) {
    if (typeof v === 'number') return isFinite(v) ? v : null;
    var n = C.toNumber(v);
    return n === null || !isFinite(n) ? null : n;
  }

  function isBlank(v) {
    return v === null || v === undefined || v === '';
  }

  /* 숫자·문자·'1월' 같은 값을 사람이 기대하는 순서로 정렬한다 */
  function compareVal(a, b) {
    var an = toNum(a), bn = toNum(b);
    if (an !== null && bn !== null) return an - bn;
    var as = String(a), bs = String(b);
    var am = as.match(/^(\D*?)(\d+)(.*)$/), bm = bs.match(/^(\D*?)(\d+)(.*)$/);
    if (am && bm && am[1] === bm[1]) {
      var d = Number(am[2]) - Number(bm[2]);
      if (d) return d;
      return am[3] < bm[3] ? -1 : am[3] > bm[3] ? 1 : 0;
    }
    return as < bs ? -1 : as > bs ? 1 : 0;
  }

  function distinct(values) {
    var seen = {}, out = [];
    values.forEach(function (v) {
      var k = isBlank(v) ? '\u0000blank' : String(v);
      if (seen[k]) return;
      seen[k] = true;
      out.push(isBlank(v) ? '' : v);
    });
    return out;
  }

  function aggregate(fn, nums, count) {
    var vals = nums.filter(function (v) { return v !== null; });
    if (fn === 'count') return count;
    if (fn === 'counta') return count;
    if (!vals.length) return fn === 'sum' ? 0 : null;
    if (fn === 'average') return vals.reduce(function (a, b) { return a + b; }, 0) / vals.length;
    if (fn === 'min') return Math.min.apply(null, vals);
    if (fn === 'max') return Math.max.apply(null, vals);
    return vals.reduce(function (a, b) { return a + b; }, 0);
  }

  function fnLabel(fn) {
    return ({ sum: '합계', count: '개수', counta: '개수', average: '평균', min: '최소', max: '최대' })[fn] || '합계';
  }

  /* ------------------------------------------------------------- 계산 */
  /**
   * spec = {
   *   source: {sheet, ref, headers:[..], rows:[[..]], types:['text'|'number']},
   *   rowFields: ['부서'], colFields: ['월'], filters: [],
   *   values: [{field:'매출', fn:'sum', caption:'합계: 매출'}]
   * }
   */
  function compute(spec) {
    var src = spec.source || {};
    var headers = src.headers || [];
    var rows = src.rows || [];
    var rowIdx = (spec.rowFields || []).map(function (f) { return headers.indexOf(f); });
    var colIdx = (spec.colFields || []).map(function (f) { return headers.indexOf(f); });
    var vals = (spec.values || []).map(function (v) {
      return { field: v.field, idx: headers.indexOf(v.field), fn: v.fn || 'sum', caption: v.caption || (fnLabel(v.fn) + ': ' + v.field), numFmtId: v.numFmtId };
    }).filter(function (v) { return v.idx >= 0; });

    var rowItems = rowIdx.length ? [] : [[]];
    if (rowIdx.length === 1) rowItems = distinct(rows.map(function (r) { return r[rowIdx[0]]; })).sort(compareVal).map(function (v) { return [v]; });
    if (rowIdx.length >= 2) {
      var tree = {};
      rows.forEach(function (r) {
        var a = isBlank(r[rowIdx[0]]) ? '' : String(r[rowIdx[0]]);
        var b = isBlank(r[rowIdx[1]]) ? '' : String(r[rowIdx[1]]);
        tree[a] = tree[a] || {};
        tree[a][b] = true;
      });
      rowItems = [];
      Object.keys(tree).sort(compareVal).forEach(function (a) {
        Object.keys(tree[a]).sort(compareVal).forEach(function (b) { rowItems.push([a, b]); });
      });
    }

    var groups;
    if (!colIdx.length) {
      groups = [{ key: [], label: '' }];
    } else if (colIdx.length === 1) {
      groups = distinct(rows.map(function (r) { return r[colIdx[0]]; })).sort(compareVal).map(function (v) {
        return { key: [v], label: String(isBlank(v) ? '(빈 값)' : v) };
      });
    } else {
      var gt = {};
      rows.forEach(function (r) {
        var a = isBlank(r[colIdx[0]]) ? '' : String(r[colIdx[0]]);
        var b = isBlank(r[colIdx[1]]) ? '' : String(r[colIdx[1]]);
        gt[a] = gt[a] || {};
        gt[a][b] = true;
      });
      groups = [];
      Object.keys(gt).sort(compareVal).forEach(function (a) {
        Object.keys(gt[a]).sort(compareVal).forEach(function (b) {
          groups.push({ key: [a, b], label: a + ' · ' + b });
        });
      });
    }

    /* (행, 열그룹, 값필드) 별 집계 — 셀 · 행합계 · 열합계 · 전체합계를 한 번에 모은다 */
    function gsKey(arr) { return arr.map(function (v) { return String(isBlank(v) ? '' : v); }).join('\u0001'); }
    var cells = {}, rowTot = {}, colTot = {};
    var grand = vals.map(function () { return { nums: [], count: 0 }; });
    function slot(store, key, vi) {
      if (!store[key]) {
        store[key] = vals.map(function () { return { nums: [], count: 0 }; });
      }
      return store[key][vi];
    }
    rows.forEach(function (r) {
      var rk = rowIdx.map(function (i) { return String(isBlank(r[i]) ? '' : r[i]); }).join('\u0001');
      var gk = gsKey(colIdx.map(function (i) { return r[i]; }));
      vals.forEach(function (v, vi) {
        var raw = r[v.idx];
        var n = toNum(raw);
        [slot(cells, rk + '\u0002' + gk, vi), slot(rowTot, rk, vi), slot(colTot, gk, vi), grand[vi]].forEach(function (s) {
          if (!isBlank(raw)) s.count += 1;
          if (n !== null) s.nums.push(n);
        });
      });
    });

    var head = (spec.rowFields || []).slice(0, Math.max(1, rowIdx.length));
    if (!head.length) head = [spec.rowCaption || '행 레이블'];
    var header = head.slice();
    groups.forEach(function (g) {
      vals.forEach(function (v) {
        var label;
        if (!colIdx.length) label = v.caption;
        else if (vals.length === 1) label = g.label;
        else label = g.label + ' · ' + v.caption;
        header.push(label);
      });
    });
    /* 열 필드가 있으면 맨 오른쪽에 총합계 열을 둔다 (엑셀과 같은 모양) */
    var hasTotalCol = colIdx.length > 0;
    if (hasTotalCol) {
      vals.forEach(function (v) { header.push(vals.length > 1 ? '합계 · ' + v.field : '합계'); });
    }
    var groupRow = null;

    var body = rowItems.map(function (ri) {
      var line = ri.slice();
      var rk = ri.map(function (v) { return String(v); }).join('\u0001');
      groups.forEach(function (g) {
        var cell = cells[rk + '\u0002' + gsKey(g.key)] || vals.map(function () { return { nums: [], count: 0 }; });
        vals.forEach(function (v, vi) { line.push(aggregate(v.fn, cell[vi].nums, cell[vi].count)); });
      });
      if (hasTotalCol) {
        var rt = rowTot[rk] || vals.map(function () { return { nums: [], count: 0 }; });
        vals.forEach(function (v, vi) { line.push(aggregate(v.fn, rt[vi].nums, rt[vi].count)); });
      }
      return line;
    });

    var total = ['총합계'];
    groups.forEach(function (g) {
      var ct = colTot[gsKey(g.key)] || vals.map(function () { return { nums: [], count: 0 }; });
      vals.forEach(function (v, vi) { total.push(aggregate(v.fn, ct[vi].nums, ct[vi].count)); });
    });
    if (hasTotalCol) {
      vals.forEach(function (v, vi) { total.push(aggregate(v.fn, grand[vi].nums, grand[vi].count)); });
    }
    while (total.length < header.length) total.push(null);

    var groupTotals = groups.map(function (g) {
      var ct = colTot[gsKey(g.key)] || vals.map(function () { return { nums: [], count: 0 }; });
      return vals.map(function (v, vi) { return aggregate(v.fn, ct[vi].nums, ct[vi].count); });
    });

    return {
      header: header,
      groupRow: groupRow,
      groupTotals: groupTotals,
      body: body,
      total: total,
      rowItems: rowItems,
      groups: groups,
      values: vals,
      nCols: header.length,
      hasTotalCol: hasTotalCol,
      colTypes: ['text'].concat(
        groups.reduce(function (acc) {
          return acc.concat(vals.map(function (v) { return v.fn === 'count' || v.fn === 'counta' ? 'number' : (v.numFmtId === 165 ? 'decimal' : 'number'); }));
        }, [])
      ).concat(hasTotalCol ? vals.map(function (v) { return v.fn === 'count' ? 'number' : 'number'; }) : []),
      rowFieldCount: Math.max(1, rowIdx.length)
    };
  }

  /* --------------------------------------------------------- 캐시 파트 */
  function cacheXml(spec, cacheId) {
    var src = spec.source || {};
    var headers = src.headers || [];
    var rows = src.rows || [];
    var types = src.types || headers.map(function () { return 'text'; });
    var cap = 4000;
    var used = rows.slice(0, cap);

    var fields = headers.map(function (h, i) {
      var numeric = types[i] === 'number';
      if (!numeric) {
        var items = distinct(used.map(function (r) { return r[i]; }));
        return '<cacheField name="' + esc(h) + '" numFmtId="0"><sharedItems count="' + items.length + '">' +
          items.map(function (v) { return '<s v="' + esc(String(isBlank(v) ? '(빈 값)' : v)) + '"/>'; }).join('') +
          '</sharedItems></cacheField>';
      }
      var nums = used.map(function (r) { return toNum(r[i]); }).filter(function (n) { return n !== null; });
      var min = nums.length ? Math.min.apply(null, nums) : 0;
      var max = nums.length ? Math.max.apply(null, nums) : 0;
      var allInt = nums.every(function (n) { return Math.abs(n - Math.round(n)) < 1e-9; });
      return '<cacheField name="' + esc(h) + '" numFmtId="' + (spec.numFmtIds && spec.numFmtIds[i] ? spec.numFmtIds[i] : 0) + '">' +
        '<sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1"' +
        (allInt ? ' containsInteger="1"' : '') +
        ' minValue="' + min + '" maxValue="' + max + '"/></cacheField>';
    }).join('');

    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<pivotCacheDefinition xmlns="' + NS + '" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
      'r:id="rId1" refreshOnLoad="1" refreshedBy="문서 자동화" refreshedVersion="6" createdVersion="6" ' +
      'minRefreshableVersion="3" recordCount="' + used.length + '">' +
      '<cacheSource type="worksheet"><worksheetSource ref="' + esc(src.ref) + '" sheet="' + esc(src.sheet) + '"/></cacheSource>' +
      '<cacheFields count="' + headers.length + '">' + fields + '</cacheFields>' +
      '</pivotCacheDefinition>';
  }

  function recordsXml(spec) {
    var src = spec.source || {};
    var headers = src.headers || [];
    var rows = (src.rows || []).slice(0, 4000);
    var types = src.types || headers.map(function () { return 'text'; });
    var body = rows.map(function (r) {
      return '<r>' + headers.map(function (h, i) {
        var v = r[i];
        if (isBlank(v)) return '<m/>';
        if (types[i] === 'number') {
          var n = toNum(v);
          return n === null ? '<m/>' : '<n v="' + n + '"/>';
        }
        return '<s v="' + esc(String(v)) + '"/>';
      }).join('') + '</r>';
    }).join('');
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<pivotCacheRecords xmlns="' + NS + '" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
      'count="' + rows.length + '">' + body + '</pivotCacheRecords>';
  }

  /* ---------------------------------------------------- 피벗 정의 파트 */
  function tableXml(spec, ref, cacheId, calc) {
    var src = spec.source || {};
    var headers = src.headers || [];
    var types = src.types || headers.map(function () { return 'text'; });
    var rowFields = spec.rowFields || [];
    var colFields = spec.colFields || [];
    var vals = spec.values || [];
    var nValues = vals.length;
    var grid = calc || compute(spec);

    /* 각 필드의 공유 항목(sharedItems) 순서 — items 의 x 인덱스와 같아야 한다 */
    var sharedOrder = headers.map(function (h, i) {
      if (types[i] === 'number') return null;
      return distinct((src.rows || []).map(function (r) { return r[i]; }));
    });
    function itemIndex(fieldName, value) {
      var i = headers.indexOf(fieldName);
      if (i < 0 || !sharedOrder[i]) return -1;
      var s = String(isBlank(value) ? '(빈 값)' : value);
      for (var k = 0; k < sharedOrder[i].length; k++) {
        if (String(isBlank(sharedOrder[i][k]) ? '(빈 값)' : sharedOrder[i][k]) === s) return k;
      }
      return -1;
    }

    var pivotFields = headers.map(function (h, i) {
      var axis = rowFields.indexOf(h) >= 0 ? 'axisRow' : (colFields.indexOf(h) >= 0 ? 'axisCol' : null);
      var isVal = vals.some(function (v) { return v.field === h; });
      var attrs = '';
      if (axis) attrs += ' axis="' + axis + '" compact="0" outline="0" defaultSubtotal="0"';
      if (isVal) attrs += ' dataField="1"';
      attrs += ' showAll="0"';
      var inner = '';
      if (axis && sharedOrder[i] && sharedOrder[i].length) {
        inner = '<items count="' + sharedOrder[i].length + '">' +
          sharedOrder[i].map(function (v, k) { return '<item x="' + k + '"/>'; }).join('') + '</items>';
      }
      return '<pivotField' + attrs + '>' + inner + '</pivotField>';
    }).join('');

    var rowFieldsXml = rowFields.filter(function (f) { return headers.indexOf(f) >= 0; })
      .map(function (f) { return '<field x="' + headers.indexOf(f) + '"/>'; }).join('');
    var colFieldsXml = colFields.filter(function (f) { return headers.indexOf(f) >= 0; })
      .map(function (f) { return '<field x="' + headers.indexOf(f) + '"/>'; }).join('');
    /* 값 필드는 열 축에 놓았으므로 -2(값 자리)를 덧붙인다 */
    colFieldsXml += '<field x="-2"/>';

    /* ---- rowItems: 각 행의 항목 index, 앞 줄과 같은 접두부는 r 로 접는다 */
    var rowLines = calc.rowItems || [];
    var prev = [];
    var rowItemsXml = rowLines.map(function (path) {
      var idxs = path.map(function (v, fi) {
        var name = rowFields[fi];
        var k = itemIndex(name, v);
        return k < 0 ? 0 : k;
      });
      var shared = 0;
      while (shared < Math.min(prev.length, idxs.length) && prev[shared] === idxs[shared]) shared += 1;
      var repeated = Math.min(shared, Math.max(idxs.length - 1, 0));
      var xs = idxs.slice(repeated).map(function (v) { return '<x v="' + v + '"/>'; }).join('');
      prev = idxs;
      return '<i r="' + repeated + '">' + xs + '</i>';
    }).join('');
    rowItemsXml += '<i t="grand"><x v="0"/></i>';

    /* ---- colItems */
    var groups = calc.groups || [{ key: [], label: '' }];
    var colItemsXml = '';
    if (colFields.length) {
      groups.forEach(function (g) {
        var idxs = g.key.map(function (v, fi) { return Math.max(0, itemIndex(colFields[fi], v)); });
        colItemsXml += '<i r="0">' + idxs.map(function (v) { return '<x v="' + v + '"/>'; }).join('') +
          '<x v="0"/></i>';
      });
    } else {
      for (var vi = 0; vi < nValues; vi++) colItemsXml += '<i r="0"><x v="' + vi + '"/></i>';
    }
    if (colFields.length) colItemsXml += '<i t="grand"><x v="0"/></i>';

    var dataFieldsXml = vals.map(function (v) {
      var i = headers.indexOf(v.field);
      return '<dataField name="' + esc(v.caption || (fnLabel(v.fn) + ': ' + v.field)) + '" fld="' + i + '" ' +
        'subtotal="' + (v.fn === 'count' || v.fn === 'counta' ? 'count' : (v.fn || 'sum')) + '" ' +
        'baseField="0" baseItem="0"' + (v.numFmtId ? ' numFmtId="' + v.numFmtId + '"' : '') + '/>';
    }).join('');

    var nHeaderRows = calc.groupRow ? 2 : 1;

    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<pivotTableDefinition xmlns="' + NS + '" name="' + esc(spec.name || 'PivotTable1') + '" cacheId="' + cacheId + '" ' +
      'dataCaption="값" updatedVersion="6" minRefreshableVersion="3" createdVersion="6" indent="0" ' +
      'outline="1" outlineData="1" compact="0" compactData="0" gridDropZones="1" multipleFieldFilters="0" ' +
      'applyWidthHeightFormats="1" preserveFormatting="1" itemPrintTitles="1" showDrill="1" ' +
      'rowGrandTotals="1" colGrandTotals="1">' +
      '<location ref="' + esc(ref) + '" firstHeaderRow="1" firstDataRow="' + nHeaderRows + '" firstDataCol="' +
      Math.max(1, Math.min(rowFields.length, 1)) + '" rowPageCount="0" colPageCount="0"/>' +
      '<pivotFields count="' + headers.length + '">' + pivotFields + '</pivotFields>' +
      (rowFieldsXml ? '<rowFields count="' + rowFields.length + '">' + rowFieldsXml + '</rowFields>' : '') +
      '<rowItems count="' + (rowLines.length + 1) + '">' + rowItemsXml + '</rowItems>' +
      '<colFields count="' + (colFieldsXml.split('<field').length - 1) + '">' + colFieldsXml + '</colFields>' +
      '<colItems count="' + (colFields.length ? groups.length + 1 : nValues) + '">' + colItemsXml + '</colItems>' +
      '<dataFields count="' + vals.length + '">' + dataFieldsXml + '</dataFields>' +
      '<pivotTableStyleInfo name="' + esc(spec.style || 'PivotStyleMedium9') + '" showRowHeaders="1" showColHeaders="1" ' +
      'showRowStripes="1" showColStripes="0" showLastColumn="1"/>' +
      '</pivotTableDefinition>';
  }

  ATC.pivot = {
    compute: compute,
    cacheXml: cacheXml,
    recordsXml: recordsXml,
    tableXml: tableXml,
    colLetter: colLetter,
    fnLabel: fnLabel
  };
})(typeof window !== 'undefined' ? window : globalThis);
