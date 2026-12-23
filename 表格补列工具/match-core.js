(function (root) {
  var HEADER_GROUPS = [
    ["工号", "员工编号", "员工号", "人员编号", "职工号", "职员编号", "员工id", "人员id", "empno", "empid", "employeeid", "userid", "编号"],
    ["姓名", "员工姓名", "名字", "人员姓名", "name"],
    ["部门", "部门名称", "所属部门", "所在部门", "dept", "department"],
    ["岗位", "职位", "职务", "岗位名称", "职位名称"],
    ["身份证", "身份证号", "身份证号码", "证件号码", "证件号", "idcard"],
    ["手机", "手机号", "手机号码", "联系电话", "电话", "mobile", "phone"]
  ];

  function toText(value) {
    if (value === null || value === undefined) return "";
    if (value instanceof Date && !isNaN(value.getTime())) {
      var y = value.getFullYear();
      var m = String(value.getMonth() + 1).padStart(2, "0");
      var d = String(value.getDate()).padStart(2, "0");
      return y + "-" + m + "-" + d;
    }
    if (typeof value === "number" && isFinite(value)) {
      if (Math.abs(value - Math.round(value)) < 1e-9) return String(Math.round(value));
      return String(value);
    }
    return String(value);
  }

  function normalizeKey(value) {
    var text = toText(value)
      .replace(/\u3000/g, " ")
      .replace(/\s+/g, " ")
      .trim()
      .toLowerCase();
    if (/^-?\d+\.0+$/.test(text)) text = text.replace(/\.0+$/, "");
    return text;
  }

  function normalizeHeader(value) {
    return toText(value).replace(/\u3000/g, " ").replace(/\s+/g, "").trim().toLowerCase();
  }

  function headerGroupId(header) {
    var n = normalizeHeader(header);
    if (!n) return "";
    for (var i = 0; i < HEADER_GROUPS.length; i++) {
      for (var j = 0; j < HEADER_GROUPS[i].length; j++) {
        if (normalizeHeader(HEADER_GROUPS[i][j]) === n) return "g" + i;
      }
    }
    return "";
  }

  function headerScore(a, b) {
    var na = normalizeHeader(a);
    var nb = normalizeHeader(b);
    if (!na || !nb) return 0;
    if (na === nb) return 100;
    var ga = headerGroupId(a);
    var gb = headerGroupId(b);
    if (ga && ga === gb) return 86;
    if (na.indexOf(nb) >= 0 || nb.indexOf(na) >= 0) return 60;
    return 0;
  }

  function uniqueRatio(rows, col) {
    var seen = {};
    var total = 0;
    for (var i = 0; i < rows.length; i++) {
      var key = normalizeKey(rows[i][col]);
      if (!key) continue;
      total++;
      seen[key] = true;
    }
    var uniq = Object.keys(seen).length;
    if (!total) return 0;
    return uniq / total;
  }

  function matchRate(mainRows, mainCol, lookupRows, lookupCol) {
    var lookupKeys = {};
    for (var i = 0; i < lookupRows.length; i++) {
      var lk = normalizeKey(lookupRows[i][lookupCol]);
      if (lk) lookupKeys[lk] = true;
    }
    var total = 0;
    var hit = 0;
    for (var j = 0; j < mainRows.length; j++) {
      var mk = normalizeKey(mainRows[j][mainCol]);
      if (!mk) continue;
      total++;
      if (lookupKeys[mk]) hit++;
    }
    if (!total) return 0;
    return hit / total;
  }

  function suggestMatch(mainHeaders, mainRows, lookupHeaders, lookupRows) {
    var best = null;
    for (var i = 0; i < mainHeaders.length; i++) {
      for (var j = 0; j < lookupHeaders.length; j++) {
        var nameScore = headerScore(mainHeaders[i], lookupHeaders[j]);
        var rate = matchRate(mainRows, i, lookupRows, j);
        var uniq = uniqueRatio(lookupRows, j);
        var score = nameScore * 2 + rate * 80 + uniq * 20;
        if (!best || score > best.score) {
          best = {
            mainCol: i,
            lookupCol: j,
            nameScore: nameScore,
            matchRate: rate,
            uniqueRatio: uniq,
            score: score
          };
        }
      }
    }
    if (!best) return null;
    if (best.nameScore >= 60 || best.matchRate >= 0.5) return best;
    return null;
  }

  function uniquifyHeaders(headers) {
    var seen = {};
    return headers.map(function (h, i) {
      var name = toText(h).trim() || "未命名列" + (i + 1);
      if (!seen[name]) {
        seen[name] = 1;
        return name;
      }
      seen[name] += 1;
      return name + "_" + seen[name];
    });
  }

  function isEmptyRow(row) {
    if (!row || !row.length) return true;
    for (var i = 0; i < row.length; i++) {
      if (toText(row[i]).trim() !== "") return false;
    }
    return true;
  }

  function detectHeaderRow(aoa) {
    var limit = Math.min(aoa.length, 10);
    for (var i = 0; i < limit; i++) {
      var row = aoa[i] || [];
      var filled = 0;
      for (var j = 0; j < row.length; j++) {
        if (toText(row[j]).trim() !== "") filled++;
      }
      if (filled >= 2) return i;
    }
    for (var k = 0; k < aoa.length; k++) {
      if (!isEmptyRow(aoa[k])) return k;
    }
    return 0;
  }

  function tableFromAoa(aoa, headerRowIndex) {
    var headerIndex = Math.max(0, headerRowIndex | 0);
    var rawHeader = aoa[headerIndex] || [];
    var width = rawHeader.length;
    for (var r = headerIndex + 1; r < aoa.length; r++) {
      if (aoa[r] && aoa[r].length > width) width = aoa[r].length;
    }
    var headers = [];
    for (var c = 0; c < width; c++) headers.push(rawHeader[c]);
    headers = uniquifyHeaders(headers);
    var rows = [];
    for (var i = headerIndex + 1; i < aoa.length; i++) {
      var src = aoa[i] || [];
      if (isEmptyRow(src)) continue;
      var row = [];
      for (var j = 0; j < width; j++) row.push(src[j] === undefined ? "" : src[j]);
      rows.push(row);
    }
    return { headers: headers, rows: rows, headerRowIndex: headerIndex };
  }

  function buildLookupIndex(rows, keyCol) {
    var map = {};
    var duplicates = [];
    var dupSeen = {};
    for (var i = 0; i < rows.length; i++) {
      var key = normalizeKey(rows[i][keyCol]);
      if (!key) continue;
      if (map[key] === undefined) {
        map[key] = i;
      } else if (!dupSeen[key]) {
        dupSeen[key] = true;
        duplicates.push({
          key: toText(rows[i][keyCol]).trim() || key,
          firstRow: map[key] + 1,
          extraRow: i + 1
        });
      }
    }
    return { map: map, duplicates: duplicates };
  }

  function joinTables(options) {
    var mainHeaders = options.mainHeaders;
    var mainRows = options.mainRows;
    var lookupHeaders = options.lookupHeaders;
    var lookupRows = options.lookupRows;
    var mainCol = options.mainCol;
    var lookupCol = options.lookupCol;
    var takeCols = options.takeCols || [];
    var addStatus = !!options.addStatus;
    var lookupLabel = options.lookupLabel || "对照表";

    var index = buildLookupIndex(lookupRows, lookupCol);
    var usedNames = {};
    mainHeaders.forEach(function (h) {
      usedNames[h] = true;
    });

    var addedHeaders = takeCols.map(function (col) {
      var base = lookupHeaders[col];
      var name = base;
      if (usedNames[name]) name = base + "（" + lookupLabel + "）";
      var n = 2;
      while (usedNames[name]) {
        name = base + "（" + lookupLabel + n + "）";
        n++;
      }
      usedNames[name] = true;
      return name;
    });

    var outHeaders = mainHeaders.concat(addedHeaders);
    if (addStatus) outHeaders.push("是否补上");

    var outRows = [];
    var matched = 0;
    var unmatched = [];
    var emptyKey = 0;

    for (var i = 0; i < mainRows.length; i++) {
      var src = mainRows[i];
      var row = src.slice();
      var key = normalizeKey(src[mainCol]);
      var found = key ? index.map[key] : undefined;
      if (!key) emptyKey++;
      if (found === undefined) {
        for (var a = 0; a < takeCols.length; a++) row.push("");
        if (addStatus) row.push("未补上");
        unmatched.push({
          rowNumber: i + 1,
          key: toText(src[mainCol]).trim(),
          reason: key ? "对照表里没有这个值" : "主表对齐列是空的"
        });
      } else {
        matched++;
        var look = lookupRows[found];
        for (var b = 0; b < takeCols.length; b++) row.push(look[takeCols[b]]);
        if (addStatus) row.push("已补上");
      }
      outRows.push(row);
    }

    return {
      headers: outHeaders,
      rows: outRows,
      matched: matched,
      unmatched: unmatched,
      emptyKey: emptyKey,
      duplicates: index.duplicates,
      addedHeaders: addedHeaders
    };
  }

  var api = {
    toText: toText,
    normalizeKey: normalizeKey,
    normalizeHeader: normalizeHeader,
    headerScore: headerScore,
    matchRate: matchRate,
    uniqueRatio: uniqueRatio,
    suggestMatch: suggestMatch,
    uniquifyHeaders: uniquifyHeaders,
    detectHeaderRow: detectHeaderRow,
    tableFromAoa: tableFromAoa,
    buildLookupIndex: buildLookupIndex,
    joinTables: joinTables
  };

  root.MatchCore = api;
  if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof window !== "undefined" ? window : global);
