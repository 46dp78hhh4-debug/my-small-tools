(function () {
  var state = {
    main: null,
    lookup: null,
    result: null,
    continuing: false
  };

  var els = {
    mainDrop: document.getElementById("mainDrop"),
    lookupDrop: document.getElementById("lookupDrop"),
    mainFile: document.getElementById("mainFile"),
    lookupFile: document.getElementById("lookupFile"),
    mainMeta: document.getElementById("mainMeta"),
    lookupMeta: document.getElementById("lookupMeta"),
    mainControls: document.getElementById("mainControls"),
    lookupControls: document.getElementById("lookupControls"),
    matchBox: document.getElementById("matchBox"),
    colsBox: document.getElementById("colsBox"),
    resultBox: document.getElementById("resultBox"),
    mainKey: document.getElementById("mainKey"),
    lookupKey: document.getElementById("lookupKey"),
    guessNotice: document.getElementById("guessNotice"),
    colChecks: document.getElementById("colChecks"),
    addStatus: document.getElementById("addStatus"),
    stats: document.getElementById("stats"),
    warnBox: document.getElementById("warnBox"),
    previewTable: document.getElementById("previewTable"),
    missList: document.getElementById("missList"),
    missTable: document.getElementById("missTable"),
    exportBtn: document.getElementById("exportBtn"),
    nextBtn: document.getElementById("nextBtn"),
    resetBtn: document.getElementById("resetBtn"),
    steps: document.getElementById("steps")
  };

  function setStep(n) {
    var nodes = els.steps.querySelectorAll(".step");
    for (var i = 0; i < nodes.length; i++) {
      nodes[i].classList.toggle("active", Number(nodes[i].getAttribute("data-step")) <= n);
    }
  }

  function showError(target, message) {
    target.innerHTML = '<div class="notice bad">' + escapeHtml(message) + "</div>";
  }

  function escapeHtml(text) {
    return String(text)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function readFileBuffer(file) {
    return new Promise(function (resolve, reject) {
      var reader = new FileReader();
      reader.onload = function () { resolve(reader.result); };
      reader.onerror = function () { reject(new Error("文件读不出来，请确认文件没有被占用。")); };
      reader.readAsArrayBuffer(file);
    });
  }

  function decodeCsv(buffer) {
    var bytes = new Uint8Array(buffer);
    if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
      return new TextDecoder("utf-8").decode(bytes);
    }
    var utf8 = new TextDecoder("utf-8", { fatal: false }).decode(bytes);
    if (utf8.indexOf("\uFFFD") >= 0) {
      try {
        return new TextDecoder("gbk").decode(bytes);
      } catch (e) {
        return utf8;
      }
    }
    return utf8;
  }

  function workbookFromBuffer(buffer, fileName) {
    var lower = fileName.toLowerCase();
    if (lower.endsWith(".csv")) {
      var text = decodeCsv(buffer);
      return XLSX.read(text, { type: "string", cellDates: true, raw: false });
    }
    return XLSX.read(buffer, { type: "array", cellDates: true, dense: false });
  }

  function sheetAoa(workbook, sheetName) {
    var ws = workbook.Sheets[sheetName];
    if (!ws) return [];
    return XLSX.utils.sheet_to_json(ws, { header: 1, defval: "", raw: true, blankrows: true });
  }

  function makeSource(fileName, workbook) {
    var sheetNames = workbook.SheetNames || [];
    if (!sheetNames.length) throw new Error("这个文件里没有工作表。");
    return {
      fileName: fileName,
      workbook: workbook,
      sheetNames: sheetNames,
      sheetName: sheetNames[0],
      headerRow: 1,
      table: null
    };
  }

  function rebuildTable(source) {
    var aoa = sheetAoa(source.workbook, source.sheetName);
    var headerIndex = Math.max(0, (source.headerRow || 1) - 1);
    if (!aoa.length) throw new Error("这张表是空的。");
    source.table = MatchCore.tableFromAoa(aoa, headerIndex);
    if (!source.table.headers.length) throw new Error("找不到表头，请确认第一行是列名。");
    if (!source.table.rows.length) throw new Error("表头下面没有数据行。");
  }

  function fillSelect(select, headers, selected) {
    select.innerHTML = "";
    headers.forEach(function (h, i) {
      var opt = document.createElement("option");
      opt.value = String(i);
      opt.textContent = h;
      if (i === selected) opt.selected = true;
      select.appendChild(opt);
    });
  }

  function renderSourceMeta(kind) {
    var source = state[kind];
    var meta = kind === "main" ? els.mainMeta : els.lookupMeta;
    var controls = kind === "main" ? els.mainControls : els.lookupControls;
    if (!source) {
      meta.textContent = kind === "main" ? "还没有放入主表" : "还没有放入对照表";
      controls.innerHTML = "";
      return;
    }
    var table = source.table;
    meta.innerHTML =
      '<div class="name">' + escapeHtml(source.fileName) + "</div>" +
      "<div>工作表：" + escapeHtml(source.sheetName) +
      "　·　" + table.rows.length + " 行　·　" + table.headers.length + " 列</div>";

    var html = "";
    if (source.sheetNames.length > 1) {
      html += '<label class="field">用哪一张工作表<select data-role="sheet">';
      source.sheetNames.forEach(function (name) {
        html += '<option value="' + escapeHtml(name) + '"' + (name === source.sheetName ? " selected" : "") + ">" + escapeHtml(name) + "</option>";
      });
      html += "</select></label>";
    }
    html += '<label class="field">第几行是表头<input data-role="header" type="number" min="1" value="' + source.headerRow + '" /></label>';
    controls.innerHTML = html;

    var sheetSel = controls.querySelector('[data-role="sheet"]');
    var headerInput = controls.querySelector('[data-role="header"]');
    if (sheetSel) {
      sheetSel.addEventListener("change", function () {
        source.sheetName = sheetSel.value;
        var aoa = sheetAoa(source.workbook, source.sheetName);
        source.headerRow = MatchCore.detectHeaderRow(aoa) + 1;
        try {
          rebuildTable(source);
          renderSourceMeta(kind);
          refreshMatchUi(true);
        } catch (err) {
          showError(meta, err.message);
        }
      });
    }
    headerInput.addEventListener("change", function () {
      source.headerRow = Math.max(1, Number(headerInput.value) || 1);
      try {
        rebuildTable(source);
        renderSourceMeta(kind);
        refreshMatchUi(true);
      } catch (err) {
        showError(meta, err.message);
      }
    });
  }

  async function loadFile(kind, file) {
    var meta = kind === "main" ? els.mainMeta : els.lookupMeta;
    try {
      meta.textContent = "正在读取…";
      var buffer = await readFileBuffer(file);
      var workbook = workbookFromBuffer(buffer, file.name);
      var source = makeSource(file.name, workbook);
      var aoa = sheetAoa(workbook, source.sheetName);
      source.headerRow = MatchCore.detectHeaderRow(aoa) + 1;
      rebuildTable(source);
      state[kind] = source;
      if (kind === "main") state.continuing = false;
      state.result = null;
      renderSourceMeta(kind);
      refreshMatchUi(true);
    } catch (err) {
      state[kind] = null;
      renderSourceMeta(kind);
      showError(meta, err.message || "这个文件打不开。请先用 Excel 打开并另存为 .xlsx 后再试。");
      refreshMatchUi(false);
    }
  }

  function bindDrop(drop, input, kind) {
    drop.addEventListener("click", function () { input.click(); });
    drop.addEventListener("keydown", function (e) {
      if (e.key === "Enter" || e.key === " ") {
        e.preventDefault();
        input.click();
      }
    });
    input.addEventListener("change", function () {
      if (input.files && input.files[0]) loadFile(kind, input.files[0]);
      input.value = "";
    });
    ["dragenter", "dragover"].forEach(function (evt) {
      drop.addEventListener(evt, function (e) {
        e.preventDefault();
        drop.classList.add("dragover");
      });
    });
    ["dragleave", "drop"].forEach(function (evt) {
      drop.addEventListener(evt, function (e) {
        e.preventDefault();
        drop.classList.remove("dragover");
      });
    });
    drop.addEventListener("drop", function (e) {
      var file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
      if (file) loadFile(kind, file);
    });
  }

  function selectedTakeCols() {
    var boxes = els.colChecks.querySelectorAll("input[type=checkbox]");
    var cols = [];
    for (var i = 0; i < boxes.length; i++) {
      if (boxes[i].checked) cols.push(Number(boxes[i].value));
    }
    return cols;
  }

  function renderColChecks(lookupKey) {
    var headers = state.lookup.table.headers;
    els.colChecks.innerHTML = "";
    headers.forEach(function (h, i) {
      var label = document.createElement("label");
      label.className = "check";
      var input = document.createElement("input");
      input.type = "checkbox";
      input.value = String(i);
      input.checked = i !== lookupKey;
      input.addEventListener("change", computeResult);
      label.appendChild(input);
      label.appendChild(document.createTextNode(h));
      els.colChecks.appendChild(label);
    });
  }

  function refreshMatchUi(resetGuess) {
    if (!state.main) setStep(1);
    else if (!state.lookup) setStep(2);

    if (!state.main || !state.lookup) {
      els.matchBox.classList.remove("show");
      els.colsBox.classList.remove("show");
      els.resultBox.classList.remove("show");
      return;
    }

    setStep(3);
    els.matchBox.classList.add("show");
    els.colsBox.classList.add("show");

    var suggestion = MatchCore.suggestMatch(
      state.main.table.headers,
      state.main.table.rows,
      state.lookup.table.headers,
      state.lookup.table.rows
    );

    var mainSel = resetGuess ? (suggestion ? suggestion.mainCol : 0) : Number(els.mainKey.value || 0);
    var lookSel = resetGuess ? (suggestion ? suggestion.lookupCol : 0) : Number(els.lookupKey.value || 0);
    fillSelect(els.mainKey, state.main.table.headers, mainSel);
    fillSelect(els.lookupKey, state.lookup.table.headers, lookSel);

    renderColChecks(Number(els.lookupKey.value || 0));
    updateGuessNotice(suggestion, resetGuess);
    computeResult();
  }

  function updateGuessNotice(suggestion, justGuessed) {
    var mainCol = Number(els.mainKey.value || 0);
    var lookupCol = Number(els.lookupKey.value || 0);
    var rate = MatchCore.matchRate(
      state.main.table.rows,
      mainCol,
      state.lookup.table.rows,
      lookupCol
    );
    var pct = Math.round(rate * 100);
    var current =
      "现在用「" + state.main.table.headers[mainCol] +
      "」对「" + state.lookup.table.headers[lookupCol] +
      "」，主表大约 " + pct + "% 的行能在对照表里找到。";
    if (justGuessed && suggestion) {
      els.guessNotice.textContent = "已先帮你选好对齐列。" + current + "如果不对，请改上面的列。";
    } else if (justGuessed && !suggestion) {
      els.guessNotice.textContent = "没能自动判断对齐列，请手动选择两张表里表示同一件事的那一列，例如工号。" + current;
    } else {
      els.guessNotice.textContent = current + (pct < 50 ? "对上的比较少，请确认这两列是不是同一类编号。" : "如果不对，请改上面的列。");
    }
  }

  function computeResult() {
    if (!state.main || !state.lookup) return;
    var takeCols = selectedTakeCols();
    if (!takeCols.length) {
      state.result = null;
      els.resultBox.classList.add("show");
      els.stats.innerHTML = "";
      els.warnBox.innerHTML = '<div class="notice warn">请至少勾选一列要补过来的内容。</div>';
      els.previewTable.innerHTML = "";
      els.missList.style.display = "none";
      setStep(3);
      return;
    }

    var lookupLabel = (state.lookup.fileName || "对照表").replace(/\.[^.]+$/, "");
    state.result = MatchCore.joinTables({
      mainHeaders: state.main.table.headers,
      mainRows: state.main.table.rows,
      lookupHeaders: state.lookup.table.headers,
      lookupRows: state.lookup.table.rows,
      mainCol: Number(els.mainKey.value),
      lookupCol: Number(els.lookupKey.value),
      takeCols: takeCols,
      addStatus: els.addStatus.checked,
      lookupLabel: lookupLabel
    });

    renderResult();
  }

  function renderResult() {
    var result = state.result;
    els.resultBox.classList.add("show");
    setStep(4);

    var total = result.rows.length;
    var miss = result.unmatched.length;
    els.stats.innerHTML =
      statHtml(total, "主表行数") +
      statHtml(result.matched, "已补上") +
      statHtml(miss, "没补上") +
      statHtml(result.addedHeaders.length, "新补的列");

    var warns = [];
    if (result.duplicates.length) {
      var sample = result.duplicates.slice(0, 5).map(function (d) { return d.key; }).join("、");
      warns.push(
        '<div class="notice warn">对照表的对齐列有重复值（例如 ' + escapeHtml(sample) +
        "）。同一个值出现多次时，按第一次出现的那一行来补。</div>"
      );
    }
    if (result.emptyKey) {
      warns.push('<div class="notice warn">主表有 ' + result.emptyKey + " 行对齐列是空的，这些行补不上。</div>");
    }
    if (miss) {
      warns.push('<div class="notice warn">有 ' + miss + " 行没补上。这些行仍会保留在结果里，补过来的格子是空的。</div>");
    } else {
      warns.push('<div class="notice ok">主表每一行都补上了。</div>');
    }
    els.warnBox.innerHTML = warns.join("");

    renderTable(els.previewTable, result.headers, result.rows.slice(0, 20), result);
    if (miss) {
      els.missList.style.display = "";
      var missRows = result.unmatched.slice(0, 200).map(function (item) {
        return [item.rowNumber, item.key || "（空）", item.reason];
      });
      renderSimpleTable(els.missTable, ["主表第几行", "对齐列的值", "原因"], missRows);
    } else {
      els.missList.style.display = "none";
    }
  }

  function statHtml(n, label) {
    return '<div class="stat"><div class="n">' + n + '</div><div class="l">' + label + "</div></div>";
  }

  function renderTable(table, headers, rows, result) {
    var statusIndex = headers.lastIndexOf("是否补上");
    var html = "<thead><tr>" + headers.map(function (h) { return "<th>" + escapeHtml(h) + "</th>"; }).join("") + "</tr></thead><tbody>";
    rows.forEach(function (row) {
      var cls = "";
      if (statusIndex >= 0) cls = row[statusIndex] === "已补上" ? "ok" : "miss";
      html += '<tr class="' + cls + '">';
      headers.forEach(function (_, i) {
        html += "<td>" + escapeHtml(MatchCore.toText(row[i])) + "</td>";
      });
      html += "</tr>";
    });
    html += "</tbody>";
    table.innerHTML = html;
  }

  function renderSimpleTable(table, headers, rows) {
    var html = "<thead><tr>" + headers.map(function (h) { return "<th>" + escapeHtml(h) + "</th>"; }).join("") + "</tr></thead><tbody>";
    rows.forEach(function (row) {
      html += "<tr>" + row.map(function (cell) { return "<td>" + escapeHtml(MatchCore.toText(cell)) + "</td>"; }).join("") + "</tr>";
    });
    html += "</tbody>";
    table.innerHTML = html;
  }

  function exportFileName() {
    var base = (state.main && state.main.fileName ? state.main.fileName : "主表").replace(/\.[^.]+$/, "");
    return base + "_已补充.xlsx";
  }

  function aoaFromResult(result) {
    var aoa = [result.headers];
    result.rows.forEach(function (row) {
      aoa.push(row.map(function (v) {
        if (v instanceof Date) return MatchCore.toText(v);
        return v;
      }));
    });
    return aoa;
  }

  function doExport() {
    if (!state.result) return false;
    var wb = XLSX.utils.book_new();
    var ws = XLSX.utils.aoa_to_sheet(aoaFromResult(state.result));
    XLSX.utils.book_append_sheet(wb, ws, "补列结果");
    XLSX.writeFile(wb, exportFileName());
    return true;
  }

  function resultAsMain() {
    if (!state.result) return;
    var aoa = aoaFromResult(state.result);
    var wb = XLSX.utils.book_new();
    var ws = XLSX.utils.aoa_to_sheet(aoa);
    XLSX.utils.book_append_sheet(wb, ws, "主表");
    state.main = {
      fileName: exportFileName(),
      workbook: wb,
      sheetNames: ["主表"],
      sheetName: "主表",
      headerRow: 1,
      table: {
        headers: state.result.headers.slice(),
        rows: state.result.rows.map(function (r) { return r.slice(); }),
        headerRowIndex: 0
      }
    };
    state.lookup = null;
    state.result = null;
    state.continuing = true;
    els.lookupFile.value = "";
    renderSourceMeta("main");
    renderSourceMeta("lookup");
    els.lookupMeta.textContent = "请放入下一张对照表。当前主表已换成刚才的补列结果。";
    refreshMatchUi(false);
    setStep(2);
  }

  function resetAll() {
    state.main = null;
    state.lookup = null;
    state.result = null;
    state.continuing = false;
    els.mainFile.value = "";
    els.lookupFile.value = "";
    renderSourceMeta("main");
    renderSourceMeta("lookup");
    refreshMatchUi(false);
    setStep(1);
  }

  bindDrop(els.mainDrop, els.mainFile, "main");
  bindDrop(els.lookupDrop, els.lookupFile, "lookup");
  els.mainKey.addEventListener("change", function () {
    var kept = snapshotChecks();
    refreshMatchUi(false);
    restoreChecks(kept);
    computeResult();
  });
  els.lookupKey.addEventListener("change", function () {
    renderColChecks(Number(els.lookupKey.value || 0));
    updateGuessNotice(null, false);
    computeResult();
  });
  els.addStatus.addEventListener("change", computeResult);
  els.exportBtn.addEventListener("click", doExport);
  els.nextBtn.addEventListener("click", function () {
    if (!state.result) return;
    doExport();
    resultAsMain();
  });
  els.resetBtn.addEventListener("click", resetAll);

  function snapshotChecks() {
    var prev = {};
    var boxes = els.colChecks.querySelectorAll("input[type=checkbox]");
    for (var i = 0; i < boxes.length; i++) prev[boxes[i].value] = boxes[i].checked;
    return prev;
  }

  function restoreChecks(prev) {
    var next = els.colChecks.querySelectorAll("input[type=checkbox]");
    for (var j = 0; j < next.length; j++) {
      if (prev[next[j].value] !== undefined) next[j].checked = prev[next[j].value];
    }
  }

  if (typeof XLSX === "undefined") {
    document.body.insertAdjacentHTML("afterbegin", '<div class="notice bad" style="margin:16px">读表组件没有加载成功。请确认整个文件夹都在，并且和「打开工具.html」放在一起。</div>');
  } else {
    document.documentElement.setAttribute("data-ready", "1");
  }
})();
