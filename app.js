(() => {
  "use strict";

  const byId = (id) => document.getElementById(id);
  const sides = ["left", "right"];
  const books = { left: null, right: null };
  const requests = { left: 0, right: 0 };
  const tables = { left: null, right: null };
  const statusText = { matched: "已匹配", missing: "未找到", empty: "匹配列为空", duplicate: "B 表有重复" };
  const reviewHeaders = ["A 表行号", "匹配值", "状态", "B 表候选行号", "核对说明"];
  const diffHeaders = ["匹配值", "字段", "A 表值", "B 表值", "A 表行号", "B 表行号", "结果"];
  const previewRows = 100;
  const previewColumns = 16;
  let mode = "fill";
  let reviewOnly = false;
  let result = null;

  function options(select, choices, selected) {
    select.replaceChildren(...choices.map(([value, label]) => new Option(label, value)));
    select.value = selected;
  }

  function columnName(index) {
    let name = "";
    for (let number = index + 1; number > 0; number = Math.floor((number - 1) / 26)) {
      name = String.fromCharCode(65 + (number - 1) % 26) + name;
    }
    return name;
  }

  function columnLabel(table, index) {
    const position = columnName(table.firstCol + index);
    return (table.headers[index] || "无列名") + "（" + position + " 列）";
  }

  function keyIndex(side) {
    return byId("key-" + side).value === "" ? null : Number(byId("key-" + side).value);
  }

  function keyKind(header) {
    const name = header.trim().toLowerCase();
    if (/^(工号|员工编号|员工工号|职工编号|职员编号)$/.test(name)) return "employee-id";
    return /(?:编号|编码|单号|工号|(^|[_ -])id$)/.test(name) ? name : "";
  }

  function suggestKeys() {
    if (!tables.left || !tables.right || sides.some((side) => keyIndex(side) !== null)) return;
    const candidates = [];
    tables.left.headers.forEach((name, left) => {
      const kind = keyKind(name);
      if (!kind) return;
      tables.right.headers.forEach((other, right) => {
        if (kind === keyKind(other)) candidates.push({ left, right });
      });
    });
    if (candidates.length === 1) {
      for (const side of sides) byId("key-" + side).value = String(candidates[0][side]);
    }
  }

  function chosenColumns() {
    return Array.from(byId("return-fields").querySelectorAll("input:checked"), (input) => Number(input.value));
  }

  function updateReturnFields() {
    const box = byId("return-fields");
    const table = tables.right;
    const previous = chosenColumns();
    box.hidden = mode !== "fill" || !table;
    if (!table) {
      box.replaceChildren();
      return;
    }
    const heading = document.createElement("p");
    heading.textContent = "想从 B 表补进哪些信息？";
    const fields = table.headers.flatMap((_, index) => {
      if (index === keyIndex("right")) return [];
      const label = document.createElement("label");
      const choice = document.createElement("input");
      choice.type = "checkbox";
      choice.value = String(index);
      choice.checked = previous.includes(index);
      label.append(choice, document.createTextNode(columnLabel(table, index)));
      return [label];
    });
    box.replaceChildren(heading, ...fields);
  }

  function resetResult() {
    result = null;
    byId("results").hidden = true;
  }

  function refresh() {
    resetResult();
    byId("setup").hidden = !books.left || !books.right;
    const hasKeys = sides.every((side) => tables[side] && keyIndex(side) !== null);
    const fields = chosenColumns();
    byId("compare").disabled = !hasKeys || (mode === "fill" && fields.length === 0);
    for (const side of sides) {
      const index = keyIndex(side);
      const sample = tables[side] && index !== null
        ? tables[side].rows.slice(0, 3).map((row) => ExcelMatch.text(row.cells[index]) || "空白")
        : [];
      byId("values-" + side).textContent = sample.length ? "这一列的示例：" + sample.join("、") : "";
    }
    byId("match-preview").textContent = !hasKeys
      ? "请在两张表里分别选一列，例如「工号」和「员工编号」。"
      : mode === "fill"
        ? "按所选两列查找，把勾选的信息加到 A 表右侧。"
        : "先按所选两列对上记录，再比较两表中名称相同的列。";
  }

  function loadTable(side) {
    tables[side] = null;
    options(byId("key-" + side), [["", "请选择匹配列"]], "");
    if (side === "right") byId("return-fields").replaceChildren();
    if (!books[side]) return;
    const name = byId("sheet-" + side).value;
    const header = byId("header-" + side);
    const table = ExcelIO.table(books[side], name, header.value === "" ? undefined : Number(header.value));
    tables[side] = table;
    header.value = table.firstRow;
    options(byId("key-" + side), [
      ["", "请选择匹配列"],
      ...table.headers.map((_, index) => [String(index), columnLabel(table, index)]),
    ], "");
  }

  function loadBook(side, workbook) {
    books[side] = workbook;
    options(byId("sheet-" + side), workbook.SheetNames.map((name) => [name, name]), workbook.SheetNames[0]);
    byId("header-" + side).value = "";
    loadTable(side);
  }

  function showNotice(message, error = false) {
    byId("notice").textContent = message;
    byId("notice").dataset.error = String(error);
  }

  function refreshTables() {
    suggestKeys();
    updateReturnFields();
    refresh();
  }

  async function loadFile(side, file) {
    if (!file) return;
    const request = ++requests[side];
    books[side] = null;
    loadTable(side);
    refreshTables();
    showNotice("正在读取 " + file.name + "…");
    try {
      if (!/\.xlsx$/i.test(file.name)) throw new Error("请选择 .xlsx 文件。旧版 .xls 可以先用 Excel 另存为 .xlsx。");
      const bytes = await file.arrayBuffer();
      if (request !== requests[side]) return;
      loadBook(side, ExcelIO.open(bytes));
      showNotice("已读取 " + file.name);
    } catch (error) {
      if (request !== requests[side]) return;
      showNotice((side === "left" ? "A 表：" : "B 表：") + error.message, true);
    }
    refreshTables();
  }

  function useExample() {
    const data = {
      left: [
        ["工号", "姓名", "部门"],
        ["00101", "林晓", "财务部"], ["00102", "王安", "市场部"],
        ["00103", "陈宁", "行政部"], ["00104", "周可", "运营部"], [null, "孙悦", "行政部"],
      ],
      right: [
        ["员工编号", "姓名", "部门", "岗位"],
        ["00101", "林晓", "财务部", "会计"], ["00102", "王安", "运营部", "运营专员"],
        ["00104", "周可", "运营部", "运营专员"], ["00104", "周可", "人事部", "招聘专员"],
        ["00106", "赵文", "行政部", "行政专员"],
      ],
    };
    for (const side of sides) {
      requests[side]++;
      byId("file-" + side).value = "";
      const bytes = ExcelIO.build([{ name: side === "left" ? "待核对名单" : "员工资料", rows: data[side] }]);
      loadBook(side, ExcelIO.open(bytes));
    }
    refreshTables();
    byId("return-fields").querySelector('input[value="2"]').checked = true;
    refresh();
    showNotice("已载入示例。A 表是待核对名单，B 表是员工资料。");
    byId("key-left").focus();
  }

  function setMode(next) {
    mode = next;
    for (const option of ["fill", "diff"]) byId("mode-" + option).setAttribute("aria-pressed", String(mode === option));
    byId("role-left").textContent = mode === "fill" ? "A · 要补信息的表" : "A · 第一份表";
    byId("role-right").textContent = mode === "fill" ? "B · 提供信息的表" : "B · 第二份表";
    byId("filter-review").textContent = mode === "fill" ? "只看待核对" : "只看有差异";
    updateReturnFields();
    refresh();
  }

  function explanation(entry) {
    if (entry.status === "empty") return "请先补齐 A 表这一行的匹配值";
    if (entry.status === "missing") return "B 表找不到相同的值";
    if (entry.status === "duplicate") {
      return "B 表第 " + entry.matches.map((row) => row.number).join("、") + " 行都符合，请核对或换一个编号列";
    }
    return "";
  }

  function fillReport(entries, reviews, matched, fields) {
    const headers = tables.left.headers.map((name, index) => name || columnLabel(tables.left, index));
    const used = new Set(headers);
    const addHeader = (label) => {
      let title = label;
      for (let number = 2; used.has(title); number++) title = label + " (" + number + ")";
      used.add(title);
      headers.push(title);
    };
    for (const index of fields) addHeader("来自 B 表 · " + columnLabel(tables.right, index));
    addHeader("匹配状态");
    addHeader("核对说明");
    const returned = entries.map((entry) => {
      const lookup = entry.status === "matched" ? entry.matches[0] : null;
      const values = tables.left.headers.map((_, index) => entry.row.cells[index]);
      return [...values, ...fields.map((index) => lookup?.cells[index] ?? null), statusText[entry.status], explanation(entry)];
    });
    return {
      headers, all: returned, review: returned.filter((_, index) => entries[index].status !== "matched"),
      counts: "已匹配 " + matched.length + " 行 · 待核对 " + reviews.length + " 行",
      filename: "补齐结果.xlsx",
      sheets: [{ name: "补齐后的 A 表", rows: [headers, ...returned] }, { name: "待核对明细", rows: [reviewHeaders, ...reviews] }],
    };
  }

  function diffReport(entries, rightOnly, reviews, matched) {
    const leftKey = keyIndex("left");
    const rightKey = keyIndex("right");
    const all = entries.flatMap((entry) => {
      const key = entry.row.cells[leftKey];
      if (entry.status !== "matched") {
        const label = entry.status === "missing" ? "仅 A 表有" : statusText[entry.status];
        return [[key, "", "", "", entry.row.number, entry.matches.map((row) => row.number).join("、"), label]];
      }
      const other = entry.matches[0];
      if (!entry.changes.length) return [[key, "", "", "", entry.row.number, other.number, "一致"]];
      return entry.changes.map(({ label, leftIndex, rightIndex }) =>
        [key, label, entry.row.cells[leftIndex], other.cells[rightIndex], entry.row.number, other.number, "内容有变化"]);
    });
    for (const row of rightOnly) all.push([row.cells[rightKey], "", "", "", "", row.number, "仅 B 表有"]);
    const changes = matched.filter((entry) => entry.changes.length).length;
    const onlyLeft = entries.filter((entry) => entry.status === "missing").length;
    const review = all.filter((row) => row[6] !== "一致");
    return {
      headers: diffHeaders, all, review,
      counts: "内容有变化 " + changes + " 行 · 仅 A 表有 " + onlyLeft + " 行 · 仅 B 表有 " + rightOnly.length +
        " 行 · 匹配值需核对 " + (reviews.length - onlyLeft) + " 行",
      filename: "对比结果.xlsx",
      sheets: [{ name: "差异明细", rows: [diffHeaders, ...review] }, { name: "待核对明细", rows: [reviewHeaders, ...reviews] }],
    };
  }

  function renderResult() {
    const { headers, all, review, counts } = result;
    byId("counts").textContent = counts;
    const rows = reviewOnly ? review : all;
    const indexes = headers.length <= previewColumns ? headers.map((_, index) => index)
      : [...headers.slice(0, previewColumns - 2).map((_, index) => index), headers.length - 2, headers.length - 1];
    const header = document.createElement("thead");
    const headerRow = header.insertRow();
    for (const index of indexes) {
      const cell = document.createElement("th");
      cell.scope = "col";
      cell.textContent = headers[index];
      headerRow.append(cell);
    }
    const body = document.createElement("tbody");
    for (const row of rows.slice(0, previewRows)) {
      const element = body.insertRow();
      for (const index of indexes) {
        const value = row[index];
        const cell = element.insertCell();
        cell.textContent = (value && typeof value === "object" ? ExcelMatch.text(value) : String(value ?? "")) || "—";
      }
    }
    byId("result-table").replaceChildren(header, body);
    const caption = byId("result-caption");
    caption.textContent = !rows.length ? "当前没有符合条件的记录。"
      : rows.length > previewRows || headers.length > previewColumns
        ? "这里只预览部分行列，下载的 Excel 包含完整结果。"
        : "显示 " + rows.length + " 条记录";
    byId("filter-all").setAttribute("aria-pressed", String(!reviewOnly));
    byId("filter-review").setAttribute("aria-pressed", String(reviewOnly));
    byId("results").hidden = false;
  }

  for (const side of sides) {
    const fileInput = byId("file-" + side);
    fileInput.addEventListener("change", () => loadFile(side, fileInput.files[0]));
    const dropZone = fileInput.closest("[data-drop]") || fileInput.parentElement;
    dropZone.addEventListener("dragover", (event) => event.preventDefault());
    dropZone.addEventListener("drop", (event) => {
      event.preventDefault();
      const file = event.dataTransfer.files[0];
      if (file) {
        const transfer = new DataTransfer();
        transfer.items.add(file);
        fileInput.files = transfer.files;
        loadFile(side, file);
      }
    });
    for (const type of ["sheet", "header"]) {
      byId(type + "-" + side).addEventListener("change", () => {
        if (type === "sheet") byId("header-" + side).value = "";
        try {
          loadTable(side);
          showNotice("");
        } catch (error) {
          showNotice((side === "left" ? "A 表：" : "B 表：") + error.message, true);
        }
        refreshTables();
      });
    }
    byId("key-" + side).addEventListener("change", () => {
      updateReturnFields();
      refresh();
    });
  }

  byId("mode-fill").addEventListener("click", () => setMode("fill"));
  byId("mode-diff").addEventListener("click", () => setMode("diff"));
  byId("example").addEventListener("click", useExample);
  byId("return-fields").addEventListener("change", refresh);
  byId("compare").addEventListener("click", () => {
    const { entries, rightOnly } = ExcelMatch.match(tables.left, tables.right, keyIndex("left"), keyIndex("right"));
    const matched = entries.filter((entry) => entry.status === "matched");
    const reviews = entries.filter((entry) => entry.status !== "matched").map((entry) => [
      entry.row.number, entry.row.cells[keyIndex("left")], statusText[entry.status],
      entry.matches.map((row) => row.number).join("、"), explanation(entry),
    ]);
    result = mode === "fill" ? fillReport(entries, reviews, matched, chosenColumns())
      : diffReport(entries, rightOnly, reviews, matched);
    reviewOnly = false;
    renderResult();
    byId("export").focus();
  });
  for (const filter of ["all", "review"]) {
    byId("filter-" + filter).addEventListener("click", () => {
      reviewOnly = filter === "review";
      renderResult();
    });
  }
  byId("export").addEventListener("click", () => {
    try {
      const content = ExcelIO.build(result.sheets);
      const url = URL.createObjectURL(new Blob([content], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
      const link = document.createElement("a");
      link.href = url;
      link.download = result.filename;
      document.body.append(link);
      link.click();
      link.remove();
      setTimeout(() => URL.revokeObjectURL(url), 30000);
    } catch (error) {
      showNotice("导出失败：" + error.message, true);
    }
  });
  setMode("fill");
})();
