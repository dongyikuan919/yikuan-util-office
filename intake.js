(() => {
  "use strict";

  const byId = (id) => document.getElementById(id);
  const templateInput = byId("template-file");
  const responsesInput = byId("response-files");
  const headerRow = byId("header-row");
  const check = byId("check");
  const responses = [];
  let template = null;
  let headers = null;
  let result = null;
  let filter = "all";

  function notice(message, error = false) {
    byId("notice").textContent = message;
    byId("notice").dataset.error = String(error);
  }

  function firstTable(workbook) {
    return ExcelIO.table(workbook, workbook.SheetNames[0], headerRow.value ? Number(headerRow.value) : undefined);
  }

  function clearResult() {
    result = null;
    byId("results").hidden = true;
  }

  function renderUploads() {
    byId("template-name").textContent = template
      ? template.name + (template.pending ? " · 正在读取" : headers ? " · " + headers.length + " 列" : "") : "尚未选择模板";
    const list = document.createElement("ul");
    list.className = "intake-files";
    for (const item of responses) {
      const row = document.createElement("li");
      const name = document.createElement("span");
      name.textContent = item.name + (item.pending ? " · 正在读取" : "");
      const remove = document.createElement("button");
      remove.type = "button";
      remove.textContent = "移除";
      remove.setAttribute("aria-label", "移除 " + item.name);
      remove.addEventListener("click", () => {
        responses.splice(responses.indexOf(item), 1);
        clearResult();
        renderUploads();
        if (check.disabled) responsesInput.focus();
        else check.focus();
      });
      row.append(name, remove);
      list.append(row);
    }
    const output = byId("response-list");
    if (responses.length) output.replaceChildren(list);
    else output.textContent = "尚未选择文件";
    check.disabled = !headers || !responses.length || responses.some((file) => file.pending);
    byId("intake-ready").textContent = check.disabled
      ? "添加模板和回收表后即可检查。使用每份文件的第一张工作表。"
      : "已准备 " + responses.length + " 份回收表，检查通过的文件可以合并。";
  }

  function prepareRules() {
    headers = null;
    clearResult();
    notice("");
    if (template?.error) {
      notice("标准模板：" + template.error, true);
    } else if (template?.workbook) {
      try {
        headers = IntakeCheck.schema(firstTable(template.workbook));
      } catch (error) {
        notice("标准模板：" + error.message, true);
      }
    }

    const rules = byId("rules");
    rules.hidden = !template?.workbook;
    byId("rule-fields").hidden = !headers;
    if (headers) {
      const key = byId("key-column");
      key.replaceChildren(new Option("不检查重复编号", ""), ...headers.map((name) => new Option(name, name)));
      const keyHints = headers.filter((name) => /(?:订单号|工号|编号|编码|^id$)/i.test(name));
      if (keyHints.length === 1) key.value = keyHints[0];
      const container = byId("date-columns");
      const options = headers.map((name) => {
        const label = document.createElement("label");
        const input = document.createElement("input");
        input.type = "checkbox";
        input.value = name;
        input.checked = /日期$/.test(name);
        label.append(input, document.createTextNode(name));
        return label;
      });
      container.replaceChildren(...options);
    }
    renderUploads();
  }

  async function read(item, file) {
    try {
      if (!/\.xlsx$/i.test(file.name)) throw new Error("请选择 .xlsx 文件，旧格式可先在 Excel 里另存为 .xlsx。");
      item.workbook = ExcelIO.open(await file.arrayBuffer());
    } catch (error) {
      item.error = error.message;
    }
    item.pending = false;
  }

  async function setTemplate(file) {
    const item = { name: file.name, pending: true };
    template = item;
    prepareRules();
    await read(item, file);
    if (template === item) prepareRules();
  }

  async function addResponses(files) {
    const items = files.map((file) => ({ name: file.name, pending: true }));
    responses.push(...items);
    clearResult();
    renderUploads();
    for (let index = 0; index < files.length; index++) {
      await read(items[index], files[index]);
      renderUploads();
    }
  }

  function choose(input, drop, load) {
    input.addEventListener("change", () => {
      const files = Array.from(input.files);
      input.value = "";
      if (files.length) load(files);
    });
    drop.addEventListener("dragover", (event) => {
      event.preventDefault();
      drop.classList.add("is-dragover");
    });
    drop.addEventListener("dragleave", () => drop.classList.remove("is-dragover"));
    drop.addEventListener("drop", (event) => {
      event.preventDefault();
      drop.classList.remove("is-dragover");
      const files = Array.from(event.dataTransfer.files);
      if (files.length) load(files);
    });
  }

  function auditedSources() {
    const labels = new Set();
    return responses.map((item) => {
      let name = item.name;
      for (let suffix = 2; labels.has(name); suffix++) name = item.name + "（第 " + suffix + " 份）";
      labels.add(name);
      if (item.error) return { name, error: item.error };
      try {
        if (item.workbook.Workbook?.WBProps?.date1904) {
          return { name, error: "该文件使用 1904 日期系统。请将数据转入采用 1900 日期系统的工作簿后重试。" };
        }
        return { name, table: firstTable(item.workbook) };
      } catch (error) {
        return { name, error: error.message };
      }
    });
  }

  function describe(issue) {
    const location = [issue.row && "第 " + issue.row + " 行", issue.column].filter(Boolean).join(" · ");
    return location ? location + "：" + issue.message : issue.message;
  }

  function issueCopy(file) {
    const actions = document.createElement("div");
    actions.className = "intake-issue-actions";
    const button = document.createElement("button");
    button.type = "button";
    button.className = "intake-copy";
    button.textContent = "复制这份的问题";
    const status = document.createElement("span");
    status.className = "muted";
    status.setAttribute("role", "status");
    const text = [file.name, ...file.issues.map((issue) => "• " + describe(issue))].join("\n");
    button.addEventListener("click", async () => {
      try {
        await navigator.clipboard.writeText(text);
        status.textContent = "已复制，可直接粘贴给填表人。";
      } catch {
        let preview = actions.querySelector("textarea");
        if (!preview) {
          preview = document.createElement("textarea");
          preview.readOnly = true;
          preview.rows = 4;
          preview.setAttribute("aria-label", file.name + "的问题");
          preview.value = text;
          actions.append(preview);
        }
        preview.focus();
        preview.select();
        status.textContent = "内容已选中，可按 Ctrl+C 或 ⌘C 复制。";
      }
    });
    actions.append(button, status);
    return actions;
  }

  function renderResults() {
    const { files, rows } = result;
    const passed = files.filter((file) => !file.issues.length).length;
    const stats = [[passed, "通过检查"], [files.length - passed, "待修正"], [rows.length, "可合并行"]];
    byId("counts").replaceChildren(...stats.map(([value, label]) => {
      const item = document.createElement("div");
      item.className = "intake-stat";
      const number = document.createElement("strong");
      number.textContent = value;
      const title = document.createElement("span");
      title.textContent = label;
      item.append(number, title);
      return item;
    }));
    for (const id of ["all", "fix", "pass"]) byId("filter-" + id).setAttribute("aria-pressed", String(id === filter));
    const visible = files.filter((file) => filter === "all" || (filter === "fix") === Boolean(file.issues.length));
    const list = byId("result-list");
    list.replaceChildren(...visible.map((file) => {
      const card = document.createElement("article");
      card.className = "intake-result";
      const title = document.createElement("div");
      title.className = "intake-result-heading";
      const name = document.createElement("h3");
      name.textContent = file.name;
      const badge = document.createElement("span");
      badge.className = "intake-badge";
      badge.dataset.state = file.issues.length ? "fix" : "pass";
      badge.textContent = file.issues.length ? "待修正 · " + file.issues.length + " 处" : "通过 · " + file.rowCount + " 行";
      title.append(name, badge);
      card.append(title);
      if (file.issues.length) {
        const issues = document.createElement("ul");
        issues.className = "intake-issues";
        for (const issue of file.issues.slice(0, 12)) {
          const line = document.createElement("li");
          line.textContent = describe(issue);
          issues.append(line);
        }
        card.append(issues);
        if (file.issues.length > 12) {
          const more = document.createElement("p");
          more.className = "muted";
          more.textContent = "其余问题可在检查清单中查看。";
          card.append(more);
        }
        card.append(issueCopy(file));
      }
      return card;
    }));
    if (!visible.length) list.textContent = filter === "fix" ? "没有待修正的文件。" : "没有通过的文件。";
    byId("export-merged").disabled = !rows.length;
    byId("results").hidden = false;
  }

  function runCheck() {
    try {
      const dateColumns = Array.from(byId("date-columns").querySelectorAll("input:checked"), (input) => input.value);
      result = IntakeCheck.audit(headers, auditedSources(), {
        keyColumn: byId("key-column").value,
        dateColumns,
        isDateFormat: XLSX.SSF.is_date,
      });
      filter = "all";
      notice("");
      renderResults();
      byId("results-title").focus();
    } catch (error) {
      clearResult();
      notice(error.message, true);
    }
  }

  function issueSheet() {
    const columns = ["来源文件", "状态", "Excel 行号", "列名", "问题说明"];
    const rows = result.files.flatMap((file) => file.issues.length
      ? file.issues.map((issue) => [file.name, "待修正", issue.row, issue.column, issue.message])
      : [[file.name, "通过", "", "", "可合并 " + file.rowCount + " 行"]]);
    return { name: "检查清单", rows: [columns, ...rows] };
  }

  function mergeSheet() {
    const columns = [...headers];
    for (const label of ["来源文件", "来源行号"]) {
      let name = label;
      for (let suffix = 2; columns.includes(name); suffix++) name = label + "（" + suffix + "）";
      columns.push(name);
    }
    const rows = result.rows.map(({ name, number, cells }) => [...cells, name, number]);
    return { name: "汇总", rows: [columns, ...rows] };
  }

  function download(merge) {
    try {
      const sheets = merge ? [mergeSheet(), issueSheet()] : [issueSheet()];
      const bytes = ExcelIO.build(sheets);
      const url = URL.createObjectURL(new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
      const link = document.createElement("a");
      link.href = url;
      link.download = merge ? "合表结果.xlsx" : "检查清单.xlsx";
      document.body.append(link);
      link.click();
      link.remove();
      setTimeout(() => URL.revokeObjectURL(url), 30000);
    } catch (error) {
      notice("下载失败：" + error.message, true);
    }
  }

  function demoWorkbook(rows) {
    return ExcelIO.open(ExcelIO.build([{ name: "订单", rows }]));
  }

  function useExample() {
    const columns = ["订单号", "日期", "门店", "金额"];
    template = { name: "标准模板.xlsx", workbook: demoWorkbook([columns]) };
    const example = [
      ["北区门店.xlsx", [columns, ["OD-001", { t: "n", v: 46357, z: "yyyy-mm-dd" }, "北区一店", 128.5], ["OD-002", "2026-12-02", "北区二店", 260]]],
      ["南区门店.xlsx", [["门店", "金额", "订单号", "日期"], ["南区一店", 99, "OD-003", "2026-12-03"]]],
      ["西区门店.xlsx", [["订单号", "门店", "金额"], ["OD-004", "西区一店", 180]]],
      ["东区门店.xlsx", [columns, ["OD-005", "2026-12-32", "东区一店", 60], ["OD-005", "2026-12-04", "东区二店", 70]]],
    ];
    responses.splice(0, responses.length, ...example.map(([name, rows]) => ({ name, workbook: demoWorkbook(rows) })));
    headerRow.value = "";
    prepareRules();
    runCheck();
  }

  choose(templateInput, byId("template-drop"), ([file]) => setTemplate(file));
  choose(responsesInput, byId("response-drop"), addResponses);
  headerRow.addEventListener("input", prepareRules);
  byId("key-column").addEventListener("change", clearResult);
  byId("date-columns").addEventListener("change", clearResult);
  byId("example").addEventListener("click", useExample);
  check.addEventListener("click", runCheck);
  for (const id of ["all", "fix", "pass"]) {
    byId("filter-" + id).addEventListener("click", () => {
      filter = id;
      renderResults();
    });
  }
  byId("export-issues").addEventListener("click", () => download(false));
  byId("export-merged").addEventListener("click", () => download(true));
  renderUploads();
})();
