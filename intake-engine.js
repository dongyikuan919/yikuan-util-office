(function () {
  function readHeaders(table) {
    const columns = new Map();
    const issues = [];
    table.headers.forEach((header, index) => {
      const label = header.trim();
      if (!label) {
        issues.push({
          row: table.firstRow,
          column: "",
          message: `第 ${table.firstCol + index + 1} 列没有表头，请填写列名。`
        });
      } else if (columns.has(label)) {
        issues.push({ row: table.firstRow, column: label, message: `列名「${label}」重复，请改成不同的列名。` });
        columns.set(label, null);
      } else {
        columns.set(label, index);
      }
    });
    return { columns, issues };
  }

  function schema(templateTable) {
    const { columns, issues } = readHeaders(templateTable);
    if (issues.length) throw new Error(issues[0].message);
    if (!columns.size) throw new Error("模板没有表头，请选择包含列名的工作表。");
    return Array.from(columns.keys());
  }

  function validDate(cell, isDateFormat) {
    if (cell?.t === "e") return false;
    const value = cell?.v;
    if (typeof value === "number") {
      const day = Math.floor(value);
      // Excel's 1900 date system includes the fictitious 1900-02-29 at day 60.
      return day >= 1 && day <= 2958465 && day !== 60 &&
        typeof cell.z === "string" && isDateFormat(cell.z);
    }
    if (value instanceof Date) return Number.isFinite(value.getTime());
    if (typeof value !== "string") return false;

    const text = value.trim();
    const match = /^(\d{4})年(\d{1,2})月(\d{1,2})日$/.exec(text) ??
      /^(\d{4})([-/.])(\d{1,2})\2(\d{1,2})$/.exec(text);
    if (!match) return false;
    const year = Number(match[1]);
    const month = Number(match.at(-2));
    const day = Number(match.at(-1));
    const leap = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
    const dayCounts = [31, leap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
    return year >= 1 && day >= 1 && day <= dayCounts[month - 1];
  }

  function audit(headers, sources, { keyColumn = "", dateColumns = [], isDateFormat = () => false } = {}) {
    const required = new Set(headers);
    const files = [];
    const candidates = [];
    const keyRows = new Map();

    for (const source of sources) {
      const { name, table, error } = source;
      const file = { name, issues: [], rowCount: table?.rows.length ?? 0 };
      files.push(file);
      if (error != null) {
        file.issues.push({ row: "", column: "", message: error.message ?? String(error) });
        continue;
      }

      const { columns, issues } = readHeaders(table);
      file.issues = issues;
      for (const header of headers) {
        if (!columns.has(header)) {
          issues.push({ row: table.firstRow, column: header, message: `缺少模板列「${header}」。` });
        }
      }
      for (const header of columns.keys()) {
        if (!required.has(header)) {
          issues.push({ row: table.firstRow, column: header, message: `多出模板未定义的列「${header}」。` });
        }
      }
      if (!table.rows.length) {
        issues.push({ row: "", column: "", message: "表头下方没有数据，请检查选择的工作表和表头行。" });
      }

      const keyIndex = keyColumn ? columns.get(keyColumn) : undefined;
      const dateIndexes = dateColumns.map(label => [label, columns.get(label)])
        .filter(([, index]) => index != null);
      for (const { number, cells } of table.rows) {
        if (keyIndex != null) {
          const cell = cells[keyIndex];
          const value = cell?.t === "e" ? "" : String(cell?.w ?? cell?.v ?? "").trim();
          if (!value) {
            issues.push({ row: number, column: keyColumn, message: "唯一编号为空或是错误值，请填入有效值。" });
          } else {
            const key = value.toLowerCase();
            if (!keyRows.has(key)) keyRows.set(key, []);
            keyRows.get(key).push({ file, number, value });
          }
        }
        for (const [label, index] of dateIndexes) {
          if (!validDate(cells[index], isDateFormat)) {
            issues.push({
              row: number,
              column: label,
              message: "日期为空或格式不正确，请填写有效的完整日期，例如 2026-12-01。"
            });
          }
        }
      }

      if (!issues.length) {
        candidates.push({ file, table, order: headers.map(header => columns.get(header)) });
      }
    }

    for (const matches of keyRows.values()) {
      if (matches.length < 2) continue;
      for (const { file, number, value } of matches) {
        file.issues.push({ row: number, column: keyColumn, message: `唯一编号「${value}」重复，共 ${matches.length} 条。` });
      }
    }

    const rows = [];
    for (const { file, table, order } of candidates) {
      if (file.issues.length) continue;
      for (const { number, cells } of table.rows) {
        rows.push({ name: file.name, number, cells: order.map(index => cells[index] ?? null) });
      }
    }
    return { files, rows };
  }

  const api = { schema, audit };
  if (typeof module === "object" && module.exports) {
    module.exports = api;
  } else {
    globalThis.IntakeCheck = api;
  }
})();
