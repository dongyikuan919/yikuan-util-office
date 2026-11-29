(function () {
  function text(cell) {
    return String(cell?.w ?? cell?.v ?? "");
  }

  function key(cell) {
    if (cell?.t === "e") return "";
    return text(cell).trim().toLowerCase();
  }

  function uniqueColumns(headers) {
    const columns = new Map();
    headers.forEach((header, index) => {
      const label = header.trim();
      if (label) columns.set(label, columns.has(label) ? null : index);
    });
    return columns;
  }

  function comparableColumns(left, right, leftKey, rightKey) {
    const rightColumns = uniqueColumns(right.headers);
    const columns = [];
    for (const [label, leftIndex] of uniqueColumns(left.headers)) {
      const rightIndex = rightColumns.get(label);
      if (leftIndex == null || rightIndex == null || leftIndex === leftKey || rightIndex === rightKey) {
        continue;
      }
      columns.push({ label, leftIndex, rightIndex });
    }
    return columns;
  }

  function raw(cell) {
    return cell?.v === "" ? null : cell?.v ?? null;
  }

  function sameValue(left, right) {
    if ((left?.t === "e") !== (right?.t === "e")) return false;
    const a = raw(left);
    const b = raw(right);
    if (a instanceof Date && b instanceof Date) return a.getTime() === b.getTime();
    return a === b;
  }

  function match(left, right, leftKey, rightKey) {
    const rowsByKey = new Map();
    for (const row of right.rows) {
      const value = key(row.cells[rightKey]);
      if (!value) continue;
      if (!rowsByKey.has(value)) rowsByKey.set(value, []);
      rowsByKey.get(value).push(row);
    }

    const columns = comparableColumns(left, right, leftKey, rightKey);
    const leftKeys = new Set();
    const entries = left.rows.map(row => {
      const value = key(row.cells[leftKey]);
      if (!value) return { row, status: "empty", matches: [], changes: [] };
      leftKeys.add(value);
      const matches = rowsByKey.get(value) ?? [];
      if (!matches.length) return { row, status: "missing", matches, changes: [] };
      if (matches.length > 1) return { row, status: "duplicate", matches, changes: [] };

      const other = matches[0];
      const changes = columns.filter(({ leftIndex, rightIndex }) =>
        !sameValue(row.cells[leftIndex], other.cells[rightIndex])
      );
      return { row, status: "matched", matches, changes };
    });

    const rightOnly = right.rows.filter(row => {
      const value = key(row.cells[rightKey]);
      return value && !leftKeys.has(value);
    });
    return { entries, rightOnly };
  }

  const api = { text, match };
  if (typeof module === "object" && module.exports) {
    module.exports = api;
  } else {
    globalThis.ExcelMatch = api;
  }
})();
