(function () {
  function readCell(cell, label, row) {
    const value = cell.trim();
    if (!value.startsWith('"')) return value;
    if (!/^"(?:[^"]|"")*"$/.test(value)) {
      throw new Error(`${label}第 ${row} 行含有未闭合的引号。请去掉单元格里的换行或制表符，再复制。`);
    }
    return value.slice(1, -1).replaceAll('""', '"').trim();
  }

  function parseList(text, hasHeader, label) {
    const records = new Map();
    let count = 0;
    let dataColumn;

    for (const [index, line] of text.split(/\r\n?|\n/).entries()) {
      for (const [column, cell] of line.split("\t").entries()) {
        const value = readCell(cell, label, index + 1);
        if (!value || (hasHeader && index === 0)) continue;
        if (dataColumn !== undefined && column !== dataColumn) {
          throw new Error(`${label}第 ${index + 1} 行发现多列内容，请回到原表只复制一列。`);
        }
        dataColumn = column;
        if (!records.has(value)) records.set(value, []);
        records.get(value).push(index + 1);
        count++;
      }
    }

    return { records, count };
  }

  function duplicates(records) {
    const result = [];
    for (const [value, rows] of records) {
      if (rows.length > 1) result.push({ value, rows });
    }
    return result;
  }

  function check(expectedText, receivedText, { expectedHeader = false, receivedHeader = false } = {}) {
    const expected = parseList(expectedText, expectedHeader, "应交名单");
    if (!expected.count) throw new Error("应交名单没有可核对的记录，请至少粘贴一条。");
    const received = parseList(receivedText, receivedHeader, "已交名单");

    const missing = [];
    let matchedCount = 0;
    for (const [value, rows] of expected.records) {
      if (rows.length > 1) continue;
      if (received.records.has(value)) matchedCount++;
      else missing.push(value);
    }

    return {
      expectedCount: expected.count,
      receivedCount: received.count,
      matchedCount,
      missing,
      extra: [...received.records.keys()].filter(value => !expected.records.has(value)),
      duplicateExpected: duplicates(expected.records),
      duplicateReceived: duplicates(received.records)
    };
  }

  const api = { check };
  if (typeof module === "object" && module.exports) {
    module.exports = api;
  } else {
    globalThis.CollectCheck = api;
  }
})();
