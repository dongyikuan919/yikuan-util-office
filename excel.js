(function (createExcelIO) {
  if (typeof module === "object" && module.exports) {
    module.exports = createExcelIO(require("./vendor/xlsx.mini.min.js"));
  } else {
    globalThis.ExcelIO = createExcelIO(globalThis.XLSX);
  }
})(function (XLSX) {
  "use strict";

  function open(bytes) {
    const data = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    try {
      if (data[0] !== 0x50 || data[1] !== 0x4b || data[2] !== 3 || data[3] !== 4) {
        throw new Error("Expected a ZIP package");
      }
      const workbook = XLSX.read(data, { type: "array", cellNF: true, cellHTML: false, bookFiles: true });
      const contentTypes = workbook.files?.["[Content_Types].xml"]?.content;
      const xlsxContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
      if (!contentTypes || !new TextDecoder().decode(contentTypes).includes(xlsxContentType)) {
        throw new Error("Expected an XLSX workbook package");
      }
      delete workbook.files;
      delete workbook.keys;
      return workbook;
    } catch {
      throw new Error("无法读取工作簿。请在 Excel 中另存为未加密的 .xlsx 文件，再重新打开。");
    }
  }

  function table(workbook, sheetName, headerRow) {
    if (!workbook.SheetNames.includes(sheetName)) {
      throw new Error("找不到选中的工作表，请重新选择工作表。");
    }
    if (headerRow !== undefined && (!Number.isInteger(headerRow) || headerRow < 1)) {
      throw new Error("表头行号须为大于等于 1 的整数。");
    }

    const populatedRows = new Map();
    let firstCol = Infinity;
    let lastCol = -1;
    for (const [address, cell] of Object.entries(workbook.Sheets[sheetName])) {
      if (address.startsWith("!") || cell.t === "z" || cell.v == null || cell.v === "") continue;
      const { r, c } = XLSX.utils.decode_cell(address);
      const number = r + 1;
      if (headerRow !== undefined && number < headerRow) continue;
      if (!populatedRows.has(number)) populatedRows.set(number, new Map());
      populatedRows.get(number).set(c, { v: cell.v, w: XLSX.utils.format_cell(cell), t: cell.t, z: cell.z });
      firstCol = Math.min(firstCol, c);
      lastCol = Math.max(lastCol, c);
    }

    const rowNumbers = Array.from(populatedRows.keys()).sort((a, b) => a - b);
    const firstRow = headerRow ?? rowNumbers[0];
    if (!populatedRows.has(firstRow)) {
      throw new Error("表头行没有内容，请选择包含列名的行。");
    }

    const readRow = (number) => {
      const cells = populatedRows.get(number);
      return Array.from({ length: lastCol - firstCol + 1 }, (_, i) => cells.get(firstCol + i) ?? null);
    };
    return {
      headers: readRow(firstRow).map((cell) => cell?.w ?? ""),
      rows: rowNumbers.slice(1).map((number) => ({ number, cells: readRow(number) })),
      firstRow,
      firstCol,
    };
  }

  function build(sheets) {
    const workbook = XLSX.utils.book_new();
    for (const { name, rows } of sheets) {
      const values = rows.map((row) => row.map((cell) => {
        if (cell === null || typeof cell !== "object") return cell;
        if (cell.v == null || cell.t === "z") return null;
        return { t: cell.t, v: cell.v, z: cell.z };
      }));
      XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(values), name);
    }
    return new Uint8Array(XLSX.write(workbook, { type: "array", bookType: "xlsx", compression: true }));
  }

  return { open, table, build };
});
