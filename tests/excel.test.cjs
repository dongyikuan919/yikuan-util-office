const assert = require("node:assert/strict");
const test = require("node:test");
const ExcelIO = require("../excel.js");
const XLSX = require("../vendor/xlsx.mini.min.js");

test("reads populated cells and preserves their Excel coordinates and formatting", () => {
  const book = XLSX.utils.book_new();
  const sheet = XLSX.utils.aoa_to_sheet([
    [null, "说明"],
    [],
    [null, "工号", null, "姓名"],
    [null, { t: "n", v: 101, z: "00000" }, null, "林晓"],
    [],
    [null, "00102", null, "王安"],
  ]);
  XLSX.utils.book_append_sheet(book, sheet, "人员");
  const workbook = ExcelIO.open(XLSX.write(book, { type: "array", bookType: "xlsx" }));
  workbook.Sheets["人员"]["!ref"] = "A1:XFD1048576";

  assert.equal(ExcelIO.table(workbook, "人员").firstRow, 1);
  const result = ExcelIO.table(workbook, "人员", 3);
  assert.equal(result.firstRow, 3);
  assert.equal(result.firstCol, 1);
  assert.deepEqual(result.headers, ["工号", "", "姓名"]);
  assert.deepEqual(result.rows.map(({ number }) => number), [4, 6]);
  assert.deepEqual(result.rows[0].cells[0], { t: "n", v: 101, w: "00101", z: "00000" });
  assert.equal(result.rows[0].cells[1], null);
  assert.equal(result.rows[1].cells[0].v, "00102");
  assert.throws(() => ExcelIO.table(workbook, "人员", 2), /表头/);
});

test("exports a multi-sheet workbook with literal strings and cached formula values", () => {
  const bytes = ExcelIO.build([
    { name: "核对结果", rows: [["工号", "合计", "状态", "备注"], [
      "00101", { t: "n", v: 6, f: "3+3", z: "000" }, false, "=1+1",
    ]] },
    { name: "核对汇总", rows: [["匹配", 1], ["未匹配", 0]] },
  ]);
  assert.ok(bytes instanceof Uint8Array);
  const workbook = ExcelIO.open(bytes);
  assert.deepEqual(workbook.SheetNames, ["核对结果", "核对汇总"]);
  const sheet = workbook.Sheets["核对结果"];
  assert.equal(sheet.A2.v, "00101");
  assert.equal(sheet.B2.v, 6);
  assert.equal(sheet.B2.w, "006");
  assert.equal(sheet.B2.f, undefined);
  assert.equal(sheet.C2.v, false);
  assert.equal(sheet.D2.v, "=1+1");
  assert.equal(sheet.D2.f, undefined);
  assert.equal(workbook.Sheets["核对汇总"].B2.v, 0);
});

test("rejects text and damaged ZIP data with actionable XLSX guidance", () => {
  assert.throws(() => ExcelIO.open(Buffer.from("name,id\nAlice,1\n")), /\.xlsx/);
  assert.throws(() => ExcelIO.open(Uint8Array.of(0x50, 0x4b, 0x03, 0x04)), /\.xlsx/);
});
