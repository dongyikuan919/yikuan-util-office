const assert = require("node:assert/strict");
const test = require("node:test");
const { schema, audit } = require("../intake-engine.js");

function row(number, ...cells) {
  return {
    number,
    cells: cells.map(cell => cell == null || typeof cell === "object" ? cell : { v: cell })
  };
}

function table(headers, ...rows) {
  return { headers, rows, firstRow: 3, firstCol: 1 };
}

test("validates and normalizes template headers without guessing blank or duplicate labels", () => {
  assert.deepEqual(schema(table([" 编号 ", "姓名"])), ["编号", "姓名"]);
  assert.throws(() => schema(table(["编号", " 编号"])), /编号.*重复/);
  assert.throws(() => schema(table(["编号", " "])), /第 3 列.*表头/);
});

test("orders complete source rows correctly and excludes whole files with issues", () => {
  const valid = row(7, "张三", "001");
  const result = audit(["编号", "姓名"], [
    { name: "可合并.xlsx", table: table([" 姓名 ", "编号"], valid) },
    { name: "缺列.xlsx", table: table(["编号", "其他", "其他", ""], row(4, "002")) },
    { name: "空表.xlsx", table: table(["编号", "姓名"]) },
    { name: "损坏.xlsx", error: new Error("无法读取工作簿") }
  ]);

  assert.deepEqual(result.rows, [
    { name: "可合并.xlsx", number: 7, cells: [valid.cells[1], valid.cells[0]] }
  ]);
  assert.deepEqual(result.files.map(file => [file.name, file.rowCount]), [
    ["可合并.xlsx", 1], ["缺列.xlsx", 1], ["空表.xlsx", 0], ["损坏.xlsx", 0]
  ]);
  assert.deepEqual(result.files[0].issues, []);
  assert.deepEqual(
    result.files[1].issues.map(issue => [issue.row, issue.column, issue.message.match(/重复|没有表头|缺少|多出/)?.[0]]),
    [[3, "其他", "重复"], [3, "", "没有表头"], [3, "姓名", "缺少"], [3, "其他", "多出"]]
  );
  assert.match(result.files[2].issues[0].message, /没有数据/);
  assert.deepEqual(result.files[3].issues, [{ row: "", column: "", message: "无法读取工作簿" }]);
});

test("marks all duplicate keys across files and keeps formatted leading zeros", () => {
  const result = audit(["编号"], [
    { name: "A.xlsx", table: table(["编号"], row(4, " aBc "), row(5, { v: 2, w: "002", t: "n" })) },
    { name: "B.xlsx", table: table(["编号", "多出的列"], row(7, "ABC"), row(8, null)) },
    { name: "C.xlsx", table: table(["编号"], row(6, "2")) }
  ], { keyColumn: "编号" });

  assert.deepEqual(result.rows, [{ name: "C.xlsx", number: 6, cells: [{ v: "2" }] }]);
  assert.deepEqual(
    result.files.map(file => file.issues.filter(issue => issue.column === "编号").map(issue => issue.row)),
    [[4], [8, 7], []]
  );
  assert.match(result.files[0].issues[0].message, /重复/);
});

test("accepts full calendar dates and rejects invalid dates, blanks and ordinary numbers", () => {
  const dateCell = { v: 45351, z: "yyyy-mm-dd", t: "n" };
  const result = audit(["日期"], [
    { name: "有效.xlsx", table: table(["日期"], row(4, "2024-02-29"), row(5, "2026/1/1"), row(6, "2026.12.1"), row(7, "2026年12月1日"), row(8, dateCell)) },
    { name: "无效.xlsx", table: table(["日期"], row(4, dateCell), row(5, "1900-02-29"), row(6, "2026-12"), row(7, { v: 45351, z: "0" }), row(8, " "), row(9, "2026/12-01")) }
  ], { dateColumns: ["日期"], isDateFormat: format => format === "yyyy-mm-dd" });

  assert.deepEqual(result.rows.map(item => [item.name, item.number]), [
    ["有效.xlsx", 4], ["有效.xlsx", 5], ["有效.xlsx", 6], ["有效.xlsx", 7], ["有效.xlsx", 8]
  ]);
  assert.deepEqual(result.files[1].issues.map(issue => [issue.row, issue.column]), [
    [5, "日期"], [6, "日期"], [7, "日期"], [8, "日期"], [9, "日期"]
  ]);
});
