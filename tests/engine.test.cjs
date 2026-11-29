const assert = require("node:assert/strict");
const test = require("node:test");
const { match, text } = require("../engine.js");

function row(number, ...cells) {
  return {
    number,
    cells: cells.map(cell =>
      cell == null || typeof cell === "object" ? cell : { v: cell }
    )
  };
}

function table(headers, ...rows) {
  return { headers, rows, firstRow: 0, firstCol: 0 };
}

test("matches displayed keys without losing leading zeros and preserves row order", () => {
  const left = table(
    ["编号"],
    row(2, { v: 3, w: "0003", t: "n" }),
    row(3, "  ABC "),
    row(4, "123"),
    row(5, 3),
    row(6, "abc"),
    row(7, " "),
    row(8, { v: 7, w: "#DIV/0!", t: "e" })
  );
  const right = table(
    ["编号"],
    row(2, "ABC"),
    row(3, "unused-b"),
    row(4, "0003"),
    row(5, null),
    row(6, { v: 7, w: "#DIV/0!", t: "e" }),
    row(7, "unused-a"),
    row(8, 123)
  );

  const result = match(left, right, 0, 0);

  assert.equal(text(left.rows[0].cells[0]), "0003");
  assert.equal(text(null), "");
  assert.deepEqual(
    result.entries.map(entry => [
      entry.row.number, entry.status, entry.matches.map(item => item.number)
    ]),
    [
      [2, "matched", [4]],
      [3, "matched", [2]],
      [4, "matched", [8]],
      [5, "missing", []],
      [6, "matched", [2]],
      [7, "empty", []],
      [8, "empty", []]
    ]
  );
  assert.deepEqual(result.rightOnly, [right.rows[1], right.rows[5]]);
});

test("returns all duplicate lookup rows without selecting or comparing one", () => {
  const left = table(["编号", "部门"], row(2, "A", "销售"));
  const right = table(["编号", "部门"], row(2, "a", "采购"), row(3, " A ", "财务"));

  assert.deepEqual(match(left, right, 0, 0), {
    entries: [{ row: left.rows[0], status: "duplicate", matches: right.rows, changes: [] }],
    rightOnly: []
  });
});

test("compares raw values in shared, uniquely named non-key columns", () => {
  const left = table(
    ["编号", " 金额 ", "部门", "重复", "重复", "", "备注", "别名"],
    row(2, "abc", { v: 1.21, w: "1.2" }, "销售", "x", "y", "z", "", "old")
  );
  const right = table(
    ["部门", "金额", "别名", "重复", "", "备注", "编号"],
    row(2, "采购", { v: 1.24, w: "1.2" }, "abc", "z", "x", null, "other")
  );

  const [entry] = match(left, right, 0, 2).entries;

  assert.deepEqual(entry.changes, [
    { label: "金额", leftIndex: 1, rightIndex: 1 },
    { label: "部门", leftIndex: 2, rightIndex: 0 }
  ]);
});
