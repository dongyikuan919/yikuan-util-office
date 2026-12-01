const assert = require("node:assert/strict");
const test = require("node:test");
const { check } = require("../collect-engine.js");

test("counts records and reports missing, extra, and ambiguous names in pasted order", () => {
  const expected = "工号\r\n 003 \r\nAlpha\n\n乙\r重复\n重复\n仅重复\n仅重复\n05";
  const received = "工号\r\n 乙  \r\n其他\r\n003\r\n003\nalpha\n其他\n重复\n";

  assert.deepEqual(check(expected, received, { expectedHeader: true, receivedHeader: true }), {
    expectedCount: 8,
    receivedCount: 7,
    matchedCount: 2,
    missing: ["Alpha", "05"],
    extra: ["其他", "alpha"],
    duplicateExpected: [{ value: "重复", rows: [6, 7] }, { value: "仅重复", rows: [8, 9] }],
    duplicateReceived: [{ value: "其他", rows: [3, 7] }, { value: "003", rows: [4, 5] }]
  });
});

test("accepts zero submissions but needs nonempty expected records", () => {
  assert.deepEqual(check("001\n张三", " \t \r\n"), {
    expectedCount: 2,
    receivedCount: 0,
    matchedCount: 0,
    missing: ["001", "张三"],
    extra: [],
    duplicateExpected: [],
    duplicateReceived: []
  });
  assert.throws(() => check("工号\n \n", "", { expectedHeader: true }), /应交名单.*至少/);
});

test("skips only the first physical line when marked as a header", () => {
  const result = check("\n工号\n1", "工号\n1", { expectedHeader: true });
  assert.equal(result.expectedCount, 2);
  assert.equal(result.matchedCount, 2);
});

test("allows empty tab padding but rejects data spread across columns", () => {
  assert.equal(check("\t001\t \n\t002\t", "001\n002").matchedCount, 2);
  assert.throws(
    () => check("工号\n\n001\t张三", "", { expectedHeader: true }),
    /应交名单.*第 3 行.*只复制一列/
  );
  assert.throws(
    () => check("001\n002", "001\t\n\t002"),
    /已交名单.*第 2 行.*只复制一列/
  );
});

test("handles quoted Excel clipboard cells and rejects embedded line breaks", () => {
  assert.deepEqual(check('"李""小明"\r\n005', '李"小明').missing, ["005"]);
  assert.throws(() => check('工号\n"张\r\n三"\n002', "", { expectedHeader: true }), /应交名单第 2 行.*换行/);
  assert.throws(() => check('"员\n工编号"\n002', "", { expectedHeader: true }), /应交名单第 1 行.*换行/);
});
