(() => {
  "use strict";

  const byId = (id) => document.getElementById(id);
  const expected = byId("expected-list");
  const received = byId("received-list");
  const expectedHeader = byId("expected-header");
  const receivedHeader = byId("received-header");
  const results = byId("results");
  const missing = byId("missing-list");
  const copy = byId("copy");
  const copyFeedback = document.createElement("p");
  copyFeedback.className = "muted";
  copyFeedback.setAttribute("role", "status");
  copy.after(copyFeedback);

  function notice(message, error = false) {
    byId("notice").textContent = message;
    byId("notice").dataset.error = String(error);
  }

  function auditGroup(title, items, describe) {
    const group = document.createElement("details");
    group.open = true;
    const heading = document.createElement("summary");
    heading.textContent = title + "（" + items.length + "）";
    const list = document.createElement("ul");
    for (const item of items) {
      const line = document.createElement("li");
      line.textContent = describe(item);
      list.append(line);
    }
    group.append(heading, list);
    return group;
  }

  function describeDuplicate({ value, rows }) {
    return value + " · 第 " + rows.join("、") + " 行";
  }

  function check() {
    try {
      const result = CollectCheck.check(expected.value, received.value, {
        expectedHeader: expectedHeader.checked,
        receivedHeader: receivedHeader.checked,
      });
      const { expectedCount, receivedCount, matchedCount, duplicateExpected, duplicateReceived, extra } = result;
      const groups = [
        ["应交名单重复，需核对", duplicateExpected, describeDuplicate],
        ["已交名单重复", duplicateReceived, describeDuplicate],
        ["应交名单里没有的记录", extra, (value) => value],
      ];
      byId("counts").textContent = "应交名单 " + expectedCount + " 条 · 已交名单 " + receivedCount +
        " 条 · 已匹配 " + matchedCount + " 项 · 待催 " + result.missing.length + " 项" +
        (duplicateExpected.length ? " · 待确认 " + duplicateExpected.length + " 项" : "");
      missing.value = result.missing.join("\n");
      missing.placeholder = duplicateExpected.length ? "请先核对应交名单里的重复项" : "目前没有待催记录";
      copy.disabled = !result.missing.length;
      copyFeedback.textContent = "";
      byId("audit").replaceChildren(...groups.filter(([, items]) => items.length)
        .map(([title, items, describe]) => auditGroup(title, items, describe)));
      notice("");
      results.hidden = false;
      results.scrollIntoView({ block: "nearest" });
    } catch (error) {
      results.hidden = true;
      notice(error.message, true);
    }
  }

  async function copyMissing() {
    try {
      if (navigator.clipboard?.writeText) {
        await navigator.clipboard.writeText(missing.value);
      } else {
        missing.focus();
        missing.select();
        if (!document.execCommand("copy")) throw new Error("Copy is unavailable");
      }
      copyFeedback.textContent = "待催名单已复制。";
    } catch {
      missing.focus();
      missing.select();
      copyFeedback.textContent = "已选中待催名单，可按 Ctrl+C 或 ⌘C 复制。";
    }
  }

  byId("check").addEventListener("click", check);
  byId("example").addEventListener("click", () => {
    expected.value = ["员工编号", "00101", "00102", "00103", "00104", "00105", "00106"].join("\n");
    received.value = ["工号", "00101", "00102", "00102", "00104", "00107"].join("\n");
    expectedHeader.checked = receivedHeader.checked = true;
    check();
  });
  for (const field of [expected, received, expectedHeader, receivedHeader]) {
    field.addEventListener("input", () => {
      results.hidden = true;
      notice("");
    });
  }
  copy.addEventListener("click", copyMissing);
})();
