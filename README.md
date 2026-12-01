# yikuan-util-office

给日常办公用的小工具。在线版的文件和名单都在浏览器本地处理，离线版下载后可直接用浏览器打开。

**[打开工具目录](https://dongyikuan919.github.io/yikuan-util-office/tools.html)**

## 合表先体检

选择一份标准模板和多份 Excel 回收表，查缺列、多余列、重复列名、选定编号的重复记录，以及选定日期列的无效值或空值。通过的文件按模板列序合并，汇总表带来源文件名和原始行号。可以复制单份问题给填表人，或下载完整检查清单。

每份 `.xlsx` 使用第一张工作表。默认把第一个有内容的行作为表头，也可以设置统一的表头行号。编号检查按显示值比对所有回收表，去掉首尾空格并忽略大小写，保留前导零。文本日期支持完整的年月日，例如 `2026-12-01` 或 `2026年12月1日`。Excel 数值日期采用 1900 日期系统。

**[打开在线版](https://dongyikuan919.github.io/yikuan-util-office/intake.html)** · **[下载离线版](https://github.com/dongyikuan919/yikuan-util-office/releases/latest/download/yikuan-util-office-intake.html)** · **[样例 Excel](examples/intake/)**

## 收齐没

对完收回来的回执、周报或报名表，直接得到待催名单。从 Excel 分别复制「应交」和「实际已交」的一列，粘贴后点击「核对名单」。工号和邮箱比姓名更适合区分同名人员。两边都用相同的标识类型，表头一并复制时可勾选「第一行是表头」。

结果可以直接复制。实际已交里的重复记录和名单外记录会单独列出，应交名单里的重复项会标为待确认。
核对时忽略首尾空格，保留原编号的大小写和前导零。

**[打开在线版](https://dongyikuan919.github.io/yikuan-util-office/collect.html)** · **[下载离线版](https://github.com/dongyikuan919/yikuan-util-office/releases/latest/download/yikuan-util-office-collect.html)**

## Excel 对一对

两份 Excel 按工号、订单号等对上，直接补信息或找差异。适合想完成常用 VLOOKUP 精确查找的办公用户。

**[打开在线版](https://dongyikuan919.github.io/yikuan-util-office/)** · **[下载离线版](https://github.com/dongyikuan919/yikuan-util-office/releases/latest/download/yikuan-util-office-excel.html)**

文件在浏览器本地处理。离线版下载后可以直接打开，无需安装。

### 怎么用

1. 放入两份 `.xlsx`。补信息时，A 是要保留的表，B 提供部门、金额等信息。
2. 各选一列做匹配。两列的名字可以不同，例如 A 的「工号」对应 B 的「员工编号」。如果工作簿有多个工作表，可以先选工作表。
3. 补信息时勾选想从 B 带回的列。找差异时，页面会对比名称相同且各表中只出现一次的非匹配列。
4. 点击「看匹配结果」。可以查看全部或只看待核对的记录，再导出新的 Excel。

点击页面上的「用示例试一下」，也可以直接下载示例文件。 [待核对名单.xlsx](examples/%E5%BE%85%E6%A0%B8%E5%AF%B9%E5%90%8D%E5%8D%95.xlsx) · [员工资料.xlsx](examples/%E5%91%98%E5%B7%A5%E8%B5%84%E6%96%99.xlsx)

### 匹配规则

- 匹配列按单元格显示值精确匹配，去掉首尾空格并忽略字母大小写。前导零保留，`00123` 和 `123` 是两个编号。
- B 表同一个编号有多条记录时，显示候选行号，带回的字段留空待核对。A 表编号为空或在 B 表找不到时，也会给出原因。
- 「补齐后的 A 表」按原顺序保留选定表头下的有内容记录，附加回填列和匹配状态。导出的是新的数据工作簿，公式单元格使用已有的计算值。
- 首版处理 `.xlsx`。旧的 `.xls` 和加密工作簿可以在 Excel 中另存为未加密的 `.xlsx` 再处理。

## 开发

双击 `tools.html` 可打开工具目录。用 Node.js 运行测试和构建独立 HTML。

```sh
node --test tests/*.cjs
node build.cjs
```

三个离线文件生成在 `dist/`。

项目采用 [MIT 许可证](LICENSE)。工作簿读写使用 [SheetJS CE 0.20.3](https://docs.sheetjs.com/docs/getting-started/installation/standalone/)，许可证见 [Apache 2.0](vendor/SHEETJS-LICENSE.txt)。
