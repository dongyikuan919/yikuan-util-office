const { mkdirSync, readFileSync, writeFileSync } = require("node:fs");
const { join } = require("node:path");

const read = (filename) => readFileSync(join(__dirname, filename), "utf8");
const output = join(__dirname, "dist");
const stylesheet = '<link rel="stylesheet" href="styles.css">';
const primaryLicense = "Project license\n" + read("LICENSE");
const sheetLicense = "\nSheetJS CE license\n" + read("vendor/SHEETJS-LICENSE.txt");

function standalone(source, destination, scripts, licenses) {
  let page = read(source).replace(/\s*<nav\b[^>]*\bdata-online\b[^>]*>[\s\S]*?<\/nav>/, "");
  if (!page.includes(stylesheet)) throw new Error("Missing stylesheet in " + source);
  page = page.replace(stylesheet, () => "<style>\n" + read("styles.css") + "\n</style>");

  for (const filename of scripts) {
    const tag = '<script src="' + filename + '"></script>';
    if (!page.includes(tag)) throw new Error("Missing script in " + source + ": " + filename);
    page = page.replace(tag, () => "<script>\n" + read(filename).replace(/<\/script/gi, "<\\/script") + "\n</script>");
  }

  page = page.replace("</head>", () => "<!--\n" + licenses + "\n-->\n</head>");
  const file = join(output, destination);
  writeFileSync(file, page);
  console.log(file);
}

mkdirSync(output, { recursive: true });
standalone("index.html", "yikuan-util-office-excel.html",
  ["vendor/xlsx.mini.min.js", "excel.js", "engine.js", "app.js"], primaryLicense + sheetLicense);
standalone("collect.html", "yikuan-util-office-collect.html",
  ["collect-engine.js", "collect.js"], primaryLicense);
standalone("intake.html", "yikuan-util-office-intake.html",
  ["vendor/xlsx.mini.min.js", "excel.js", "intake-engine.js", "intake.js"], primaryLicense + sheetLicense);
