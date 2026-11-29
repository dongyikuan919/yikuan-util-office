const { mkdirSync, readFileSync, writeFileSync } = require("node:fs");
const { join } = require("node:path");

const read = (filename) => readFileSync(join(__dirname, filename), "utf8");
const output = join(__dirname, "dist");
const component = '<link rel="stylesheet" href="styles.css">';
let page = read("index.html").replace(component, () => "<style>\n" + read("styles.css") + "\n</style>");

for (const filename of ["vendor/xlsx.mini.min.js", "excel.js", "engine.js", "app.js"]) {
  const tag = '<script src="' + filename + '"></script>';
  if (!page.includes(tag)) throw new Error("Missing script in index.html: " + filename);
  page = page.replace(tag, () => "<script>\n" + read(filename).replace(/<\/script/gi, "<\\/script") + "\n</script>");
}

const licenses = "Project license\n" + read("LICENSE") + "\nSheetJS CE license\n" + read("vendor/SHEETJS-LICENSE.txt");
page = page.replace("</head>", () => "<!--\n" + licenses + "\n-->\n</head>");
mkdirSync(output, { recursive: true });
const file = join(output, "yikuan-util-office-excel.html");
writeFileSync(file, page);
console.log(file);
