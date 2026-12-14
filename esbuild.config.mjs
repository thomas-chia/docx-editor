import esbuild from "esbuild";
import fs from "fs";
const prod = process.argv[2] === "production";
await esbuild.build({
  entryPoints: ["src/main.ts"], bundle: true, format: "cjs", target: "es2020", outfile: "main.js",
  external: ["obsidian", "electron", "@codemirror/*", "@lezer/*"], platform: "browser",
  sourcemap: prod ? false : "inline", minify: prod, treeShaking: true, logLevel: "info",
  banner: { js: "/* DOCX Editor for Obsidian, built for Thomas Chia's MEGA vault. Source in ./source */" },
});
// styles.css = styles/base.css followed by every other styles/*.css in name order
const files = fs.readdirSync("styles").filter((f) => f.endsWith(".css")).sort((a, b) => (a === "base.css" ? -1 : b === "base.css" ? 1 : a.localeCompare(b)));
fs.writeFileSync("styles.css", files.map((f) => `/* ---- ${f} ---- */\n` + fs.readFileSync("styles/" + f, "utf8")).join("\n"));
