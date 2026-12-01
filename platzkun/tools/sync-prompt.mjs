// prompt.js の解説ルールと、public/figure.js の図を描く部品を、
// claude.ai 版（artifact/）とテストページ（eval/）に書きこむ
//   npm run sync:prompt
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { SYSTEM_PROMPT, PROMPT_VERSION } from "../prompt.js";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
const targets = ["artifact/platzkun-artifact.html", "eval/platzkun-eval.html"];
const promptBlock =
  `// <<SYSTEM_PROMPT\n` +
  `const PROMPT_VERSION = ${PROMPT_VERSION};\n` +
  `const SYSTEM_PROMPT = ${JSON.stringify(SYSTEM_PROMPT)};\n` +
  `// SYSTEM_PROMPT>>`;
const figureSrc = fs.readFileSync(path.join(root, "public/figure.js"), "utf8");
const figureBlock = figureSrc.match(/\/\/ <<FIGURE_CODE[\s\S]*?\/\/ FIGURE_CODE>>/)[0];

for (const t of targets) {
  const file = path.join(root, t);
  if (!fs.existsSync(file)) continue;
  let src = fs.readFileSync(file, "utf8");
  for (const [re, block, name] of [
    [/\/\/ <<SYSTEM_PROMPT[\s\S]*?\/\/ SYSTEM_PROMPT>>/, promptBlock, "SYSTEM_PROMPT"],
    [/\/\/ <<FIGURE_CODE[\s\S]*?\/\/ FIGURE_CODE>>/, figureBlock, "FIGURE_CODE"],
  ]) {
    if (!re.test(src)) throw new Error(`${t} に // <<${name} の目印がありません`);
    src = src.replace(re, () => block);
  }
  fs.writeFileSync(file, src);
  console.log(`反映しました: ${t}（ルール v${PROMPT_VERSION}・図の部品）`);
}
