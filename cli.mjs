#!/usr/bin/env node
import { runExcelEnginePipeline } from "./src/index.mjs";
import { execSync } from "child_process";
import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";

// 【Windows 终端乱码防御机制】如果是 Windows 系统，自动将标准输出流设为 UTF-8，防止 cmd/powershell 下中文与 Emoji 变成乱码
try { if (process.platform === 'win32') { process.stdout.setEncoding('utf8'); } } catch (e) {}

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

// 【纯净极速零报错版：全量 Video ID 批量自动抓取与剪贴板复制脚本】
const ID_EXTRACTOR_SCRIPT = `const r={};
const seen = new Set();
function safeStr(obj, depth = 0) {
  if (!obj || typeof obj !== 'object' || depth > 7 || seen.has(obj)) return '';
  try { if (typeof Node !== 'undefined' && obj instanceof Node) return ''; } catch(e){}
  seen.add(obj);
  let s = '';
  for (const k in obj) {
    if (k.includes('pictureInPicture') || k.includes('fullscreen') || k.includes('ownerDocument') || k.startsWith('on')) continue;
    try {
      const v = obj[k];
      if (typeof v === 'string' || typeof v === 'number') s += " \\"" + k + "\\": \\"" + v + "\\"";
      else if (typeof v === 'object' && v !== null && k !== 'return' && k !== '_owner' && k !== 'stateNode') s += safeStr(v, depth + 1);
    } catch(e){}
  }
  return s;
}
// 1. 深度行级与全屏 Fiber 双重收割：遍历全屏所有 DOM 及其对应的 React Fiber 数据树
document.querySelectorAll('*').forEach(el => {
  const k = Object.keys(el).find(key => key.startsWith('__reactFiber$') || key.startsWith('__reactProps$'));
  if (k && el[k]) {
    let curr = el[k];
    for (let i = 0; i < 60 && curr; i++) {
      const p = curr.memoizedProps || curr.props;
      if (p && typeof p === 'object') {
        const str = safeStr(p);
        if (str && (str.includes('oldestVideoxID') || str.includes('oldestVideoID') || str.includes('IdolEmpire') || str.includes('copy_text') || str.includes('.mp4'))) {
          const vIdMatch = str.match(/"(?:oldestVideoxID|oldestVideoID|oldest_videox_id|copy_text|copyText)"\\s*:\\s*"?([1-9]\\d{14,16})"?/i);
          let fnMatch = str.match(/"((?:IdolEmpire|Auto_Cropped)[^"]*?(?:\\.mp4|\\.mov)?)"/i) || str.match(/"([^"]*?\\.mp4)"/i);
          
          // 如果当前 Fiber 找到了 oldestVideoxID，但本层级没带完整文件名，尝试向父级所在表格行或相邻节点寻找文件名
          if (vIdMatch && !fnMatch) {
            const rowEl = el.closest('tr, [role="row"], div[class*="row"], div[class*="table"], div[class*="cell"]');
            if (rowEl) {
              const rowText = rowEl.innerText || rowEl.innerHTML || '';
              const m = rowText.match(/((?:IdolEmpire|Auto_Cropped)[a-zA-Z0-9_ -]+?(?:\\.mp4|\\.mov)?)/i) || rowText.match(/([a-zA-Z0-9_ -]+?\\.mp4)/i);
              if (m) {
                const fnClean = m[1].replace(/\\.mp4$|\\.mov$/i, '').trim();
                if (fnClean) r[fnClean] = 'v:' + vIdMatch[1];
              }
            }
          } else if (vIdMatch && fnMatch) {
            const fn = fnMatch[1].replace(/\\.[^.]+$/, '').trim();
            if (fn) r[fn] = 'v:' + vIdMatch[1];
          } else if (fnMatch) {
            const genMatch = str.match(/"(?:video_id|videoId|id|asset_id|media_id)"\\s*:\\s*"?([1-9]\\d{14,16})"?/i) || str.match(/"([1-9]\\d{14,16})"/);
            const fn = fnMatch[1].replace(/\\.[^.]+$/, '').trim();
            if (genMatch && fn && !r[fn]) r[fn] = 'v:' + genMatch[1];
          }
        }
      }
      curr = curr.return;
    }
  }
});
// 2. 针对表格行 (TR/Row) 深度遍历解析：应对虚拟滚动及表单行拆分渲染
document.querySelectorAll('tr, [role="row"], div[role="row"], div[class*="row"]').forEach(row => {
  const html = row.innerHTML || '';
  const text = row.innerText || '';
  const fnMatch = html.match(/((?:IdolEmpire|Auto_Cropped)[^"'>\\s<]+?(?:\\.mp4|\\.mov)?)/i) || text.match(/((?:IdolEmpire|Auto_Cropped)[a-zA-Z0-9_ -]+?(?:\\.mp4|\\.mov)?)/i);
  if (fnMatch) {
    const fn = fnMatch[1].replace(/\\.[^.]+$/, '').trim();
    // 深度搜索当前行内所有子元素的 Fiber
    row.querySelectorAll('*').forEach(child => {
      const k = Object.keys(child).find(key => key.startsWith('__reactFiber$') || key.startsWith('__reactProps$'));
      if (k && child[k]) {
        let curr = child[k];
        for (let i = 0; i < 40 && curr; i++) {
          const str = safeStr(curr.memoizedProps || curr.props);
          const vMatch = str.match(/"(?:oldestVideoxID|oldestVideoID|oldest_videox_id|copy_text|copyText)"\\s*:\\s*"?([1-9]\\d{14,16})"?/i) || str.match(/"(?:video_id|videoId|id)"\\s*:\\s*"?([1-9]\\d{14,16})"?/i);
          if (vMatch && fn) {
            if (!r[fn] || str.includes('oldestVideoxID')) r[fn] = 'v:' + vMatch[1];
          }
          curr = curr.return;
        }
      }
    });
    // 纯文本后备
    const idMatch = text.match(/^(?:ID:?\\s*|编号:?\\s*|资产\\s*ID:?\\s*|ID\\s+|#)?([1-9]\\d{14,16})$/im) || text.match(/\\b([1-9]\\d{14,16})\\b/);
    if (idMatch && fn && !r[fn]) {
      r[fn] = 'v:' + idMatch[1];
    }
  }
});
const out = Object.entries(r).map(([k,v]) => k + ':' + v).join(',');
console.log("🎉 成功精准锁定真实 oldestVideoxID！自动收割并复制到剪贴板(共 " + Object.keys(r).length + " 个素材 ID)：\\n", out);
copy(out);`;

function parseArgs(argv) {
  const args = {};
  for (let i = 2; i < argv.length; i++) {
    const arg = argv[i];
    if (arg.startsWith("--")) {
      const key = arg.slice(2);
      if (key === "append" || key === "equal" || key === "ios" || key === "ids" || key === "get-ids" || key === "step1") {
        args[key] = true;
      } else if (i + 1 < argv.length && !argv[i + 1].startsWith("--")) {
        args[key] = argv[i + 1];
        i++;
      } else {
        args[key] = true;
      }
    }
  }
  return args;
}

function showHelp() {
  console.log(`
==================================================
📊 Ads Excel/CSV 自动化批量构建命令行工具
==================================================
【第二步：自动化构建表格文件】
  node cli.mjs [选项]
  (提示：如不填参数直接运行 node cli.mjs，将全自动从项目的 ./templates、./assets 目录构建并输出至 ./output 目录！)

路径参数 (可省略，系统自带完美兜底):
  --input     <path>    从广告后台导出的参考模板表 (默认: 项目下 ./templates/master_template.csv)
  --assets    <path>    本地素材文件夹路径 (默认: 项目下 ./assets)
  --video-export <path> TikTok 视频库导出表路径 (默认: 自动读取 ./video_exports 下最新的 .xlsx/.csv)
  --output    <path>    生成的全新表格保存路径 (默认: 项目下 ./output/new_campaign_ready.csv)

可选参数:
  --ids, --get-ids      【步骤一】直接输出并自动复制媒体库 ID 抓取脚本到系统剪贴板
  --campaign-name <名>  统一将生成的广告计划(Campaign Name)命名为您指定的名称
  --equal               启用全量精准均分算法 (根据系统环境进行最优绑定)
  --ios                 启用 iOS App 专用逻辑 (严格确保单广告系列下不多于 5 个广告组)
  --video-ids <ids>     直接传入抓取到的视频 ID 字典字符 (如: "素材名:v:123,素材名2:v:456")
  --append              追加模式：保留原 ID，仅在已有的广告组中追加广告素材
  --new-date  <token>   修改并替换原表的所有日期标识 (例如: 20260707)
  --old-date  <token>   指定原表需被替换的旧日期标识 (例如: 20260409)
  --help                查看此帮助信息
==================================================`);
}

function findLatestSpreadsheet(dirPath) {
  if (!fs.existsSync(dirPath)) return "";
  const files = fs.readdirSync(dirPath)
    .filter(f => /\.(xlsx|xls|csv|tsv)$/i.test(f))
    .map(f => {
      const fullPath = path.resolve(dirPath, f);
      return { fullPath, mtimeMs: fs.statSync(fullPath).mtimeMs };
    })
    .sort((a, b) => b.mtimeMs - a.mtimeMs);
  return files[0]?.fullPath || "";
}

function handleGetIds() {
  console.log(`
==================================================
⚡ [第一步] 广告媒体库 Video ID 极速提取助手
==================================================`);
  try {
    // 自动复制到 Mac 系统剪贴板
    execSync("pbcopy", { input: ID_EXTRACTOR_SCRIPT });
    console.log(`
🎉 【已全自动复制到您的系统剪贴板！】
最强双保险版【批量提取 Video ID 代码】已经存入系统剪贴板，您完全不用记、也不用存！

👉 接下来请选择最适合您的姿势，在 Chrome 打开媒体库网页操作：

【第一步：打开网页控制台 (Console) —— 3 种姿势任选】
  🍎 Mac 电脑快捷键   ：按  ⌥ + ⌘ + J  (Option + Command + J)
  🪟 Windows 电脑快捷键：按键盘顶部的  F12  键（或  Ctrl + Shift + J ）
  🖱️ 鼠标通用无脑大法 ：鼠标在网页空白处【右键点击】➔ 选择【检查 (Inspect)】➔ 顶部菜单点击【Console (控制台)】

【第二步：粘贴并回车收割 —— 2 种姿势任选】
  ⌨️ 键盘粘贴：直接在光标处按  Command + V (Mac)  或  Ctrl + V (Win) ，然后敲回车键 (Enter)！
  🖱️ 鼠标粘贴：在光标处鼠标【右键点击】➔ 选择【粘贴 (Paste)】，然后敲回车键 (Enter)！

💫 敲完回车后，网页在 0.05 秒内自动抓完所有 Video ID，并【自动存回您的系统剪贴板】！
接下来您只需回来执行第二步构建命令（按 Cmd+V / Ctrl+V / 右键粘贴 即可）：
  node cli.mjs --campaign-name "你的新计划" --ios --equal --video-ids "在这里粘贴你抓到的ID"
`);
  } catch (err) {
    console.log(`
⚠️ 自动复制到剪贴板失败，请手动选择下方虚线内的代码复制 (Cmd+C / Ctrl+C / 右键复制)：
--------------------------------------------------
${ID_EXTRACTOR_SCRIPT}
--------------------------------------------------
`);
  }
}

async function main() {
  const args = parseArgs(process.argv);
  
  // 如果触发了步骤一：获取 ID 模式
  if (args.ids || args["get-ids"] || args.step1) {
    handleGetIds();
    return;
  }

  if (args.help) {
    showHelp();
    return;
  }

  // 智能兜底路径设置：如果用户没传 --input，自动探测 ./templates 目录下最近放入的 .csv / .xlsx 母表
  if (!args.input) {
    try {
      const tDir = path.resolve(__dirname, "templates");
      const files = fs.readdirSync(tDir).filter(f => f.endsWith(".csv") || f.endsWith(".xlsx"));
      if (files.length > 0) {
        args.input = path.resolve(tDir, files[0]);
        console.log(`💡 [智能发现] 自动选取模板目录下的活体母表: ${args.input}`);
      } else {
        args.input = path.resolve(tDir, "master_template.csv");
      }
    } catch(e) {
      args.input = path.resolve(__dirname, "templates/master_template.csv");
    }
  }
  if (!args.assets) {
    args.assets = path.resolve(__dirname, "assets");
  }
  if (!args["video-export"] && !args["video-library"]) {
    const latestVideoExport = findLatestSpreadsheet(path.resolve(__dirname, "video_exports"));
    if (latestVideoExport) {
      args["video-export"] = latestVideoExport;
      console.log(`💡 [智能发现] 自动选取 TikTok 视频库导出表: ${args["video-export"]}`);
    }
  }
  if (!args.output) {
    args.output = path.resolve(__dirname, "output/new_campaign_ready.csv");
  }

    let replaceTokens = [];
    if (args.replace) {
      if (typeof args.replace === "string") {
        args.replace.split(",").forEach(pair => {
          const parts = pair.split(/[:：；;]/);
          if (parts.length >= 2) {
            replaceTokens.push({ oldStr: parts[0].trim(), newStr: parts[1].trim() });
          }
        });
      }
    }

  try {
    const startTime = Date.now();
    const res = runExcelEnginePipeline({
      inputPath: args.input,
      outputPath: args.output,
      assetsDir: args.assets,
      oldDateToken: args["old-date"],
      newDateToken: args["new-date"],
      replaceTokens,
      isAppend: Boolean(args.append),
      isIos: Boolean(args.ios),
      isPure: Boolean(args.pure || args.strict || args.p),
      videoIds: args["video-ids"],
      videoLibraryPath: args["video-export"] || args["video-library"],
      campaignName: args["campaign-name"] || args["campaign"]
    });
    const costMs = Date.now() - startTime;
    console.log(`⏱️ 整个表格构建处理耗时: ${costMs} ms`);
  } catch (err) {
    console.error(`❌ 自动化构建表格失败:`, err.message || err);
    process.exit(1);
  }
}

main();
