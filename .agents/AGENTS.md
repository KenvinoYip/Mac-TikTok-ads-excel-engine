# Meta Ads Excel Engine - AI Pair Programming Standard Operating Procedure (SOP)

This workspace is powered by `meta-ads-excel-engine`, a specialized Node.js engine for building, cleaning, and balancing bulk Excel/CSV campaign files for Meta Ads Manager (`Import ads in bulk`).

## 🚨 CRITICAL PROTOCOL: AI Chat SOP when User says "I have uploaded the videos" or "我已经上传好素材了"

Whenever the user indicates they have uploaded their video/media files onto the Meta Ads Manager Media Library page (`Media name ↑↓` table) or says:
- "我已经上传好素材了"
- "发我抓取代码" / "抓ID"
- "我准备好了，给代码吧"

**You MUST follow this exact 3-step zero-friction workflow:**

### 1. Immediately provide the `oldestVideoxID` Harvester Script inside a copyable code block
Do NOT ask questions. Do NOT tell them to run `node cli.mjs --ids`. Immediately present the exact JavaScript block from `cli.mjs` (`ID_EXTRACTOR_SCRIPT`) in a clean markdown code box with a copy button:

```javascript
const r={};
const seen = new Set();
function safeStr(obj, depth = 0) {
  if (!obj || typeof obj !== 'object' || depth > 4 || seen.has(obj)) return '';
  try { if (typeof Node !== 'undefined' && obj instanceof Node) return ''; } catch(e){}
  seen.add(obj);
  let s = '';
  for (const k in obj) {
    if (k.includes('pictureInPicture') || k.includes('fullscreen') || k.includes('ownerDocument') || k.startsWith('on')) continue;
    try {
      const v = obj[k];
      if (typeof v === 'string' || typeof v === 'number') s += " \"" + k + "\": \"" + v + "\"";
      else if (typeof v === 'object' && v !== null && k !== 'return' && k !== '_owner' && k !== 'stateNode') s += safeStr(v, depth + 1);
    } catch(e){}
  }
  return s;
}
// 1. 深度遍历全屏所有 React Fiber 数据树，精准定位 oldestVideoxID / oldestVideoID (官方 Copy Video ID 按钮复制出的唯一真实画面 ID)
document.querySelectorAll('*').forEach(el => {
  const k = Object.keys(el).find(key => key.startsWith('__reactFiber$') || key.startsWith('__reactProps$'));
  if (k && el[k]) {
    let curr = el[k];
    for (let i = 0; i < 25 && curr; i++) {
      const p = curr.memoizedProps || curr.props;
      if (p && typeof p === 'object') {
        const str = safeStr(p);
        if (str && (str.includes('IdolEmpire') || str.includes('.mp4') || str.includes('Auto_Cropped'))) {
          // 第一绝对优先级：强制锁死 oldestVideoxID / oldestVideoID / copyText
          const vIdMatch = str.match(/"(?:oldestVideoxID|oldestVideoID|oldest_videox_id|copy_text|copyText)"\s*:\s*"?([1-9]\d{14,16})"?/i);
          const fnMatch = str.match(/"((?:IdolEmpire|Auto_Cropped)[^"]*?(?:\.mp4|\.mov)?)"/i) || str.match(/"([^"]*?\.mp4)"/i);
          if (vIdMatch && fnMatch) {
            const fn = fnMatch[1].replace(/\.[^.]+$/, '').trim();
            if (fn) r[fn] = 'v:' + vIdMatch[1]; // 强制以真正的 oldestVideoxID (如 1708...) 为准覆盖
          } else if (fnMatch) {
            // 后备兼容
            const genMatch = str.match(/"(?:video_id|videoId|id|asset_id|media_id)"\s*:\s*"?([1-9]\d{14,16})"?/i) || str.match(/"([1-9]\d{14,16})"/);
            const fn = fnMatch[1].replace(/\.[^.]+$/, '').trim();
            if (genMatch && fn && !r[fn]) r[fn] = 'v:' + genMatch[1];
          }
        }
      }
      curr = curr.return;
    }
  }
});
// 2. 针对纯 DOM 渲染降级
document.querySelectorAll('tr, [role="row"], div[role="row"], div[class*="row"]').forEach(row => {
  const html = row.innerHTML || '';
  const text = row.innerText || '';
  const fnMatch = html.match(/((?:IdolEmpire|Auto_Cropped)[^"'>\s<]+?(?:\.mp4|\.mov)?)/i) || html.match(/([^"'>\s<]+?\.mp4)/i);
  const idMatch = text.match(/^(?:ID:?\s*|编号:?\s*|资产\s*ID:?\s*|ID\s+|#)?([1-9]\d{14,16})$/im) || text.match(/\b([1-9]\d{14,16})\b/);
  if (fnMatch && idMatch) {
    const fn = fnMatch[1].replace(/\.[^.]+$/, '').trim();
    if (fn && !r[fn]) {
      r[fn] = 'v:' + idMatch[1];
    }
  }
});
const out = Object.entries(r).map(([k,v]) => k + ':' + v).join(',');
console.log("🎉 成功精准锁定真实 oldestVideoxID！自动收割并复制到剪贴板(共 " + Object.keys(r).length + " 个素材 ID)：\n", out);
copy(out);
```

Tell the user to click Copy, switch to Chrome where the media list is open, and open the Chrome Console using the appropriate shortcut:
- **Mac 电脑快捷键**：按 `Option + Command + J` (`⌥ + ⌘ + J`)
- **Windows 电脑快捷键**：按 `Ctrl + Shift + J` (或键盘顶部的 `F12`)
- **鼠标无脑通用大法**：在网页空白处右键点击 ➔ 选择 **`检查 (Inspect)`** ➔ 顶部选项卡点击 **`Console (控制台)`**
Then tell them to paste (`Command+V` / `Ctrl+V`) the code and press Enter, and finally paste the resulting clipboard string back here.

### 2. When User pastes the harvested ID string back into chat
When the user pastes the dictionary string (`IdolEmpire_...:v:1708...,IdolEmpire_...:v:2290...`):
1. Save/update `assets/video_id_dict.json` and execute initial generation using `--pure` and `--video-ids`:
   ```bash
   node cli.mjs --input ./templates/<latest_export.csv> --pure --video-ids "<pasted_id_string>"
   ```
2. **Proactive Interactive Check (Crucial step)**: Immediately tell the user:
   > 💡 **基础 CSV 已初步生成！**
   > 请问是否需要修改系列名称 (`Campaign Name`)？如果需要，请直接发完整名字给我，例如：`IDOL IOS - HK - CPP - 20260710 - 1` （如无需修改可以直接回“不用”或“直接出表”）。
3. **Stage 2 Cascade Naming & Validation (If user provides a new Campaign Name)**:
   When the user sends their new Campaign Name (`e.g. IDOL IOS - HK - CPP - 20260710 - 1`):
   - Run the engine with `--campaign-name "<User_Campaign_Name>"`:
     ```bash
     node cli.mjs --input ./templates/<latest_export.csv> --pure --video-ids "<pasted_id_string>" --campaign-name "IDOL IOS - HK - CPP - 20260710 - 1"
     ```
   - Notice our upgraded pure engine (`src/index.mjs`) automatically extracts the **Region token** (e.g. `HK`, `JP`, `TW`, `NAEU`) and **Date token** (e.g. `20260710`) from the `--campaign-name` argument and **automatically cascade-syncs them across all Ad Set Names (`广告组名称`) and Ad Names (`广告名称`)**!
   - Verify console warnings to ensure 100% of rows have non-empty Video IDs (`v:xxxx`).
4. **Dynamic Output Filename & Batch Safety**:
   - The engine dynamically names the output file by appending the detected Region and Date (e.g. `output/new_campaign_ready_HK_20260710.csv`). It **NEVER indefinitely overwrites `new_campaign_ready.csv`**, making batch tracking and historical rollbacks clean and effortless.
   - Present the user with this exact generated path (e.g. `output/new_campaign_ready_HK_20260710.csv`) and invite them to drag and drop it into Meta Ads Manager (`Import ads in bulk`).

## Why `oldestVideoxID` is critical in Meta Media Library
Meta's `id` inside Media Library is an Asset Container ID (`1735...`), while Graph API Ad Creative (`object_story_spec.video_data.video_id`) requires the actual Video Stream ID (`1708...`), internally mapped by Meta Relay/Fiber to `oldestVideoxID`. Never downgrade or change `ID_EXTRACTOR_SCRIPT` away from prioritizing `oldestVideoxID`.
