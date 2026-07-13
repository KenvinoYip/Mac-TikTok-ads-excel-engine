# 📊 Meta Ads Excel/CSV 批量构建引擎 (Spreadsheet Engine)

**路线二：数据流与表格驱动派** —— 专门针对 Meta 广告后台（Ads Manager）的 **批量导入/导出 (Bulk Import & Export)** 功能设计的自动化构建与清洗工具。

---

## ✨ 核心优势与特色

1. **🛡️ 100% 绝对防风控（Anti-Ban & Safe）**
   - **摆脱网页 UI 模拟点击**：不再依赖 Chrome 浏览器，不需要在网页上高频点击“复制”、“删除”或拉起弹窗，彻底规避 Meta 的前端行为反爬与风控系统。
   - **官方企业级通路**：通过修改 Meta 官方导出的 `.xlsx` 或 `.csv` 表格，再利用后台的 `Import ads in bulk` 一键提交，符合大客户与代理商的正规合规业务流。

2. **⚡ 毫秒级极速处理（Ultra-Fast）**
   - 纯 Node.js 内存运算，处理 100 条广告的复制、改名、均分与素材绑定仅需 **0.2 秒**！
   - 导入 Meta 后台后台服务器生成仅需 5~10 秒。

3. **🎯 内存级绝对均分算法（In-Memory True-Equal Balance）**
   - 自动扫描本地素材文件夹里的视频（如 22 个 `.mp4` 文件）。
   - 自动识别表格里的广告组（如 3 个 Ad Set）。
   - 在内存中直接把 22 个素材按 `7, 7, 8` 极其公平地分配到对应广告组下，生成清清爽爽的数据行！**根本不需要在网页里费时费力地删除多余旧广告！**

4. **🔄 智能去 ID 洗白与一键改名**
   - 自动清空表格中的 `Campaign ID`、`Ad Set ID`、`Ad ID` 列（Meta 规则：ID 为空即代表全新建立或追加）。
   - 一键将旧日期标识（如 `20260701`）全局替换为新日期（如 `20260707`）。
   - 自动将素材文件名关联到表格的 `Video File Name` / `Video ID` 等创意字段中。

---

## 🛠️ 安装与准备

### 1. 安装依赖
在当前项目目录下打开终端，运行：
```bash
npm install
```

### 2. 从 Meta 后台导出一份“参考模板表”
为了让表格成功导入，请务必遵守以下官方规则：
1. **必须包含所有层级**：在 Meta 后台点击第三个标签页 **【Ads for 1 Campaign（1个系列下的广告）】**，点击全选框，选择 `More -> Export -> Export selected`。确保导出的表格包含 Campaign、Ad Set 和 Ad 三级数据。
2. **务必为单文案结构（极其重要！）**：Meta 官方表格不支持导出或导入“多文案/多标题组合（Multiple text options）”的广告。作为模板的参考系列，在搭建时必须确保每个广告只填 **【1个标题 + 1个正文 + 1个描述】**！

---

## 🚀 命令行使用指南 (CLI Usage)

基本使用语法：
```bash
node cli.mjs --input <导出的模板表> --assets <素材文件夹> --output <新生成待导入的表> [可选参数]
```

### 典型使用示例：

#### 示例 1：复制新建系列 + 绝对均分 22 个素材到多个广告组
```bash
node cli.mjs \
  --input ~/Downloads/meta_export_template.xlsx \
  --assets ~/Downloads/meta-ads-upload \
  --output ./ready_to_import.xlsx \
  --old-date 20260701 \
  --new-date 20260707 \
  --equal
```
👉 **效果**：将模板表去 ID 洗白，改名为 `20260707`，读取 `--assets` 目录下的所有 `.mp4/.mov` 视频，平分绑定到模板表里的各个广告组下，输出 `ready_to_import.xlsx`。

#### 示例 2：追加模式 (Append) - 在老系列里追加新广告组和新广告
```bash
node cli.mjs \
  --input ~/Downloads/meta_export_template.xlsx \
  --assets ~/Downloads/meta-ads-upload \
  --output ./append_ready.xlsx \
  --append \
  --equal
```
👉 **效果**：保留原表的 `Campaign ID` 和 `Campaign Name`（告诉 Meta 这是在原系列追加），清空广告组和广告的 ID，生成分配好的新广告行！

---

## 💎 纯净极密模式 (Pure Mode) & `oldestVideoxID` 收割机制

为了完美适配 iOS 14 / SKAdNetwork 转化死锁设置并彻底避免 Meta 广告后台 `Video ID does not exist` 或 `(#100) Tried accessing nonexisting field (captions)` 报错，本引擎升级了 **【纯净模式 (`--pure`)】与【专属 `oldestVideoxID` 画面流收割机制】**：

### 1. 为什么必须获取 `oldestVideoxID`？
在 Meta 广告媒体库 (`Media name ↑↓` 列表) 底层的 React Fiber / Relay GraphQL 数据中，常规的 `id` 仅代表外层容器节点（Asset Node ID），直接绑定会导致后台素材预览为空（`* Media` 空白）；只有官方 `[📄] Copy Video ID` 按钮对应的专属字段 **`oldestVideoxID`** (或 `oldestVideoID`) 才是真正发给 Ads Manager 渲染视频流的唯一合法真身 ID！

### 2. `--pure` 极密纯净模式核心行为
```bash
node cli.mjs --input ./templates/my_latest_export.csv --pure --replace JP:NAEU --video-ids "IdolEmpire_...:v:1708...,..."
```
- **100% 传承活体母表属性**：自动克隆您从当前新账号中最新导出的母表 (`my_latest_export.csv`) 中所有列与底层参数（包括 `User OS Version: 14.0_and_above`、像素配置、归因设置与 SKAdNetwork 映射）。
- **精准洗白与映射**：仅将系列名、组名、广告名（配合 `--replace` 批量正则替换字符）以及底层 Video ID 精确对位替换，生成终极无错表单 `output/new_campaign_ready.csv`。

---

## 🤖 AI 智能助手日常投放协作规约 (AI Chat SOP)

为节约使用者敲击命令行的时间，本项目与 AI 智能编码助手建立固定了 **【对话框全包办协作流程】**。日后打开与 AI 助手的会话时，双方严格遵循以下 3 步极简流程：

1. **使用者发出触发暗号**：
   使用者在 Chrome 浏览器把素材传完到 Meta 媒体库页面后，直接在会话框对 AI 说一句：**“我已经上传好素材了”**（或“抓ID”）。
2. **AI 第一时间呈上带复制按钮的专属收割脚本**：
   AI 听到暗号后，不废话不问询，直接在代码复制面板里发出来自 `cli.mjs` 中定义的完整 `ID_EXTRACTOR_SCRIPT` 代码块：
   ```javascript
   // 深度遍历全屏 React Fiber 数据树，精准锁死 oldestVideoxID / oldestVideoID 自动抓取并复制到剪贴板
   ```
   *(使用者只需点击右上角“复制” ➔ 切换到 Chrome 媒体库网页，通过 **Mac (`Option + Command + J`)**、**Windows (`Ctrl + Shift + J` / `F12`)** 或 **鼠标右键 `检查 -> Console`** 打开控制台粘贴回车。)*
3. **两阶段分步智能构建与级联对齐**：
   - **第一阶段（基础构建与主动询问）**：使用者把剪贴板收割回来的 ID 字符串贴回给 AI。AI 先结合 `templates/` 活体母表与本地素材生成基础 CSV，然后**主动向使用者询问**：
     > “💡 基础 CSV 已生成。是否需要修改 Campaign Name？如果需要，请直接发完整名字，例如：`IDOL IOS - HK - CPP - 20260710 - 1`。”
   - **第二阶段（智能级联同步与 Video ID 严密校验）**：使用者发来新系列名后，AI/引擎执行二次重命名同步：
     * 修改 `Campaign Name` / `系列名称` 为全新名称；
     * 自动从 Campaign Name 里智能拆解提取**区域 Token** (`HK` / `JP` / `TW` / `KR` / `NAEU`) 与 **日期 Token** (`20260710`)；
     * **级联同步修改所有 `Ad Set Name` (广告组名称) 里的旧区域和旧日期**，让定向名称全层级严丝合缝；
     * 自动校验该表每一行的 `Video ID` 不为空；
     * **智能防覆盖与批次命名**：引擎根据自动识别出的区域与日期，把输出文件名自动升级为 `new_campaign_ready_HK_20260710.csv`（绝不永远覆盖单一旧文件，方便批次区分与历史回滚）；
     * 最后把处理完毕无任何瑕疵的新文件呈现给使用者，直接一键拖入 Meta 后台批量导入！

---

## 📖 导入 Meta 后台

1. 打开 Meta Ads Manager 广告后台。
2. 点击中间菜单栏的 `More (更多) -> Import and export ad configuration -> Import ads in bulk (批量导入)`。
3. 把生成好的 `output/new_campaign_ready.csv` 拖拽进去，点击导入！
4. 3 秒钟后，所有广告层级、视频缩略图、iOS 14 转化跟踪全部严丝合缝在后台生成完毕！直接一键绿灯发布！
