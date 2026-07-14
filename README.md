# TikTok Ads Excel 批量构建引擎

这是一个面向 TikTok Ads 批量导入表的本地构建工具。它会读取 TikTok 导出的广告母表，克隆保留其中的投放配置，再按本地素材自动生成新的广告行。

核心目标：上传完素材后，只需要导出一份 TikTok 视频库表，程序就能自动匹配视频名并生成可导入的广告 Excel。

## 核心能力

- 保留 TikTok 导出母表的完整列结构和投放参数。
- 自动清空 `Campaign ID`、`Ad Group ID`、`Ad ID`，用于创建新系列/广告组/广告。
- 自动按 `assets/` 中的素材均分到母表里的 `Ad Group Name`。
- 自动读取 `video_exports/` 中最新的视频库导出表，兼容 `Creative Name` / `Video Material ID` 等 TikTok 导出列名。
- 用本地素材名匹配 TikTok 后台完整 `Video` 名称，并写入最终表的 `Video Name`，格式为 `[xxx.mp4]`。
- 支持通过 `--campaign-name` 统一修改 `Campaign Name`，并级联同步广告组中的地区和日期。
- 自动修正 `Start Time`，避免导入时报开始时间早于当前时间。
- 自动清空 `Creative automatic enhancements`，避免 TikTok 导入器提示无效增强项。
- 自动按地区和日期生成输出文件名，例如 `output/new_campaign_ready_TW_20260716.csv`。

## 目录说明

- `assets/`：放本批次要上传到 TikTok 的视频素材。
- `templates/`：放 TikTok Ads 导出的广告母表。当前已有一份示例母表。
- `video_exports/`：放 TikTok 素材库 Videos 页导出的 Excel/CSV。
- `output/`：程序生成的最终批量导入表。
- `src/index.mjs`：核心表格处理逻辑。
- `cli.mjs`：命令行入口。

## 安装

```bash
npm install
```

## 推荐工作流

1. 把本批次视频素材放进 `assets/`。
2. 在 TikTok Ads 后台上传这些素材。
3. 到 TikTok 素材库的 Videos 页面导出表格，表里通常包含 `Creative Name` 和 `Video Material ID`，有些页面也会显示为 `Video` 和 `Video ID`。
4. 把导出的表格放进 `video_exports/`。
5. 运行生成命令：

```bash
node cli.mjs --pure --campaign-name "IDOL IOS - KR - CPP - 20260713 - 1"
```

程序会自动：

- 选择 `templates/` 里的母表。
- 读取 `assets/` 里的素材。
- 读取 `video_exports/` 里最新的视频库导出表。
- 清空 ID。
- 生成新的广告行。
- 输出最终 CSV 到 `output/`。

## 常用命令

指定母表和视频库导出表：

```bash
node cli.mjs \
  --input ./templates/ExportAds_V2_7_IdolEmpire-TT-01_20260713093409.xlsx \
  --video-export ./video_exports/tiktok_video_export.xlsx \
  --pure \
  --campaign-name "IDOL IOS - KR - CPP - 20260713 - 1"
```

指定素材目录：

```bash
node cli.mjs \
  --assets ./assets \
  --pure \
  --campaign-name "IDOL IOS - TW - CPP - 20260713 - 1"
```

只查看帮助：

```bash
node cli.mjs --help
```

生成后的文件通常类似：

```text
output/new_campaign_ready_TW_20260716.csv
```

## 自动修正字段

程序会在生成表时自动处理几个 TikTok 导入常见报错：

- `Start Time`：优先使用 `Campaign Name` 里的日期，例如 `20260716` 会写成 `2026/7/16 00:00`；如果日期已经早于当前时间，则改成当前时间后 2 小时。
- `Creative automatic enhancements`：自动清空，避免导入器提示 invalid creative automation enhancement。
- `Campaign ID` / `Ad Group ID` / `Ad ID`：自动清空，用于创建新的系列、广告组和广告。

## 关于视频匹配

TikTok 后台导出的视频名可能带随机后缀，例如：

```text
IdolEmpire_junxiang_134tTW1_NSFW_charactershowcase_Melody_Marica_1080x1920_auo456Az.mp4
```

而本地文件名可能是：

```text
IdolEmpire_junxiang_134tTW1_NSFW_charactershowcase_Melody_Marica_1080x1920.mp4
```

程序会优先用稳定的素材名前缀匹配，并把 TikTok 后台导出的完整名称写回最终表：

```text
[IdolEmpire_junxiang_134tTW1_NSFW_charactershowcase_Melody_Marica_1080x1920_auo456Az.mp4]
```

## 注意事项

- TikTok 这套流程不需要再用 Meta 项目里的页面 Console 抓取脚本。
- `video_exports/` 里的导出表不会提交到 Git，只用于本地生成。
- `output/` 里的生成结果不会提交到 Git，方便每次批次独立保存。
- 如果素材没有匹配到视频库导出表，程序会退回使用本地素材文件名写入 `Video Name`。
