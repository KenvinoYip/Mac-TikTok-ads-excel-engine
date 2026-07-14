# TikTok Ads Excel Engine 标准工作流 SOP

## 日常最简流程

1. 把本批次视频放入 `assets/`。
2. 登录 TikTok Ads 后台，把这些视频上传到素材库。
3. 在素材库 Videos 页面导出一份 Excel/CSV。
4. 把导出的表放入 `video_exports/`。
5. 让 AI 或终端运行生成命令。

推荐命令：

```bash
node cli.mjs --pure --campaign-name "IDOL IOS - KR - CPP - 20260713 - 1"
```

程序会自动读取：

- `templates/` 中的 TikTok 广告母表。
- `assets/` 中的本地素材。
- `video_exports/` 中最新的 TikTok 视频库导出表。

最终 CSV 会生成到 `output/`，文件名会自动带上地区和日期，例如：

```text
output/new_campaign_ready_TW_20260716.csv
```

## 和 AI 配合时怎么说

上传素材并导出视频库表后，可以直接对 AI 说：

```text
我已经上传好素材，也把 TikTok 视频库导出表放到 video_exports 了，帮我生成表。
```

如果需要指定系列名，直接带上完整名称：

```text
系列名用：IDOL IOS - KR - CPP - 20260713 - 1
```

AI 应该直接运行生成命令，并检查输出表。

## 文件夹怎么放

`assets/`：

放本批次本地视频文件，例如：

```text
IdolEmpire_junxiang_134tTW1_NSFW_charactershowcase_Melody_Marica_1080x1920.mp4
```

`video_exports/`：

放 TikTok 素材库 Videos 页面导出的表格。表里应包含类似这些列：

```text
Creative Name
Video Material ID
```

有些页面可能会显示为 `Video` / `Video ID`，程序也兼容。

`templates/`：

放 TikTok Ads 导出的广告母表，作为克隆投放配置的底板。

`output/`：

程序生成的最终导入表会放在这里。

## 导入 TikTok 后台

1. 打开 TikTok Ads Manager。
2. 进入批量导入/批量编辑入口。
3. 上传 `output/` 中生成的 CSV。
4. 检查 Campaign、Ad Group、Ad 和 Video Name 是否正确。
5. 确认无误后发布。

## 程序会自动修正的字段

- `Start Time`：按 `Campaign Name` 里的日期写入，例如 `20260716` 会写成 `2026/7/16 00:00`；如果日期已经早于当前时间，则自动改成当前时间后 2 小时。
- `Creative automatic enhancements`：自动清空，避免 TikTok 导入时报 invalid creative automation enhancement。
- `Campaign ID` / `Ad Group ID` / `Ad ID`：自动清空，确保导入时创建新的系列、广告组和广告。

## 注意

- TikTok 后台的视频库已经明文展示并支持导出 `Video ID`，所以本项目不需要再用页面 Console 抓隐藏 ID。
- `--pure` 是推荐模式，会尽量保留母表原有列和配置，只替换系列名、广告组名、广告名、视频名等必要字段。
- 如果 `video_exports/` 中有多份表，程序默认选择最新修改的一份。
- `assets/` 中的视频素材和 `output/` 里的结果文件都是本地批次文件，不提交到 GitHub。
