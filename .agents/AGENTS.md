# TikTok Ads Excel Engine - AI Workflow Rules

This workspace builds TikTok Ads bulk import Excel files from:

- a TikTok ad export template in `templates/`
- local media files in `assets/`
- a TikTok Videos library export in `video_exports/`

## Critical Workflow

When the user says any of the following:

- "我已经上传好素材了"
- "素材传好了"
- "视频库导出表放好了"
- "帮我生成 TikTok 表"
- "开始出表"

Do not provide the old Meta Console ID harvester script.

Instead:

1. Check `assets/` for local media files.
2. Check `video_exports/` for the latest TikTok Videos export spreadsheet.
3. Check `templates/` for the latest TikTok ad template spreadsheet.
4. Ask for `Campaign Name` only if the user has not provided one and the current template name should not be reused.
5. Run:

```bash
node cli.mjs --pure --campaign-name "<USER_CAMPAIGN_NAME>"
```

Use explicit paths only when needed:

```bash
node cli.mjs \
  --input ./templates/<template.xlsx> \
  --video-export ./video_exports/<video-export.xlsx> \
  --assets ./assets \
  --pure \
  --campaign-name "<USER_CAMPAIGN_NAME>"
```

After generation:

1. Report the exact output path.
2. Verify row count, preserved columns, cleared IDs, and `Video Name` values.
3. Tell the user to upload the generated file from `output/` to TikTok Ads Manager bulk import.

## Important Notes

- TikTok Videos exports already expose `Video` and `Video ID` in plain columns.
- The Meta `oldestVideoxID` / React Fiber harvester is not part of the normal TikTok workflow.
- Prefer `--pure` mode for TikTok because it preserves the source template's full column structure and delivery settings.
- The generated output and user-exported video library spreadsheets are local batch artifacts and should not be committed.
