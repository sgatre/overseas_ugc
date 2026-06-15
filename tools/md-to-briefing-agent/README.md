# MD 增强转换 Agent v2

v2 面向正式备忘录和汇报材料，重点解决 v1 暴露的问题：

- 执行摘要改为结论、依据、风险、下一步
- 删除工具痕迹
- 导航表改成每节回答的问题
- 增加来源与待核验事项
- 自动识别主题并插入图片
- 表格使用更紧凑的 Word 样式

## 运行

```powershell
& "C:\Users\Mayn\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe" .\work\md_agent_v2\md_agent_v2.py .\work\input\ugc-product-analysis.md --out-dir .\outputs
```

## 图片逻辑

脚本会扫描段落关键词：

- Roblox
- Fortnite / UEFN / Epic
- Fall Guys
- Minecraft
- 蛋仔 / Eggy

命中后，会在段落后插入对应主题视觉卡，并附来源说明。当前默认使用脚本生成的说明型图片，避免未授权使用平台 logo 或截图。后续可以把 `THEMES` 配置里的 `asset_path` 指向本地授权图片。

默认命令会联网搜索图片：

```powershell
& "C:\Users\Mayn\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe" .\work\md_agent_v2\md_agent_v2.py .\work\input\ugc-product-analysis.md --out-dir .\outputs --image-mode search
```

图片模式：

- `search`：自动搜索并下载图片，失败时生成主题视觉卡
- `generated`：只生成主题视觉卡
- `off`：不插入图片

当前实现使用公开图片搜索结果抓取可下载图片 URL，并通过搜索词覆盖 Google/Pinterest/官方图等方向；如果你有 API Key，可以在后续版本替换成 Google Custom Search、SerpAPI 或 Pinterest API。
