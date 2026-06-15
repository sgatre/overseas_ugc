# 15_ugc_thumbnail_competition 图片审核

日期：2026-06-10  
审核依据：`assets/image-search/image-quality-standards.md`

## 审核结论

这一类原始图片存在两个主要问题：部分图 logo 占比过高，部分图偏角色或品牌宣传。已将不适合主库的图移入 `_rejected/15_ugc_thumbnail_competition`，并用场景裁剪图和无 logo 场景图补足主库。当前主库保留 12 张，通过数量要求。

## 当前主库保留逻辑

| 类型 | 保留理由 |
|---|---|
| `doors_scene_crop_*.jpg` | 从原始 DOORS 缩略图裁掉标题区，保留房间、怪物、门、走廊等场景信息 |
| `roblox_scene_no_logo_*.jpg` | 低 logo 或无 logo，能观察 Roblox 微恐缩略图的空间、怪物和色彩组织 |
| `minecraft_search_cards*.png` | 展示 UGC / Marketplace 卡片如何用场景图组织浏览入口 |

## 已移入 rejected

| 文件 | 处理原因 |
|---|---|
| `fortnite_uefn_01.png` | 偏角色 pose，缺少场景和 UGC 缩略图竞争信息 |
| `roblox_search_cards.png` | 平台 logo 占比过高，遮蔽缩略图观察目标 |
| `roblox_theme_01.jpg` - `roblox_theme_07.jpg` | 原图标题占比过高，已用裁剪后的场景图替代 |
| `roblox_search_cards_cropped_source.png` | 仍然以平台 logo 为主，未达到低 logo 标准 |
| `roblox_scene_no_logo_02.jpg` | 偏怪物概念图，缺少场景展示 |
| `minecraft_search_cards_02_duplicate.png` | 与已保留图重复 |
| `doors_scene_crop_03_logo_fragment.jpg` | 裁剪后仍有标题碎片残留 |

## 后续补图建议

- 优先继续找 Roblox Discover / Fortnite Discover / Minecraft Marketplace 的卡片墙截图。
- 单张缩略图要优先保留空间、目标和危险点，标题或 logo 只能作为辅助。
- 如果后续补到更好的官方 Discover 截图，可以替换掉部分 DOORS 裁剪图。
