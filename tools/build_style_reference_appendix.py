from __future__ import annotations

import html
import os
import shutil
from pathlib import Path

from PIL import Image
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]
BASE = ROOT / "assets/image-search/style-reference-2026-06-10-expanded"
OUT_DIR = ROOT / "outputs/visual-direction"
TMP = ROOT / "work/_style_appendix_thumbs"
HTML_OUT = OUT_DIR / "蛋仔海外画风参考附录.html"
DOCX_OUT = OUT_DIR / "蛋仔海外画风关键词参考附录.docx"
IMG_EXTS = {".png", ".jpg", ".jpeg", ".webp"}


SECTIONS = [
    {
        "id": "01_glitch_toy_show",
        "title": "失控玩具秀",
        "anchor": "The Amazing Digital Circus + Superliminal",
        "slogan": "用明亮玩具感包装异常规则，让可爱第一眼成立，第二眼开始不安。",
        "concept": "数字舞台 / 玩具房间 / 阈限空间 / 规则失控",
        "users": "13-22 岁；短视频动画、表情包、轻微恐反差用户；女性用户可接受，青年用户需要故障感和空间压力。",
        "art": "高饱和塑胶、舞台布景、夸张表情、空旷房间、尺度错位、干净光色。",
        "product": "适合作为蛋仔海外微恐主轴：房间池、怪物首帧、直播表演、UGC 主题包。执行重点是抽象出异常规则和空间尺度，弱化单一 IP 符号。",
        "keywords": "glitch toy show / digital circus / surreal room / superliminal space",
        "exclude": ["spongebob_"],
        "extra": [
            ("07_liminal_mall_hotel_school", "superliminal_extra_01.jpg"),
            ("07_liminal_mall_hotel_school", "superliminal_extra_02.jpg"),
            ("07_liminal_mall_hotel_school", "superliminal_extra_03.jpg"),
            ("07_liminal_mall_hotel_school", "superliminal_extra_04.jpg"),
        ],
        "representative": [
            ("01_glitch_toy_show", "digital_circus_theme_01.png"),
            ("01_glitch_toy_show", "tadc_theme_04.png"),
            ("07_liminal_mall_hotel_school", "superliminal_extra_01.jpg"),
            ("07_liminal_mall_hotel_school", "superliminal_extra_04.jpg"),
        ],
    },
    {
        "id": "02_lego_toy_adventure",
        "title": "积木玩具冒险",
        "anchor": "The LEGO Movie / LEGO Bricktales",
        "slogan": "把 UGC 世界做成可拆、可拼、可复用的玩具系统。",
        "concept": "模块拼装 / 玩具尺度 / 低成本资产复用 / 创作者友好",
        "users": "家庭用户、轻创作者、喜欢建造与收集的玩家；青年化需要混入怪诞事件和社交挑战。",
        "art": "硬边塑料、颗粒结构、清晰模块边界、低复杂材质、可替换组件。",
        "product": "适合编辑器资产规范、房间模板、主题组件包和 UGC 量产。风险是低龄感偏强，需要用任务压力和怪诞规则抬高年龄感。",
        "keywords": "LEGO movie / brick toy / modular world / buildable environment",
        "representative": [
            ("02_lego_toy_adventure", "lego_movie_theme_01.jpg"),
            ("02_lego_toy_adventure", "lego_bricktales_extra_01.jpg"),
            ("02_lego_toy_adventure", "lego_builders_journey_01.jpg"),
            ("02_lego_toy_adventure", "lego_2k_drive_extra_02.jpg"),
        ],
    },
    {
        "id": "04_plush_mascot_comedy_horror",
        "title": "布偶吉祥物微恐",
        "anchor": "Five Nights at Freddy's",
        "slogan": "把可亲近的吉祥物变成追逐压力的来源。",
        "concept": "布偶反差 / 套装角色 / 舞台设施 / 怪物记忆点",
        "users": "13-20 岁微恐用户、反应视频用户、怪物收集用户。",
        "art": "毛绒材质、塑料眼珠、夸张嘴部、舞台灯、强剪影、表演姿态。",
        "product": "适合 Boss、追逐怪、玩偶皮肤、失败动画和周边想象。关键是把恐怖转成动作状态，避免只靠阴暗贴图制造刺激。",
        "keywords": "mascot horror / plush monster / animatronic / comedy horror",
        "representative": [
            ("04_plush_mascot_comedy_horror", "fnaf_security_breach_03.jpg"),
            ("04_plush_mascot_comedy_horror", "fnaf2_extra_02.jpg"),
            ("04_plush_mascot_comedy_horror", "fnaf4_extra_03.jpg"),
            ("04_plush_mascot_comedy_horror", "fnaf_theme_03.jpg"),
        ],
    },
    {
        "id": "05_theme_park_gone_wrong",
        "title": "失控主题乐园",
        "anchor": "Poppy Playtime / Indigo Park",
        "slogan": "让玩家在熟悉娱乐设施中快速读懂地点、目标和危险。",
        "concept": "主题馆 / 工厂通道 / 员工区 / 大型道具 / 安全提示",
        "users": "大盘微恐用户；喜欢可爱设施转向危险的玩家；适合好友局传播。",
        "art": "彩色标识、旧设备、巨型玩具、维修通道、灯箱、明暗分区。",
        "product": "适合活动季、主题房、Boss 场景和 UGC 资产包。要加入蛋仔式合作、整蛊和路线选择，减少同质化玩具厂感。",
        "keywords": "toy factory / mascot park / theme attraction / staff only area",
        "representative": [
            ("05_theme_park_gone_wrong", "poppy_theme_01.jpg"),
            ("05_theme_park_gone_wrong", "poppy_chapter3_extra_02.jpg"),
            ("05_theme_park_gone_wrong", "indigo_park_02.jpg"),
            ("05_theme_park_gone_wrong", "garten_extra_02.jpg"),
        ],
    },
    {
        "id": "07_liminal_mall_hotel_school",
        "title": "阈限空间",
        "anchor": "Escape the Backrooms / Superliminal",
        "slogan": "用空旷、重复、尺度异常的空间制造更成熟的心理压力。",
        "concept": "空商场 / 酒店走廊 / 学校房间 / Backrooms / 尺度错位",
        "users": "17-26 岁；规则怪谈、都市传说、PC/主机恐怖用户。",
        "art": "长走廊、荧光灯、门牌、重复结构、低饱和色、空房间、空间透视压迫。",
        "product": "适合中后期房间池、Boss 前压力段和青年化内容。商业化偏场景与玩法，Avatar 付费需要另接角色主题。",
        "keywords": "liminal space / backrooms / empty mall / hotel hallway / superliminal",
        "representative": [
            ("07_liminal_mall_hotel_school", "escape_backrooms_01.jpg"),
            ("07_liminal_mall_hotel_school", "pools_extra_02.jpg"),
            ("07_liminal_mall_hotel_school", "superliminal_extra_01.jpg"),
            ("07_liminal_mall_hotel_school", "superliminal_extra_02.jpg"),
        ],
    },
    {
        "id": "09_social_avatar_playground",
        "title": "社交 Avatar 游乐场",
        "anchor": "Rec Room / Disney Dreamlight Valley",
        "slogan": "让角色既能玩关卡，也能承担好友关系和身份展示。",
        "concept": "公共大厅 / 换装 / 手势 / 创作者房间 / 好友互动",
        "users": "社交型玩家、轻创作者、装扮付费用户、女性向 Avatar 用户。",
        "art": "明亮公共空间、圆润角色、清晰服装层级、夸张动作、可展示的房间背景。",
        "product": "适合大厅、好友房、创作者主页、身份装扮和活动入口。需要用房间事件和异常规则补充微恐张力。",
        "keywords": "avatar social game / virtual playground / dress up social space",
        "representative": [
            ("09_social_avatar_playground", "rec_room_theme_01.jpg"),
            ("09_social_avatar_playground", "rec_room_theme_03.jpg"),
            ("09_social_avatar_playground", "dreamlight_avatar_extra_01.jpg"),
            ("09_social_avatar_playground", "tower_unite_extra_02.jpg"),
        ],
    },
    {
        "id": "11_youth_graffiti_horror_comedy",
        "title": "青年涂鸦怪诞",
        "anchor": "Hi-Fi Rush / Splatoon Adjacent",
        "slogan": "用涂鸦、节奏和贴纸感补足青年表达。",
        "concept": "街头图形 / 音乐节奏 / 贴纸 UI / 高动作张力 / 怪诞喜剧",
        "users": "15-26 岁；短视频、音乐、潮流、动作表达用户。",
        "art": "粗描边、高对比色、霓虹、喷漆、节奏特效、夸张 pose。",
        "product": "适合高阶皮肤、赛季视觉、活动页和 UI 层。风险是潮流符号过重，需要保留蛋仔的亲和和可读性。",
        "keywords": "graffiti cartoon / rhythm action / sticker UI / youth horror comedy",
        "representative": [
            ("11_youth_graffiti_horror_comedy", "hifi_rush_theme_01.jpg"),
            ("11_youth_graffiti_horror_comedy", "hifi_rush_theme_02.jpg"),
            ("11_youth_graffiti_horror_comedy", "hifi_rush_theme_04.jpg"),
            ("11_youth_graffiti_horror_comedy", "sunset_overdrive_extra_03.jpg"),
        ],
    },
    {
        "id": "12_bright_micro_horror_rooms",
        "title": "明亮微恐房间",
        "anchor": "DOORS / Dandy's World / Hello Neighbor",
        "slogan": "把恐怖压进日常房间和好友路线，让大盘用户愿意进第一局。",
        "concept": "酒店门房 / 邻里住宅 / 明亮追逐 / 合作机器 / 低强度惊吓",
        "users": "移动端大盘、好友局玩家、轻恐怖用户、Roblox 微恐受众。",
        "art": "暖光走廊、彩色房间、门与遮挡、明确逃跑路线、角色追逐、低 logo 场景缩略图。",
        "product": "适合新手房、好友挑战、UGC 模板和低强度房间池。Doors 提供门房推进，Dandy's World 提供合作任务和角色反差。",
        "keywords": "Roblox Doors / Dandy's World / bright horror room / co-op micro horror",
        "extra": [("20_family_friendly_monster_movie", "dandy_monster_cast_01.jpg")],
        "representative": [
            ("12_bright_micro_horror_rooms", "doors_hotel_corridor_01.jpg"),
            ("12_bright_micro_horror_rooms", "doors_hotel_corridor_04.jpg"),
            ("20_family_friendly_monster_movie", "dandy_monster_cast_01.jpg"),
            ("12_bright_micro_horror_rooms", "hello_neighbor_theme_02.jpg"),
        ],
    },
    {
        "id": "14_western_mobile_cartoon_clarity",
        "title": "西方移动卡通可读性",
        "anchor": "Brawl Stars / Clash Royale / Squad Busters",
        "slogan": "用 Supercell 式首帧可读性，降低海外用户理解成本。",
        "concept": "强剪影 / 阵营色 / 小屏 UI / 技能图标 / 表情识别",
        "users": "移动端大盘、轻竞技、轻策略和短时长局内用户。",
        "art": "大头身、强轮廓、干净材质、夸张表情、明确技能反馈、色块分区。",
        "product": "适合怪物、道具、危险提示、活动页和缩略图规范。重点参考可读性、信息层级和角色识别速度。",
        "keywords": "Brawl Stars / Clash Royale / Supercell readability / mobile cartoon clarity",
        "representative": [
            ("14_western_mobile_cartoon_clarity", "brawl_stars_official_01.jpg"),
            ("14_western_mobile_cartoon_clarity", "brawl_stars_official_04.webp"),
            ("14_western_mobile_cartoon_clarity", "brawl_stars_official_06.webp"),
            ("14_western_mobile_cartoon_clarity", "clash_royale_gameplay_02.png"),
        ],
    },
    {
        "id": "18_cute_dark_fantasy",
        "title": "可爱暗黑童话",
        "anchor": "Little Nightmares / Cult of the Lamb",
        "slogan": "用小体型角色对抗巨大危险，形成高质感微恐上限。",
        "concept": "小角色 / 巨大场景 / 暗黑童话 / 压迫感 / 高级光影",
        "users": "17-26 岁；PC/主机审美、愿意接受更强情绪压迫的玩家。",
        "art": "低机位、大比例家具、强光影、暗色童话、材质细节、弱小角色姿态。",
        "product": "适合高强度房、Boss 房、宣发高光和高质感赛季。要控制出现频率，避免影响移动端大盘留存。",
        "keywords": "Little Nightmares / cute dark fantasy / storybook horror / small hero",
        "representative": [
            ("18_cute_dark_fantasy", "little_nightmares_theme_01.jpg"),
            ("18_cute_dark_fantasy", "little_nightmares_theme_03.jpg"),
            ("18_cute_dark_fantasy", "cult_of_the_lamb_02.jpg"),
            ("18_cute_dark_fantasy", "tandem_extra_02.jpg"),
        ],
    },
    {
        "id": "19_anime_internet_surreal",
        "title": "互联网动画怪诞",
        "anchor": "Murder Drones / TADC",
        "slogan": "用高表情、高冲突、高二创语言服务传播。",
        "concept": "互联网动画 / 机器人与故障 / 夸张表情 / 黑色幽默 / 二创友好",
        "users": "青少年、动画社区、二创用户、短视频平台用户。",
        "art": "强姿态、极端表情、故障画面、冷暖对比、角色关系张力。",
        "product": "适合角色表情、怪物设定、短视频素材和联动想象。执行时需要拆出传播机制，减少对具体角色脸和剧情设定的依赖。",
        "keywords": "Murder Drones / web animation / glitch character / internet surreal",
        "representative": [
            ("19_anime_internet_surreal", "murder_drones_theme_02.png"),
            ("19_anime_internet_surreal", "murder_drones_theme_03.png"),
            ("19_anime_internet_surreal", "murder_drones_theme_04.png"),
            ("19_anime_internet_surreal", "tadc_internet_animation_01.png"),
        ],
    },
]


def all_files(section: dict[str, object]) -> list[Path]:
    category = str(section["id"])
    exclude = tuple(section.get("exclude", []))
    paths = []
    for p in sorted((BASE / category).iterdir()):
        if p.suffix.lower() in IMG_EXTS and not any(p.name.startswith(prefix) for prefix in exclude):
            paths.append(p)
    for cat, name in section.get("extra", []):
        p = BASE / str(cat) / str(name)
        if p.exists() and p not in paths:
            paths.append(p)
    return paths


def representative(section: dict[str, object]) -> list[Path]:
    paths = []
    for cat, name in section.get("representative", []):
        p = BASE / str(cat) / str(name)
        if p.exists():
            paths.append(p)
    return paths[:4]


def make_thumb(src: Path, max_w: int = 1000, max_h: int = 700) -> Path:
    TMP.mkdir(parents=True, exist_ok=True)
    dst = TMP / f"{src.parent.name}_{src.stem}.jpg"
    if dst.exists() and dst.stat().st_mtime >= src.stat().st_mtime:
        return dst
    im = Image.open(src).convert("RGB")
    im.thumbnail((max_w, max_h))
    canvas = Image.new("RGB", im.size, "white")
    canvas.paste(im, (0, 0))
    canvas.save(dst, quality=86, optimize=True)
    return dst


def set_font(run, size: float | None = None, bold: bool = False, color: tuple[int, int, int] | None = None) -> None:
    run.font.name = "Microsoft YaHei"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    if size:
        run.font.size = Pt(size)
    run.font.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)


def add_label_para(doc: Document, label: str, text: str) -> None:
    p = doc.add_paragraph()
    set_font(p.add_run(f"{label}："), 9.5, True, (31, 77, 120))
    set_font(p.add_run(text), 9.5, False, (39, 49, 61))


def write_html() -> None:
    css = """
:root{--ink:#17202a;--muted:#5f6b7a;--line:#d9dee7;--bg:#f6f7f9;--card:#fff;--accent:#315f86}
*{box-sizing:border-box}body{margin:0;font-family:"Microsoft YaHei",Arial,sans-serif;color:var(--ink);background:var(--bg);line-height:1.55}
header{padding:40px 56px 24px;background:#111827;color:#fff}h1{margin:0 0 10px;font-size:30px}.sub{color:#cbd5e1;max-width:980px}
nav{position:sticky;top:0;background:#fff;border-bottom:1px solid var(--line);padding:10px 40px;z-index:5;display:flex;gap:10px;flex-wrap:wrap}.navlink{font-size:12px;color:#244d70;text-decoration:none;border:1px solid #d5e2ec;border-radius:14px;padding:4px 9px;background:#f8fbfd}
main{padding:28px 44px 60px;max-width:1440px;margin:auto}.style{background:var(--card);border:1px solid var(--line);border-radius:10px;margin:0 0 24px;padding:24px;box-shadow:0 1px 2px rgba(0,0,0,.04)}
.head{display:flex;justify-content:space-between;gap:16px;align-items:flex-start;flex-wrap:wrap}.style h2{margin:0 0 8px;font-size:24px;color:#163d5a}.tag{font-size:12px;background:#eef5fa;color:#244d70;border-radius:14px;padding:4px 9px;border:1px solid #d5e2ec}.slogan{font-size:18px;font-weight:700;margin:8px 0 14px;color:#111827}
.info{display:grid;grid-template-columns:repeat(4,minmax(170px,1fr));gap:12px;margin:14px 0 16px}.box{border-left:3px solid var(--accent);padding:2px 0 2px 10px}.box h3{margin:0 0 4px;font-size:13px;color:#244d70}.box p{margin:0;color:#27313d;font-size:13px}.keys{font-size:12px;color:#5f6b7a;margin-top:8px}
.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(220px,1fr));gap:12px}.thumb{background:#f8fafc;border:1px solid #e2e8f0;border-radius:8px;overflow:hidden}.thumb img{width:100%;height:150px;object-fit:cover;display:block}.cap{font-size:11px;color:#5f6b7a;padding:6px 8px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
@media(max-width:900px){header{padding:28px 24px}main{padding:20px}.info{grid-template-columns:1fr}.thumb img{height:130px}}
"""
    parts = [f'<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><title>蛋仔海外画风参考附录</title><style>{css}</style></head><body>']
    parts.append("<header><h1>蛋仔海外画风参考附录</h1><div class=\"sub\">精简为 11 类画风。每类用一句重点描述、短语式设计信息和代表图片辅助讨论。图片仅供内部研究，公开使用前需重新确认授权。</div></header><nav>")
    for i, section in enumerate(SECTIONS, 1):
        parts.append(f'<a class="navlink" href="#{section["id"]}">{i:02d} {html.escape(str(section["title"]))}</a>')
    parts.append("</nav><main>")
    for i, section in enumerate(SECTIONS, 1):
        imgs = all_files(section)
        parts.append(f'<section class="style" id="{section["id"]}"><div class="head"><h2>{i:02d}. {html.escape(str(section["title"]))}</h2><span class="tag">主题参考：{html.escape(str(section["anchor"]))}</span></div>')
        parts.append(f'<div class="slogan">{html.escape(str(section["slogan"]))}</div>')
        parts.append('<div class="info">')
        for label, key in [("关键词概念", "concept"), ("目标用户", "users"), ("美术描述", "art"), ("产品判断", "product")]:
            parts.append(f'<div class="box"><h3>{label}</h3><p>{html.escape(str(section[key]))}</p></div>')
        parts.append(f'</div><div class="keys">搜索关键词：{html.escape(str(section["keywords"]))} ｜ 图片数：{len(imgs)}</div>')
        parts.append('<div class="grid">')
        for p in imgs:
            rel = os.path.relpath(p, HTML_OUT.parent).replace("\\", "/")
            parts.append(f'<figure class="thumb"><img src="{html.escape(rel)}" alt="{html.escape(p.stem)}"><figcaption class="cap">{html.escape(p.parent.name + "/" + p.name)}</figcaption></figure>')
        parts.append("</div></section>")
    parts.append("</main></body></html>")
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    HTML_OUT.write_text("\n".join(parts), encoding="utf-8")


def write_docx() -> None:
    if TMP.exists():
        shutil.rmtree(TMP)
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Inches(0.82)
    sec.bottom_margin = Inches(0.82)
    sec.left_margin = Inches(0.82)
    sec.right_margin = Inches(0.82)
    styles = doc.styles
    styles["Normal"].font.name = "Microsoft YaHei"
    styles["Normal"]._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    styles["Normal"].font.size = Pt(9.5)
    styles["Normal"].paragraph_format.space_after = Pt(4)
    styles["Normal"].paragraph_format.line_spacing = 1.12
    for sname, size, color in [("Heading 1", 15, "1F4D78"), ("Heading 2", 11.5, "1F4D78")]:
        st = styles[sname]
        st.font.name = "Microsoft YaHei"
        st._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
        st.font.size = Pt(size)
        st.font.color.rgb = RGBColor.from_string(color)
        st.paragraph_format.space_before = Pt(8)
        st.paragraph_format.space_after = Pt(4)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(p.add_run("蛋仔海外画风关键词参考附录"), 22, True, (23, 32, 42))
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(p.add_run("11 类精简版：一句重点、代表图片、用户与产品判断"), 10, False, (95, 107, 122))
    doc.add_paragraph("使用说明", style="Heading 1")
    doc.add_paragraph("本附录用于内部画风讨论。图片作为研究参考，公开使用前需重新确认授权。代表图已优先选择低 logo、带场景、能说明空间或玩法信息的图片。")
    doc.add_paragraph("画风目录", style="Heading 1")
    for i, section in enumerate(SECTIONS, 1):
        add_label_para(doc, f"{i:02d} {section['title']}", str(section["slogan"]))

    for i, section in enumerate(SECTIONS, 1):
        doc.add_page_break()
        doc.add_paragraph(f"{i:02d}. {section['title']}", style="Heading 1")
        p = doc.add_paragraph()
        set_font(p.add_run(str(section["slogan"])), 12, True, (17, 24, 39))
        add_label_para(doc, "主题参考", str(section["anchor"]))
        add_label_para(doc, "关键词概念", str(section["concept"]))
        add_label_para(doc, "目标用户", str(section["users"]))
        add_label_para(doc, "美术描述", str(section["art"]))
        add_label_para(doc, "产品判断", str(section["product"]))
        add_label_para(doc, "搜索关键词", str(section["keywords"]))
        doc.add_paragraph("代表图片", style="Heading 2")
        pic_table = doc.add_table(rows=2, cols=2)
        for idx, img in enumerate(representative(section)):
            cell = pic_table.rows[idx // 2].cells[idx % 2]
            par = cell.paragraphs[0]
            par.alignment = WD_ALIGN_PARAGRAPH.CENTER
            par.add_run().add_picture(str(make_thumb(img)), width=Inches(2.85))
            cap = cell.add_paragraph(f"{img.parent.name}/{img.name}")
            cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in cap.runs:
                set_font(run, 7.2, False, (95, 107, 122))
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    doc.save(DOCX_OUT)


def main() -> None:
    write_html()
    write_docx()
    print(f"HTML={HTML_OUT}")
    print(f"DOCX={DOCX_OUT}")
    print(f"SECTIONS={len(SECTIONS)}")
    print(f"HTML_IMAGES={sum(len(all_files(section)) for section in SECTIONS)}")
    print(f"DOCX_IMAGES={sum(len(representative(section)) for section in SECTIONS)}")


if __name__ == "__main__":
    main()
