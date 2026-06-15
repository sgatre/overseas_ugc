from __future__ import annotations

import argparse
import html as html_lib
import json
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass, field
from io import BytesIO
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


@dataclass
class Block:
    kind: str
    text: str = ""
    level: int = 0
    rows: list[list[str]] = field(default_factory=list)
    ordered: bool = False


@dataclass
class Theme:
    name: str
    keywords: tuple[str, ...]
    title: str
    subtitle: str
    source_label: str
    source_url: str
    colors: tuple[str, str, str]
    search_queries: tuple[str, ...]
    validation_terms: tuple[str, ...]
    asset_path: str = ""


THEMES = [
    Theme(
        name="roblox",
        keywords=("Roblox", "roblox", "DevEx", "Avatar Marketplace", "Creator Store"),
        title="Roblox 创作者生态",
        subtitle="流量、商业化、安全治理同时放大",
        source_label="参考：Roblox Creator Hub / Roblox Safety",
        source_url="https://create.roblox.com/",
        colors=("0F172A", "E11D48", "F8FAFC"),
        search_queries=(
            "Roblox creator hub UGC game screenshot",
            "Roblox UGC creator economy screenshot",
            "site:pinterest.com Roblox game creator map",
        ),
        validation_terms=("roblox",),
    ),
    Theme(
        name="fortnite",
        keywords=("Fortnite", "UEFN", "Epic", "Discover", "engagement payout", "Sponsored Row"),
        title="Fortnite UEFN 分发与收益",
        subtitle="Discover 与 engagement payout 共同塑造内容供给",
        source_label="参考：Fortnite Platform & Economy",
        source_url="https://www.fortnite.com/developer/platform-and-economy?lang=en-US",
        colors=("111827", "7C3AED", "F5F3FF"),
        search_queries=(
            "Fortnite UEFN creative island screenshot",
            "UEFN creator economy Fortnite screenshot",
            "site:pinterest.com Fortnite creative map screenshot",
        ),
        validation_terms=("fortnite", "uefn", "epicgames"),
    ),
    Theme(
        name="fall-guys",
        keywords=("Fall Guys", "Creative Construction", "Blunderdome"),
        title="Fall Guys Creative",
        subtitle="低门槛编辑器提升关卡补给，也暴露玩法深度压力",
        source_label="参考：Fall Guys Creative 官方介绍",
        source_url="https://www.fallguys.com/news/introducing-fall-guys-creative?lang=en-US",
        colors=("082F49", "06B6D4", "ECFEFF"),
        search_queries=(
            "Fall Guys Creative level editor screenshot",
            "Fall Guys creative construction screenshot",
            "site:pinterest.com Fall Guys creative map",
        ),
        validation_terms=("fall guys", "fallguys"),
    ),
    Theme(
        name="minecraft",
        keywords=("Minecraft", "Marketplace", "Partner Program", "Minecoins"),
        title="Minecraft Marketplace",
        subtitle="强管理换来品牌安全，也提高普通创作者门槛",
        source_label="参考：Minecraft Partner Program",
        source_url="https://www.minecraft.net/en-us/partner",
        colors=("14532D", "22C55E", "F0FDF4"),
        search_queries=(
            "Minecraft Marketplace map screenshot",
            "Minecraft marketplace creator content screenshot",
            "site:pinterest.com Minecraft marketplace map",
        ),
        validation_terms=("minecraft",),
    ),
    Theme(
        name="eggy",
        keywords=("蛋仔", "Eggy", "Eggy Party", "蛋仔派对", "Eggyverse"),
        title="蛋仔派对 UGC",
        subtitle="海外重点在可传播的模板化派对体验",
        source_label="参考：Eggy Party 官方信息与公开报道",
        source_url="https://www.eggyparty.com/",
        colors=("78350F", "F59E0B", "FFFBEB"),
        search_queries=(
            "Eggy Party UGC map screenshot",
            "Eggy Party creator map gameplay screenshot",
            "site:pinterest.com Eggy Party map",
        ),
        validation_terms=("eggy", "eggyparty", "蛋仔"),
    ),
]


SOURCES = [
    ["蛋仔 UGC 地图规模与创作工具进入率", "Pocket Tactics", "https://www.pockettactics.com/eggy-party/user-generated-maps", "用于核验 1 亿地图和 60% 创作工具进入率"],
    ["蛋仔海外原创地图与创作者回报", "Eggy Party 官方网站", "https://www.eggyparty.com/news/newest/20250619/38685_1241714.html", "用于区分国内规模与全球版本进展"],
    ["UEFN 收益与 Discover 机制", "Fortnite Platform & Economy", "https://www.fortnite.com/developer/platform-and-economy?lang=en-US", "用于核验 9 亿美元 engagement payouts"],
    ["Fortnite engagement payout 规则", "Epic Developer Community", "https://dev.epicgames.com/documentation/fortnite/engagement-payout-in-fortnite-creative?lang=en-US", "用于核验分发和收益绑定机制"],
    ["Fall Guys Creative", "Fall Guys 官方文章", "https://www.fallguys.com/news/introducing-fall-guys-creative?lang=en-US", "用于核验 2023 年 Creative 上线与编辑器逻辑"],
    ["Roblox 安全与规模", "Roblox Newsroom", "https://about.roblox.com/newsroom/2025/07/roblox-ai-moderation-massive-scale", "用于核验 DAU、聊天消息和语音规模"],
    ["Minecraft Partner Program", "Minecraft 官方网站", "https://www.minecraft.net/en-us/partner", "用于核验 Marketplace 合作伙伴机制"],
]


def clean_inline(text: str) -> str:
    text = re.sub(r"\*\*(.*?)\*\*", r"\1", text)
    text = re.sub(r"\*(.*?)\*", r"\1", text)
    text = re.sub(r"`([^`]+)`", r"\1", text)
    text = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r"\1 (\2)", text)
    return text.strip()


def parse_table(lines: list[str], start: int) -> tuple[Block | None, int]:
    if start + 1 >= len(lines):
        return None, start
    sep = r"^\s*\|?\s*:?-{3,}:?\s*(\|\s*:?-{3,}:?\s*)+\|?\s*$"
    if "|" not in lines[start] or not re.match(sep, lines[start + 1]):
        return None, start
    table_lines = [lines[start], lines[start + 1]]
    i = start + 2
    while i < len(lines) and "|" in lines[i] and lines[i].strip():
        table_lines.append(lines[i])
        i += 1
    rows = []
    for idx, line in enumerate(table_lines):
        if idx == 1:
            continue
        rows.append([clean_inline(c.strip()) for c in line.strip().strip("|").split("|")])
    return Block(kind="table", rows=rows), i


def parse_markdown(path: Path) -> list[Block]:
    lines = path.read_text(encoding="utf-8").splitlines()
    blocks: list[Block] = []
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line:
            i += 1
            continue
        table, next_i = parse_table(lines, i)
        if table:
            blocks.append(table)
            i = next_i
            continue
        heading = re.match(r"^(#{1,6})\s+(.+)$", line)
        if heading:
            blocks.append(Block(kind="heading", level=len(heading.group(1)), text=clean_inline(heading.group(2))))
            i += 1
            continue
        ordered = re.match(r"^\d+\.\s+(.+)$", line)
        bullet = re.match(r"^[-*+]\s+(.+)$", line)
        if ordered or bullet:
            is_ordered = bool(ordered)
            items = []
            while i < len(lines):
                item = lines[i].strip()
                match = re.match(r"^\d+\.\s+(.+)$", item) if is_ordered else re.match(r"^[-*+]\s+(.+)$", item)
                if not match:
                    break
                items.append([clean_inline(match.group(1))])
                i += 1
            blocks.append(Block(kind="list", rows=items, ordered=is_ordered))
            continue
        para = [line]
        i += 1
        while i < len(lines) and lines[i].strip():
            probe = lines[i].strip()
            if re.match(r"^(#{1,6})\s+", probe) or re.match(r"^[-*+]\s+|^\d+\.\s+", probe) or parse_table(lines, i)[0]:
                break
            para.append(probe)
            i += 1
        blocks.append(Block(kind="paragraph", text=clean_inline(" ".join(para))))
    return blocks


def first_title(blocks: list[Block], fallback: str) -> str:
    for block in blocks:
        if block.kind == "heading" and block.level == 1:
            return block.text
    return fallback


def section_questions(heading: str) -> str:
    if "核心" in heading:
        return "这篇备忘录的主判断是什么，以及海外 UGC 最先该验证什么。"
    if "结论" in heading:
        return "把内容供给、社交激活、创作者投入压缩成一页判断。"
    if "创作端" in heading:
        return "工具要怎样降低可消费内容的制作门槛。"
    if "分发端" in heading:
        return "系统奖励会如何塑造创作者行为，以及分发应识别哪些场景。"
    if "激励端" in heading:
        return "早期创作者需要哪类回报，收益机制何时进入。"
    if "治理端" in heading:
        return "海外 UGC 的功能开放如何与安全、版权、社交风险绑定。"
    if "平台" in heading:
        return "从 Roblox、Fortnite、Minecraft、Fall Guys 等样本提炼可借鉴点。"
    if "指标" in heading:
        return "把战略问题转成可观察、可复盘的产品指标。"
    if "优先级" in heading:
        return "把分析落到产品推进顺序。"
    return "说明本节的关键问题和可执行含义。"


def section_takeaway(heading: str) -> str:
    if "创作端" in heading:
        return "判断：海外创作工具的关键不只在组件丰富度，还在普通作品的可消费下限。"
    if "分发端" in heading:
        return "判断：分发规则会改变内容形态，派对 UGC 需要按使用场景识别价值。"
    if "激励端" in heading:
        return "判断：早期激励应先提供确认感、身份感和成长权限，再评估收益分成。"
    if "治理端" in heading:
        return "判断：模板、素材、社交和创作者信用需要从第一版开始嵌入治理设计。"
    if "平台" in heading:
        return "判断：竞品样本的核心差异来自工具自由度、分发规则、商业化和治理成本的组合。"
    if "指标" in heading:
        return "判断：验证指标要覆盖消费质量、社交传播、创作者回访和治理风险。"
    return ""


def find_theme(text: str) -> Theme | None:
    for theme in THEMES:
        if any(keyword in text for keyword in theme.keywords):
            return theme
    return None


def font_path() -> str | None:
    candidates = [
        "C:/Windows/Fonts/msyh.ttc",
        "C:/Windows/Fonts/simhei.ttf",
        "C:/Windows/Fonts/arial.ttf",
    ]
    for candidate in candidates:
        if Path(candidate).exists():
            return candidate
    return None


def generate_theme_card(theme: Theme, asset_dir: Path) -> Path:
    asset_dir.mkdir(parents=True, exist_ok=True)
    out = asset_dir / f"{theme.name}.png"
    if out.exists():
        return out
    bg, accent, light = theme.colors
    img = Image.new("RGB", (1400, 760), "#" + light)
    draw = ImageDraw.Draw(img)
    fp = font_path()
    title_font = ImageFont.truetype(fp, 68) if fp else ImageFont.load_default()
    sub_font = ImageFont.truetype(fp, 34) if fp else ImageFont.load_default()
    small_font = ImageFont.truetype(fp, 26) if fp else ImageFont.load_default()
    draw.rectangle((0, 0, 1400, 760), fill="#" + light)
    draw.rectangle((0, 0, 1400, 118), fill="#" + bg)
    draw.text((72, 28), theme.title, fill="white", font=title_font)
    draw.rounded_rectangle((72, 178, 1328, 620), radius=28, outline="#" + accent, width=5, fill="white")
    draw.text((116, 225), theme.subtitle, fill="#" + bg, font=sub_font)
    labels = ["创作工具", "分发入口", "激励反馈", "安全治理"]
    x0 = 130
    for idx, label in enumerate(labels):
        x = x0 + idx * 305
        draw.rounded_rectangle((x, 350, x + 235, 470), radius=22, fill="#" + accent)
        draw.text((x + 36, 389), label, fill="white", font=small_font)
        if idx < len(labels) - 1:
            draw.line((x + 250, 410, x + 294, 410), fill="#" + bg, width=5)
            draw.polygon([(x + 294, 410), (x + 276, 398), (x + 276, 422)], fill="#" + bg)
    draw.text((116, 555), theme.source_label, fill="#475569", font=small_font)
    img.save(out)
    return out


def fetch_url(url: str, timeout: int = 12) -> bytes:
    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/125 Safari/537.36",
            "Accept": "text/html,image/avif,image/webp,image/apng,image/svg+xml,image/*,*/*;q=0.8",
        },
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read()


def search_image_candidates(query: str, limit: int = 12) -> list[tuple[str, str]]:
    url = "https://www.bing.com/images/search?" + urllib.parse.urlencode({"q": query, "form": "HDRSC2", "first": "1"})
    try:
        html_text = fetch_url(url).decode("utf-8", errors="ignore")
    except Exception:
        return []

    candidates: list[tuple[str, str]] = []
    seen: set[str] = set()

    for raw in re.findall(r'm="([^"]+)"', html_text):
        decoded = html_lib.unescape(raw)
        try:
            data = json.loads(decoded)
        except Exception:
            continue
        murl = str(data.get("murl", ""))
        context = " ".join(str(data.get(k, "")) for k in ("t", "purl", "murl", "desc", "mid"))
        if murl.startswith("http") and murl not in seen:
            seen.add(murl)
            candidates.append((murl, context))
        if len(candidates) >= limit:
            return candidates

    patterns = [
        r'"murl"\s*:\s*"([^"]+)"',
        r'&quot;murl&quot;\s*:\s*&quot;([^&]+)&quot;',
        r'"contentUrl"\s*:\s*"([^"]+)"',
    ]
    for pattern in patterns:
        for raw in re.findall(pattern, html_text):
            value = raw.replace("\\/", "/")
            value = value.encode("utf-8").decode("unicode_escape", errors="ignore")
            value = urllib.parse.unquote(value)
            if value.startswith("http") and value not in seen:
                seen.add(value)
                candidates.append((value, value))
            if len(candidates) >= limit:
                return candidates
    return candidates


def candidate_matches_theme(theme: Theme, url: str, context: str) -> bool:
    haystack = (url + " " + context).lower()
    return any(term.lower() in haystack for term in theme.validation_terms)


def download_image_as_png(url: str, out_path: Path) -> bool:
    try:
        data = fetch_url(url, timeout=14)
        if len(data) < 8_000:
            return False
        img = Image.open(BytesIO(data))
        img.verify()
        img = Image.open(BytesIO(data)).convert("RGB")
        if img.width < 360 or img.height < 220:
            return False
        img.thumbnail((1400, 850))
        out_path.parent.mkdir(parents=True, exist_ok=True)
        img.save(out_path)
        return True
    except Exception:
        return False


def image_from_source_page(theme: Theme, asset_dir: Path) -> tuple[Path | None, str]:
    out = asset_dir / f"{theme.name}-source.png"
    if out.exists():
        return out, theme.source_url
    try:
        page = fetch_url(theme.source_url, timeout=12).decode("utf-8", errors="ignore")
    except Exception:
        return None, ""
    patterns = [
        r'<meta[^>]+property=["\']og:image["\'][^>]+content=["\']([^"\']+)["\']',
        r'<meta[^>]+content=["\']([^"\']+)["\'][^>]+property=["\']og:image["\']',
        r'<meta[^>]+name=["\']twitter:image["\'][^>]+content=["\']([^"\']+)["\']',
        r'<meta[^>]+content=["\']([^"\']+)["\'][^>]+name=["\']twitter:image["\']',
    ]
    for pattern in patterns:
        match = re.search(pattern, page, flags=re.I)
        if not match:
            continue
        img_url = html_lib.unescape(match.group(1))
        img_url = urllib.parse.urljoin(theme.source_url, img_url)
        if download_image_as_png(img_url, out):
            return out, img_url
    return None, ""


def search_theme_image(theme: Theme, asset_dir: Path, max_candidates: int = 16) -> tuple[Path | None, str, str]:
    manifest_path = asset_dir / "image-search-manifest.json"
    downloaded = asset_dir / f"{theme.name}-search.png"
    if downloaded.exists():
        source = ""
        method = "search-cache"
        if manifest_path.exists():
            try:
                manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
                source = manifest.get(theme.name, {}).get("source_url", "")
                method = manifest.get(theme.name, {}).get("method", method)
            except Exception:
                source = ""
        return downloaded, source, method

    manifest: dict[str, dict[str, str]] = {}
    if manifest_path.exists():
        try:
            manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        except Exception:
            manifest = {}

    tried = 0
    for query in theme.search_queries:
        for candidate, context in search_image_candidates(query, limit=max_candidates):
            tried += 1
            if not candidate_matches_theme(theme, candidate, context):
                continue
            if download_image_as_png(candidate, downloaded):
                manifest[theme.name] = {
                    "method": "image-search",
                    "query": query,
                    "source_url": candidate,
                    "downloaded_at": time.strftime("%Y-%m-%d %H:%M:%S"),
                }
                manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
                return downloaded, candidate, "image-search"
            if tried >= max_candidates:
                source_img, source_url = image_from_source_page(theme, asset_dir)
                if source_img:
                    manifest[theme.name] = {
                        "method": "source-page-og-image",
                        "query": theme.source_url,
                        "source_url": source_url,
                        "downloaded_at": time.strftime("%Y-%m-%d %H:%M:%S"),
                    }
                    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
                return source_img, source_url, "source-page-og-image" if source_img else ""
    source_img, source_url = image_from_source_page(theme, asset_dir)
    if source_img:
        manifest[theme.name] = {
            "method": "source-page-og-image",
            "query": theme.source_url,
            "source_url": source_url,
            "downloaded_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        }
        manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    return source_img, source_url, "source-page-og-image" if source_img else ""


def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_cell_margins(cell, top=90, start=90, bottom=90, end=90) -> None:
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for m, v in [("top", top), ("start", start), ("bottom", bottom), ("end", end)]:
        node = tc_mar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")


def style_doc(doc: Document) -> None:
    section = doc.sections[0]
    section.orientation = WD_ORIENT.PORTRAIT
    section.top_margin = Inches(0.72)
    section.bottom_margin = Inches(0.72)
    section.left_margin = Inches(0.7)
    section.right_margin = Inches(0.7)
    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    normal.font.size = Pt(10.5)
    for name, size, color in [
        ("Heading 1", 17, "1F4E79"),
        ("Heading 2", 13, "334155"),
        ("Heading 3", 11, "475569"),
    ]:
        style = doc.styles[name]
        style.font.name = "Arial"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor.from_string(color)


def add_lead(doc: Document, label: str, text: str) -> None:
    table = doc.add_table(rows=1, cols=1)
    table.style = "Table Grid"
    cell = table.cell(0, 0)
    set_cell_shading(cell, "F1F5F9")
    set_cell_margins(cell, 140, 160, 140, 160)
    p = cell.paragraphs[0]
    run = p.add_run(label + " ")
    run.bold = True
    run.font.color.rgb = RGBColor.from_string("1F4E79")
    p.add_run(text)
    doc.add_paragraph()


def add_table(doc: Document, rows: list[list[str]], caption: str = "") -> None:
    if not rows:
        return
    if caption:
        p = doc.add_paragraph()
        p.add_run(caption).bold = True
    cols = max(len(r) for r in rows)
    table = doc.add_table(rows=len(rows), cols=cols)
    table.style = "Table Grid"
    for r_idx, row in enumerate(rows):
        for c_idx in range(cols):
            cell = table.cell(r_idx, c_idx)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            cell.text = row[c_idx] if c_idx < len(row) else ""
            set_cell_margins(cell)
            if r_idx == 0:
                set_cell_shading(cell, "D9EAF7")
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.space_after = Pt(0)
                if c_idx > 0 and len(cell.text) <= 12:
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in paragraph.runs:
                    run.font.name = "Arial"
                    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
                    run.font.size = Pt(8.4 if cols >= 5 else 9)
                    if r_idx == 0:
                        run.bold = True
    doc.add_paragraph()


def add_theme_image(
    doc: Document,
    theme: Theme,
    asset_dir: Path,
    image_mode: str,
    max_candidates: int,
    generated_fallback: bool,
) -> None:
    if image_mode == "off":
        return
    source_url = theme.source_url
    if theme.asset_path:
        asset = Path(theme.asset_path)
        method = "local"
    elif image_mode == "search":
        found, found_url, method = search_theme_image(theme, asset_dir, max_candidates=max_candidates)
        if found:
            asset = found
            source_url = found_url or theme.source_url
        elif generated_fallback:
            asset = generate_theme_card(theme, asset_dir)
            method = "generated-fallback"
        else:
            p = doc.add_paragraph()
            run = p.add_run(f"图片未插入：未找到与“{theme.title}”足够相关的可下载网页图片。")
            run.italic = True
            run.font.size = Pt(9)
            run.font.color.rgb = RGBColor.from_string("B45309")
            return
    else:
        asset = generate_theme_card(theme, asset_dir)
        method = "generated"
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    run.add_picture(str(asset), width=Inches(6.15))
    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if method == "image-search":
        source_label = "自动图片搜索来源"
    elif method == "source-page-og-image":
        source_label = "主题网页封面图来源"
    elif method == "local":
        source_label = "本地图片"
    elif method == "generated-fallback":
        source_label = "未找到合适网页图片，使用自动生成视觉卡"
    else:
        source_label = theme.source_label
    cap_run = cap.add_run(f"图：{theme.title}。{source_label}：{source_url}")
    cap_run.italic = True
    cap_run.font.size = Pt(8.5)
    cap_run.font.color.rgb = RGBColor.from_string("64748B")


def build_docx(
    blocks: list[Block],
    input_path: Path,
    out_path: Path,
    work_dir: Path,
    image_mode: str,
    max_image_candidates: int,
    generated_fallback: bool,
) -> None:
    title = first_title(blocks, input_path.stem)
    doc = Document()
    style_doc(doc)
    asset_dir = work_dir / "assets" / input_path.stem

    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title_p.add_run(title)
    run.bold = True
    run.font.size = Pt(22)
    run.font.color.rgb = RGBColor.from_string("1F4E79")

    add_lead(
        doc,
        "主结论",
        "蛋仔海外 UGC 应优先验证可传播的模板化派对体验：让普通玩家低成本做出有蛋仔味、可被好友转发、旁观者能看懂笑点的内容。",
    )

    doc.add_heading("执行摘要", level=1)
    add_table(
        doc,
        [
            ["问题", "判断", "产品动作"],
            ["先验证什么", "模板化派对体验的可消费下限", "先做追逐、淘汰、协作、整蛊、限时挑战等玩法骨架"],
            ["为什么重要", "UGC 价值来自内容供给、社交传播和创作者生态共同成立", "指标同时看有效游玩、组队邀请、分享、编辑器回访"],
            ["最大风险", "分发指标会被学习和利用，商业化会放大治理成本", "早期把收益机制放在信用、审核、反作弊稳定之后"],
            ["下一步", "用场景分发验证内容类型", "按好友房、直播、单人挑战、主题赛、创作者成长分别建指标"],
        ],
    )

    headings = [b.text for b in blocks if b.kind == "heading" and b.level in (2, 3)]
    doc.add_heading("章节导读", level=1)
    add_table(doc, [["章节", "本节回答的问题"]] + [[h, section_questions(h)] for h in headings])

    doc.add_heading("正文分析", level=1)
    inserted_themes: set[str] = set()
    current_heading = ""
    for block in blocks:
        if block.kind == "heading":
            if block.level == 1:
                continue
            current_heading = block.text
            doc.add_heading(block.text, level=min(block.level, 3))
            takeaway = section_takeaway(block.text)
            if takeaway:
                add_lead(doc, "本节判断", takeaway)
        elif block.kind == "paragraph":
            p = doc.add_paragraph(block.text)
            p.paragraph_format.space_after = Pt(7)
            theme = find_theme(block.text)
            if theme and theme.name not in inserted_themes:
                add_theme_image(
                    doc,
                    theme,
                    asset_dir,
                    image_mode=image_mode,
                    max_candidates=max_image_candidates,
                    generated_fallback=generated_fallback,
                )
                inserted_themes.add(theme.name)
        elif block.kind == "list":
            style = "List Number" if block.ordered else "List Bullet"
            for row in block.rows:
                doc.add_paragraph(row[0], style=style)
        elif block.kind == "table":
            add_table(doc, block.rows)

    doc.add_heading("来源与待核验事项", level=1)
    add_table(doc, [["事项", "来源", "链接", "用途"]] + SOURCES)

    doc.add_heading("指标口径建议", level=1)
    add_table(
        doc,
        [
            ["指标", "建议口径", "排除规则"],
            ["7 日有效游玩次数", "发布后 7 天内，单局时长超过最低有效阈值的游玩次数", "排除作者本人、测试账号、异常重复设备"],
            ["组队邀请数", "从地图页或局内触发并成功进入房间的邀请", "排除系统推荐自动拉起"],
            ["分享率", "分享行为人数 / 有效游玩人数", "分渠道区分站内、短视频、直播间"],
            ["编辑器 7 日回访率", "发布作品后 7 天内再次打开编辑器的创作者占比", "排除只进入未编辑的误触会话"],
            ["违规率", "被系统或人工确认违规的作品数 / 发布作品数", "分风险类型和创作者信用层级观察"],
        ],
    )

    doc.save(out_path)


def main() -> None:
    parser = argparse.ArgumentParser(description="Build a readable Word memo from Markdown with theme-aware images.")
    parser.add_argument("input", type=Path)
    parser.add_argument("--out-dir", type=Path, default=Path("outputs"))
    parser.add_argument("--work-dir", type=Path, default=Path("work/md_agent_v2"))
    parser.add_argument("--image-mode", choices=("search", "generated", "off"), default="search")
    parser.add_argument("--max-image-candidates", type=int, default=18)
    parser.add_argument("--allow-generated-fallback", action="store_true")
    parser.add_argument("--output-name", default="")
    args = parser.parse_args()
    args.out_dir.mkdir(parents=True, exist_ok=True)
    blocks = parse_markdown(args.input)
    out_name = args.output_name or f"{args.input.stem}-agent-v2.docx"
    out_path = args.out_dir / out_name
    build_docx(
        blocks,
        args.input,
        out_path,
        args.work_dir,
        image_mode=args.image_mode,
        max_image_candidates=args.max_image_candidates,
        generated_fallback=args.allow_generated_fallback,
    )
    print(out_path.resolve())


if __name__ == "__main__":
    main()
