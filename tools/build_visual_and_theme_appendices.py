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
OUT_DIR = ROOT / "outputs/visual-direction"
TMP = ROOT / "work/_split_appendix_thumbs"
IMG_EXTS = {".png", ".jpg", ".jpeg", ".webp"}


def p(rel: str) -> Path:
    return ROOT / rel


VISUAL_STYLES = [
    {
        "title": "高饱和塑胶玩具风 · 怪诞卡通",
        "anchor": "神奇数字马戏团",
        "slogan": "糖果色塑胶、圆润玩具比例和轻微失序感，在亲和外表下埋入轻微的怪诞。",
        "concept": "高饱和三维卡通；光滑塑胶质感；圆润玩具比例；夸张面部表情；干净边缘与舞台式明亮光。",
        "users": "13-22 岁互联网动画用户、短视频用户、偏好轻度怪诞和黑色幽默审美的用户。",
        "art": "该画风可概括为塑胶质感怪诞三维卡通。关键词是糖果色、玩具感、亮面材质、强表情、干净模型、轻微故障艺术元素的点缀。",
        "product": "适合角色表情、房间入口、传播图和活动包装。执行时应抽取材质、色彩和表情规则，减少马戏、小丑、帐篷等题材符号依赖。",
        "keywords": "高饱和三维卡通 / 塑胶玩具材质 / 可爱怪诞角色 / 亮面玩具渲染",
        "files": [
            "assets/image-search/image-search-神奇数字马戏团/01_tadc_1.png",
            "assets/image-search/image-search-神奇数字马戏团/02_tadc_2.png",
            "assets/image-search/image-search-神奇数字马戏团/03_tadc_3.png",
            "assets/image-search/image-search-神奇数字马戏团/04_tadc_4.png",
            "assets/image-search/style-reference-2026-06-10-expanded/01_glitch_toy_show/tadc_theme_04.png",
            "assets/image-search/style-reference-2026-06-10-expanded/01_glitch_toy_show/tadc_theme_07.png",
        ],
        "captions": [
            "圆润角色 + 亮面塑胶，怪诞感被包在可爱外壳里。",
            "糖果色舞台和高饱和灯光，第一眼足够亲和。",
            "暗部和故障感只做点缀，恐怖强度没有压过角色可爱。",
            "多人同框时仍然保持表情和角色轮廓清楚。",
            "舞台、角色、道具的边缘都很干净，适合缩略图传播。",
            "低粗糙度材质让画面像数字玩具，而非写实动画。",
        ],
        "representative": [0, 1, 2, 4],
    },
    {
        "title": "冷色金属 · 哥特动画风",
        "anchor": "无机杀手",
        "slogan": "冷色金属、霓虹眼部光效和尖锐姿态，为可爱角色注入青年动画式的危险气质。",
        "concept": "三维机械角色；金属与黑色材质；蓝紫冷光；剪影尖锐；眼部高亮；电影化逆光和雾气。",
        "users": "青少年动画社区、二创用户、短视频剧情剪辑用户。",
        "art": "美术风格定位为机械哥特三维动画。关键词是冷色金属、霓虹光感的瞳孔、尖爪/翅形轮廓、强逆光、黑色幽默表情。",
        "product": "适合怪物变体、表情动作、剧情短片和高阶皮肤。要控制攻击性和暗度，确保蛋仔原本的圆润特征仍然清晰可辨。",
        "keywords": "机械哥特三维动画 / 冷色金属材质 / 霓虹眼部光效 / 风格化机器人角色",
        "files": [
            "assets/image-search/image-search-无机杀手/02_murder_drones_2.png",
            "assets/image-search/image-search-无机杀手/03_murder_drones_3.png",
            "assets/image-search/image-search-无机杀手/04_murder_drones_4.png",
            "assets/image-search/image-search-无机杀手/05_murder_drones_5.png",
            "assets/image-search/style-reference-2026-06-10-expanded/19_anime_internet_surreal/murder_drones_theme_03.png",
            "assets/image-search/style-reference-2026-06-10-expanded/19_anime_internet_surreal/murder_drones_theme_04.png",
        ],
        "captions": [
            "冷色金属、紫色光源和破碎背景，建立机械哥特气质。",
            "小体型角色被强逆光包住，危险感来自姿态和光影。",
            "月光剪影强化敌人形体，适合提取怪物轮廓规则。",
            "角色关系和场景压迫比单纯怪物脸更有信息量。",
            "蓝紫逆光、雾气和高亮眼部，是这类风格的关键语法。",
            "尖锐翅形剪影和高对比光影，能拉高青年感。",
        ],
        "representative": [0, 1, 4, 5],
    },
    {
        "title": "积木颗粒塑胶玩具风",
        "anchor": "乐高大电影 / 乐高积木传说",
        "slogan": "硬边塑料、标准颗粒和模块边界，使整个世界自然呈现出可拆解、可拼搭的观感。",
        "concept": "标准化积木比例；硬边塑料材质；组件网格清晰；低复杂材质；场景像实体玩具套装。",
        "users": "家庭用户、入门创作者、建造收集玩家。",
        "art": "美术风格定位为颗粒化塑胶玩具风。关键词是拼装边界、凸点结构、实体玩具尺度、干净材质、可替换组件。",
        "product": "适合编辑器组件库、房间模板、主题资产包和创作者教学。若要面向青年用户，可加入规则反差、合作挑战与怪诞事件来增强吸引力。",
        "keywords": "积木玩具风 / 塑胶模块化环境 / 凸点积木 / 玩具尺度渲染",
        "files": [
            "assets/image-search/style-reference-2026-06-10-expanded/02_lego_toy_adventure/lego_movie_theme_01.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/02_lego_toy_adventure/lego_bricktales_extra_01.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/02_lego_toy_adventure/lego_builders_journey_01.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/02_lego_toy_adventure/lego_2k_drive_extra_02.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/02_lego_toy_adventure/lego_movie_theme_04.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/02_lego_toy_adventure/lego_bricktales_extra_04.jpg",
        ],
        "captions": [
            "角色、载具和场景都像实体玩具套装，组件边界清楚。",
            "俯视角能看出模块化地块，适合编辑器资产拆解。",
            "低复杂材质和标准化块面，让创作者更容易复刻。",
            "玩法场景仍保留颗粒塑料质感，不只是静态摆件。",
            "城市级场景也能保持积木颗粒规则。",
            "绿色地块和拼装边界适合做主题资产包参考。",
        ],
        "representative": [0, 1, 2, 3],
    },
    {
        "title": "半写实青年虚拟形象卡通风",
        "anchor": "堡垒之夜 / 堡垒之夜虚幻编辑器",
        "slogan": "在真实头身比的基础上降低写实程度，加潮流服装和事件光效，塑造青年用户的社交身份感。",
        "concept": "半写实卡通比例；材质完成度高；服装层级清晰；动作姿态英雄化；活动场景光效强。",
        "users": "13-26 岁社交竞技用户、虚拟形象付费用户、创作者岛屿浏览用户。",
        "art": "美术风格定位为青年化半写实虚拟形象卡通风。关键词是真人比例、装备层级、潮流服装、电影化活动光、海报式姿态。",
        "product": "适合研究虚拟形象付费、活动包装和用户生成内容发现页。蛋仔可借鉴年龄感、服装层级和场景展示强度，同时保留蛋仔圆润的标志性辨识度。",
        "keywords": "半写实风格化虚拟形象 / 青年社交虚拟形象 / 堡垒之夜式角色 / 活动光效",
        "files": [
            "assets/image-search/style-reference-2026-06-10/05_youth_stylized_competitive/fortnite_uefn.jpg",
            "assets/image-search/split-reference-2026-06-13/fortnite_style/fortnite_festival_gameplay_01.jpg",
            "assets/image-search/split-reference-2026-06-13/fortnite_style/fortnite_festival_stage_01.jpg",
            "assets/image-search/split-reference-2026-06-13/fortnite_style/fortnite_lego_uefn_build_01.jpg",
            "assets/image-search/split-reference-2026-06-13/fortnite_style/fortnite_lego_uefn_obstacle_01.jpg",
        ],
        "captions": [
            "半写实比例、装备层级和英雄姿态，承担青年虚拟形象展示。",
            "音乐舞台把虚拟形象、界面和活动光效放在同一张图里。",
            "演出场景说明堡垒之夜的社交活动包装能力。",
            "堡垒之夜虚幻编辑器场景图更偏创作生态，适合观察岛屿展示包装。",
            "建造空间能补充用户生成内容环境展示，但不能替代角色证据。",
        ],
        "representative": [0, 1, 2, 3],
    },
    {
        "title": "强剪影 · 移动端商业卡通风格",
        "anchor": "荒野乱斗 / 皇室战争 / 爆裂小队",
        "slogan": "大头身、强剪影和高明度色块，确保小屏幕上的第一眼可读性。",
        "concept": "大头身角色；强外轮廓；阵营色清晰；技能图标化；界面层级干净；奖励反馈强。",
        "users": "移动端大盘、轻竞技、轻策略、短局用户。",
        "art": "该画风可概括为移动端商业卡通风。关键词是强剪影、干净材质、夸张表情、色块分区、图标化战斗反馈。",
        "product": "适合怪物首帧、道具识别、危险提示、缩略图和活动页信息层级。重点参考可读性和商业化效率。",
        "keywords": "移动端卡通可读性 / 强剪影 / 高识别角色 / 超级细胞式美术",
        "files": [
            "assets/image-search/style-reference-2026-06-10-expanded/14_western_mobile_cartoon_clarity/brawl_stars_official_01.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/14_western_mobile_cartoon_clarity/brawl_stars_official_04.webp",
            "assets/image-search/style-reference-2026-06-10-expanded/14_western_mobile_cartoon_clarity/brawl_stars_official_06.webp",
            "assets/image-search/style-reference-2026-06-10-expanded/14_western_mobile_cartoon_clarity/clash_royale_gameplay_02.png",
            "assets/image-search/style-reference-2026-06-10-expanded/14_western_mobile_cartoon_clarity/clash_royale_official_04.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/14_western_mobile_cartoon_clarity/squad_busters_01.jpg",
        ],
        "captions": [
            "角色轮廓和表情在小图里仍然清楚。",
            "强色块和大动作让技能感一眼成立。",
            "角色体型夸张，适合移动端快速识别。",
            "竖屏战斗界面显示信息层级和操作反馈。",
            "卡牌阵列强调角色商业化和收集展示。",
            "多人阵容统一在同一套大头身商业卡通规则下。",
        ],
        "representative": [0, 1, 2, 3],
    },
    {
        "title": "高对比涂鸦贴纸卡通风",
        "anchor": "完美音浪 / 喷射战士相邻参考 / 日落过载",
        "slogan": "粗描边、喷漆色块和贴纸界面，让整体视觉更贴近张扬的青年表达方式。",
        "concept": "粗描边；高对比撞色；喷漆和贴纸图形；节奏特效；平面界面叠层；动作线强。",
        "users": "15-26 岁音乐、潮流、短视频和动作表达用户。",
        "art": "该画风可概括为街头贴纸卡通风。关键词是涂鸦字形、贴纸边框、霓虹色块、漫画速度线、强姿态。",
        "product": "适合赛季视觉、高阶皮肤、活动页、音乐玩法和创作者封面。需要控制图形密度，避免削弱整体亲和力以及移动端的信息识别度。",
        "keywords": "涂鸦贴纸卡通 / 粗描边 / 高对比青年美术 / 贴纸界面",
        "files": [
            "assets/image-search/style-reference-2026-06-10-expanded/11_youth_graffiti_horror_comedy/hifi_rush_theme_01.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/11_youth_graffiti_horror_comedy/hifi_rush_theme_02.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/11_youth_graffiti_horror_comedy/hifi_rush_theme_04.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/11_youth_graffiti_horror_comedy/sunset_overdrive_extra_03.jpg",
            "assets/image-search/style-reference-2026-06-10/05_youth_stylized_competitive/splatoon.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/11_youth_graffiti_horror_comedy/jet_set_radio_01.jpg",
        ],
        "captions": [
            "动作线、强光效和粗描边，让战斗像动态海报。",
            "暖色舞台和夸张姿态，适合活动主视觉。",
            "城市空间的高饱和图形能支撑青年化场景。",
            "贴纸式界面和分数反馈增强短视频感。",
            "涂鸦和墨水对抗提供非血腥竞技表达。",
            "街头运动姿态比纯卡通更有年龄感。",
        ],
        "representative": [0, 1, 2, 3],
    },
]


CONTENT_THEMES = [
    {
        "title": "失控规则宇宙",
        "anchor": "神奇数字马戏团 / 游戏宇宙",
        "slogan": "玩家进入一个表面明亮、规则清晰的异世界，但底层规则随时可能崩溃或被改写。",
        "concept": "核心概念围绕规则失控的异世界展开，包括虚拟空间、游戏宇宙、主持感非玩家角色、异常任务、失败惩罚和可截屏表情。",
        "users": "适合青少年、动画社区、表情包用户和偏好轻度怪诞表达的人；门槛低，传播效率高。",
        "art": "一张好的参考图应能呈现舞台氛围、角色对异常的反应，而非只是角色静态站立。",
        "product": "适合主宣传题材、活动房间和创作者挑战。互联网动画式的怪诞感可作为传播视觉的补充，规则失控才是更适合游戏化的核心。",
        "image_note": "代表图优先选择能同时看到舞台空间、角色反应和异常规则的画面。",
        "keywords": "失控规则宇宙 / 电子游戏世界 / 明亮异世界 / 怪诞任务",
        "files": [
            "assets/image-search/image-search-神奇数字马戏团/01_tadc_1.png",
            "assets/image-search/style-reference-2026-06-10-expanded/01_glitch_toy_show/tadc_theme_04.png",
            "assets/image-search/style-reference-2026-06-10-expanded/20_family_friendly_monster_movie/digital_circus_monster_comedy_01.png",
            "assets/image-search/image-search-神奇数字马戏团/02_tadc_2.png",
            "assets/image-search/image-search-神奇数字马戏团/03_tadc_3.png",
            "assets/image-search/gameoverse-conclusion/gameoverse_poster_official.png",
            "assets/image-search/gameoverse-conclusion/gameoverse_bg_official.png",
            "assets/image-search/gameoverse-conclusion/gameoverse_character_official.png",
        ],
        "captions": [
            "角色、房间和异常节目感同时成立，是这一主题的核心。",
            "多人同框和舞台灯光支撑短视频传播。",
            "角色群像适合作为用户生成内容房间封面参考。",
            "彩色空间要服务规则异常，不能只做可爱舞台。",
            "表情和动作幅度决定玩家是否愿意截图分享。",
        ],
        "representative": [0, 1, 2, 3],
    },
    {
        "title": "社交虚拟形象游乐场",
        "anchor": "娱乐室 / 迪士尼梦幻星谷 / 塔楼联合",
        "slogan": "让用户生成内容房间成为好友关系、身份装扮和轻创作的展示空间。",
        "concept": "核心概念围绕社交展示空间展开，包括大厅、好友房、换装、手势互动、小游戏与玩家主页等。",
        "users": "目标用户：社交型玩家、装扮付费用户、轻度创作玩家、女性向虚拟形象用户。",
        "art": "画面应突出明亮的公共空间、角色同框的社交感、清晰的活动入口，以及可供展示的房间背景。",
        "product": "适合大厅、创作者主页、好友挑战和装扮商业化；需要给每个空间明确可玩目标。",
        "image_note": "代表图优先选择角色同框、公共空间和可展示房间背景同时成立的画面。",
        "keywords": "社交虚拟形象游乐场 / 好友聚会游戏 / 换装房间 / 创作者空间",
        "files": [
            "assets/image-search/style-reference-2026-06-10-expanded/09_social_avatar_playground/rec_room_theme_01.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/09_social_avatar_playground/rec_room_theme_03.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/09_social_avatar_playground/dreamlight_avatar_extra_01.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/09_social_avatar_playground/tower_unite_extra_02.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/10_fashion_toy_avatar/sims_avatar_extra_01.jpg",
        ],
        "captions": [
            "公共空间和角色同框说明社交入口。",
            "好友动作与轻玩法比静态大厅更有参考价值。",
            "角色装扮、场景和非玩家角色关系能带出身份展示。",
            "保龄球馆提供清晰的线下社交空间隐喻。",
            "家庭式室内场景可参考装扮展示和好友参观。",
        ],
        "representative": [0, 1, 2, 3],
    },
    {
        "title": "布偶吉祥物微恐 + 失控主题乐园",
        "anchor": "玩具熊的五夜后宫 / 波比的游戏时间 / 班班幼儿园",
        "slogan": "当熟悉的游乐设施突然变得危险，玩家能立刻理解追逐与逃生的目标。",
        "concept": "核心概念围绕失控娱乐设施展开，包括吉祥物、玩具厂、员工通道、主题馆、维修区和舞台设施。",
        "users": "目标用户：13-20 岁轻恐怖用户、好友局玩家、反应视频用户。",
        "art": "画面应清楚呈现布偶怪物、玩具设施、彩色标识、暗处通道和追逐启动点。",
        "product": "适合首领房、主题季、怪物皮肤和用户生成内容房间模板；题材拥挤，需要蛋仔式合作和整蛊机制。",
        "image_note": "代表图优先选择带有场景设施、危险来源和逃生路线暗示的画面。",
        "keywords": "吉祥物微恐 / 玩具工厂 / 失控主题乐园 / 布偶怪物",
        "files": [
            "assets/image-search/style-reference-2026-06-10-expanded/04_plush_mascot_comedy_horror/fnaf_security_breach_03.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/04_plush_mascot_comedy_horror/fnaf2_extra_02.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/05_theme_park_gone_wrong/poppy_theme_01.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/05_theme_park_gone_wrong/poppy_chapter3_extra_02.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/05_theme_park_gone_wrong/garten_extra_02.jpg",
        ],
        "captions": [
            "明亮走廊里的异常角色，适合作为低门槛微恐入口。",
            "监控画面提供紧张感，但可读性偏弱，适合少量参考。",
            "玩具厂舞台让玩家快速理解地点和危险。",
            "手掌界面、通道和暗处说明追逐/解谜目标。",
            "彩色墙绘和怪物位置能支撑移动端首帧理解。",
        ],
        "representative": [0, 1, 2, 3],
    },
    {
        "title": "阈限空间",
        "anchor": "后室 / 超阈限空间",
        "slogan": "空旷、重复且方向感失衡的空间，能营造更深层、更沉浸的心理压迫感。",
        "concept": "核心概念围绕现实空间的陌生化展开，包括酒店走廊、空商场、泳池房间、学校、办公室和尺度错位。",
        "users": "目标用户：17-26 岁规则怪谈、都市传说、电脑和主机恐怖用户。",
        "art": "画面应突出荧光灯、长走廊、门牌、空房间、重复结构和低饱和色。",
        "product": "适合中后期房间池和首领前压力段；移动端要保证亮度和路径识别。",
        "image_note": "代表图优先选择空间重复、路径不确定但仍能看清方向的画面。",
        "keywords": "阈限空间 / 后室 / 空商场 / 酒店走廊 / 超阈限空间",
        "files": [
            "assets/image-search/style-reference-2026-06-10-expanded/07_liminal_mall_hotel_school/escape_backrooms_01.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/07_liminal_mall_hotel_school/pools_extra_02.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/07_liminal_mall_hotel_school/superliminal_extra_01.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/07_liminal_mall_hotel_school/superliminal_extra_02.jpg",
        ],
        "captions": [
            "空房间和重复墙面制造方向感不稳定。",
            "泳池空间保留现实感，心理压力来自空旷和重复。",
            "酒店走廊更适合移动端路径识别。",
            "家具和尺度错位让主题更轻，也更适合蛋仔调性。",
        ],
        "representative": [0, 1, 2, 3],
    },
    {
        "title": "明亮微恐房间",
        "anchor": "门 / 丹迪的世界 / 你好邻居",
        "slogan": "将惊吓元素埋入明亮的日常空间中，让大众用户有勇气点开第一局。",
        "concept": "核心概念围绕低门槛微恐展开，包括门房推进、邻里住宅、合作任务、轻追逐和低强度惊吓。",
        "users": "目标用户：移动端大盘、好友局玩家、罗布乐思微恐受众。",
        "art": "画面应突出暖光走廊、彩色房间、门、遮挡、明确逃跑路线，以及弱界面标识的场景预览图。",
        "product": "适合新手房、好友挑战和用户生成内容模板；可借鉴门的开门推进结构，再结合丹迪的世界的合作任务设计。",
        "image_note": "代表图优先选择亮度足够、路线清楚、惊吓来源可被快速识别的画面。",
        "keywords": "罗布乐思门 / 丹迪的世界 / 明亮微恐房间 / 合作微恐",
        "files": [
            "assets/image-search/style-reference-2026-06-10-expanded/12_bright_micro_horror_rooms/doors_hotel_corridor_01.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/12_bright_micro_horror_rooms/doors_hotel_corridor_04.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/20_family_friendly_monster_movie/dandy_monster_cast_01.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/12_bright_micro_horror_rooms/hello_neighbor_theme_02.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/12_bright_micro_horror_rooms/garten_room_extra_02.jpg",
        ],
        "captions": [
            "门房推进和走廊怪物是一眼能懂的微恐结构。",
            "酒店走廊提供更强的空间纵深和追逐预期。",
            "丹迪的世界更像合作任务与角色反差参考。",
            "邻里住宅把惊吓降到大盘用户能接受的强度。",
            "明亮房间里的怪物比纯黑暗场景更适合移动端。",
        ],
        "representative": [0, 1, 2, 3],
    },
    {
        "title": "可爱暗黑童话",
        "anchor": "小小梦魇 / 咩咩启示录",
        "slogan": "小角色进入巨大危险世界，在情绪体验上提供更高品质的紧张感与沉浸感。",
        "concept": "核心概念围绕小角色与巨大危险世界的反差展开，包括暗黑童话、巨大家具、弱小角色、首领压迫和仪式空间。",
        "users": "目标用户：17-26 岁审美型玩家、电脑和主机恐怖用户。",
        "art": "画面应突出低机位、大比例场景、强光影、暗色童话和细节材质。",
        "product": "适合高强度房、首领房和宣发高光；出现频率需克制，以免劝退大众用户。",
        "image_note": "代表图优先选择低机位、尺度压迫和童话道具同时成立的画面。",
        "keywords": "可爱暗黑童话 / 小小梦魇 / 绘本恐怖 / 小体型主角",
        "files": [
            "assets/image-search/style-reference-2026-06-10-expanded/18_cute_dark_fantasy/little_nightmares_theme_01.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/18_cute_dark_fantasy/little_nightmares_theme_03.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/18_cute_dark_fantasy/cult_of_the_lamb_02.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/18_cute_dark_fantasy/tandem_extra_02.jpg",
        ],
        "captions": [
            "小角色和巨大暗部构成压迫关系。",
            "家具体量和低机位能迅速建立危险世界。",
            "童话仪式感适合首领房和高光宣传图。",
            "暗色森林和童话道具提供更高质感上限。",
        ],
        "representative": [0, 1, 2, 3],
    },
    {
        "title": "音乐演出与节奏派对",
        "anchor": "完美音浪 / 塔楼联合 / 娱乐室",
        "slogan": "让用户生成内容从闯关扩展到演出、打歌、舞台和好友围观。",
        "concept": "核心概念围绕可围观的表演空间展开，包括舞台、节奏挑战、乐队、灯光秀、观众席和表演房。",
        "users": "目标用户：青年音乐用户、短视频用户、社交围观用户。",
        "art": "画面应突出舞台灯、节奏特效、霓虹、表演动作和分数反馈。",
        "product": "适合非恐怖活动季、用户生成内容表演房、创作者赛和虚拟形象动作售卖。",
        "image_note": "代表图优先选择舞台、角色表演和观众或好友围观关系清楚的画面。",
        "keywords": "音乐派对用户生成内容 / 节奏房间 / 演唱会舞台 / 社交表演",
        "files": [
            "assets/image-search/split-reference-2026-06-13/fortnite_style/fortnite_festival_stage_01.jpg",
            "assets/image-search/split-reference-2026-06-13/fortnite_style/fortnite_festival_jam_stage_01.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/11_youth_graffiti_horror_comedy/hifi_rush_theme_01.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/11_youth_graffiti_horror_comedy/hifi_rush_theme_04.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/09_social_avatar_playground/tower_unite_extra_02.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/09_social_avatar_playground/rec_room_theme_03.jpg",
        ],
        "captions": [
            "舞台、灯光和多人表演构成明确活动空间。",
            "即兴合奏场景更接近好友围观和共同演奏。",
            "节奏动作能把演出主题转成可玩反馈。",
            "城市舞台和大装置适合赛季活动视觉。",
            "保龄球馆可作为线下娱乐空间的补充参考。",
            "娱乐室展示了低门槛好友表演与围观。",
        ],
        "representative": [0, 1, 2, 3],
    },
    {
        "title": "潮流摄影棚与虚拟衣橱",
        "anchor": "迪士尼梦幻星谷 / 模拟人生 / 时尚梦想家",
        "slogan": "房间像拍照棚和衣橱，玩家来这里展示穿搭、姿态和社交身份。",
        "concept": "核心概念围绕穿搭展示和拍照动机展开，包括换装镜头、摄影棚、衣橱房、主题套装、好友参观与拍照任务。",
        "users": "适合虚拟形象付费用户、女性向社交用户和喜欢晒图的玩家。",
        "art": "画面需要看到服装层级、角色姿态和展示空间；仅有单独的界面截图不足以说明问题，需要完整的展示场景。",
        "product": "适合皮肤、表情、动作、装饰件和创作者身份页。关键是让穿搭和用户生成内容房间互相导流。",
        "image_note": "代表图优先选择角色穿搭、姿态和可拍照空间同时清楚的画面。",
        "keywords": "潮流摄影棚用户生成内容 / 虚拟衣橱 / 虚拟形象拍照房 / 穿搭展示",
        "files": [
            "assets/image-search/style-reference-2026-06-10-expanded/10_fashion_toy_avatar/dreamlight_fashion_extra_01.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/10_fashion_toy_avatar/dreamlight_fashion_extra_03.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/10_fashion_toy_avatar/sims_avatar_extra_01.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/10_fashion_toy_avatar/style_dreamer_01.jpg",
        ],
        "captions": [
            "角色、服装和场景同框，比纯衣柜界面更适合正文展示。",
            "衣柜界面可以说明系统能力，但不宜作为唯一证据。",
            "家庭合照强化社交展示和身份表达。",
            "拍照式构图适合观察用户分享动机。",
        ],
        "representative": [0, 1, 2, 3],
    },
    {
        "title": "电视闯关综艺 / 荒诞竞技秀",
        "anchor": "糖豆人 / 绊倒的家伙 / 蛋仔派对",
        "slogan": "把障碍竞速包装成节目现场：观众能看懂，玩家愿意反复整活。",
        "concept": "核心概念围绕节目化闯关展开，包括闯关舞台、淘汰赛制、软体障碍、节目惩罚、队伍对抗和胜利秀。",
        "users": "目标用户：大盘派对玩家、好友局玩家、直播整活用户、短视频围观用户。",
        "art": "画面应突出高亮赛道、巨型机关、节目舞台、软体角色、夸张失败反馈和明确终点。",
        "product": "适合非恐怖大盘内容池、创作者挑战赛和运营活动。它可以承接蛋仔派对基因，也能和微恐内容形成强弱节奏交替。",
        "image_note": "代表图优先选择赛道、机关、角色受挫和终点目标一眼可读的画面。",
        "keywords": "电视综艺闯关 / 荒诞竞技秀 / 水上闯关式挑战 / 用户生成内容派对舞台",
        "files": [
            "assets/image-search/style-reference-2026-06-10/04_party_avatar/fall_guys_source.png",
            "assets/image-search/style-reference-2026-06-10/04_party_avatar/stumble_guys.jpg",
            "assets/image-search/style-reference-2026-06-10/04_party_avatar/party_animals.jpg",
            "assets/image-search/style-reference-2026-06-10/04_party_avatar/eggy_source.png",
        ],
        "captions": [
            "赛道、角色和障碍一眼可读，适合节目闯关主题。",
            "绊倒的家伙图有标识干扰，但能说明综艺式混乱场面。",
            "动物派对这张标识占比偏高，后续应替换成实机场景。",
            "蛋仔派对图适合对照自身派对基因。",
        ],
        "representative": [0, 1, 2, 3],
    },
    {
        "title": "生活小镇与轻经营",
        "anchor": "迪士尼梦幻星谷 / 菲伊农场 / 模拟人生",
        "slogan": "用轻目标和日常空间给用户生成内容提供低压力长尾内容。",
        "concept": "核心概念围绕低压力长期经营展开，包括小镇、家园、种植、家具、邻里、拍照和轻任务。",
        "users": "目标用户：放松型玩家、女性用户、收集装饰用户、长期留存用户。",
        "art": "画面应突出暖色户外、家屋室内、角色生活动作、装饰物和任务点。",
        "product": "适合非恐怖长期内容池、装饰商业化和创作者房间展示；需要轻量目标推动游玩。",
        "image_note": "代表图优先选择生活动作、家园空间和轻任务目标同时可见的画面。",
        "keywords": "舒适小镇用户生成内容 / 生活模拟房间 / 家园装饰 / 种田社交",
        "files": [
            "assets/image-search/style-reference-2026-06-10-expanded/10_fashion_toy_avatar/fae_farm_avatar_extra_01.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/10_fashion_toy_avatar/fae_farm_avatar_extra_02.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/10_fashion_toy_avatar/sims_avatar_extra_02.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/09_social_avatar_playground/dreamlight_avatar_extra_03.jpg",
        ],
        "captions": [
            "种植和家园任务提供低压力长期目标。",
            "室内生活动作适合观察日常空间玩法。",
            "房屋结构和装饰布局说明玩家可展示的资产。",
            "角色、场景和任务点共同支撑轻经营主题。",
        ],
        "representative": [0, 1, 2, 3],
    },
    {
        "title": "机关工坊与迷宫实验室",
        "anchor": "宝藏世界 / 泰拉瑞亚 / 杀戮尖塔",
        "slogan": "玩家进入一座由创作者精心设计的机关房间，路线选择与潜在风险即是核心内容。",
        "concept": "核心概念围绕创作者设计的机关房展开，包括工坊房间、机关组合、分岔路线、奖励节点、陷阱测试和创作者署名。",
        "users": "适合中重度创作者、策略玩家和喜欢组队讨论路线的用户。",
        "art": "画面需要看到房间结构、机关触发点和路线选择；纯系统界面应仅作为辅助示意，避免用作主图。",
        "product": "适合进阶用户生成内容、肉鸽房间池和创作者素材包。需要提供模板降低制作门槛。",
        "image_note": "代表图优先选择房间结构、机关触发点和路线选择同时清楚的画面。",
        "keywords": "机关工坊 / 迷宫实验室 / 模块化陷阱房 / 创作者挑战",
        "files": [
            "assets/image-search/style-reference-2026-06-10-expanded/16_modular_room_kit/trove_extra_01.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/16_modular_room_kit/terraria_room_building_01.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/16_modular_room_kit/creativerse_01.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/16_modular_room_kit/trove_extra_02.jpg",
            "assets/image-search/style-reference-2026-06-10-expanded/17_rogue_room_selection_ui/slay_the_spire_theme_01.jpg",
        ],
        "captions": [
            "模块房间和机关感比单纯路线界面更适合主题正文。",
            "泰拉瑞亚房屋结构能说明创作者搭建和路线组织。",
            "体素空间有工坊感，可参考机关房外观。",
            "探索场景比纯卡牌界面更接近玩家进入的内容世界。",
            "路线界面可作为机制补充，不应成为主题主图。",
        ],
        "representative": [0, 1, 2, 3],
    },
    {
        "title": "建议收束：主推失控规则宇宙",
        "anchor": "游戏宇宙 / 神奇数字马戏团",
        "slogan": "各主题都能做，主轴建议收在失控规则宇宙：它同时解决世界观、玩法规则和创作者供给。",
        "concept": "企划可以先由官方建立 6 名长期角色，再让它们进入不同游戏宇宙冒险。官方负责角色关系、主线悬念和基础规则；玩家负责扩展各个宇宙里的关卡、怪物、任务和结局。",
        "users": "这类内容符合欧美青年近年的互联网动画消费习惯。神奇数字马戏团、游戏宇宙的共同点都在于：角色关系可追，世界观可猜，规则会反转，粉丝有持续二创空间。",
        "art": "视觉上需要先抓住角色，再交代规则。参考传说之下和神奇数字马戏团：角色不多，但辨识度强，性格关系清楚，后续每进入一个新世界都能带出新的冲突。",
        "product": "这个方向更适合蛋仔长期做。规则失控可以直接转成关卡目标、失败惩罚、合作任务和创作者模板；多宇宙结构也能容纳冒险、喜剧、竞速、解谜、追逐和社交整活。相比单一微恐题材，它的内容寿命更长，创作者可接的题也更多。",
        "field_images": {
            "concept": [
                "assets/image-search/role-cast/undertale_cast_reference.png",
                "assets/image-search/role-cast/digital_circus_cast_reference.png",
            ]
        },
        "image_note": "代表图重点看两件事：角色群像是否能长期被记住，以及世界规则是否能支撑不断扩写。",
        "keywords": "失控规则宇宙 / 游戏宇宙 / 官方角色冒险 / 多世界用户生成内容",
        "files": [
            "assets/image-search/gameoverse-conclusion/gameoverse_poster_official.png",
            "assets/image-search/gameoverse-conclusion/gameoverse_bg_official.png",
            "assets/image-search/gameoverse-conclusion/gameoverse_character_official.png",
            "assets/image-search/image-search-神奇数字马戏团/01_tadc_1.png",
            "assets/image-search/style-reference-2026-06-10-expanded/01_glitch_toy_show/tadc_theme_04.png",
            "assets/image-search/image-search-神奇数字马戏团/02_tadc_2.png",
        ],
        "captions": [
            "游戏宇宙官方海报能看到多角色、多敌人和多世界扩展潜力。",
            "游戏宇宙场景参考补充电子游戏世界的空间感。",
            "游戏宇宙角色参考说明明亮主角和危机宇宙可以并存。",
            "神奇数字马戏团提供被困异世界和规则异化的角色入口。",
            "舞台式空间适合转译为官方角色进入各类宇宙的冒险入口。",
            "角色反应和异常规则适合作为创作者房间的任务触发点。",
        ],
        "representative": [0, 1, 2, 3],
    },
]


def existing_files(items: list[str]) -> list[Path]:
    return [p(x) for x in items if p(x).exists()]


def representative_files(section: dict[str, object]) -> list[Path]:
    files = existing_files(section["files"])
    return [files[i] for i in section.get("representative", []) if i < len(files)]


def make_thumb(src: Path, max_w: int = 1000, max_h: int = 720) -> Path:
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
    para = doc.add_paragraph()
    set_font(para.add_run(f"{label}："), 9.4, True, (31, 77, 120))
    set_font(para.add_run(text), 9.4, False, (39, 49, 61))


def html_doc(
    title: str,
    subtitle: str,
    sections: list[dict[str, object]],
    out: Path,
    labels: list[tuple[str, str]] | None = None,
    intro: str | None = None,
) -> None:
    css = """
:root{--ink:#17202a;--muted:#5f6b7a;--line:#d9dee7;--bg:#f6f7f9;--card:#fff;--accent:#315f86}
*{box-sizing:border-box}body{margin:0;font-family:"Microsoft YaHei",Arial,sans-serif;color:var(--ink);background:var(--bg);line-height:1.55}
header{padding:40px 56px 24px;background:#111827;color:#fff}h1{margin:0 0 10px;font-size:30px}.sub{color:#cbd5e1;max-width:980px}
nav{position:sticky;top:0;background:#fff;border-bottom:1px solid var(--line);padding:10px 40px;z-index:5;display:flex;gap:10px;flex-wrap:wrap}.navlink{font-size:12px;color:#244d70;text-decoration:none;border:1px solid #d5e2ec;border-radius:14px;padding:4px 9px;background:#f8fbfd}
main{padding:24px 34px 52px;max-width:1560px;margin:auto}.intro{background:#fff;border:1px solid var(--line);border-radius:10px;padding:16px 20px;margin:0 0 18px;color:#27313d;font-size:15px}.style{background:var(--card);border:1px solid var(--line);border-radius:10px;margin:0 0 20px;padding:20px;box-shadow:0 1px 2px rgba(0,0,0,.04)}
.head{display:flex;justify-content:space-between;gap:16px;align-items:flex-start;flex-wrap:wrap}.style h2{margin:0 0 8px;font-size:24px;color:#163d5a}.tag{font-size:12px;background:#eef5fa;color:#244d70;border-radius:14px;padding:4px 9px;border:1px solid #d5e2ec}.slogan{font-size:18px;font-weight:700;margin:8px 0 14px;color:#111827}
.info{display:grid;grid-template-columns:repeat(2,minmax(260px,1fr));gap:10px;margin:12px 0 14px}.box{border-left:3px solid var(--accent);padding:2px 0 2px 10px}.box h3{margin:0 0 4px;font-size:13px;color:#244d70}.box p{margin:0;color:#27313d;font-size:14px}.inline-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:8px;margin-top:10px}.inline-grid img{width:100%;height:126px;object-fit:cover;border:1px solid #e2e8f0;border-radius:6px;background:#f8fafc}.image-note{font-size:13px;color:#334155;background:#f8fafc;border:1px solid #e2e8f0;border-radius:6px;padding:8px 10px;margin:2px 0 8px}.keys{font-size:12px;color:#5f6b7a;margin:6px 0 12px}
.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(250px,1fr));gap:8px}.thumb{background:#f8fafc;border:1px solid #e2e8f0;border-radius:6px;overflow:hidden;margin:0}.thumb img{width:100%;height:205px;object-fit:cover;display:block}
@media(max-width:900px){header{padding:28px 24px}main{padding:16px}.info{grid-template-columns:1fr}.grid{grid-template-columns:repeat(auto-fill,minmax(160px,1fr));gap:6px}.thumb img{height:150px}}
"""
    parts = [f'<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><title>{html.escape(title)}</title><style>{css}</style></head><body>']
    parts.append(f"<header><h1>{html.escape(title)}</h1><div class=\"sub\">{html.escape(subtitle)}</div></header><nav>")
    for i, section in enumerate(sections, 1):
        parts.append(f'<a class="navlink" href="#s{i:02d}">{i:02d} {html.escape(str(section["title"]))}</a>')
    parts.append("</nav><main>")
    if intro:
        parts.append(f'<div class="intro">{html.escape(intro)}</div>')
    for i, section in enumerate(sections, 1):
        files = existing_files(section["files"])
        parts.append(f'<section class="style" id="s{i:02d}"><div class="head"><h2>{i:02d}. {html.escape(str(section["title"]))}</h2><span class="tag">主题参考：{html.escape(str(section["anchor"]))}</span></div>')
        parts.append(f'<div class="slogan">{html.escape(str(section["slogan"]))}</div><div class="info">')
        for label, key in labels or [("关键词概念", "concept"), ("目标用户", "users"), ("美术描述", "art"), ("蛋仔适配方向", "product")]:
            box = f'<div class="box"><h3>{label}</h3><p>{html.escape(str(section[key]))}</p>'
            field_images = section.get("field_images", {})
            if isinstance(field_images, dict) and key in field_images:
                box += '<div class="inline-grid">'
                for inline in existing_files(field_images[key]):
                    rel = os.path.relpath(inline, out.parent).replace("\\", "/")
                    box += f'<img src="{html.escape(rel)}" alt="角色参考图">'
                box += '</div>'
            box += '</div>'
            parts.append(box)
        if "image_note" in section:
            parts.append(f'</div><div class="image-note">画面方向：{html.escape(str(section["image_note"]))}</div><div class="keys">搜索关键词：{html.escape(str(section["keywords"]))} ｜ 图片数：{len(files)}</div><div class="grid">')
        else:
            parts.append(f'</div><div class="keys">搜索关键词：{html.escape(str(section["keywords"]))} ｜ 图片数：{len(files)}</div><div class="grid">')
        for img in files:
            rel = os.path.relpath(img, out.parent).replace("\\", "/")
            parts.append(f'<figure class="thumb"><img src="{html.escape(rel)}" alt="参考图"></figure>')
        parts.append("</div></section>")
    parts.append("</main></body></html>")
    out.write_text("\n".join(parts), encoding="utf-8")


def docx_doc(
    title: str,
    subtitle: str,
    sections: list[dict[str, object]],
    out: Path,
    labels: list[tuple[str, str]] | None = None,
) -> None:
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

    para = doc.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(para.add_run(title), 22, True, (23, 32, 42))
    para = doc.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(para.add_run(subtitle), 10, False, (95, 107, 122))
    doc.add_paragraph("使用说明", style="Heading 1")
    doc.add_paragraph("本附录用于内部讨论。图片作为研究参考，公开使用前需重新确认授权。代表图按标识占比低、带场景、能说明视觉或玩法信息的标准筛选。")
    doc.add_paragraph("目录", style="Heading 1")
    for i, section in enumerate(sections, 1):
        add_label_para(doc, f"{i:02d} {section['title']}", str(section["slogan"]))

    for i, section in enumerate(sections, 1):
        doc.add_page_break()
        doc.add_paragraph(f"{i:02d}. {section['title']}", style="Heading 1")
        para = doc.add_paragraph()
        set_font(para.add_run(str(section["slogan"])), 12, True, (17, 24, 39))
        add_label_para(doc, "主题参考", str(section["anchor"]))
        for label, key in labels or [("关键词概念", "concept"), ("目标用户", "users"), ("美术描述", "art"), ("蛋仔适配方向", "product")]:
            add_label_para(doc, label, str(section[key]))
        add_label_para(doc, "搜索关键词", str(section["keywords"]))
        doc.add_paragraph("代表图片", style="Heading 2")
        table = doc.add_table(rows=2, cols=2)
        for idx, img in enumerate(representative_files(section)[:4]):
            cell = table.rows[idx // 2].cells[idx % 2]
            par = cell.paragraphs[0]
            par.alignment = WD_ALIGN_PARAGRAPH.CENTER
            par.add_run().add_picture(str(make_thumb(img)), width=Inches(2.85))
            cap = cell.add_paragraph(str(img.relative_to(ROOT)))
            cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in cap.runs:
                set_font(run, 7.0, False, (95, 107, 122))
    doc.save(out)


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    if TMP.exists():
        shutil.rmtree(TMP)
    visual_html = OUT_DIR / "蛋仔海外画风参考附录_画风文档.html"
    visual_docx = OUT_DIR / "蛋仔海外画风参考附录_画风文档.docx"
    theme_html = OUT_DIR / "蛋仔海外内容主题参考附录.html"
    theme_docx = OUT_DIR / "蛋仔海外内容主题参考附录.docx"
    visual_labels = [("画风定义", "concept"), ("目标用户", "users"), ("美术描述", "art"), ("蛋仔适配方向", "product")]
    theme_labels = [("核心概念", "concept"), ("目标用户", "users"), ("关键画面", "art"), ("蛋仔适配建议", "product")]
    visual_intro = "本附录仅从画面构成要素进行分析，关注角色比例、材质、色彩、光影、剪影与界面信息层级。题材符号只用作灵感来源提示，不纳入画风命名。"
    theme_intro = "本附录仅分析玩家进入用户生成内容后会进入的内容世界，不讨论独立的玩法、系统或商业模块。每个主题都需清晰交代幻想场景、情绪承诺、可玩入口和传播点。纯粹的玩法、系统或商业模块不会单独列为主题。"
    html_doc("蛋仔海外画风参考附录：画风文档", "本文档聚焦视觉语言，具体涵盖造型、色彩、材质、渲染、界面及剪影。", VISUAL_STYLES, visual_html, visual_labels, visual_intro)
    html_doc("蛋仔海外画风参考附录：内容主题文档", "本文档聚焦内容题材，具体涵盖玩家进入用户生成内容后会遇到的空间、目标、社交关系与商业化入口。", CONTENT_THEMES, theme_html, theme_labels, theme_intro)
    # DOCX generation is kept available for earlier workflows, but this iteration intentionally ships HTML only.
    print(f"VISUAL_HTML={visual_html}")
    print(f"VISUAL_DOCX={visual_docx}")
    print(f"THEME_HTML={theme_html}")
    print(f"THEME_DOCX={theme_docx}")
    print(f"VISUAL_SECTIONS={len(VISUAL_STYLES)}")
    print(f"THEME_SECTIONS={len(CONTENT_THEMES)}")
    print(f"VISUAL_IMAGES={sum(len(existing_files(s['files'])) for s in VISUAL_STYLES)}")
    print(f"THEME_IMAGES={sum(len(existing_files(s['files'])) for s in CONTENT_THEMES)}")


if __name__ == "__main__":
    main()
