#!/usr/bin/env python3
"""Generate Path of Exile character-stats UI diagrams and a Word spec."""

from __future__ import annotations

import os
from copy import deepcopy

from PIL import Image, ImageDraw, ImageFont, ImageFilter, ImageEnhance
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Emu, Pt, RGBColor, Inches

ROOT = os.path.dirname(os.path.abspath(__file__))
IMG_DIR = os.path.join(ROOT, "figures")
FONT_PATH = "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc"
DOC_PATH = os.path.join(ROOT, "流放之路人物属性界面设计规格说明书.docx")

# ---------------------------------------------------------------------------
# Layout constants (px @ 1920x1080). All child coords are relative to MAIN.
# ---------------------------------------------------------------------------
CANVAS_W, CANVAS_H = 1920, 1080
MAIN_W, MAIN_H = 1600, 900
MAIN_X = (CANVAS_W - MAIN_W) // 2  # 160
MAIN_Y = (CANVAS_H - MAIN_H) // 2  # 90
PAD = 16
TITLE_H = 48
FOOTER_H = 48
CONTENT_Y = TITLE_H + PAD  # 64
CONTENT_H = MAIN_H - TITLE_H - FOOTER_H - PAD * 2  # 772
LEFT_W = 480
RIGHT_W = MAIN_W - PAD * 3 - LEFT_W  # 1072
LEFT_X = PAD
RIGHT_X = LEFT_X + LEFT_W + PAD  # 512

B1_H, B2_H, B4_H = 52, 640, 48
B1_Y = CONTENT_Y
B2_Y = B1_Y + B1_H + PAD
B4_Y = B2_Y + B2_H + PAD

C1_H, C2_H, C3_H, C4_H, C5_H, C6_H = 72, 80, 96, 40, 376, 56
C1_Y = CONTENT_Y
C2_Y = C1_Y + C1_H + 12
C3_Y = C2_Y + C2_H + 12
C4_Y = C3_Y + C3_H + 8
C5_Y = C4_Y + C4_H + 8
C6_Y = C5_Y + C5_H + 12
FOOTER_Y = MAIN_H - FOOTER_H

SLOT = 56
FLASK_W, FLASK_H = 40, 56


def font(size: int) -> ImageFont.FreeTypeFont:
    return ImageFont.truetype(FONT_PATH, size, index=0)


def cover_resize(im: Image.Image, w: int, h: int) -> Image.Image:
    ir, tr = im.width / im.height, w / h
    if ir > tr:
        nw = int(im.height * tr)
        x = (im.width - nw) // 2
        im = im.crop((x, 0, x + nw, im.height))
    else:
        nh = int(im.width / tr)
        y = (im.height - nh) // 2
        im = im.crop((0, y, im.width, y + nh))
    return im.resize((w, h), Image.Resampling.LANCZOS)


CONTROLS = [
    # region, id, name, x, y, w, h, function
    ("A", "A", "标题栏", 0, 0, MAIN_W, TITLE_H, "承载窗口标题、热键提示与关闭入口，拖动此栏可移动窗口。"),
    ("A", "A1", "窗口标题", 24, 10, 420, 28, "显示「流放之路 · 人物属性」，标识当前界面。"),
    ("A", "A2", "关闭按钮", 1548, 8, 36, 32, "关闭人物属性界面，返回游戏主画面。等价快捷键 C 或 Esc。"),
    ("A", "A3", "热键提示", 1380, 12, 156, 24, "展示当前关闭热键（默认 C），避免玩家找不到退出方式。"),
    ("B", "B", "左侧全身像区", LEFT_X, CONTENT_Y, LEFT_W, CONTENT_H, "独立展示角色全身三维模型、环绕装备槽与视角控制，满足「必须看见全身像」的核心需求。"),
    ("B", "B1", "角色名牌", LEFT_X, B1_Y, LEFT_W, B1_H, "显示角色名、职业与升华职业；点击可复制角色名，长按弹出角色简介。"),
    ("B", "B2", "全身像视口", LEFT_X, B2_Y, LEFT_W, B2_H, "实时渲染角色从头顶到靴底的完整立姿模型，随装备更换外观；比例 3:4，禁止裁切头部或脚部。"),
    ("B", "B3", "装备槽覆盖层", LEFT_X, B2_Y, LEFT_W, B2_H, "半透明贴边覆盖在全身像之上，10 个防具/饰品槽 + 5 个药剂槽，不遮挡躯干主体。"),
    ("B", "B3-H", "头盔槽", LEFT_X + 212, B2_Y + 16, SLOT, SLOT, "显示已装备头盔图标；点击打开装备对比，右键卸下。"),
    ("B", "B3-A", "护符槽", LEFT_X + 408, B2_Y + 16, SLOT, SLOT, "显示护符；点击对比，右键卸下。"),
    ("B", "B3-W", "主手槽", LEFT_X + 16, B2_Y + 88, SLOT, SLOT, "显示主手武器；双手武器时副手槽显示锁定态。"),
    ("B", "B3-O", "副手槽", LEFT_X + 408, B2_Y + 88, SLOT, SLOT, "显示副手、盾或箭袋。"),
    ("B", "B3-C", "胸甲槽", LEFT_X + 212, B2_Y + 148, SLOT, SLOT, "显示胸甲，决定模型躯干外观。"),
    ("B", "B3-R1", "戒指槽 1", LEFT_X + 16, B2_Y + 240, SLOT, SLOT, "左戒指；两枚戒指可互换拖放。"),
    ("B", "B3-R2", "戒指槽 2", LEFT_X + 408, B2_Y + 240, SLOT, SLOT, "右戒指。"),
    ("B", "B3-G", "手套槽", LEFT_X + 16, B2_Y + 400, SLOT, SLOT, "显示手套，影响模型手部外观。"),
    ("B", "B3-L", "腰带槽", LEFT_X + 212, B2_Y + 430, SLOT, SLOT, "显示腰带。"),
    ("B", "B3-B", "鞋子槽", LEFT_X + 408, B2_Y + 400, SLOT, SLOT, "显示鞋子，影响模型脚部外观。"),
    ("B", "B3-F", "药剂栏", LEFT_X + 124, B2_Y + B2_H - 16 - FLASK_H, 5 * FLASK_W + 4 * 8, FLASK_H, "5 个药剂槽（各 40×56），显示充能与品质；点击使用（仅城镇外可用预览）。"),
    ("B", "B4", "模型控制条", LEFT_X, B4_Y, LEFT_W, B4_H, "旋转、缩放、重置视角，以及「显示/隐藏装备槽」开关。"),
    ("B", "B4-L", "左转按钮", LEFT_X + 16, B4_Y + 8, 72, 32, "模型绕 Y 轴逆时针旋转 15°，按住连续旋转。"),
    ("B", "B4-R", "右转按钮", LEFT_X + 96, B4_Y + 8, 72, 32, "模型绕 Y 轴顺时针旋转 15°，按住连续旋转。"),
    ("B", "B4-Z+", "放大按钮", LEFT_X + 180, B4_Y + 8, 40, 32, "视口焦距放大，范围 0.85×–1.60×，仍须保证头脚可见。"),
    ("B", "B4-Z-", "缩小按钮", LEFT_X + 228, B4_Y + 8, 40, 32, "视口焦距缩小。"),
    ("B", "B4-RST", "重置视角", LEFT_X + 280, B4_Y + 8, 88, 32, "恢复默认正面 12° 俯视、缩放 1.0×。"),
    ("B", "B4-EQ", "槽位开关", LEFT_X + 376, B4_Y + 8, 88, 32, "隐藏装备槽，便于纯欣赏全身像；再次点击显示。"),
    ("C", "C", "右侧属性区", RIGHT_X, CONTENT_Y, RIGHT_W, CONTENT_H, "集中展示身份、三维属性、资源、分页详细数值与跳转按钮。"),
    ("C", "C1", "身份信息条", RIGHT_X, C1_Y, RIGHT_W, C1_H, "展示职业图标、角色名、升华、等级、联盟与当前地区。"),
    ("C", "C1-I", "职业图标", RIGHT_X + 16, C1_Y + 8, 56, 56, "显示七大职业之一的纹章，鼠标悬停给出职业简介。"),
    ("C", "C1-N", "名称与升华", RIGHT_X + 84, C1_Y + 10, 420, 52, "第一行角色名，第二行「职业 · 升华职业」。"),
    ("C", "C1-LV", "等级徽章", RIGHT_X + 520, C1_Y + 8, 72, 56, "显示当前等级（1–100）；悬停显示经验百分比与距下级经验。"),
    ("C", "C1-M", "联盟与地区", RIGHT_X + 604, C1_Y + 12, 452, 48, "左列联盟（标准/挑战等），右列当前区域名称。"),
    ("C", "C2", "三维属性条", RIGHT_X, C2_Y, RIGHT_W, C2_H, "力量 / 敏捷 / 智慧三项总览，不满足装备需求时该项标红。"),
    ("C", "C2-S", "力量卡片", RIGHT_X + 16, C2_Y + 8, 338, 64, "显示力量总值；悬停列出：每 10 点 +5 生命、+2% 近战物理伤害，以及装备需求差额。"),
    ("C", "C2-D", "敏捷卡片", RIGHT_X + 366, C2_Y + 8, 338, 64, "显示敏捷总值；悬停列出：每 10 点 +20 命中、+2% 闪避。"),
    ("C", "C2-I", "智慧卡片", RIGHT_X + 716, C2_Y + 8, 338, 64, "显示智慧总值；悬停列出：每 10 点 +5 魔力、+2% 最大能量护盾。"),
    ("C", "C3", "资源条组", RIGHT_X, C3_Y, RIGHT_W, C3_H, "生命、魔力、能量护盾、灵魂（Spirit）四条资源，含当前/最大与预留。"),
    ("C", "C3-L", "生命条", RIGHT_X + 16, C3_Y + 8, 514, 36, "红色条：当前生命 / 未预留最大生命；悬停展开再生、偷取、药剂回复。"),
    ("C", "C3-M", "魔力条", RIGHT_X + 542, C3_Y + 8, 514, 36, "蓝色条：当前魔力 / 未预留最大魔力；显示光环预留占用。"),
    ("C", "C3-E", "能量护盾条", RIGHT_X + 16, C3_Y + 52, 514, 36, "青色条：能量护盾当前/最大；悬停显示充能速度与充能延迟。"),
    ("C", "C3-P", "灵魂条", RIGHT_X + 542, C3_Y + 52, 514, 36, "金色条：灵魂占用/总量，用于常驻技能与召唤物预留（PoE2 机制，PoE1 可隐藏）。"),
    ("C", "C4", "属性页签条", RIGHT_X, C4_Y, RIGHT_W, C4_H, "在总览、进攻、防御、抗性、杂项五页之间切换 C5 内容。"),
    ("C", "C4-1", "总览页签", RIGHT_X + 16, C4_Y + 2, 200, 36, "默认页。展示护甲/闪避/格挡/暴击/攻速/移速与抗性摘要。"),
    ("C", "C4-2", "进攻页签", RIGHT_X + 224, C4_Y + 2, 200, 36, "命中、暴击、伤害、异常、击中回复等进攻数值。"),
    ("C", "C4-3", "防御页签", RIGHT_X + 432, C4_Y + 2, 200, 36, "护甲减免估算、闪避率、格挡、能量护盾、晕眩与异常阈值。"),
    ("C", "C4-4", "抗性页签", RIGHT_X + 640, C4_Y + 2, 200, 36, "火/冰/电/混沌抗性、上限、穿透与对持续伤害抗性。"),
    ("C", "C4-5", "杂项页签", RIGHT_X + 848, C4_Y + 2, 200, 36, "移速、充能球、药剂、召唤物、经验与其他杂项。"),
    ("C", "C5", "属性内容区", RIGHT_X, C5_Y, RIGHT_W, C5_H, "当前页签的可滚动内容区。默认总览为卡片网格 + 抗性条 + 充能球。"),
    ("C", "C5-G", "总览卡片网格", RIGHT_X + 16, C5_Y + 16, RIGHT_W - 32, 240, "4×3 卡片：护甲、闪避、格挡、能量护盾（物品）、命中、暴击率、攻击速度、移动速度、格挡回复、晕眩回复、范围、物品稀有度。单卡 251×72。"),
    ("C", "C5-R", "抗性摘要条", RIGHT_X + 16, C5_Y + 268, RIGHT_W - 32, 48, "火 75% / 冰 75% / 电 75% / 混沌 12%。达到上限显示金色，超上限显示红色警告。"),
    ("C", "C5-C", "充能球指示", RIGHT_X + 16, C5_Y + 328, RIGHT_W - 32, 36, "显示最大暴击/狂怒/耐力球数量及当前层数。"),
    ("C", "C6", "操作按钮条", RIGHT_X, C6_Y, RIGHT_W, C6_H, "跳转装备栏、天赋树、导出属性与关闭。"),
    ("C", "C6-1", "装备栏按钮", RIGHT_X + 152, C6_Y + 8, 180, 40, "打开角色装备/背包界面（默认 I），全身像保持同步。"),
    ("C", "C6-2", "天赋树按钮", RIGHT_X + 348, C6_Y + 8, 180, 40, "打开被动天赋树（默认 P）。"),
    ("C", "C6-3", "导出属性", RIGHT_X + 544, C6_Y + 8, 180, 40, "将当前属性快照复制为文本，便于配装分享。"),
    ("C", "C6-4", "关闭按钮", RIGHT_X + 740, C6_Y + 8, 180, 40, "关闭本界面，与标题栏关闭按钮行为一致。"),
    ("D", "D", "底部提示栏", 0, FOOTER_Y, MAIN_W, FOOTER_H, "显示当前悬停控件的快捷键与操作说明。"),
    ("D", "D1", "快捷键说明", 24, FOOTER_Y + 10, 1180, 28, "动态文案，例如「左键对比装备 · 右键卸下 · 拖动旋转模型」。"),
    ("D", "D2", "规格标注", 1280, FOOTER_Y + 10, 296, 28, "显示界面规格版本与基准分辨率 1920×1080。"),
]


# ===========================================================================
# Drawing helpers
# ===========================================================================
GOLD = (196, 162, 90)
GOLD_DIM = (138, 112, 62)
INK = (28, 24, 20)
MUTED = (90, 82, 72)
PAPER = (247, 243, 232)
PANEL = (22, 18, 14)
LIFE = (176, 48, 48)
MANA = (46, 96, 180)
ES = (64, 186, 198)
SPIRIT = (210, 168, 58)


def round_rect(draw, box, r, fill=None, outline=None, width=1):
    draw.rounded_rectangle(box, radius=r, fill=fill, outline=outline, width=width)


def text_size(draw, text, fnt):
    b = draw.textbbox((0, 0), text, font=fnt)
    return b[2] - b[0], b[3] - b[1]


def draw_label(draw, xy, text, fnt, fill=INK, anchor="lt"):
    draw.text(xy, text, font=fnt, fill=fill, anchor=anchor)


def dim_h(draw, x0, x1, y, text, fnt, color=(180, 50, 40), tick=8):
    draw.line((x0, y, x1, y), fill=color, width=2)
    draw.line((x0, y - tick, x0, y + tick), fill=color, width=2)
    draw.line((x1, y - tick, x1, y + tick), fill=color, width=2)
    tw, th = text_size(draw, text, fnt)
    cx = (x0 + x1) / 2
    draw.rectangle((cx - tw / 2 - 6, y - th / 2 - 3, cx + tw / 2 + 6, y + th / 2 + 3), fill=PAPER)
    draw.text((cx, y), text, font=fnt, fill=color, anchor="mm")


def dim_v(draw, x, y0, y1, text, fnt, color=(180, 50, 40), tick=8):
    draw.line((x, y0, x, y1), fill=color, width=2)
    draw.line((x - tick, y0, x + tick, y0), fill=color, width=2)
    draw.line((x - tick, y1, x + tick, y1), fill=color, width=2)
    tw, th = text_size(draw, text, fnt)
    cy = (y0 + y1) / 2
    draw.rectangle((x - tw / 2 - 6, cy - th / 2 - 3, x + tw / 2 + 6, cy + th / 2 + 3), fill=PAPER)
    draw.text((x, cy), text, font=fnt, fill=color, anchor="mm")


def badge(draw, x, y, text, fnt, fill=(40, 70, 130), s=22):
    draw.ellipse((x, y, x + s, y + s), fill=fill, outline=(255, 255, 255), width=2)
    draw.text((x + s / 2, y + s / 2 + 1), text, font=fnt, fill=(255, 255, 255), anchor="mm")


# ===========================================================================
# 1) Visual mockup
# ===========================================================================
def draw_mockup() -> Image.Image:
    im = Image.new("RGB", (CANVAS_W, CANVAS_H), (8, 7, 6))
    draw = ImageDraw.Draw(im, "RGBA")
    f12, f14, f16, f18, f20, f24, f28 = [font(s) for s in (12, 14, 16, 18, 20, 24, 28)]

    # vignette background
    for i in range(80):
        a = int(40 * (1 - i / 80))
        draw.rectangle((i, i, CANVAS_W - i, CANVAS_H - i), outline=(20, 16, 10, a))

    ox, oy = MAIN_X, MAIN_Y
    # outer frame
    round_rect(draw, (ox - 4, oy - 4, ox + MAIN_W + 4, oy + MAIN_H + 4), 10, fill=(18, 14, 10), outline=GOLD, width=3)
    round_rect(draw, (ox, oy, ox + MAIN_W, oy + MAIN_H), 8, fill=(26, 20, 14), outline=GOLD_DIM, width=1)

    # title bar
    round_rect(draw, (ox, oy, ox + MAIN_W, oy + TITLE_H), 8, fill=(36, 28, 18))
    draw.rectangle((ox, oy + 36, ox + MAIN_W, oy + TITLE_H), fill=(36, 28, 18))
    draw.line((ox, oy + TITLE_H, ox + MAIN_W, oy + TITLE_H), fill=GOLD_DIM, width=1)
    draw.text((ox + 24, oy + 24), "流放之路  ·  人物属性", font=f20, fill=GOLD, anchor="lm")
    draw.text((ox + 1380, oy + 24), "热键 C 关闭", font=f14, fill=(160, 148, 120), anchor="lm")
    round_rect(draw, (ox + 1544, oy + 10, ox + 1584, oy + 38), 4, fill=(90, 28, 24), outline=GOLD_DIM)
    draw.text((ox + 1564, oy + 24), "×", font=f20, fill=(240, 210, 180), anchor="mm")

    # left column bg
    lx, ly = ox + LEFT_X, oy + CONTENT_Y
    round_rect(draw, (lx, ly, lx + LEFT_W, ly + CONTENT_H), 6, fill=(14, 12, 10), outline=GOLD_DIM)

    # name plate
    round_rect(draw, (lx + 8, ly + 6, lx + LEFT_W - 8, ly + B1_H - 4), 4, fill=(40, 32, 22), outline=GOLD_DIM)
    draw.text((lx + LEFT_W / 2, ly + 18), "帆布 · 烈风", font=f18, fill=(240, 228, 196), anchor="mm")
    draw.text((lx + LEFT_W / 2, ly + 38), "游侠  ·  狂烈女猎手", font=f13 if False else font(13), fill=GOLD, anchor="mm")

    # portrait viewport
    px, py = ox + LEFT_X, oy + B2_Y
    portrait = Image.open(os.path.join(IMG_DIR, "fullbody-portrait.png")).convert("RGB")
    portrait = cover_resize(portrait, LEFT_W - 8, B2_H - 8)
    mask = Image.new("L", portrait.size, 0)
    md = ImageDraw.Draw(mask)
    md.rounded_rectangle((0, 0, portrait.size[0] - 1, portrait.size[1] - 1), 4, fill=255)
    im.paste(portrait, (px + 4, py + 4), mask)
    draw.rounded_rectangle((px, py, px + LEFT_W, py + B2_H), 6, outline=GOLD, width=2)

    # equipment slots
    slot_defs = [
        ("头盔", LEFT_X + 212, B2_Y + 16),
        ("护符", LEFT_X + 408, B2_Y + 16),
        ("主手", LEFT_X + 16, B2_Y + 88),
        ("副手", LEFT_X + 408, B2_Y + 88),
        ("胸甲", LEFT_X + 212, B2_Y + 148),
        ("戒指", LEFT_X + 16, B2_Y + 240),
        ("戒指", LEFT_X + 408, B2_Y + 240),
        ("手套", LEFT_X + 16, B2_Y + 400),
        ("腰带", LEFT_X + 212, B2_Y + 430),
        ("鞋子", LEFT_X + 408, B2_Y + 400),
    ]
    for name, sx, sy in slot_defs:
        ax, ay = ox + sx, oy + sy
        overlay = Image.new("RGBA", (SLOT, SLOT), (12, 10, 8, 170))
        im.paste(overlay, (ax, ay), overlay)
        draw.rounded_rectangle((ax, ay, ax + SLOT, ay + SLOT), 4, outline=GOLD, width=1)
        draw.text((ax + SLOT / 2, ay + SLOT / 2), name, font=font(11), fill=(230, 214, 170), anchor="mm")

    fx = ox + LEFT_X + 124
    fy = oy + B2_Y + B2_H - 16 - FLASK_H
    for i in range(5):
        x = fx + i * (FLASK_W + 8)
        overlay = Image.new("RGBA", (FLASK_W, FLASK_H), (18, 14, 10, 180))
        im.paste(overlay, (x, fy), overlay)
        draw.rounded_rectangle((x, fy, x + FLASK_W, fy + FLASK_H), 4, outline=(120, 160, 90), width=1)
        draw.text((x + FLASK_W / 2, fy + FLASK_H / 2), f"药{i+1}", font=font(11), fill=(180, 210, 140), anchor="mm")

    # model controls
    by = oy + B4_Y
    labels = [(16, "左转", 72), (96, "右转", 72), (180, "+", 40), (228, "−", 40), (280, "重置", 88), (376, "隐藏槽", 88)]
    for xoff, lab, w in labels:
        round_rect(draw, (lx + xoff, by + 8, lx + xoff + w, by + 40), 4, fill=(48, 38, 26), outline=GOLD_DIM)
        draw.text((lx + xoff + w / 2, by + 24), lab, font=f12, fill=GOLD, anchor="mm")

    # right column
    rx, ry = ox + RIGHT_X, oy + CONTENT_Y
    round_rect(draw, (rx, ry, rx + RIGHT_W, ry + CONTENT_H), 6, fill=(20, 16, 12), outline=GOLD_DIM)

    # C1 identity
    round_rect(draw, (rx + 8, oy + C1_Y + 6, rx + RIGHT_W - 8, oy + C1_Y + C1_H - 6), 4, fill=(34, 26, 18))
    draw.ellipse((rx + 16, oy + C1_Y + 10, rx + 68, oy + C1_Y + 62), outline=GOLD, width=2)
    draw.text((rx + 42, oy + C1_Y + 36), "猎", font=f18, fill=GOLD, anchor="mm")
    draw.text((rx + 84, oy + C1_Y + 24), "帆布 · 烈风", font=f18, fill=(240, 228, 196), anchor="lm")
    draw.text((rx + 84, oy + C1_Y + 48), "标准联盟    ·    奥瑞亚 · 狩猎者小屋", font=f13 if False else font(13), fill=(168, 156, 128), anchor="lm")
    draw.ellipse((rx + 530, oy + C1_Y + 10, rx + 590, oy + C1_Y + 62), outline=GOLD, width=2, fill=(42, 32, 20))
    draw.text((rx + 560, oy + C1_Y + 36), "92", font=f20, fill=GOLD, anchor="mm")
    draw.text((rx + 640, oy + C1_Y + 24), "等级 92", font=f16, fill=(240, 228, 196), anchor="lm")
    draw.text((rx + 640, oy + C1_Y + 48), "距下级  38.4%", font=font(13), fill=(168, 156, 128), anchor="lm")

    # C2 attributes
    attrs = [("力量 STR", "214", (176, 72, 56)), ("敏捷 DEX", "338", (72, 156, 88)), ("智慧 INT", "126", (72, 128, 186))]
    for i, (lab, val, col) in enumerate(attrs):
        ax = rx + 16 + i * 350
        round_rect(draw, (ax, oy + C2_Y + 8, ax + 338, oy + C2_Y + 72), 4, fill=(32, 24, 16), outline=col)
        draw.text((ax + 16, oy + C2_Y + 28), lab, font=f14, fill=col, anchor="lm")
        draw.text((ax + 310, oy + C2_Y + 40), val, font=f28, fill=(240, 228, 196), anchor="rm")

    # C3 resources
    bars = [
        (16, 8, "生命", "6840 / 6840", LIFE, 1.0),
        (542, 8, "魔力", "1120 / 1540", MANA, 1120 / 1540),
        (16, 52, "能量护盾", "420 / 420", ES, 1.0),
        (542, 52, "灵魂", "187 / 200", SPIRIT, 187 / 200),
    ]
    for xoff, yoff, lab, val, col, ratio in bars:
        bx, by2 = rx + xoff, oy + C3_Y + yoff
        round_rect(draw, (bx, by2, bx + 514, by2 + 36), 4, fill=(12, 10, 8), outline=(50, 42, 32))
        round_rect(draw, (bx + 1, by2 + 1, bx + 1 + int(512 * ratio), by2 + 35), 3, fill=col)
        draw.text((bx + 10, by2 + 18), lab, font=f14, fill=(255, 255, 255), anchor="lm")
        draw.text((bx + 504, by2 + 18), val, font=f14, fill=(255, 255, 255), anchor="rm")

    # C4 tabs
    tabs = ["总览", "进攻", "防御", "抗性", "杂项"]
    for i, t in enumerate(tabs):
        tx = rx + 16 + i * 208
        fill = (70, 52, 28) if i == 0 else (32, 26, 18)
        outline = GOLD if i == 0 else GOLD_DIM
        round_rect(draw, (tx, oy + C4_Y + 2, tx + 200, oy + C4_Y + 38), 4, fill=fill, outline=outline)
        draw.text((tx + 100, oy + C4_Y + 20), t, font=f14, fill=GOLD if i == 0 else (160, 148, 120), anchor="mm")

    # C5 cards
    cards = [
        ("护甲", "18 420"), ("闪避", "22 150"), ("格挡", "32%"), ("物品能量护盾", "420"),
        ("命中", "1 842"), ("暴击率", "8.4%"), ("攻击速度", "1.42"), ("移动速度", "128%"),
        ("格挡回复", "+25%"), ("晕眩回复", "+18%"), ("范围", "32"), ("物品稀有度", "+42%"),
    ]
    cw, ch, gap = 251, 72, 12
    for i, (lab, val) in enumerate(cards):
        col, row = i % 4, i // 4
        cx = rx + 16 + col * (cw + gap)
        cy = oy + C5_Y + 16 + row * (ch + gap)
        round_rect(draw, (cx, cy, cx + cw, cy + ch), 4, fill=(30, 24, 16), outline=(70, 58, 40))
        draw.text((cx + 12, cy + 18), lab, font=f13 if False else font(13), fill=(168, 156, 128), anchor="lm")
        draw.text((cx + 12, cy + 48), val, font=f20, fill=(240, 228, 196), anchor="lm")

    # resistances
    rsy = oy + C5_Y + 268
    round_rect(draw, (rx + 16, rsy, rx + RIGHT_W - 16, rsy + 48), 4, fill=(28, 22, 16), outline=GOLD_DIM)
    res = [("火抗", "75%", (210, 80, 50)), ("冰抗", "75%", (80, 160, 210)), ("电抗", "75%", (210, 190, 70)), ("混沌", "12%", (150, 80, 180))]
    for i, (lab, val, col) in enumerate(res):
        x = rx + 40 + i * 260
        draw.ellipse((x, rsy + 12, x + 24, rsy + 36), fill=col)
        draw.text((x + 36, rsy + 24), f"{lab}  {val}", font=f16, fill=(240, 228, 196), anchor="lm")

    # charges
    csy = oy + C5_Y + 328
    draw.text((rx + 24, csy + 18), "充能球    暴击 3    狂怒 3    耐力 3", font=f14, fill=(200, 186, 150), anchor="lm")

    # C6 buttons
    btns = [("装备栏", False), ("天赋树", False), ("导出属性", False), ("关闭", True)]
    for i, (lab, danger) in enumerate(btns):
        bx = rx + 152 + i * 196
        byb = oy + C6_Y + 8
        fill = (110, 36, 28) if danger else (48, 38, 24)
        round_rect(draw, (bx, byb, bx + 180, byb + 40), 4, fill=fill, outline=GOLD)
        draw.text((bx + 90, byb + 20), lab, font=f16, fill=GOLD, anchor="mm")

    # footer
    fy2 = oy + FOOTER_Y
    draw.line((ox, fy2, ox + MAIN_W, fy2), fill=GOLD_DIM, width=1)
    draw.rectangle((ox, fy2, ox + MAIN_W, oy + MAIN_H), fill=(18, 14, 10))
    draw.text((ox + 24, fy2 + 24), "左键查看详情  ·  右键卸下装备  ·  拖动全身像可旋转  ·  滚轮缩放", font=f14, fill=(168, 156, 128), anchor="lm")
    draw.text((ox + MAIN_W - 24, fy2 + 24), "基准 1920×1080  ·  主界面 1600×900", font=f14, fill=GOLD_DIM, anchor="rm")

    # canvas size caption outside
    draw.text((24, 24), "画布 1920 × 1080 px", font=f16, fill=(120, 110, 90), anchor="lt")
    return im.convert("RGB")


# ===========================================================================
# 2) Overall annotated wireframe
# ===========================================================================
def draw_overall_wireframe() -> Image.Image:
    scale = 2
    W, H = CANVAS_W * scale, CANVAS_H * scale
    im = Image.new("RGB", (W, H), (244, 239, 226))
    d = ImageDraw.Draw(im)

    def P(*vals):
        return tuple(int(v * scale) for v in vals)

    f18, f22, f28, f32, f40 = font(18 * scale // 2), font(22 * scale // 2), font(14 * scale), font(16 * scale), font(20 * scale)
    # title
    d.text(P(60, 28), "流放之路 · 人物属性界面  ·  整体尺寸标注图", font=font(22), fill=INK)
    d.text(P(60, 64), "基准画布 1920×1080 px    主界面 1600×900 px（居中，左边距 160，上边距 90）    单位：像素", font=f18, fill=MUTED)

    ox, oy = MAIN_X, MAIN_Y
    # canvas frame
    d.rectangle(P(0, 0, CANVAS_W - 1, CANVAS_H - 1), outline=(180, 170, 150), width=2)
    # dim canvas
    dim_h(d, 40 * scale, (CANVAS_W - 40) * scale, 100 * scale, "画布宽度 1920", font(16), (140, 50, 40))
    dim_v(d, 36 * scale, 120 * scale, (CANVAS_H - 40) * scale, "画布高度 1080", font(16), (140, 50, 40))

    # main
    d.rounded_rectangle(P(ox, oy, ox + MAIN_W, oy + MAIN_H), radius=8 * scale, fill=(255, 253, 246), outline=(40, 32, 24), width=3)

    regions = [
        (0, 0, MAIN_W, TITLE_H, "A  标题栏  1600×48", (232, 220, 190)),
        (LEFT_X, CONTENT_Y, LEFT_W, CONTENT_H, "B  左侧全身像区  480×772", (214, 228, 236)),
        (RIGHT_X, CONTENT_Y, RIGHT_W, CONTENT_H, "C  右侧属性区  1072×772", (232, 236, 214)),
        (0, FOOTER_Y, MAIN_W, FOOTER_H, "D  底部提示栏  1600×48", (232, 220, 190)),
    ]
    for x, y, w, h, lab, fill in regions:
        d.rounded_rectangle(P(ox + x, oy + y, ox + x + w, oy + y + h), radius=6 * scale, fill=fill, outline=(50, 42, 34), width=2)

    # left internals
    left_boxes = [
        (LEFT_X, B1_Y, LEFT_W, B1_H, "B1 角色名牌  480×52"),
        (LEFT_X, B2_Y, LEFT_W, B2_H, "B2 角色全身像视口  480×640\n（含 B3 装备槽覆盖层）"),
        (LEFT_X, B4_Y, LEFT_W, B4_H, "B4 模型控制条  480×48"),
    ]
    for x, y, w, h, lab in left_boxes:
        d.rounded_rectangle(P(ox + x + 8, oy + y + 6, ox + x + w - 8, oy + y + h - 6), radius=4 * scale, outline=(40, 90, 140), width=2)
        d.text(P(ox + x + 24, oy + y + 18), lab, font=font(15), fill=(20, 60, 100))

    right_boxes = [
        (RIGHT_X, C1_Y, RIGHT_W, C1_H, "C1 身份信息  1072×72"),
        (RIGHT_X, C2_Y, RIGHT_W, C2_H, "C2 力量 / 敏捷 / 智慧  1072×80"),
        (RIGHT_X, C3_Y, RIGHT_W, C3_H, "C3 生命 / 魔力 / 能量护盾 / 灵魂  1072×96"),
        (RIGHT_X, C4_Y, RIGHT_W, C4_H, "C4 页签 总览·进攻·防御·抗性·杂项  1072×40"),
        (RIGHT_X, C5_Y, RIGHT_W, C5_H, "C5 属性内容区（可滚动）  1072×376"),
        (RIGHT_X, C6_Y, RIGHT_W, C6_H, "C6 操作按钮  1072×56"),
    ]
    for x, y, w, h, lab in right_boxes:
        d.rounded_rectangle(P(ox + x + 8, oy + y + 4, ox + x + w - 8, oy + y + h - 4), radius=4 * scale, outline=(70, 110, 40), width=2)
        d.text(P(ox + x + 24, oy + y + h / 2), lab, font=font(14), fill=(40, 70, 20), anchor="lm")

    d.text(P(ox + 24, oy + 16), "A  标题栏  1600×48    功能：窗口标题 / 热键提示 / 关闭", font=font(16), fill=INK)
    d.text(P(ox + 24, oy + FOOTER_Y + 16), "D  底部提示栏  1600×48    功能：动态快捷键与操作说明", font=font(16), fill=INK)

    # dimension arrows around main
    dim_h(d, ox * scale, (ox + MAIN_W) * scale, (oy - 18) * scale, "主界面宽 1600", font(15), (160, 40, 30))
    dim_v(d, (ox + MAIN_W + 22) * scale, oy * scale, (oy + MAIN_H) * scale, "主界面高 900", font(15), (160, 40, 30))
    dim_h(d, (ox + LEFT_X) * scale, (ox + LEFT_X + LEFT_W) * scale, (oy + CONTENT_Y - 8) * scale, "480", font(13), (30, 80, 140))
    dim_h(d, (ox + RIGHT_X) * scale, (ox + RIGHT_X + RIGHT_W) * scale, (oy + CONTENT_Y - 8) * scale, "1072", font(13), (50, 100, 30))
    dim_v(d, (ox + 6) * scale, (oy + CONTENT_Y) * scale, (oy + CONTENT_Y + CONTENT_H) * scale, "772", font(13), (30, 80, 140))

    # gutters note
    d.text(P(60, CANVAS_H - 36), "间距规范：外边距 16  ·  左右栏间距 16  ·  身份/三维/资源间距 12  ·  页签与内容间距 8    关闭热键 C / Esc", font=f18, fill=MUTED)
    return im


# ===========================================================================
# 3) Left column detail
# ===========================================================================
def draw_left_detail() -> Image.Image:
    W, H = 1600, 2000
    im = Image.new("RGB", (W, H), (244, 239, 226))
    d = ImageDraw.Draw(im)
    d.text((48, 28), "左侧全身像区（B）子控件尺寸与功能", font=font(28), fill=INK)
    d.text((48, 72), "相对主界面坐标，原点位于主界面左上角。全身像视口 480×640（3:4），必须完整显示头到脚。", font=font(16), fill=MUTED)

    # scale column to fit: 480 -> 720 (1.5x)
    s = 1.5
    ox, oy = 80, 120
    d.rounded_rectangle((ox - 8, oy - 8, ox + LEFT_W * s + 8, oy + CONTENT_H * s + 8), 8, outline=(40, 32, 24), width=3, fill=(255, 253, 246))

    def box(x, y, w, h, fill, outline, title, sub):
        rx0, ry0 = ox + x * s, oy + (y - CONTENT_Y) * s
        rx1, ry1 = rx0 + w * s, ry0 + h * s
        d.rounded_rectangle((rx0, ry0, rx1, ry1), 4, fill=fill, outline=outline, width=2)
        d.text((rx0 + 10, ry0 + 8), title, font=font(16), fill=INK)
        if sub:
            d.text((rx0 + 10, ry0 + 32), sub, font=font(13), fill=MUTED)
        return rx0, ry0, rx1, ry1

    box(0, B1_Y, LEFT_W, B1_H, (232, 220, 190), GOLD_DIM, "B1 角色名牌  480×52", "角色名 + 职业 · 升华")
    box(0, B2_Y, LEFT_W, B2_H, (214, 228, 236), (40, 90, 140), "B2 全身像视口  480×640", "实时 3D 全身模型，禁止裁切头/脚")

    # paste portrait inside B2
    portrait = Image.open(os.path.join(IMG_DIR, "fullbody-portrait.png")).convert("RGB")
    pw, ph = int((LEFT_W - 24) * s), int((B2_H - 80) * s)
    portrait = cover_resize(portrait, pw, ph)
    pox = ox + 12 * s
    poy = oy + (B2_Y - CONTENT_Y + 48) * s
    im.paste(portrait, (int(pox), int(poy)))

    slots = [
        ("B3-H 头盔 56×56", 212, 16),
        ("B3-A 护符 56×56", 408, 16),
        ("B3-W 主手 56×56", 16, 88),
        ("B3-O 副手 56×56", 408, 88),
        ("B3-C 胸甲 56×56", 212, 148),
        ("B3-R1 戒指 56×56", 16, 240),
        ("B3-R2 戒指 56×56", 408, 240),
        ("B3-G 手套 56×56", 16, 400),
        ("B3-L 腰带 56×56", 212, 430),
        ("B3-B 鞋子 56×56", 408, 400),
    ]
    for lab, x, y in slots:
        rx0 = ox + x * s
        ry0 = oy + (B2_Y - CONTENT_Y + y) * s
        d.rounded_rectangle((rx0, ry0, rx0 + SLOT * s, ry0 + SLOT * s), 4, fill=(255, 255, 255, ), outline=(160, 40, 30), width=2)
        d.text((rx0 + SLOT * s / 2, ry0 + SLOT * s / 2), lab.split()[1], font=font(12), fill=(120, 30, 20), anchor="mm")

    fx = ox + 124 * s
    fy = oy + (B2_Y - CONTENT_Y + B2_H - 16 - FLASK_H) * s
    for i in range(5):
        x = fx + i * (FLASK_W + 8) * s
        d.rounded_rectangle((x, fy, x + FLASK_W * s, fy + FLASK_H * s), 4, outline=(50, 110, 40), width=2, fill=(236, 242, 228))
        d.text((x + FLASK_W * s / 2, fy + FLASK_H * s / 2), f"药{i+1}", font=font(12), fill=(40, 80, 30), anchor="mm")

    box(0, B4_Y, LEFT_W, B4_H, (232, 220, 190), GOLD_DIM, "B4 模型控制条  480×48", "左转 72  右转 72  放大 40  缩小 40  重置 88  槽位开关 88")

    dim_h(d, ox, ox + LEFT_W * s, oy - 24, "480 px", font(14))
    dim_v(d, ox + LEFT_W * s + 28, oy, oy + CONTENT_H * s, "772 px", font(14))
    dim_v(d, ox - 28, oy + (B2_Y - CONTENT_Y) * s, oy + (B2_Y - CONTENT_Y + B2_H) * s, "640", font(13), (30, 80, 140))

    # legend on the right
    lx = 900
    d.text((lx, 120), "控件功能说明", font=font(22), fill=INK)
    notes = [
        ("B1", "角色名牌", "480×52", "展示角色名与升华职业。"),
        ("B2", "全身像视口", "480×640", "核心需求。3:4 实时全身模型，头脚必须完整可见。"),
        ("B3", "装备槽层", "覆盖于 B2", "10 个 56×56 槽贴边放置，半透明，不挡躯干。"),
        ("B3-F", "药剂栏", "232×56", "5 个 40×56 药剂槽，间距 8。"),
        ("B4", "模型控制", "480×48", "旋转 / 缩放 0.85–1.60 / 重置 / 隐藏槽位。"),
        ("—", "默认镜头", "—", "正面偏转 8°，俯视 12°，角色脚底留 24px。"),
        ("—", "灯光", "—", "主光 35° 侧上方暖光，辅光冷色轮廓，与场景光解耦。"),
        ("—", "低配回退", "—", "关闭 3D 时改用 2D 全身立绘，尺寸与视口相同。"),
    ]
    y = 170
    for cid, name, size, func in notes:
        d.rounded_rectangle((lx, y, 1540, y + 88), 6, fill=(255, 253, 246), outline=(180, 170, 150))
        d.text((lx + 16, y + 16), f"{cid}  {name}", font=font(16), fill=(40, 70, 130))
        d.text((lx + 16, y + 42), f"尺寸 {size}", font=font(14), fill=MUTED)
        d.text((lx + 16, y + 64), func, font=font(14), fill=INK)
        y += 100

    d.text((48, 1920), "装备槽相对视口 B2 的坐标：头盔 (212,16)  护符 (408,16)  主手 (16,88)  副手 (408,88)  胸甲 (212,148)", font=font(14), fill=MUTED)
    d.text((48, 1948), "戒指1 (16,240)  戒指2 (408,240)  手套 (16,400)  腰带 (212,430)  鞋子 (408,400)  药剂栏 (124, 568)", font=font(14), fill=MUTED)
    return im


# ===========================================================================
# 4) Right column detail
# ===========================================================================
def draw_right_detail() -> Image.Image:
    W, H = 1800, 1750
    im = Image.new("RGB", (W, H), (244, 239, 226))
    d = ImageDraw.Draw(im)
    d.text((48, 24), "右侧属性区（C）子控件尺寸与功能", font=font(28), fill=INK)
    d.text((48, 68), "相对主界面坐标。右栏宽 1072、高 772。页签切换仅更新 C5，其余区域保持固定，避免全身像与三维属性跳动。", font=font(16), fill=MUTED)

    s = 1.35
    ox, oy = 48, 110
    d.rounded_rectangle((ox - 6, oy - 6, ox + RIGHT_W * s + 6, oy + CONTENT_H * s + 6), 8, outline=(40, 32, 24), width=3, fill=(255, 253, 246))

    items = [
        (C1_Y, C1_H, "C1 身份信息条  1072×72", "职业图标 56×56  ·  名称区 420×52  ·  等级徽章 72×56  ·  联盟/地区 452×48", (232, 236, 214)),
        (C2_Y, C2_H, "C2 三维属性条  1072×80", "三张卡片各 338×64，间距 12：力量 / 敏捷 / 智慧", (214, 228, 200)),
        (C3_Y, C3_H, "C3 资源条组  1072×96", "2×2 网格，单条 514×36：生命、魔力、能量护盾、灵魂", (214, 222, 236)),
        (C4_Y, C4_H, "C4 页签条  1072×40", "五页签各 200×36，间距 8：总览 · 进攻 · 防御 · 抗性 · 杂项", (236, 226, 200)),
        (C5_Y, C5_H, "C5 属性内容区  1072×376", "可滚动。总览页：12 张 251×72 卡片 + 抗性条 1040×48 + 充能球 1040×36", (236, 236, 220)),
        (C6_Y, C6_H, "C6 操作按钮条  1072×56", "四按钮各 180×40：装备栏 / 天赋树 / 导出属性 / 关闭", (232, 220, 190)),
    ]
    for y, h, title, sub, fill in items:
        rx0 = ox + 8
        ry0 = oy + (y - CONTENT_Y) * s
        rx1 = ox + RIGHT_W * s - 8
        ry1 = ry0 + h * s
        d.rounded_rectangle((rx0, ry0, rx1, ry1), 5, fill=fill, outline=(70, 110, 40), width=2)
        d.text((rx0 + 16, ry0 + 10), title, font=font(18), fill=INK)
        d.text((rx0 + 16, ry0 + 38), sub, font=font(14), fill=MUTED)
        d.text((rx1 - 12, ry0 + 14), f"高 {h}", font=font(14), fill=(50, 100, 30), anchor="ra")

    # inner C2 cards
    for i, name in enumerate(["力量 338×64", "敏捷 338×64", "智慧 338×64"]):
        cx = ox + (16 + i * 350) * s
        cy = oy + (C2_Y - CONTENT_Y + 18) * s
        d.rounded_rectangle((cx, cy, cx + 338 * s, cy + 44 * s), 4, outline=(120, 80, 40), width=1)
        d.text((cx + 338 * s / 2, cy + 22 * s), name, font=font(13), fill=INK, anchor="mm")

    for i, name in enumerate(["总览", "进攻", "防御", "抗性", "杂项"]):
        tx = ox + (16 + i * 208) * s
        ty = oy + (C4_Y - CONTENT_Y + 6) * s
        fill = (70, 52, 28) if i == 0 else (255, 255, 255)
        fg = (255, 240, 200) if i == 0 else INK
        d.rounded_rectangle((tx, ty, tx + 200 * s, ty + 28 * s), 3, fill=fill, outline=GOLD_DIM)
        d.text((tx + 100 * s, ty + 14 * s), f"{name} 200×36", font=font(12), fill=fg, anchor="mm")

    dim_h(d, ox, ox + RIGHT_W * s, oy - 22, "1072 px", font(14), (50, 100, 30))
    dim_v(d, ox + RIGHT_W * s + 26, oy, oy + CONTENT_H * s, "772 px", font(14), (50, 100, 30))

    # bottom function table-like notes
    d.text((48, 1220), "页签 C5 内容规格", font=font(22), fill=INK)
    tabspec = [
        ("总览", "12 张摘要卡片（4×3，单卡 251×72，间距 12）+ 抗性摘要条 1040×48 + 充能球指示 1040×36。"),
        ("进攻", "列表行高 32，分组：伤害、命中与暴击、攻速、击中回复、击杀回复、投射物。可滚动。"),
        ("防御", "列表分组：护甲与物理减免估算、闪避、格挡、能量护盾充能、晕眩/异常阈值、伤害转化。"),
        ("抗性", "四抗大卡各 248×120 + 抗性上限 + 持续伤害抗性 + 穿透减免。超上限红色警告。"),
        ("杂项", "移速、药剂、召唤物、经验、范围、物品数量/稀有度、武器切换时间等。"),
    ]
    y = 1264
    for name, spec in tabspec:
        d.rounded_rectangle((48, y, 1752, y + 70), 6, fill=(255, 253, 246), outline=(180, 170, 150))
        d.text((64, y + 14), name, font=font(18), fill=(40, 70, 130))
        d.text((64, y + 42), spec, font=font(14), fill=INK)
        y += 80
    return im


# ===========================================================================
# 5) Numbered index map
# ===========================================================================
def draw_index_map() -> Image.Image:
    scale = 2
    im = Image.new("RGB", (CANVAS_W * scale, CANVAS_H * scale), (244, 239, 226))
    d = ImageDraw.Draw(im)

    def P(*vals):
        return tuple(int(v * scale) for v in vals)

    d.text(P(48, 24), "控件编号索引图  ·  与规格表 ID 一一对应", font=font(22), fill=INK)
    d.text(P(48, 60), "主界面 1600×900 居中于 1920×1080。编号规则：A 标题  B 全身像  C 属性  D 提示栏。", font=font(16), fill=MUTED)

    ox, oy = MAIN_X, MAIN_Y
    d.rounded_rectangle(P(ox, oy, ox + MAIN_W, oy + MAIN_H), radius=8 * scale, fill=(255, 253, 246), outline=(40, 32, 24), width=3)

    boxes = [
        (0, 0, MAIN_W, TITLE_H, "A", (40, 70, 130)),
        (LEFT_X, B1_Y, LEFT_W, B1_H, "B1", (40, 90, 140)),
        (LEFT_X, B2_Y, LEFT_W, B2_H, "B2+B3", (40, 90, 140)),
        (LEFT_X, B4_Y, LEFT_W, B4_H, "B4", (40, 90, 140)),
        (RIGHT_X, C1_Y, RIGHT_W, C1_H, "C1", (50, 110, 40)),
        (RIGHT_X, C2_Y, RIGHT_W, C2_H, "C2", (50, 110, 40)),
        (RIGHT_X, C3_Y, RIGHT_W, C3_H, "C3", (50, 110, 40)),
        (RIGHT_X, C4_Y, RIGHT_W, C4_H, "C4", (50, 110, 40)),
        (RIGHT_X, C5_Y, RIGHT_W, C5_H, "C5", (50, 110, 40)),
        (RIGHT_X, C6_Y, RIGHT_W, C6_H, "C6", (50, 110, 40)),
        (0, FOOTER_Y, MAIN_W, FOOTER_H, "D", (40, 70, 130)),
    ]
    bf = font(14)
    for x, y, w, h, lab, col in boxes:
        d.rounded_rectangle(P(ox + x + 4, oy + y + 3, ox + x + w - 4, oy + y + h - 3), radius=4 * scale, outline=col, width=2, fill=(255, 255, 255))
        badge(d, (ox + x + 10) * scale, (oy + y + 8) * scale, lab, font(11), col, s=28 * scale // 2 if False else 26)
        d.text(P(ox + x + 44, oy + y + 12), lab, font=font(16), fill=col)

    d.text(P(ox + LEFT_X + 24, oy + B2_Y + B2_H / 2), "全身像视口 480×640", font=font(18), fill=(20, 60, 100), anchor="lm")
    d.text(P(ox + RIGHT_X + 40, oy + C5_Y + C5_H / 2), "属性内容 1072×376", font=font(18), fill=(40, 80, 20), anchor="lm")

    # legend
    legend = [
        "A 标题栏 1600×48",
        "B1 名牌 480×52",
        "B2 全身像 480×640",
        "B3 装备槽覆盖",
        "B4 模型控制 480×48",
        "C1 身份 1072×72",
        "C2 三维属性 1072×80",
        "C3 资源条 1072×96",
        "C4 页签 1072×40",
        "C5 内容 1072×376",
        "C6 按钮 1072×56",
        "D 提示栏 1600×48",
    ]
    x0, y0 = 48 * scale, 980 * scale
    d.rounded_rectangle((x0, y0, 1870 * scale, 1060 * scale), 8, fill=(255, 253, 246), outline=(180, 170, 150))
    for i, t in enumerate(legend):
        d.text((x0 + 20 * scale + (i % 6) * 300 * scale, y0 + 16 * scale + (i // 6) * 28 * scale), t, font=font(14), fill=INK)
    return im


# ===========================================================================
# Word document
# ===========================================================================
def set_run_font(run, name="微软雅黑", size=11, bold=False, color=None, east="微软雅黑"):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), east)
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)


def shade(cell, hex_color):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), hex_color)
    shd.set(qn("w:val"), "clear")
    tcPr.append(shd)


def set_cell_border(cell, color="8A7340", sz="4"):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), sz)
        el.set(qn("w:color"), color)
        tcBorders.append(el)
    tcPr.append(tcBorders)


def cell_text(cell, text, size=9, bold=False, color=None, align="left", fill=None):
    if fill:
        shade(cell, fill)
    set_cell_border(cell)
    p = cell.paragraphs[0]
    p.alignment = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER}[align]
    p.clear()
    run = p.add_run(text)
    set_run_font(run, size=size, bold=bold, color=color)
    pf = p.paragraph_format
    pf.space_before = Pt(2)
    pf.space_after = Pt(2)
    pf.line_spacing = 1.15


def add_heading_cn(doc, text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        set_run_font(run, size={1: 18, 2: 14, 3: 12}[level], bold=True, color=(92, 64, 28))
    return h


def add_para(doc, text, size=11, bold=False, first_line=True, center=False, color=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.35
    if first_line and not center:
        p.paragraph_format.first_line_indent = Cm(0.74)
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    set_run_font(run, size=size, bold=bold, color=color)
    return p


def add_caption(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(12)
    run = p.add_run(text)
    set_run_font(run, size=9, color=(90, 82, 72))


def add_picture(doc, path, width_cm=16.2):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run()
    run.add_picture(path, width=Cm(width_cm))


def set_col_widths(table, widths_cm):
    table.autofit = False
    for row in table.rows:
        for i, w in enumerate(widths_cm):
            row.cells[i].width = Cm(w)


def header_row(table, headers, fill="4A3B22"):
    for i, h in enumerate(headers):
        cell_text(table.rows[0].cells[i], h, size=9, bold=True, color=(255, 248, 230), align="center", fill=fill)


def add_table(doc, headers, rows, widths, header_fill="4A3B22"):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    header_row(table, headers, header_fill)
    for r, row in enumerate(rows, start=1):
        fill = "F7F1E4" if r % 2 else "FFFFFF"
        for c, val in enumerate(row):
            align = "center" if c == 0 or (len(row) > 3 and c in (2, 3) and headers[c] in ("尺寸", "位置", "宽×高", "ID")) else "left"
            if headers[c] in ("ID", "尺寸", "宽×高", "位置"):
                align = "center"
            cell_text(table.rows[r].cells[c], str(val), size=8.5, align=align, fill=fill)
    set_col_widths(table, widths)
    doc.add_paragraph().paragraph_format.space_after = Pt(8)
    return table


def set_doc_defaults(doc):
    sect = doc.sections[0]
    sect.page_width = Cm(21.0)
    sect.page_height = Cm(29.7)
    sect.left_margin = Cm(1.8)
    sect.right_margin = Cm(1.8)
    sect.top_margin = Cm(1.8)
    sect.bottom_margin = Cm(1.8)
    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "微软雅黑"
    normal.font.size = Pt(11)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")

    header = sect.header
    hp = header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = hp.add_run("流放之路 · 人物属性界面设计规格说明书")
    set_run_font(run, size=8, color=(138, 115, 64))

    footer = sect.footer
    fp = footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = fp.add_run("机密 / 设计规格  ·  第 ")
    set_run_font(run, size=8, color=(120, 110, 90))
    # page number
    fld1 = OxmlElement("w:fldChar")
    fld1.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fld2 = OxmlElement("w:fldChar")
    fld2.set(qn("w:fldCharType"), "end")
    r2 = fp.add_run()
    r2._r.append(fld1)
    r2._r.append(instr)
    r2._r.append(fld2)
    set_run_font(r2, size=8, color=(120, 110, 90))
    run = fp.add_run(" 页")
    set_run_font(run, size=8, color=(120, 110, 90))


def build_docx(paths: dict):
    doc = Document()
    set_doc_defaults(doc)

    # cover
    for _ in range(3):
        doc.add_paragraph()
    add_para(doc, "PATH OF EXILE", size=12, bold=True, first_line=False, center=True, color=(138, 115, 64))
    add_para(doc, "流放之路", size=22, bold=True, first_line=False, center=True, color=(74, 59, 34))
    add_para(doc, "人物属性界面设计规格说明书", size=26, bold=True, first_line=False, center=True, color=(74, 59, 34))
    add_para(doc, "Character Stats Panel  ·  UI Specification", size=12, first_line=False, center=True, color=(120, 110, 90))
    doc.add_paragraph()
    add_picture(doc, paths["mockup"], width_cm=15.4)
    add_caption(doc, "图 0  界面效果预览（含角色全身像）")
    add_para(doc, "文档版本  V1.0        基准分辨率  1920 × 1080        主界面  1600 × 900        日期  2026-08-24", size=10, first_line=False, center=True, color=(90, 82, 72))
    add_para(doc, "说明：本规格面向 PC 端人物属性界面（默认热键 C）。左侧强制展示角色全身三维立姿，右侧分页展示全部角色属性。尺寸单位均为像素（px）。", size=10, first_line=False, center=True)

    doc.add_page_break()

    add_heading_cn(doc, "1. 文档说明", 1)
    add_heading_cn(doc, "1.1 目的", 2)
    add_para(doc, "本文档规定《流放之路》人物属性界面的整体尺寸、分区布局、子控件大小与功能，以及「角色全身像必须完整可见」的专项需求。用于美术、UI、客户端程序对齐同一套像素规格，避免实现时裁切模型或控件互相遮挡。")
    add_heading_cn(doc, "1.2 适用范围", 2)
    add_para(doc, "适用于 PC（键鼠）1920×1080 基准设计。2560×1440、3840×2160 按等比例缩放。主机版全屏菜单可复用左侧全身像区与右侧属性信息架构，但触控热区需按主机规范另行放大，不在本文展开。")
    add_heading_cn(doc, "1.3 术语", 2)
    add_table(
        doc,
        ["术语", "含义"],
        [
            ["主界面", "居中浮层窗口，尺寸 1600×900，是本规格的坐标原点所在容器。"],
            ["全身像视口 B2", "左侧 480×640 的 3:4 渲染窗口，必须显示角色从头顶到靴底的完整立姿。"],
            ["装备槽覆盖层 B3", "叠在全身像上的半透明槽位，贴边布置，不得遮挡躯干与面部。"],
            ["三维属性", "力量 Strength、敏捷 Dexterity、智慧 Intelligence。"],
            ["灵魂 Spirit", "常驻技能/召唤预留资源（PoE2）。PoE1 客户端可隐藏 C3-P。"],
        ],
        [3.5, 13.9],
    )

    add_heading_cn(doc, "2. 设计目标与全身像需求", 1)
    add_heading_cn(doc, "2.1 设计目标", 2)
    add_para(doc, "人物属性界面是玩家理解配装与生存能力的核心面板。本方案将「看清我穿了什么」与「看清我数值是多少」放在同一屏：左看人、右看数，打开即可完成外观确认与属性核对，不必在装备栏和属性栏之间反复切换。")
    bullets = [
        "一眼确认当前装备在角色身上的真实外观（含武器、护甲、头盔、药剂）。",
        "一眼确认生命/魔力/能量护盾/灵魂与四抗是否达标。",
        "三维属性不足时立即标红，避免穿不上装备却找不到原因。",
        "详细数值按进攻/防御/抗性/杂项分页，避免单页过长。",
        "全身像可旋转缩放，但任何缩放级别都不得裁掉头或脚。",
    ]
    for b in bullets:
        p = doc.add_paragraph(style="List Bullet")
        run = p.add_run(b)
        set_run_font(run, size=11)

    add_heading_cn(doc, "2.2 角色全身像专项需求（强制）", 2)
    add_para(doc, "现有《流放之路》PC 人物面板（热键 C）以半身头像或无模型列表为主；主机版全屏菜单已提供角色全身预览。本规格将全身像升级为 PC 属性界面的必要组成部分，列为验收项，而不是可选项。")
    add_table(
        doc,
        ["编号", "需求", "验收标准"],
        [
            ["R1", "完整全身", "视口内同时可见头顶（含头盔羽饰）与靴底，不得裁切。默认镜头脚底保留 ≥24px 安全边。"],
            ["R2", "比例锁定", "视口固定 480×640（宽:高 = 3:4）。窗口缩放时同步等比缩放，禁止拉伸变形。"],
            ["R3", "装备驱动外观", "更换头盔/胸甲/武器/手套/鞋子后，模型在 0.2s 内更新对应部位。双手武器时副手槽锁定。"],
            ["R4", "槽位不挡人", "10 个装备槽贴左右边与顶部布置。胸甲/腰带可位于躯干，但必须半透明（不透明度 ≤70%）；开启「隐藏槽」后中轴完全无遮挡。"],
            ["R5", "可旋转可缩放", "水平旋转 360°；缩放 0.85×–1.60×。放大到上限时仍须满足 R1，否则限制继续放大。"],
            ["R6", "独立灯光", "全身像使用界面专用灯光，不受场景昼夜、技能特效影响，保证护甲花纹可读。"],
            ["R7", "性能回退", "低配或 Mac 集显可切换 2D 全身立绘，立绘尺寸仍为 480×640，头脚完整。"],
            ["R8", "可纯欣赏", "「隐藏槽」开关关闭 B3 后，视口仅保留角色与地面圆台，便于截图。"],
        ],
        [2.0, 3.6, 11.8],
    )
    add_picture(doc, paths["portrait"], width_cm=8.4)
    add_caption(doc, "图 1  全身像参考（3:4）。视口须完整容纳此类立姿，包含武器与靴底。")

    add_heading_cn(doc, "3. 整体界面尺寸", 1)
    add_heading_cn(doc, "3.1 基准画布与主窗口", 2)
    add_para(doc, "设计在 16:9 的 1920×1080 画布上完成。主界面为居中暗色浮层，四周露出被压暗的游戏场景（约 70% 暗角），表明这是可关闭的模态界面，而不是替换整个 HUD。")
    add_table(
        doc,
        ["对象", "宽度", "高度", "位置 / 规则"],
        [
            ["基准画布", "1920", "1080", "设计稿与标注均相对此画布"],
            ["主界面", "1600", "900", "居中：X=160，Y=90；（画布宽-主宽）/2"],
            ["标题栏 A", "1600", "48", "主界面顶部，Y=0"],
            ["内容区", "1568", "772", "左右各留 16 边距，Y=64"],
            ["左侧全身像区 B", "480", "772", "X=16，Y=64"],
            ["左右栏间距", "16", "772", "X=496"],
            ["右侧属性区 C", "1072", "772", "X=512，Y=64"],
            ["底部提示栏 D", "1600", "48", "Y=852"],
        ],
        [4.4, 2.4, 2.4, 8.2],
    )
    add_heading_cn(doc, "3.2 间距与网格", 2)
    add_para(doc, "基础网格 8px。外边距与栏间距 16px。身份信息、三维属性、资源条之间为 12px。页签与内容、资源条与页签为 8px。所有可点击热区高度不小于 32px（页签 36、按钮 40）。")
    add_heading_cn(doc, "3.3 多分辨率适配", 2)
    add_table(
        doc,
        ["分辨率", "缩放", "主界面尺寸", "全身像视口"],
        [
            ["1920×1080", "100%", "1600×900", "480×640"],
            ["2560×1440", "133%", "2133×1200", "640×853"],
            ["3840×2160", "200%", "3200×1800", "960×1280"],
            ["1680×1050*", "88%", "1408×792", "422×563"],
            ["1280×720（最低）", "67%", "1072×603", "322×429"],
        ],
        [4.4, 2.4, 4.4, 6.2],
    )
    add_para(doc, "* 非 16:9 屏幕：主界面仍按高度优先居中，左右额外留黑/留景，不拉伸 3:4 全身像。低于 1280×720 不保证本布局，应改用仅属性列表的紧凑模式。")

    add_heading_cn(doc, "4. 界面示意图", 1)
    add_para(doc, "以下四张图与第 5 章规格表使用同一套坐标。效果图用于确认氛围与信息层级；标注图与编号图用于开发对照。")
    add_picture(doc, paths["concept"], width_cm=16.2)
    add_caption(doc, "图 2  视觉概念效果图。用于确认暗金哥特风格、全身立姿与右栏信息层级。")
    add_picture(doc, paths["mockup"], width_cm=16.2)
    add_caption(doc, "图 3  按本规格像素对齐的界面效果图（1920×1080）。左：全身像 + 装备槽；右：属性与页签。")
    add_picture(doc, paths["overall"], width_cm=16.2)
    add_caption(doc, "图 4  整体尺寸标注图。画布 1920×1080，主界面 1600×900，左栏 480、右栏 1072、内容高 772。")
    add_picture(doc, paths["index"], width_cm=16.2)
    add_caption(doc, "图 5  控件编号索引图。表中 ID 与图中编号一致。")
    add_picture(doc, paths["left"], width_cm=16.2)
    add_caption(doc, "图 6  左侧全身像区分解。视口 480×640，装备槽 56×56，药剂槽 40×56。")
    add_picture(doc, paths["right"], width_cm=16.2)
    add_caption(doc, "图 7  右侧属性区分解。C1–C6 高度依次为 72 / 80 / 96 / 40 / 376 / 56。")

    add_heading_cn(doc, "5. 子控件规格与功能", 1)
    add_para(doc, "下表坐标均相对主界面左上角（0,0），单位像素。热区尺寸与可视尺寸一致。层级：背景场景 < 主框 < 全身像渲染 < 装备槽 < 属性文字 < 提示条/模态对比框。")
    rows = []
    for region, cid, name, x, y, w, h, func in CONTROLS:
        rows.append([cid, name, f"{x},{y}", f"{w}×{h}", func])
    add_table(doc, ["ID", "名称", "位置", "尺寸", "功能"], rows, [2.2, 2.8, 2.4, 2.4, 7.6])

    add_heading_cn(doc, "6. 分区说明", 1)
    add_heading_cn(doc, "6.1 A 标题栏（1600×48）", 2)
    add_para(doc, "深色金属饰边。左侧标题「流放之路 · 人物属性」，右侧热键提示与 36×32 关闭按钮。按住标题栏空白可拖动窗口（若系统允许浮动）；双击标题栏不最大化，以保持全身像 3:4 不被破坏。")
    add_heading_cn(doc, "6.2 B 左侧全身像区（480×772）", 2)
    add_para(doc, "自上而下：名牌 52 → 间距 16 → 全身像 640 → 间距 16 → 控制条 48。名牌与控制条使用不透明底，把「可变的模型」夹在中间，形成稳定的视觉锚点。")
    add_para(doc, "装备槽采用「纸娃娃贴边」：头部与饰品靠上，武器在肩高，手套/鞋子靠下，药剂贴视口底边居中。槽位默认半透明黑底（约 67% 不透明）+ 金色描边，稀有度颜色描边（普通白 / 魔法蓝 / 稀有黄 / 传奇橙）。鼠标悬停槽位时，对应模型部位高亮轮廓，建立「槽位—身体」映射。")
    add_heading_cn(doc, "6.3 C 右侧属性区（1072×772）", 2)
    add_para(doc, "信息密度自上而下递减：身份与三维属性永远可见；资源条永远可见；中间 C5 才滚动。这样即使玩家在「杂项」页签里翻到钓鱼数值，生命和四抗摘要也不会丢失。灵魂条在 PoE1 模式隐藏后，C3 改为三行（生命、魔力、能量护盾）并增加行高到 44px。")
    add_heading_cn(doc, "6.4 D 底部提示栏（1600×48）", 2)
    add_para(doc, "跟随焦点刷新。未悬停时显示通用操作；悬停全身像时改为旋转/缩放提示；悬停抗性时提示「达到上限 75%（可被提高上限的天赋修改）」。")

    add_heading_cn(doc, "7. 页签内容规格", 1)
    add_para(doc, "C5 为唯一滚动容器，内部行高 32px，分组标题 28px，组间距 12px。悬停任意数值弹出计算来源（装备 / 天赋 / Buff）。")
    add_table(
        doc,
        ["页签", "C5 布局", "主要字段"],
        [
            ["总览", "4×3 卡片 251×72 + 抗性条 + 充能球", "护甲、闪避、格挡、物品 ES、命中、暴击率、攻速、移速、格挡回复、晕眩回复、范围、物品稀有度；火/冰/电/混沌抗；暴击/狂怒/耐力球"],
            ["进攻", "分组列表", "主副手 DPS、物理/元素/混沌伤害、命中、暴击率与倍率、攻速/施法速度、击中回血回蓝、击杀回复、投射物数量与速度"],
            ["防御", "分组列表", "护甲与预估物理减免、闪避率、格挡与最大格挡、能量护盾充能速度/延迟、生命/魔力再生、晕眩阈值、异常阈值与持续时间"],
            ["抗性", "四张 248×120 大卡 + 列表", "火焰/冰霜/闪电/混沌抗性及上限；持续伤害抗性；抗性穿透减免；超上限警告"],
            ["杂项", "分组列表", "移动速度、药剂持续与充能、召唤物生命/伤害、经验加成、物品数量/稀有度、武器切换时间、范围"],
        ],
        [2.4, 4.8, 10.2],
    )

    add_heading_cn(doc, "8. 交互说明", 1)
    add_table(
        doc,
        ["操作", "对象", "行为"],
        [
            ["C / Esc", "全局", "打开或关闭本界面。战斗中可打开，游戏不暂停。"],
            ["左键", "装备槽", "弹出装备对比浮层（当前 vs 背包悬停物）。"],
            ["右键", "装备槽", "卸下到背包；背包满时提示失败。"],
            ["拖动", "全身像空白处", "水平旋转模型。"],
            ["滚轮", "全身像视口", "缩放。触达头脚裁切限制时停止并轻微震动提示。"],
            ["左键", "数值", "展开/折叠计算来源。Ctrl+C 复制该行。"],
            ["左键", "页签", "切换 C5；记住本次会话的最后页签。"],
            ["左键", "导出属性", "复制纯文本快照到剪贴板（角色名、三维、资源、四抗、关键进攻防御）。"],
        ],
        [3.2, 3.6, 10.6],
    )

    add_heading_cn(doc, "9. 视觉规范", 1)
    add_table(
        doc,
        ["角色", "色值", "用途"],
        [
            ["面板底", "#1A140E", "主界面填充"],
            ["金色描边", "#C4A25A", "框、选中页签、按钮描边"],
            ["标题文字", "#E8DCC0", "主文字"],
            ["弱文字", "#A89C80", "标签、提示"],
            ["生命", "#B03030", "生命条"],
            ["魔力", "#2E60B4", "魔力条"],
            ["能量护盾", "#40BAC6", "护盾条"],
            ["灵魂", "#D2A83A", "灵魂条"],
            ["火/冰/电/混沌", "#D25032 / #50A0D2 / #D2BE46 / #9650B4", "抗性色"],
            ["不足/超上限", "#E05050", "属性不满足装备需求、抗性超上限"],
        ],
        [3.6, 6.4, 7.4],
    )
    add_para(doc, "正文字号：名牌与三维属性 18–22px，卡片数值 20px，标签 13px，提示栏 14px。中文优先使用带衬线装饰的标题体仅用于窗口标题，其余用无衬线以保证数字对齐。数字采用等宽或表格对齐，千分位空格（如 18 420）。")

    add_heading_cn(doc, "10. 验收清单", 1)
    checks = [
        "主界面在 1920×1080 下实测为 1600×900，居中误差 ≤2px。",
        "全身像视口 480×640，默认镜头可见头盔最高点与靴底，左右不裁切武器。",
        "隐藏装备槽后，截图中角色仍为完整全身。",
        "缩放滑到最大，头或脚仍在视口内。",
        "更换胸甲/武器，模型外观与槽位图标同时更新。",
        "力量不足时 C2-S 标红，且对应装备槽出现红色叹号。",
        "四抗达到 75% 显示金色，超过当前上限显示红色并在提示栏说明。",
        "切换页签时左侧全身像不重新加载、不闪烁。",
        "关闭再打开，页签停留在上次选择（进程内）。",
        "低配回退 2D 立绘时，布局与热区不变。",
    ]
    for i, c in enumerate(checks, 1):
        p = doc.add_paragraph(style="List Number")
        run = p.add_run(c)
        set_run_font(run, size=11)

    add_heading_cn(doc, "附录 A  总览卡片字段", 1)
    add_table(
        doc,
        ["卡片", "显示值", "悬停补充"],
        [
            ["护甲", "整数", "预估物理伤害减免 %（相对被击中）"],
            ["闪避", "整数", "预估闪避率 %"],
            ["格挡", "百分比", "攻击格挡 / 法术格挡 / 最大格挡"],
            ["物品能量护盾", "整数", "来自装备的 ES 合计"],
            ["命中", "整数", "预估命中率（对同级怪物）"],
            ["暴击率", "百分比", "暴击伤害加成"],
            ["攻击速度", "每秒次数", "主手 / 副手分别列出"],
            ["移动速度", "百分比", "相对基础 100%"],
            ["格挡回复", "百分比", "格挡后的恢复速度修正"],
            ["晕眩回复", "百分比", "被晕眩后的恢复速度修正"],
            ["范围", "整数", "Presence / 光环与部分技能范围"],
            ["物品稀有度", "百分比", "与物品数量分列"],
        ],
        [4.0, 3.6, 9.8],
    )

    add_heading_cn(doc, "附录 B  三维属性换算（PoE1）", 1)
    add_para(doc, "每 10 点力量：+5 最大生命、+2% 近战物理伤害。每 10 点敏捷：+20 命中、+2% 闪避。每 10 点智慧：+5 最大魔力、+2% 最大能量护盾。界面悬停必须展示上述换算及当前装备需求差额，这是玩家打开本界面的高频原因。")

    add_heading_cn(doc, "附录 C  修订记录", 1)
    add_table(
        doc,
        ["版本", "日期", "说明"],
        [
            ["V1.0", "2026-08-24", "初稿。确定 1600×900 主界面、480×640 全身像视口及全部子控件尺寸与功能。"],
        ],
        [3.0, 4.0, 10.4],
    )

    add_para(doc, "— 文档结束 —", size=10, first_line=False, center=True, color=(138, 115, 64))
    doc.save(DOC_PATH)
    print("Wrote", DOC_PATH)


def main():
    os.makedirs(IMG_DIR, exist_ok=True)
    print("Drawing mockup...")
    mockup = draw_mockup()
    p_mockup = os.path.join(IMG_DIR, "ui-mockup-1920x1080.png")
    mockup.save(p_mockup, quality=95)

    print("Drawing overall wireframe...")
    overall = draw_overall_wireframe()
    p_overall = os.path.join(IMG_DIR, "wireframe-overall.png")
    overall.save(p_overall, optimize=True)

    print("Drawing left detail...")
    left = draw_left_detail()
    p_left = os.path.join(IMG_DIR, "wireframe-left-portrait.png")
    left.save(p_left, optimize=True)

    print("Drawing right detail...")
    right = draw_right_detail()
    p_right = os.path.join(IMG_DIR, "wireframe-right-stats.png")
    right.save(p_right, optimize=True)

    print("Drawing index map...")
    index = draw_index_map()
    p_index = os.path.join(IMG_DIR, "wireframe-index.png")
    index.save(p_index, optimize=True)

    print("Building Word document...")
    build_docx(
        {
            "mockup": p_mockup,
            "overall": p_overall,
            "left": p_left,
            "right": p_right,
            "index": p_index,
            "portrait": os.path.join(IMG_DIR, "fullbody-portrait.png"),
            "concept": os.path.join(IMG_DIR, "concept-render.png"),
        }
    )
    print("Done.")


if __name__ == "__main__":
    main()
