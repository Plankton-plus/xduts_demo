from __future__ import annotations

import datetime as dt
import shutil
import zipfile
import xml.etree.ElementTree as ET
import re
from pathlib import Path
from typing import Callable

import rework_final_defense_pptm_v2 as base


DECK = base.DECK
ROOT = base.ROOT
FIG = ROOT / "figures"
BACKUP_DIR = base.BACKUP_DIR

P = base.P
A = base.A
R = base.R
EMU = base.EMU
BLACK = base.BLACK
DARK_RED = base.DARK_RED
WHITE = base.WHITE
FONT = base.FONT

REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
IMG_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

ET.register_namespace("p", P)
ET.register_namespace("a", A)
ET.register_namespace("r", R)


def q(ns: str, tag: str) -> str:
    return f"{{{ns}}}{tag}"


class SlideBuilder(base.SlideBuilder):
    def rect(
        self,
        x: int,
        y: int,
        w: int,
        h: int,
        *,
        fill: str | None = None,
        line: str | None = BLACK,
        radius: str = "rect",
    ) -> ET.Element:
        return self.shape(x, y, w, h, kind=radius, line_color=line, fill_color=fill)

    def textbox(
        self,
        x: int,
        y: int,
        w: int,
        h: int,
        value: str,
        *,
        size: int = 18,
        color: str = BLACK,
        bold: bool = False,
        align: str = "left",
    ) -> ET.Element:
        algn = {"center": "ctr", "left": "l", "right": "r"}.get(align, align)
        return self.text(x, y, w, h, value, size=size, color=color, bold=bold, align=algn)

    def line(
        self,
        x1: int,
        y1: int,
        x2: int,
        y2: int,
        color: str = BLACK,
        width: float = 2,
        arrow: bool = False,
    ) -> None:
        super().line(x1, y1, x2, y2, color=color, width=width, arrow=arrow)

    def picture(self, x: int, y: int, w: int, h: int, rid: str, name: str) -> None:
        pic = ET.Element(q(P, "pic"))
        nv = ET.SubElement(pic, q(P, "nvPicPr"))
        ET.SubElement(nv, q(P, "cNvPr"), id=str(self._id()), name=name)
        ET.SubElement(nv, q(P, "cNvPicPr"))
        ET.SubElement(nv, q(P, "nvPr"))

        blip_fill = ET.SubElement(pic, q(P, "blipFill"))
        ET.SubElement(blip_fill, q(A, "blip"), {q(R, "embed"): rid})
        stretch = ET.SubElement(blip_fill, q(A, "stretch"))
        ET.SubElement(stretch, q(A, "fillRect"))

        sp_pr = ET.SubElement(pic, q(P, "spPr"))
        xfrm = ET.SubElement(sp_pr, q(A, "xfrm"))
        ET.SubElement(xfrm, q(A, "off"), x=str(int(x * EMU)), y=str(int(y * EMU)))
        ET.SubElement(xfrm, q(A, "ext"), cx=str(int(w * EMU)), cy=str(int(h * EMU)))
        ET.SubElement(sp_pr, q(A, "prstGeom"), prst="rect").append(ET.Element(q(A, "avLst")))
        self.sp_tree.append(pic)


def replace_title(sp_tree: ET.Element, title: str) -> None:
    for sp in sp_tree.findall(q(P, "sp")):
        texts = sp.findall(f".//{{{A}}}t")
        if not texts:
            continue
        content = "".join(t.text or "" for t in texts).strip()
        if content.startswith(("2.", "3.", "4.", "5.")):
            texts[0].text = title
            for t in texts[1:]:
                t.text = ""
            return


def clear_body(sp_tree: ET.Element, y_threshold: int = 125) -> None:
    for child in list(sp_tree):
        tag = child.tag
        if tag.endswith("}nvGrpSpPr") or tag.endswith("}grpSpPr"):
            continue
        y = base.element_y(child)
        if y >= y_threshold:
            sp_tree.remove(child)


def add_section_label(b: SlideBuilder, x: int, y: int, label: str) -> None:
    b.rect(x, y, 170, 38, fill=WHITE, line=DARK_RED, radius="roundRect")
    b.textbox(x + 14, y + 5, 142, 24, label, size=17, color=DARK_RED, bold=True, align="center")


def add_caption(b: SlideBuilder, x: int, y: int, w: int, text: str) -> None:
    b.textbox(x, y, w, 28, text, size=15, color=BLACK, align="center")


def add_arrow_between(b: SlideBuilder, x1: int, y: int, x2: int) -> None:
    b.line(x1, y, x2, y, color=BLACK, width=2.2, arrow=True)


def callout(b: SlideBuilder, x: int, y: int, w: int, title: str, body: list[str]) -> None:
    b.rect(x, y, 8, 86, fill=BLACK, line=BLACK)
    b.textbox(x + 22, y - 3, w - 28, 24, title, size=18, color=DARK_RED, bold=True)
    b.textbox(x + 22, y + 28, w - 28, 56, "\n".join(body), size=14, color=BLACK)


def mini_table(
    b: SlideBuilder,
    x: int,
    y: int,
    col_ws: list[int],
    row_h: int,
    rows: list[list[str]],
    header: bool = True,
    font_size: int = 12,
) -> None:
    top = y
    for r_idx, row in enumerate(rows):
        left = x
        for c_idx, val in enumerate(row):
            fill = WHITE
            line = BLACK
            color = DARK_RED if (header and r_idx == 0) or c_idx == 0 else BLACK
            bold = (header and r_idx == 0) or c_idx == 0
            b.rect(left, top, col_ws[c_idx], row_h, fill=fill, line=line)
            b.textbox(left + 4, top + 5, col_ws[c_idx] - 8, row_h - 8, str(val), size=font_size, color=color, bold=bold, align="center")
            left += col_ws[c_idx]
        top += row_h


def bars(
    b: SlideBuilder,
    x: int,
    y: int,
    w: int,
    h: int,
    labels: list[str],
    values_a: list[int],
    values_b: list[int],
    label_a: str = "ETH",
    label_b: str = "4SQ",
) -> None:
    b.rect(x, y, w, h, fill=WHITE, line=BLACK)
    max_v = max(values_a + values_b + [1])
    plot_x = x + 52
    plot_y = y + 32
    plot_w = w - 78
    plot_h = h - 70
    b.line(plot_x, plot_y + plot_h, plot_x + plot_w, plot_y + plot_h, color=BLACK, width=1.5)
    b.line(plot_x, plot_y, plot_x, plot_y + plot_h, color=BLACK, width=1.5)
    n = len(labels)
    group_w = plot_w / n
    bw = max(8, int(group_w * 0.22))
    for i, label in enumerate(labels):
        gx = int(plot_x + i * group_w + group_w * 0.24)
        ha = int(plot_h * values_a[i] / max_v)
        hb = int(plot_h * values_b[i] / max_v)
        b.rect(gx, plot_y + plot_h - ha, bw, ha, fill=DARK_RED, line=DARK_RED)
        b.rect(gx + bw + 4, plot_y + plot_h - hb, bw, hb, fill=BLACK, line=BLACK)
        b.textbox(int(plot_x + i * group_w), y + h - 32, int(group_w), 18, label, size=8, color=BLACK, align="center")
    b.textbox(x + 52, y + 6, w - 100, 20, "命中对象数", size=13, color=DARK_RED, bold=True, align="center")
    b.rect(x + w - 165, y + 12, 12, 12, fill=DARK_RED, line=DARK_RED)
    b.textbox(x + w - 148, y + 7, 58, 18, label_a, size=9, color=BLACK)
    b.rect(x + w - 88, y + 12, 12, 12, fill=BLACK, line=BLACK)
    b.textbox(x + w - 71, y + 7, 58, 18, label_b, size=9, color=BLACK)


def window_rows() -> list[dict[str, str]]:
    rows: list[dict[str, str]] = []
    for w in (2, 4, 8, 16, 32):
        eth_or = base.one(base.DATA["eth_window"], window_size=str(w), query_type="or")
        fsq_or = base.one(base.DATA["fsq_window"], window_size=str(w), query_type="or")
        eth_r = base.one(base.DATA["eth_window"], window_size=str(w), query_type="range_1d")
        fsq_r = base.one(base.DATA["fsq_window"], window_size=str(w), query_type="range_1d")
        rows.append(
            {
                "w": str(w),
                "eth_or": base.fmt_int(eth_or["vscc_result_size"]),
                "eth_r1d": base.fmt_int(eth_r["vscc_result_size"]),
                "fsq_or": base.fmt_int(fsq_or["vscc_result_size"]),
                "fsq_r1d": base.fmt_int(fsq_r["vscc_result_size"]),
                "fsq_ads_kb": base.fmt(fsq_or["vscc_ads_kb"], 1),
            }
        )
    return rows


def slide8(sp_tree: ET.Element) -> None:
    clear_body(sp_tree)
    b = SlideBuilder(sp_tree)
    b.picture(300, 145, 1320, 355, "rIdCodex8_1", "encrypted table")
    add_caption(b, 300, 515, 1320, "图 2-3  明文对象转换为密文对象与编号化索引入口")

    boxes = [
        (90, "明文输入", ["关键字：医院、学校", "数值：时间、经纬度", "仅 DO/DU 侧出现明文"]),
        (715, "统一转换", ["τ(w)=F(sk,w) → id_w", "TR([α,β]) → τ(p) → id_p", "所有查询先编号化"]),
        (1340, "编号入口", ["AttDigest 接收 id_w", "RngDigest 接收 id_p", "SP 只维护密文与摘要"]),
    ]
    for x, title, body in boxes:
        b.rect(x, 650, 490, 185, fill=WHITE, line=BLACK, radius="roundRect")
        b.textbox(x + 24, 668, 440, 28, title, size=22, color=DARK_RED, bold=True, align="center")
        b.textbox(x + 34, 708, 420, 82, "\n".join(body), size=16, color=BLACK, align="center")
    add_arrow_between(b, 590, 742, 690)
    add_arrow_between(b, 1215, 742, 1315)
    b.textbox(420, 880, 1080, 34, "统一入口把“语义可读”的明文条件压缩为“结构可验证”的编号条件。", size=18, color=BLACK, align="center")


def slide7(sp_tree: ET.Element) -> None:
    clear_body(sp_tree)
    b = SlideBuilder(sp_tree)
    b.picture(70, 178, 760, 430, "rIdCodex7_1", "prefix tree original figure")
    add_caption(b, 70, 625, 760, "图 2-2  区间 [2,6] 的最小前缀覆盖示例")

    b.textbox(960, 165, 500, 40, "前缀转换举例", size=30, color=DARK_RED, bold=True, align="center")
    steps = [
        ("范围条件", "q=[2,6]"),
        ("前缀覆盖", "{01*, 10*}"),
        ("密态入口", "τ → id_p → RngDigest"),
    ]
    y = 245
    for title, body in steps:
        b.rect(925, y, 440, 92, fill=WHITE, line=BLACK, radius="roundRect")
        b.textbox(945, y + 12, 400, 24, title, size=19, color=DARK_RED, bold=True, align="center")
        b.textbox(950, y + 50, 390, 24, body, size=16, color=BLACK, align="center")
        if y < 485:
            b.line(1145, y + 96, 1145, y + 135, color=BLACK, width=2, arrow=True)
        y += 135
    b.textbox(790, 690, 720, 42, "范围查询 → 前缀关键字查询", size=30, color=BLACK, align="center")


def slide10(sp_tree: ET.Element) -> None:
    clear_body(sp_tree)
    b = SlideBuilder(sp_tree)
    b.picture(55, 150, 820, 545, "rIdCodex10_1", "AttDigest original figure")
    add_caption(b, 65, 714, 800, "图 2-5  AttDigest：关键字集合与布尔查询验证结构")
    callout(b, 930, 170, 820, "叶节点：关键字对象集合", ["id_w 指向对象集合 S_w。", "acc(S_w) 将集合成员压缩为可验证证明。"])
    callout(b, 930, 315, 820, "Merkle 路径：绑定摘要根", ["叶节点哈希沿路径回推根摘要。", "证明当前集合来自发布后的 AttDigest。"])
    callout(b, 930, 460, 820, "布尔查询：集合交并", ["AND 对应集合交，OR 对应集合并。", "SP 返回 VO，DU 本地复算并核对根。"])
    b.rect(930, 620, 780, 120, fill=WHITE, line=BLACK, radius="roundRect")
    b.textbox(965, 640, 710, 28, "信息关联", size=18, color=DARK_RED, bold=True, align="center")
    b.textbox(970, 678, 700, 34, "右侧每条说明都对应左图的一类节点或证明路径，避免文字与图片脱节。", size=15, color=BLACK, align="center")


def slide11(sp_tree: ET.Element) -> None:
    clear_body(sp_tree)
    replace_title(sp_tree, "2.5 RngDigest支持范围查询")
    b = SlideBuilder(sp_tree)
    b.picture(55, 150, 830, 537, "rIdCodex11_1", "RngDigest original figure")
    add_caption(b, 70, 706, 800, "图 2-6  RngDigest：范围查询转化为前缀关键字并集")
    callout(b, 930, 168, 820, "前缀叶节点：范围分解", ["范围 [α,β] 先分解为最小前缀集合。", "每个前缀对应一个 id_p 叶节点。"])
    callout(b, 930, 312, 820, "前缀并集：覆盖命中对象", ["同一维度内多个前缀先求并集。", "acc 证明覆盖结果没有被篡改。"])
    callout(b, 930, 456, 820, "跨维度组合：回到布尔验证", ["范围条件产出的集合可继续参与 AND/OR。", "最终仍通过根摘要完成一致性校验。"])
    b.rect(930, 618, 780, 120, fill=WHITE, line=BLACK, radius="roundRect")
    b.textbox(965, 638, 710, 28, "和 AttDigest 的区别", size=18, color=DARK_RED, bold=True, align="center")
    b.textbox(970, 676, 700, 34, "范围节点不直接给单个关键字集合，而是先展开为前缀关键字集合的并集。", size=15, color=BLACK, align="center")


def dag_node(b: SlideBuilder, x: int, y: int, w: int, h: int, title: str, body: str, fill: str = WHITE) -> None:
    b.rect(x, y, w, h, fill=fill, line=BLACK, radius="roundRect")
    b.textbox(x + 8, y + 8, w - 16, 22, title, size=16, color=DARK_RED, bold=True, align="center")
    b.textbox(x + 10, y + 38, w - 20, h - 46, body, size=12, color=BLACK, align="center")


def slide14(sp_tree: ET.Element) -> None:
    clear_body(sp_tree)
    b = SlideBuilder(sp_tree)

    b.textbox(110, 132, 720, 30, "VSCC：密态编号空间中的范围索引", size=21, color=DARK_RED, bold=True, align="center")
    b.textbox(1080, 132, 620, 30, "vChain+：明文范围索引", size=21, color=DARK_RED, bold=True, align="center")
    b.line(960, 155, 960, 552, color=BLACK, width=1.4)

    dag_node(b, 110, 210, 170, 70, "查询 Q", "明文条件")
    dag_node(b, 350, 210, 230, 70, "陷门转换", "F(sk,·)\nTR([α,β])")
    dag_node(b, 655, 190, 185, 110, "RngDigest", "前缀叶节点\nacc 并集证明")
    dag_node(b, 655, 330, 185, 92, "AttDigest", "关键字叶节点\nacc 集合证明")
    add_arrow_between(b, 285, 245, 345)
    add_arrow_between(b, 585, 245, 650)
    b.line(580, 245, 650, 375, color=BLACK, width=2, arrow=True)
    b.textbox(310, 330, 280, 72, "SP 只看到编号化入口，数据对象与查询语义保持密态。", size=15, color=BLACK, align="center")

    dag_node(b, 1080, 210, 170, 70, "查询 Q", "明文范围")
    dag_node(b, 1320, 210, 210, 70, "范围索引", "窗口内节点")
    dag_node(b, 1580, 210, 170, 70, "VO", "路径证明")
    add_arrow_between(b, 1255, 245, 1315)
    add_arrow_between(b, 1535, 245, 1575)
    b.textbox(1180, 330, 470, 72, "结构更轻量，但不能隐藏查询语义，也不能支持密文对象检索入口。", size=15, color=BLACK, align="center")

    b.textbox(150, 570, 1560, 28, "功能对比", size=21, color=DARK_RED, bold=True, align="center")
    rows = [
        ["能力", "VSCC", "vChain+", "说明"],
        ["布尔查询", "支持", "支持", "交并集合运算均可验证"],
        ["范围查询", "支持", "支持", "VSCC 先转前缀关键字并集"],
        ["数据隐私", "支持", "不支持", "密文对象与编号索引"],
        ["查询隐私", "支持", "不支持", "陷门隐藏明文语义"],
        ["可验证性", "支持", "支持", "根摘要与 VO 对齐验证"],
    ]
    mini_table(b, 185, 620, [210, 210, 210, 780], 48, rows, font_size=15)


def conclusion_block(b: SlideBuilder, title: str, lines: list[str]) -> None:
    b.rect(890, 165, 900, 250, fill=WHITE, line=BLACK, radius="roundRect")
    b.textbox(925, 188, 830, 34, title, size=22, color=DARK_RED, bold=True, align="center")
    b.textbox(930, 238, 820, 130, "\n".join(lines), size=17, color=BLACK, align="left")


def data_title(b: SlideBuilder, title: str) -> None:
    b.textbox(910, 452, 840, 28, title, size=20, color=DARK_RED, bold=True, align="center")


def slide15(sp_tree: ET.Element) -> None:
    clear_body(sp_tree)
    b = SlideBuilder(sp_tree)
    add_section_label(b, 65, 140, "ADS 构建")
    b.picture(70, 205, 760, 285, "rIdCodex15_1", "ETH ADS figure")
    b.picture(70, 535, 760, 285, "rIdCodex15_2", "4SQ ADS figure")
    add_caption(b, 70, 838, 760, "图 3-1  ADS 构建时间与大小随窗口大小变化")
    conclusion_block(
        b,
        "关键实验结论",
        [
            "1. w=16 时 VSCC 构建与存储成本均高于 vChain+。",
            "2. 4SQ 数据上 RngDigest 占 VSCC ADS 大小约 95.8%，范围索引是主要成本来源。",
            "3. 构建开销换来密态范围索引与查询隐私能力。",
        ],
    )
    data_title(b, "w=16 关键数据")
    rows = [["数据集", "VSCC(s)", "vC+(s)", "VSCC KB", "vC+ KB", "Rng%"]]
    rows.extend(base.ads_rows())
    mini_table(b, 900, 495, [120, 120, 110, 135, 120, 105], 46, rows, font_size=13)
    b.textbox(900, 625, 760, 56, "ETH：863.5s / 1185.4KB；4SQ：1558.3s / 7483.6KB。", size=16, color=BLACK, align="center")


def slide16(sp_tree: ET.Element) -> None:
    clear_body(sp_tree)
    b = SlideBuilder(sp_tree)
    add_section_label(b, 65, 140, "关键字数量")
    b.picture(65, 215, 790, 378, "rIdCodex16_1", "ETH keyword figure")
    b.picture(65, 635, 790, 210, "rIdCodex16_2", "4SQ keyword figure")
    add_caption(b, 70, 858, 780, "图 3-2  关键字数量对查询与验证的影响")
    conclusion_block(
        b,
        "关键实验结论",
        [
            "1. AND 查询会迅速收缩结果集，k≥2 时本组数据命中为 0。",
            "2. OR 查询随关键字数量扩大命中集合，VO 与验证成本同步上升。",
            "3. VSCC 与 vChain+ 在可验证集合运算上趋势一致，差异主要来自密态入口。",
        ],
    )
    data_title(b, "命中对象数：k=1/2/4/8")
    rows = [["数据集", "查询", "1", "2", "4", "8"]]
    for row in base.keyword_hit_rows():
        label = row[0].split()
        rows.append([label[0], label[1]] + row[1:])
    mini_table(b, 925, 492, [120, 100, 90, 90, 90, 90], 42, rows, font_size=13)


def slide17(sp_tree: ET.Element) -> None:
    clear_body(sp_tree)
    b = SlideBuilder(sp_tree)
    add_section_label(b, 65, 140, "范围选择率")
    b.picture(65, 205, 790, 205, "rIdCodex17_1", "ETH range figure")
    b.picture(65, 455, 790, 205, "rIdCodex17_2", "4SQ range figure")
    add_caption(b, 70, 682, 780, "图 3-3  范围选择率对查询与命中对象的影响")
    conclusion_block(
        b,
        "关键实验结论",
        [
            "1. 选择率越高，命中对象数越多，VO 生成与验证时间随之增加。",
            "2. ETH 在 1D 选择率从 0.001 到 0.5 时，命中对象由 2 增至 525。",
            "3. 4SQ 结果集增长更温和，但同样呈单调扩大趋势。",
        ],
    )
    eth_labels, eth_hits = base.range_hits("eth_range", "range_1d")
    fsq_labels, fsq_hits = base.range_hits("fsq_range", "range_1d")
    labels = [v.replace("0.", ".") for v in eth_labels]
    data_title(b, "命中对象图表")
    bars(b, 910, 495, 760, 300, labels, eth_hits, fsq_hits)


def slide18(sp_tree: ET.Element) -> None:
    clear_body(sp_tree)
    b = SlideBuilder(sp_tree)
    add_section_label(b, 65, 140, "数据比例")
    b.picture(65, 215, 790, 378, "rIdCodex18_1", "ETH data ratio figure")
    b.picture(65, 635, 790, 210, "rIdCodex18_2", "4SQ data ratio figure")
    add_caption(b, 70, 858, 780, "图 3-4  数据比例对命中对象与查询开销的影响")
    conclusion_block(
        b,
        "关键实验结论",
        [
            "1. 数据比例提高时，索引规模与可命中对象整体增加。",
            "2. 范围查询命中对象随数据规模扩大近似同步增长。",
            "3. ETH 的 AND 查询在 50% 数据比例处出现一次集中命中。",
        ],
    )
    labels, eth_r = base.data_hits("eth_data", "range_1d")
    _, fsq_r = base.data_hits("fsq_data", "range_1d")
    labels = [v.rstrip("0").rstrip(".") for v in labels]
    data_title(b, "范围查询命中对象")
    bars(b, 910, 495, 720, 250, labels, eth_r, fsq_r)
    _, eth_and = base.data_hits("eth_data", "and")
    b.textbox(910, 770, 720, 38, f"ETH AND-4：50% 数据比例时命中 {eth_and[2]} 个对象。", size=16, color=BLACK, align="center")


def slide19(sp_tree: ET.Element) -> None:
    clear_body(sp_tree)
    b = SlideBuilder(sp_tree)
    add_section_label(b, 65, 140, "窗口大小")
    b.picture(65, 215, 790, 287, "rIdCodex19_1", "ETH window figure")
    b.picture(65, 555, 790, 287, "rIdCodex19_2", "4SQ window figure")
    add_caption(b, 70, 858, 780, "图 3-5  窗口大小对查询、验证与 ADS 大小的影响")
    conclusion_block(
        b,
        "关键实验结论",
        [
            "1. 窗口越大，命中对象、VO 规模与 ADS 大小整体增长。",
            "2. 4SQ 的范围索引存储增长更快，体现高维范围前缀带来的代价。",
            "3. 查询耗时仍保持在秒级以下，主要瓶颈转向 ADS 构建与存储。",
        ],
    )
    data_title(b, "关键窗口数据")
    rows = [["w", "ETH OR", "ETH R1D", "4SQ OR", "4SQ R1D", "4SQ ADS KB"]]
    for row in window_rows():
        rows.append([
            str(row["w"]),
            str(row["eth_or"]),
            str(row["eth_r1d"]),
            str(row["fsq_or"]),
            str(row["fsq_r1d"]),
            str(row["fsq_ads_kb"]),
        ])
    mini_table(b, 900, 495, [80, 100, 105, 100, 105, 135], 42, rows, font_size=12)
    b.textbox(900, 760, 740, 38, "w=32 时 4SQ ADS 约 13568.8KB，显著高于小窗口。", size=16, color=BLACK, align="center")


REBUILDERS: dict[int, Callable[[ET.Element], None]] = {
    7: slide7,
    8: slide8,
    10: slide10,
    11: slide11,
    14: slide14,
    15: slide15,
    16: slide16,
    17: slide17,
    18: slide18,
    19: slide19,
}


IMAGE_SPECS: dict[int, list[tuple[str, Path, str]]] = {
    7: [("rIdCodex7_1", FIG / "prefix-tree.png", "codex_s07_prefix_tree.png")],
    8: [("rIdCodex8_1", FIG / "encyted_table.png", "codex_s08_encyted_table.png")],
    10: [("rIdCodex10_1", FIG / "AttDigest.png", "codex_s10_attdigest.png")],
    11: [("rIdCodex11_1", FIG / "RngDigest.png", "codex_s11_rngdigest.png")],
    15: [
        ("rIdCodex15_1", FIG / "fig_exp_ads_eth.png", "codex_s15_ads_eth.png"),
        ("rIdCodex15_2", FIG / "fig_exp_ads_4sq.png", "codex_s15_ads_4sq.png"),
    ],
    16: [
        ("rIdCodex16_1", FIG / "fig_exp_keyword_eth.png", "codex_s16_keyword_eth.png"),
        ("rIdCodex16_2", FIG / "fig_exp_keyword_4sq.png", "codex_s16_keyword_4sq.png"),
    ],
    17: [
        ("rIdCodex17_1", FIG / "fig_exp_range_eth.png", "codex_s17_range_eth.png"),
        ("rIdCodex17_2", FIG / "fig_exp_range_4sq.png", "codex_s17_range_4sq.png"),
    ],
    18: [
        ("rIdCodex18_1", FIG / "fig_exp_data_eth.png", "codex_s18_data_eth.png"),
        ("rIdCodex18_2", FIG / "fig_exp_data_4sq.png", "codex_s18_data_4sq.png"),
    ],
    19: [
        ("rIdCodex19_1", FIG / "fig_exp_window_eth.png", "codex_s19_window_eth.png"),
        ("rIdCodex19_2", FIG / "fig_exp_window_4sq.png", "codex_s19_window_4sq.png"),
    ],
}


def patch_slide(xml_bytes: bytes, builder_fn: Callable[[ET.Element], None]) -> bytes:
    root = ET.fromstring(xml_bytes)
    sp_tree = root.find(f".//{{{P}}}spTree")
    if sp_tree is None:
        raise RuntimeError("slide has no spTree")
    builder_fn(sp_tree)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def serialize_default_namespace(root: ET.Element, ns: str) -> bytes:
    raw = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    marker = f'xmlns:'.encode("utf-8")
    ns_bytes = f'="{ns}"'.encode("utf-8")
    pos = raw.find(ns_bytes)
    if pos == -1:
        return raw
    start = raw.rfind(marker, 0, pos)
    if start == -1:
        return raw
    prefix_start = start + len(marker)
    prefix = raw[prefix_start:pos]
    raw = raw.replace(b"xmlns:" + prefix + ns_bytes, b'xmlns="' + ns.encode("utf-8") + b'"', 1)
    raw = raw.replace(b"<" + prefix + b":", b"<")
    raw = raw.replace(b"</" + prefix + b":", b"</")
    return raw


def patch_rels(xml_bytes: bytes | None, specs: list[tuple[str, Path, str]]) -> bytes:
    if xml_bytes:
        root = ET.fromstring(xml_bytes)
    else:
        root = ET.Element(q(REL_NS, "Relationships"))
    for child in list(root):
        if child.attrib.get("Id", "").startswith("rIdCodex"):
            root.remove(child)
    for rid, _src, media in specs:
        ET.SubElement(
            root,
            q(REL_NS, "Relationship"),
            {
                "Id": rid,
                "Type": IMG_REL_TYPE,
                "Target": f"../media/{media}",
            },
        )
    return serialize_default_namespace(root, REL_NS)


def ensure_png_content_type(xml_bytes: bytes) -> bytes:
    root = ET.fromstring(xml_bytes)
    found = False
    for child in root.findall(q(CT_NS, "Default")):
        if child.attrib.get("Extension") == "png":
            found = True
            break
    if not found:
        ET.SubElement(root, q(CT_NS, "Default"), Extension="png", ContentType="image/png")
    return serialize_default_namespace(root, CT_NS)


def write_package() -> Path:
    timestamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    backup = BACKUP_DIR / f"{DECK.stem}.before-v3-{timestamp}.pptm"
    shutil.copy2(DECK, backup)

    tmp = DECK.with_suffix(".pptm.v3tmp")
    all_image_media = {f"ppt/media/{media}" for specs in IMAGE_SPECS.values() for _, _, media in specs}
    rel_paths = {f"ppt/slides/_rels/slide{slide}.xml.rels" for slide in IMAGE_SPECS}

    seen: set[str] = set()
    with zipfile.ZipFile(DECK, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename in seen:
                continue
            seen.add(item.filename)

            if item.filename in all_image_media:
                continue
            data = zin.read(item.filename)

            if item.filename == "[Content_Types].xml":
                data = ensure_png_content_type(data)
            elif item.filename.startswith("ppt/slides/slide") and item.filename.endswith(".xml"):
                slide_no = int(Path(item.filename).stem.replace("slide", ""))
                if slide_no in REBUILDERS:
                    data = patch_slide(data, REBUILDERS[slide_no])
            elif item.filename in rel_paths:
                match = re.search(r"slide(\d+)\.xml\.rels$", item.filename)
                if not match:
                    raise RuntimeError(f"cannot parse slide rel path: {item.filename}")
                slide_no = int(match.group(1))
                data = patch_rels(data, IMAGE_SPECS.get(slide_no, []))

            zout.writestr(item, data)

        for slide_no, specs in IMAGE_SPECS.items():
            rel_path = f"ppt/slides/_rels/slide{slide_no}.xml.rels"
            if rel_path not in seen:
                zout.writestr(rel_path, patch_rels(None, specs))
            for _rid, src, media in specs:
                if not src.exists():
                    raise FileNotFoundError(src)
                zout.write(src, f"ppt/media/{media}")

    shutil.move(tmp, DECK)
    return backup


if __name__ == "__main__":
    backup_path = write_package()
    print(f"Updated {DECK}")
    print(f"Backup {backup_path}")
