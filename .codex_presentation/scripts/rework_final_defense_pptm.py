from __future__ import annotations

import csv
import math
import os
import shutil
import zipfile
from copy import deepcopy
from pathlib import Path
from xml.etree import ElementTree as ET


ROOT = Path(__file__).resolve().parents[2]
DECK = ROOT / "轻量化密态区块数据库系统设计与实现最终答辩ppt.pptm"
DATA_DIR = Path(r"D:\documents\zhiboStudy\结项材料\毕设项目\vscc\result\comparison_tables")
BACKUP_DIR = ROOT / ".codex_presentation" / "backups"

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

ET.register_namespace("p", P)
ET.register_namespace("a", A)
ET.register_namespace("r", R)

SLIDE_W = 1920
SLIDE_H = 1080
EMU = 6350

BLACK = "000000"
DARK_RED = "8B0000"
FONT = "Microsoft YaHei"
MONO = "Consolas"
FONT_SCALE = 0.72


def q(ns: str, tag: str) -> str:
    return f"{{{ns}}}{tag}"


def emu(v: float) -> str:
    return str(int(round(v * EMU)))


class SlideBuilder:
    def __init__(self, sp_tree: ET.Element):
        self.sp_tree = sp_tree
        self.next_id = 10

    def _id(self) -> int:
        self.next_id += 1
        return self.next_id

    def solid_fill(self, color: str) -> ET.Element:
        solid = ET.Element(q(A, "solidFill"))
        ET.SubElement(solid, q(A, "srgbClr"), {"val": color})
        return solid

    def add_title(self, section: str, subtitle: str) -> None:
        self.text(
            70,
            45,
            560,
            70,
            section,
            size=34,
            color=BLACK,
            bold=True,
            underline=True,
            name="section-title",
        )
        self.line(70, 114, 292, 114, color=BLACK, width=3)
        self.text(650, 57, 900, 48, subtitle, size=22, color=BLACK, name="slide-title")

    def text(
        self,
        x: float,
        y: float,
        w: float,
        h: float,
        value: str,
        *,
        size: float = 22,
        color: str = BLACK,
        bold: bool = False,
        align: str = "l",
        valign: str = "top",
        name: str = "text",
        font: str = FONT,
        line_spacing: int | None = None,
        inset: int = 4,
        underline: bool = False,
    ) -> ET.Element:
        size = max(size * FONT_SCALE, 9)
        sp = ET.Element(q(P, "sp"))
        nv = ET.SubElement(sp, q(P, "nvSpPr"))
        ET.SubElement(nv, q(P, "cNvPr"), {"id": str(self._id()), "name": name})
        ET.SubElement(nv, q(P, "cNvSpPr"), {"txBox": "1"})
        ET.SubElement(nv, q(P, "nvPr"))
        sppr = ET.SubElement(sp, q(P, "spPr"))
        xfrm = ET.SubElement(sppr, q(A, "xfrm"))
        ET.SubElement(xfrm, q(A, "off"), {"x": emu(x), "y": emu(y)})
        ET.SubElement(xfrm, q(A, "ext"), {"cx": emu(w), "cy": emu(h)})
        prst = ET.SubElement(sppr, q(A, "prstGeom"), {"prst": "rect"})
        ET.SubElement(prst, q(A, "avLst"))
        ET.SubElement(sppr, q(A, "noFill"))

        tx = ET.SubElement(sp, q(P, "txBody"))
        anchor = {"top": "t", "mid": "ctr", "center": "ctr", "bottom": "b"}.get(valign, "t")
        body = ET.SubElement(
            tx,
            q(A, "bodyPr"),
            {
                "wrap": "square",
                "rtlCol": "0",
                "anchor": anchor,
                "lIns": str(inset * 12700),
                "rIns": str(inset * 12700),
                "tIns": str(inset * 12700),
                "bIns": str(inset * 12700),
            },
        )
        ET.SubElement(body, q(A, "spAutoFit"))
        ET.SubElement(tx, q(A, "lstStyle"))
        paragraphs = value.split("\n") if value else [""]
        for para in paragraphs:
            p_el = ET.SubElement(tx, q(A, "p"))
            p_pr = ET.SubElement(p_el, q(A, "pPr"), {"algn": align})
            if line_spacing:
                lnspc = ET.SubElement(p_pr, q(A, "lnSpc"))
                ET.SubElement(lnspc, q(A, "spcPct"), {"val": str(line_spacing)})
            run = ET.SubElement(p_el, q(A, "r"))
            rpr_attrs = {"lang": "zh-CN", "altLang": "en-US", "sz": str(int(size * 100))}
            if bold:
                rpr_attrs["b"] = "1"
            if underline:
                rpr_attrs["u"] = "sng"
            rpr = ET.SubElement(run, q(A, "rPr"), rpr_attrs)
            rpr.append(self.solid_fill(color))
            ET.SubElement(rpr, q(A, "latin"), {"typeface": font})
            ET.SubElement(rpr, q(A, "ea"), {"typeface": font})
            ET.SubElement(rpr, q(A, "cs"), {"typeface": font})
            ET.SubElement(run, q(A, "t")).text = para
            ET.SubElement(p_el, q(A, "endParaRPr"), {"lang": "zh-CN", "altLang": "en-US", "sz": str(int(size * 100))})
        self.sp_tree.append(sp)
        return sp

    def shape(
        self,
        x: float,
        y: float,
        w: float,
        h: float,
        *,
        kind: str = "rect",
        line_color: str = BLACK,
        line_width: float = 1.4,
        fill_color: str | None = None,
        name: str = "shape",
    ) -> ET.Element:
        sp = ET.Element(q(P, "sp"))
        nv = ET.SubElement(sp, q(P, "nvSpPr"))
        ET.SubElement(nv, q(P, "cNvPr"), {"id": str(self._id()), "name": name})
        ET.SubElement(nv, q(P, "cNvSpPr"))
        ET.SubElement(nv, q(P, "nvPr"))
        sppr = ET.SubElement(sp, q(P, "spPr"))
        xfrm = ET.SubElement(sppr, q(A, "xfrm"))
        ET.SubElement(xfrm, q(A, "off"), {"x": emu(x), "y": emu(y)})
        ET.SubElement(xfrm, q(A, "ext"), {"cx": emu(w), "cy": emu(h)})
        prst = ET.SubElement(sppr, q(A, "prstGeom"), {"prst": kind})
        ET.SubElement(prst, q(A, "avLst"))
        if fill_color:
            sppr.append(self.solid_fill(fill_color))
        else:
            ET.SubElement(sppr, q(A, "noFill"))
        ln = ET.SubElement(sppr, q(A, "ln"), {"w": str(int(line_width * 12700))})
        ln.append(self.solid_fill(line_color))
        self.sp_tree.append(sp)
        return sp

    def line(
        self,
        x1: float,
        y1: float,
        x2: float,
        y2: float,
        *,
        color: str = BLACK,
        width: float = 1.5,
        arrow: bool = False,
        name: str = "line",
    ) -> ET.Element:
        cxn = ET.Element(q(P, "cxnSp"))
        nv = ET.SubElement(cxn, q(P, "nvCxnSpPr"))
        ET.SubElement(nv, q(P, "cNvPr"), {"id": str(self._id()), "name": name})
        ET.SubElement(nv, q(P, "cNvCxnSpPr"))
        ET.SubElement(nv, q(P, "nvPr"))
        sppr = ET.SubElement(cxn, q(P, "spPr"))
        attrs = {}
        left = min(x1, x2)
        top = min(y1, y2)
        if x2 < x1:
            attrs["flipH"] = "1"
        if y2 < y1:
            attrs["flipV"] = "1"
        xfrm = ET.SubElement(sppr, q(A, "xfrm"), attrs)
        ET.SubElement(xfrm, q(A, "off"), {"x": emu(left), "y": emu(top)})
        ET.SubElement(xfrm, q(A, "ext"), {"cx": emu(abs(x2 - x1)), "cy": emu(abs(y2 - y1))})
        prst = ET.SubElement(sppr, q(A, "prstGeom"), {"prst": "line"})
        ET.SubElement(prst, q(A, "avLst"))
        ln = ET.SubElement(sppr, q(A, "ln"), {"w": str(int(width * 12700))})
        ln.append(self.solid_fill(color))
        if arrow:
            ET.SubElement(ln, q(A, "tailEnd"), {"type": "triangle"})
        self.sp_tree.append(cxn)
        return cxn

    def arrow_text(self, x: float, y: float, w: float, title: str, body: str, target: tuple[float, float] | None = None) -> None:
        self.line(x, y + 6, x, y + 100, color=BLACK, width=2)
        self.text(x + 18, y, w - 18, 34, title, size=22, color=DARK_RED, bold=True, name="label-title")
        self.text(x + 18, y + 38, w - 18, 76, body, size=16, color=BLACK, line_spacing=105000, name="label-body")
        if target:
            self.line(x - 14, y + 52, target[0], target[1], color=BLACK, width=1.2, arrow=True)

    def node(
        self,
        x: float,
        y: float,
        w: float,
        h: float,
        label: str,
        *,
        color: str = BLACK,
        line_color: str = BLACK,
        size: float = 17,
        bold: bool = False,
        ellipse: bool = False,
        name: str = "node",
    ) -> None:
        self.shape(x, y, w, h, kind="ellipse" if ellipse else "roundRect", line_color=line_color, line_width=1.4, name=name)
        self.text(x + 4, y + 3, w - 8, h - 6, label, size=size, color=color, bold=bold, align="ctr", valign="mid", name=f"{name}-text")

    def key_icon(self, x: float, y: float, scale: float = 1.0) -> None:
        self.shape(x, y, 38 * scale, 38 * scale, kind="ellipse", line_color=DARK_RED, line_width=2.0, name="key-ring")
        self.line(x + 35 * scale, y + 19 * scale, x + 105 * scale, y + 19 * scale, color=DARK_RED, width=2.4)
        self.line(x + 80 * scale, y + 19 * scale, x + 80 * scale, y + 38 * scale, color=DARK_RED, width=2.4)
        self.line(x + 98 * scale, y + 19 * scale, x + 98 * scale, y + 33 * scale, color=DARK_RED, width=2.4)

    def icon_stack(self, x: float, y: float, title: str) -> None:
        self.shape(x, y, 150, 90, kind="rect", line_color=DARK_RED, line_width=2.2, name="icon-main")
        self.shape(x + 24, y + 26, 150, 90, kind="rect", line_color=BLACK, line_width=1.8, name="icon-back")
        self.line(x + 20, y + 22, x + 130, y + 22, color=DARK_RED, width=2)
        self.text(x - 10, y + 138, 220, 46, title, size=30, color=DARK_RED, bold=True, align="ctr", name="icon-title")

    def mini_table(
        self,
        x: float,
        y: float,
        cols: list[str],
        rows: list[list[str]],
        *,
        col_w: list[float],
        row_h: float = 38,
        font_size: float = 16,
        header_size: float = 16,
        name: str = "table",
    ) -> None:
        total_w = sum(col_w)
        total_h = row_h * (len(rows) + 1)
        self.shape(x, y, total_w, total_h, kind="rect", line_color=BLACK, line_width=1.2, name=f"{name}-box")
        cur = x
        for cw in col_w[:-1]:
            cur += cw
            self.line(cur, y, cur, y + total_h, color=BLACK, width=1.0)
        self.line(x, y + row_h, x + total_w, y + row_h, color=BLACK, width=1.4)
        cur = x
        for j, (c, cw) in enumerate(zip(cols, col_w)):
            self.text(cur + 4, y + 5, cw - 8, row_h - 10, c, size=header_size, color=DARK_RED, bold=True, align="ctr", valign="mid", name=f"{name}-h-{j}")
            cur += cw
        for i, row in enumerate(rows):
            yy = y + row_h * (i + 1)
            if i > 0:
                self.line(x, yy, x + total_w, yy, color=BLACK, width=0.8)
            cur = x
            for j, (cell, cw) in enumerate(zip(row, col_w)):
                self.text(cur + 4, yy + 4, cw - 8, row_h - 8, cell, size=font_size, color=BLACK, align="ctr", valign="mid", name=f"{name}-r{i}c{j}")
                cur += cw

    def bar_chart(
        self,
        x: float,
        y: float,
        w: float,
        h: float,
        labels: list[str],
        series: list[tuple[str, list[float], str]],
        *,
        max_value: float | None = None,
        title: str = "",
    ) -> None:
        if title:
            self.text(x, y - 34, w, 28, title, size=18, color=DARK_RED, bold=True, name="chart-title")
        max_v = max_value or max(max(vals) for _, vals, _ in series) or 1
        plot_x = x + 44
        plot_y = y + 18
        plot_w = w - 60
        plot_h = h - 74
        self.line(plot_x, plot_y + plot_h, plot_x + plot_w, plot_y + plot_h, color=BLACK, width=1.2)
        self.line(plot_x, plot_y, plot_x, plot_y + plot_h, color=BLACK, width=1.2)
        n = len(labels)
        m = len(series)
        slot = plot_w / n
        bar_w = min(30, slot / (m + 1.4))
        for i, lab in enumerate(labels):
            cx = plot_x + i * slot + slot / 2
            self.text(cx - slot / 2, plot_y + plot_h + 8, slot, 24, lab, size=12, color=BLACK, align="ctr", name="chart-x")
            for j, (_, vals, color) in enumerate(series):
                val = vals[i]
                bh = 0 if max_v == 0 else plot_h * val / max_v
                bx = cx - (m * bar_w + (m - 1) * 6) / 2 + j * (bar_w + 6)
                by = plot_y + plot_h - bh
                self.shape(bx, by, bar_w, bh, kind="rect", line_color=color, line_width=0.8, fill_color=color, name="chart-bar")
                if val >= max_v * 0.12:
                    self.text(bx - 10, by - 20, bar_w + 20, 18, f"{int(val)}", size=11, color=BLACK, align="ctr", name="chart-value")
        lx = x + w - 180
        ly = y + 6
        for k, (label, _, color) in enumerate(series):
            self.shape(lx, ly + k * 24, 16, 12, kind="rect", line_color=color, line_width=1, fill_color=color, name="legend")
            self.text(lx + 22, ly + k * 24 - 5, 150, 24, label, size=13, color=BLACK, name="legend-label")


def read_rows(filename: str) -> list[dict[str, str]]:
    with (DATA_DIR / filename).open("r", encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def one(rows: list[dict[str, str]], **conds: str) -> dict[str, str]:
    for row in rows:
        if all(row.get(k) == str(v) for k, v in conds.items()):
            return row
    raise KeyError(conds)


def fmt_s(v: str, nd: int = 3) -> str:
    return f"{float(v):.{nd}f}"


def fmt_kb(v: str, nd: int = 1) -> str:
    return f"{float(v):.{nd}f}"


DATA = {
    "eth_window": read_rows("final_eth_window_compare.csv"),
    "fsq_window": read_rows("final_4sq_window_compare.csv"),
    "eth_keyword": read_rows("final_eth_keyword_compare.csv"),
    "fsq_keyword": read_rows("final_4sq_keyword_compare.csv"),
    "eth_range": read_rows("final_eth_range_compare.csv"),
    "fsq_range": read_rows("final_4sq_range_compare.csv"),
    "eth_data": read_rows("final_eth_data_compare.csv"),
    "fsq_data": read_rows("final_4sq_data_compare.csv"),
}


def rebuild_slide_6(b: SlideBuilder) -> None:
    b.add_title("二、方案设计", "2.1 系统模型")
    xs = [80, 435, 790, 1145, 1500]
    algs = [
        ("SetUp", "初始化密钥与公共参数", "1^λ", "sk, pk\nM_W, M_P\nT_O,T_A,T_R"),
        ("GenIndex", "构建三类认证索引", "D, sk/pk\n对象/关键字/数值", "root_O, root_A, root_R\n写入区块头"),
        ("Trapdoor", "明文查询转编号", "Q, sk\nM_W, M_P", "T_Q\n{id_w},{id_p}"),
        ("Query", "服务端检索并生成VO", "T_Q\nT_O,T_A,T_R", "R, VO\n集合证明+路径"),
        ("Verify", "客户端验证结果可信", "R, VO, pk\n区块头root_*", "1/0\n接受或拒绝"),
    ]
    for i, (x, item) in enumerate(zip(xs, algs)):
        name, subtitle, inp, out = item
        b.shape(x, 165, 300, 310, kind="roundRect", line_color=BLACK, line_width=1.5, name="algorithm-box")
        if i == 0:
            b.key_icon(x + 22, 190, 0.62)
            name_x = x + 104
            name_w = 172
        else:
            name_x = x + 20
            name_w = 260
        b.text(name_x, 183, name_w, 38, name, size=27, color=DARK_RED, bold=True, align="ctr", name="alg-name")
        b.text(x + 24, 226, 252, 38, subtitle, size=16, color=BLACK, align="ctr", name="alg-sub")
        b.line(x + 34, 275, x + 266, 275, color=BLACK, width=1.0)
        b.text(x + 28, 288, 52, 24, "输入", size=15, color=DARK_RED, bold=True, name="input-label")
        b.text(x + 84, 286, 192, 70, inp, size=14, color=BLACK, line_spacing=105000, name="input-body")
        b.text(x + 28, 374, 52, 24, "输出", size=15, color=DARK_RED, bold=True, name="output-label")
        b.text(x + 84, 366, 192, 86, out, size=14, color=BLACK, line_spacing=105000, name="output-body")
        if i < len(xs) - 1:
            b.line(x + 300, 320, xs[i + 1] - 18, 320, color=BLACK, width=1.8, arrow=True)

    b.text(84, 512, 680, 40, "示例：一条查询如何流过五个算法", size=25, color=DARK_RED, bold=True, name="example-title")
    b.text(
        86,
        560,
        560,
        54,
        '示例：Q = "住院记录" AND "理赔" ∧ 金额∈[2,6]',
        size=20,
        color=BLACK,
        name="example-query",
    )
    b.shape(78, 642, 1720, 236, kind="roundRect", line_color=BLACK, line_width=1.2, name="example-frame")
    steps = [
        ("sk/pk", "Setup输出密钥\n钥匙表示私钥/公钥", DARK_RED),
        ("T_Q", "Trapdoor得到\n{id_住院,id_理赔,\nid_01*,id_10*,id_110}", BLACK),
        ("R, VO", "Query返回\nR={o3,o8}\nVO=路径+集合证明", BLACK),
        ("Verify=1", "DU用 pk 和 root_* 验证\n对象证明与区块头一致", DARK_RED),
    ]
    sx = [130, 520, 960, 1390]
    for i, (x, (head, body, color)) in enumerate(zip(sx, steps)):
        b.node(x, 690, 260, 58, head, color=color, line_color=color, size=24, bold=True, name="example-node")
        b.text(x - 18, 765, 296, 78, body, size=17, color=BLACK, align="ctr", line_spacing=105000, name="example-body")
        if i == 0:
            b.key_icon(x + 35, 708, 0.48)
        if i < len(sx) - 1:
            b.line(x + 270, 719, sx[i + 1] - 18, 719, color=BLACK, width=1.6, arrow=True)
    b.text(86, 920, 1700, 58, "公共阐述：链上只保存 root_O/root_A/root_R；DU 不保存完整链下索引，只用根摘要验证 SP 返回的结果与 VO。", size=22, color=BLACK, name="public-explain")


def rebuild_slide_8(b: SlideBuilder) -> None:
    b.add_title("二、方案设计", "2.2 明文变成密文")
    b.text(96, 152, 360, 42, "明文对象", size=28, color=DARK_RED, bold=True, name="plain-title")
    b.shape(82, 210, 390, 620, kind="roundRect", line_color=BLACK, line_width=1.5, name="plain-box")
    b.text(116, 248, 320, 54, "关键字", size=24, color=DARK_RED, bold=True, align="ctr", name="kw-head")
    b.text(118, 300, 330, 86, 'w = "住院记录"\nw = "理赔材料"', size=21, color=BLACK, align="ctr", line_spacing=110000, name="kw-values")
    b.line(122, 410, 432, 410, color=BLACK, width=1.0)
    b.text(116, 446, 320, 54, "数值", size=24, color=DARK_RED, bold=True, align="ctr", name="val-head")
    b.text(118, 500, 330, 92, "v = 4\n范围 [2,6]", size=21, color=BLACK, align="ctr", line_spacing=110000, name="val-values")
    b.text(114, 665, 334, 84, "明文只在 DO/DU 侧出现；服务端之后只面对标签和编号。", size=19, color=BLACK, align="ctr", line_spacing=112000, name="plain-note")

    b.text(610, 152, 560, 42, "统一转换入口", size=28, color=DARK_RED, bold=True, align="ctr", name="entry-title")
    b.shape(535, 210, 700, 620, kind="roundRect", line_color=BLACK, line_width=1.5, name="entry-box")
    b.node(590, 275, 170, 52, "规范化", color=BLACK, line_color=BLACK, size=18, bold=True, name="norm1")
    b.node(820, 275, 220, 52, "τ(w)=F(sk,w)", color=DARK_RED, line_color=DARK_RED, size=18, bold=True, name="tag1")
    b.node(1090, 275, 96, 52, "id_w", color=BLACK, line_color=BLACK, size=20, bold=True, name="idw")
    b.text(560, 230, 210, 32, "关键字通道", size=19, color=DARK_RED, bold=True, name="kw-channel")
    b.line(760, 301, 820, 301, color=BLACK, width=1.4, arrow=True)
    b.line(1040, 301, 1090, 301, color=BLACK, width=1.4, arrow=True)
    b.text(590, 350, 600, 48, '例：F(sk,"住院记录") → τ_w → id_27', size=18, color=BLACK, align="ctr", name="kw-example")
    b.line(570, 430, 1205, 430, color=BLACK, width=1.0)
    b.node(590, 500, 170, 52, "归一化", color=BLACK, line_color=BLACK, size=18, bold=True, name="norm2")
    b.node(820, 500, 220, 52, "TR(v)", color=DARK_RED, line_color=DARK_RED, size=20, bold=True, name="tr")
    b.node(1090, 500, 96, 52, "id_p", color=BLACK, line_color=BLACK, size=20, bold=True, name="idp")
    b.text(560, 456, 210, 32, "数值通道", size=19, color=DARK_RED, bold=True, name="val-channel")
    b.line(760, 526, 820, 526, color=BLACK, width=1.4, arrow=True)
    b.line(1040, 526, 1090, 526, color=BLACK, width=1.4, arrow=True)
    b.text(590, 575, 600, 82, "例：4=(100)₂，TR(4)={1*,10*,100}\n[2,6] 被覆盖为 {01*,10*,110}", size=18, color=BLACK, align="ctr", line_spacing=110000, name="val-example")

    b.line(1235, 520, 1332, 520, color=BLACK, width=1.8, arrow=True)
    b.text(1384, 152, 390, 42, "索引只见编号", size=28, color=DARK_RED, bold=True, align="ctr", name="index-title")
    b.shape(1322, 210, 490, 620, kind="roundRect", line_color=BLACK, line_width=1.5, name="index-box")
    b.node(1390, 265, 350, 58, "AttDigest(id_w)", color=BLACK, line_color=BLACK, size=22, bold=True, name="att-entry")
    b.node(1390, 365, 350, 58, "RngDigest(id_p)", color=BLACK, line_color=BLACK, size=22, bold=True, name="rng-entry")
    b.text(1368, 466, 398, 78, "M_W: τ(w) → id_w\nM_P: τ(p) → id_p", size=22, color=DARK_RED, bold=True, align="ctr", line_spacing=115000, name="maps")
    b.text(1354, 600, 420, 94, "两类明文条件共用“标签→编号”接口，后续索引不直接处理明文词表或明文数值。", size=20, color=BLACK, align="ctr", line_spacing=112000, name="unified-note")
    b.text(118, 892, 1640, 60, "这页的核心：关键字和数值不是两套割裂流程，而是都被统一压到编号空间，再进入三类认证索引。", size=24, color=BLACK, align="ctr", name="bottom-note")


def rebuild_slide_10(b: SlideBuilder) -> None:
    b.add_title("二、研究工作进展", "2.4 AttDigest支持布尔查询")
    b.text(86, 150, 1050, 38, "带认证能力的倒排索引：叶节点给集合，内部节点给根摘要，集合运算给 Acc 证明", size=22, color=BLACK, name="lead")
    root = (565, 230)
    b.node(520, 205, 90, 48, "root_A", color=DARK_RED, line_color=DARK_RED, size=18, bold=True, name="root")
    mids = [(300, 350, "id_a"), (565, 350, "id_b"), (830, 350, "id_c")]
    for x, y, label in mids:
        b.line(root[0], root[1] + 24, x + 45, y, color=BLACK, width=1.2)
        b.node(x, y, 90, 44, label, color=BLACK, line_color=BLACK, size=17, bold=True, name="kw-node")
        for k in range(3):
            lx = x - 72 + k * 72
            b.line(x + 45, y + 44, lx + 52, 505, color=BLACK, width=1.0)
            b.node(lx, 505, 104, 50, f"S_{label[-1]}[{k+1}]", color=BLACK, line_color=DARK_RED if k == 1 else BLACK, size=15, name="leaf")
    b.text(112, 572, 1050, 36, "叶节点：关键字编号 → 对象编号集合；Merkle 路径证明集合来自当前 root_A", size=19, color=BLACK, name="leaf-note")
    b.node(300, 685, 120, 56, "S_a", color=BLACK, line_color=BLACK, size=20, bold=True, name="set-a")
    b.node(500, 685, 120, 56, "S_b", color=BLACK, line_color=BLACK, size=20, bold=True, name="set-b")
    b.node(400, 800, 120, 60, "∩", color=DARK_RED, line_color=DARK_RED, size=32, bold=True, name="intersect")
    b.node(710, 685, 120, 56, "S_c", color=BLACK, line_color=BLACK, size=20, bold=True, name="set-c")
    b.node(585, 800, 120, 60, "∪", color=DARK_RED, line_color=DARK_RED, size=32, bold=True, name="union")
    b.node(805, 800, 150, 60, "R_W", color=BLACK, line_color=BLACK, size=24, bold=True, name="rw")
    b.line(360, 741, 445, 800, color=BLACK, width=1.2, arrow=True)
    b.line(560, 741, 475, 800, color=BLACK, width=1.2, arrow=True)
    b.line(520, 830, 585, 830, color=BLACK, width=1.2, arrow=True)
    b.line(770, 741, 660, 800, color=BLACK, width=1.2, arrow=True)
    b.line(705, 830, 805, 830, color=BLACK, width=1.2, arrow=True)
    b.text(238, 906, 830, 38, "集合运算以 AND/OR 为主体；Acc 累加器证明中间结果未被篡改。", size=20, color=BLACK, align="ctr", name="acc-note")

    b.arrow_text(1350, 250, 430, "叶节点", "维护关键字编号对应的对象编号集合。", target=(938, 530))
    b.arrow_text(1350, 430, 430, "Merkle路径", "证明某个叶节点确实属于当前认证索引。", target=(590, 250))
    b.arrow_text(1350, 610, 430, "Acc累加器证明", "证明 AND / OR 等集合运算没有被篡改。", target=(595, 832))


def rebuild_slide_11(b: SlideBuilder) -> None:
    b.add_title("二、研究工作进展", "2.5 RngDigest支持范围查询")
    b.text(86, 150, 1110, 38, "范围查询先拆成前缀关键字，再进入与关键字查询相同的集合认证框架", size=22, color=BLACK, name="lead")
    b.node(505, 210, 170, 54, "[2,6]", color=DARK_RED, line_color=DARK_RED, size=24, bold=True, name="range")
    prefixes = [(210, 360, "01*"), (505, 360, "10*"), (800, 360, "110")]
    for x, y, pfx in prefixes:
        b.line(590, 264, x + 85, y, color=BLACK, width=1.2)
        b.node(x, y, 170, 52, pfx, color=BLACK, line_color=BLACK, size=22, bold=True, name="prefix")
        b.line(x + 85, y + 52, x + 85, 500, color=BLACK, width=1.0, arrow=True)
        b.node(x + 20, 500, 130, 54, f"S_{pfx}", color=BLACK, line_color=DARK_RED, size=17, bold=True, name="prefix-set")
    b.text(180, 590, 825, 40, "范围节点例外：不是直接查一个叶子，而是先展开成多个前缀叶节点", size=20, color=BLACK, align="ctr", name="range-note")
    b.node(455, 680, 220, 64, "前缀∪", color=DARK_RED, line_color=DARK_RED, size=28, bold=True, name="prefix-union")
    for x, y, _ in prefixes:
        b.line(x + 85, 554, 565, 680, color=BLACK, width=1.2, arrow=True)
    b.node(792, 680, 150, 64, "S_kw", color=BLACK, line_color=BLACK, size=24, bold=True, name="keyword-set")
    b.node(650, 800, 170, 64, "∩ / ∪", color=DARK_RED, line_color=DARK_RED, size=28, bold=True, name="bool-op")
    b.node(925, 800, 160, 64, "R_R", color=BLACK, line_color=BLACK, size=25, bold=True, name="range-result")
    b.line(675, 712, 704, 800, color=BLACK, width=1.2, arrow=True)
    b.line(865, 744, 760, 800, color=BLACK, width=1.2, arrow=True)
    b.line(820, 832, 925, 832, color=BLACK, width=1.2, arrow=True)
    b.text(410, 912, 760, 38, "子前缀并集先由 Acc 证明，再与其他维度/关键字做布尔运算。", size=20, color=BLACK, align="ctr", name="acc-note")
    b.arrow_text(1350, 250, 430, "叶节点", "维护前缀编号对应的对象编号集合。", target=(590, 525))
    b.arrow_text(1350, 430, 430, "Merkle路径", "证明前缀叶节点来自当前 RngDigest 根。", target=(590, 238))
    b.arrow_text(1350, 610, 430, "Acc累加器证明", "先证明子前缀并集，再证明范围与关键字之间的集合关系。", target=(565, 710))


def rebuild_slide_12(b: SlideBuilder) -> None:
    b.add_title("二、研究工作进展", "2.6 验证结果")
    cols = [(72, "① VO组成"), (690, "② DAG验证结构"), (1325, "③ 验证结果")]
    for x, title in cols:
        b.text(x, 150, 500, 40, title, size=26, color=DARK_RED, bold=True, name="col-title")

    # Column 1: VO components
    x = 72
    b.node(x + 120, 255, 220, 56, "VO", color=DARK_RED, line_color=DARK_RED, size=26, bold=True, name="vo")
    parts = [("Merkle证明", "叶节点来源"), ("Acc证明", "集合运算"), ("Obj证明", "对象一致")]
    for i, (head, body) in enumerate(parts):
        yy = 420 + i * 140
        b.line(x + 230, 311, x + 230, yy, color=BLACK, width=1.0, arrow=True)
        b.node(x + 80, yy, 300, 58, head, color=BLACK, line_color=BLACK, size=21, bold=True, name="vo-part")
        b.text(x + 92, yy + 68, 276, 34, body, size=17, color=DARK_RED, align="ctr", name="vo-part-body")

    # Column 2: verification DAG
    x = 690
    b.node(x + 20, 270, 145, 52, "kw₁", color=BLACK, line_color=BLACK, size=20, bold=True, name="dag-leaf")
    b.node(x + 190, 270, 145, 52, "kw₂", color=BLACK, line_color=BLACK, size=20, bold=True, name="dag-leaf")
    b.node(x + 380, 240, 175, 52, "p₁,p₂,p₃", color=BLACK, line_color=BLACK, size=20, bold=True, name="dag-prefix")
    b.node(x + 372, 350, 190, 58, "前缀∪", color=DARK_RED, line_color=DARK_RED, size=24, bold=True, name="dag-prefix-union")
    b.line(x + 468, 292, x + 468, 350, color=BLACK, width=1.1, arrow=True)
    b.node(x + 105, 460, 185, 64, "∩ / ∪", color=DARK_RED, line_color=DARK_RED, size=28, bold=True, name="dag-bool")
    b.line(x + 92, 322, x + 155, 460, color=BLACK, width=1.1, arrow=True)
    b.line(x + 262, 322, x + 220, 460, color=BLACK, width=1.1, arrow=True)
    b.line(x + 468, 408, x + 250, 460, color=BLACK, width=1.1, arrow=True)
    b.node(x + 185, 630, 230, 62, "对象ID集合", color=BLACK, line_color=BLACK, size=22, bold=True, name="dag-ids")
    b.line(x + 198, 524, x + 300, 630, color=BLACK, width=1.1, arrow=True)
    b.node(x + 190, 805, 220, 60, "ObjReg对象证明", color=DARK_RED, line_color=DARK_RED, size=20, bold=True, name="dag-obj")
    b.line(x + 300, 692, x + 300, 805, color=BLACK, width=1.1, arrow=True)
    b.text(x + 30, 905, 520, 44, "大节点负责集合运算；叶节点主要核验 Merkle 路径，范围叶先合并。", size=18, color=BLACK, align="ctr", name="dag-note")

    # Column 3: result
    x = 1325
    b.node(x + 50, 285, 380, 58, "root_A / root_R / root_O", color=BLACK, line_color=BLACK, size=22, bold=True, name="roots")
    b.node(x + 70, 455, 340, 58, "区块头承诺", color=DARK_RED, line_color=DARK_RED, size=24, bold=True, name="block")
    b.line(x + 240, 343, x + 240, 455, color=BLACK, width=1.2, arrow=True)
    b.text(x + 165, 378, 150, 42, "逐一对齐", size=18, color=BLACK, align="ctr", name="align")
    b.node(x + 88, 635, 304, 58, "对象证明引出 R", color=BLACK, line_color=BLACK, size=22, bold=True, name="object-proof")
    b.line(x + 240, 513, x + 240, 635, color=BLACK, width=1.2, arrow=True)
    b.node(x + 125, 805, 230, 64, "Verify=1", color=DARK_RED, line_color=DARK_RED, size=26, bold=True, name="verify")
    b.line(x + 240, 693, x + 240, 805, color=BLACK, width=1.2, arrow=True)
    b.line(585, 540, 650, 540, color=BLACK, width=1.4, arrow=True)
    b.line(1260, 540, 1310, 540, color=BLACK, width=1.4, arrow=True)


def rebuild_slide_13(b: SlideBuilder) -> None:
    b.add_title("三、理论与实验分析", "3.1 安全性证明")
    b.text(92, 152, 920, 38, "主体证明围绕正确性与完备性：若错误结果仍能通过验证，则必与根摘要或 Acc 证明矛盾", size=22, color=BLACK, name="lead")
    b.node(230, 245, 360, 64, "反证假设", color=DARK_RED, line_color=DARK_RED, size=27, bold=True, name="contradiction")
    b.text(240, 318, 340, 50, "SP 返回错误或漏查，但 DU 仍输出 Verify=1", size=18, color=BLACK, align="ctr", line_spacing=108000, name="assumption")
    b.node(110, 470, 300, 70, "正确性", color=BLACK, line_color=BLACK, size=25, bold=True, name="correctness")
    b.text(120, 548, 280, 58, "返回对象不满足查询条件", size=18, color=BLACK, align="ctr", name="correctness-body")
    b.node(520, 470, 300, 70, "完备性", color=BLACK, line_color=BLACK, size=25, bold=True, name="completeness")
    b.text(530, 548, 280, 58, "存在满足条件对象被遗漏", size=18, color=BLACK, align="ctr", name="completeness-body")
    b.line(410, 365, 260, 470, color=BLACK, width=1.2, arrow=True)
    b.line(410, 365, 670, 470, color=BLACK, width=1.2, arrow=True)
    b.node(250, 700, 430, 72, "Merkle 根 / Acc 集合证明\n至少一项无法通过", color=DARK_RED, line_color=DARK_RED, size=22, bold=True, name="fail-proof")
    b.line(260, 606, 395, 700, color=BLACK, width=1.2, arrow=True)
    b.line(670, 606, 520, 700, color=BLACK, width=1.2, arrow=True)
    b.node(315, 860, 300, 66, "与 Verify=1 矛盾\n定理成立", color=BLACK, line_color=BLACK, size=23, bold=True, name="theorem")
    b.line(465, 772, 465, 860, color=BLACK, width=1.3, arrow=True)

    b.text(1015, 220, 340, 36, "定理表达", size=26, color=DARK_RED, bold=True, name="theorem-title")
    b.shape(990, 270, 760, 250, kind="roundRect", line_color=BLACK, line_width=1.3, name="theorem-box")
    b.text(1028, 300, 700, 62, "正确性：若验证通过，返回对象必满足查询条件。", size=22, color=BLACK, name="correct-theorem")
    b.text(1028, 386, 700, 62, "完备性：若验证通过，所有满足条件对象均被覆盖。", size=22, color=BLACK, name="complete-theorem")
    b.text(1015, 585, 340, 36, "简短说明", size=26, color=DARK_RED, bold=True, name="privacy-title")
    b.shape(990, 635, 760, 270, kind="roundRect", line_color=BLACK, line_width=1.3, name="privacy-box")
    b.text(1028, 665, 700, 60, "查询隐私：Q 被转换为 T_Q，服务端只见标签/编号。", size=21, color=BLACK, name="query-privacy")
    b.text(1028, 755, 700, 60, "数据隐私：对象以密文保存，索引不暴露明文语义。", size=21, color=BLACK, name="data-privacy")
    b.text(1028, 840, 700, 36, "证明重点不在展开长公式，而在说明每类伪造都会落到可验证结构上。", size=18, color=DARK_RED, name="short-proof")


def rebuild_slide_14(b: SlideBuilder) -> None:
    b.add_title("三、理论与实验分析", "3.2 功能分析")
    b.text(100, 148, 980, 38, "同一类布尔+范围查询，VSCC 和 vChain+ 的功能差异主要来自“是否先进入密态编号空间”", size=22, color=BLACK, name="lead")
    b.text(170, 220, 280, 36, "VSCC", size=28, color=DARK_RED, bold=True, align="ctr", name="vscc-title")
    b.shape(95, 270, 690, 290, kind="roundRect", line_color=BLACK, line_width=1.3, name="vscc-box")
    b.node(135, 330, 150, 54, "明文Q", color=BLACK, line_color=BLACK, size=20, bold=True, name="vscc-node")
    b.node(340, 330, 210, 54, "F(sk,·)→编号", color=DARK_RED, line_color=DARK_RED, size=20, bold=True, name="vscc-node")
    b.node(600, 330, 140, 54, "ADS", color=BLACK, line_color=BLACK, size=20, bold=True, name="vscc-node")
    b.line(285, 357, 340, 357, color=BLACK, width=1.2, arrow=True)
    b.line(550, 357, 600, 357, color=BLACK, width=1.2, arrow=True)
    b.text(150, 430, 600, 70, "AttDigest 支持关键字/布尔；RngDigest 将范围转前缀并集；ObjReg 给对象证明。", size=19, color=BLACK, align="ctr", line_spacing=112000, name="vscc-desc")
    b.text(1075, 220, 300, 36, "vChain+", size=28, color=DARK_RED, bold=True, align="ctr", name="vchain-title")
    b.shape(975, 270, 690, 290, kind="roundRect", line_color=BLACK, line_width=1.3, name="vchain-box")
    b.node(1018, 330, 160, 54, "明文Q", color=BLACK, line_color=BLACK, size=20, bold=True, name="vc-node")
    b.node(1235, 330, 190, 54, "范围索引", color=DARK_RED, line_color=DARK_RED, size=20, bold=True, name="vc-node")
    b.node(1490, 330, 130, 54, "VO", color=BLACK, line_color=BLACK, size=20, bold=True, name="vc-node")
    b.line(1178, 357, 1235, 357, color=BLACK, width=1.2, arrow=True)
    b.line(1425, 357, 1490, 357, color=BLACK, width=1.2, arrow=True)
    b.text(1028, 430, 600, 70, "直接面向明文数据与明文查询语义；验证能力保留，但缺少密态保护层。", size=19, color=BLACK, align="ctr", line_spacing=112000, name="vchain-desc")
    b.line(860, 260, 860, 570, color=BLACK, width=1.0)
    b.text(760, 590, 290, 36, "功能对比落点", size=25, color=DARK_RED, bold=True, align="ctr", name="table-title")
    rows = [
        ["布尔查询", "支持", "支持", "集合交并验证"],
        ["范围查询", "支持", "支持", "VSCC 先转前缀"],
        ["数据隐私", "支持", "不支持", "密文对象与编号索引"],
        ["查询隐私", "支持", "不支持", "陷门隐藏明文语义"],
        ["可验证性", "支持", "支持", "根摘要与 VO 对齐"],
    ]
    b.mini_table(235, 645, ["能力", "VSCC", "vChain+", "说明"], rows, col_w=[260, 220, 220, 600], row_h=48, font_size=18, header_size=19, name="feature")


def rebuild_slide_15(b: SlideBuilder) -> None:
    b.add_title("三、理论与实验分析", "3.3 ADS构建")
    b.icon_stack(120, 235, "ADS\n构建")
    b.text(72, 520, 330, 170, "三类索引共同决定构建开销；其中 RngDigest 是密文范围查询的主要成本来源。", size=22, color=BLACK, align="ctr", line_spacing=112000, name="left-note")
    b.text(470, 160, 1180, 38, "关键实验结论", size=30, color=DARK_RED, bold=True, name="key-title")
    conclusions = [
        "w=16 时，VSCC 构建时间整体高于 vChain+，4SQ 数据集差距较小但存储差距明显。",
        "4SQ 的 VSCC ADS 大小为 7483.646 KB，约为 vChain+ 的 4.76×。",
        "新增开销主要集中在 RngDigest：4SQ 中范围索引占 VSCC ADS 的 95.75%。",
    ]
    y = 222
    for c in conclusions:
        b.text(505, y, 1160, 44, f"· {c}", size=22, color=BLACK, name="conclusion")
        y += 70
    eth = one(DATA["eth_window"], window_size="16", query_type="and")
    fsq = one(DATA["fsq_window"], window_size="16", query_type="and")
    rows = [
        ["ETH", fmt_s(eth["vscc_build_s"]), fmt_s(eth["vchain_build_s"]), fmt_kb(eth["vscc_ads_kb"]), fmt_kb(eth["vchain_ads_kb"]), fmt_kb(eth["vscc_range_kb"])],
        ["4SQ", fmt_s(fsq["vscc_build_s"]), fmt_s(fsq["vchain_build_s"]), fmt_kb(fsq["vscc_ads_kb"]), fmt_kb(fsq["vchain_ads_kb"]), fmt_kb(fsq["vscc_range_kb"])],
    ]
    b.text(470, 515, 1180, 38, "关键数据：w=16", size=28, color=DARK_RED, bold=True, name="data-title")
    b.mini_table(470, 580, ["数据集", "VSCC构建(s)", "vChain+(s)", "VSCC ADS(KB)", "vChain+ ADS(KB)", "RngDigest(KB)"], rows, col_w=[130, 210, 190, 230, 230, 210], row_h=56, font_size=18, header_size=17, name="ads-data")
    b.text(472, 780, 1180, 44, "读法：时间体现构建成本；ADS 大小体现链下索引存储压力，RngDigest 越大，范围查询越重。", size=20, color=BLACK, name="read-note")


def kw_rows(dataset: str) -> dict[str, list[int]]:
    rows = DATA["eth_keyword" if dataset == "ETH" else "fsq_keyword"]
    out = {"AND": [], "OR": []}
    for k in ["1", "2", "4", "8"]:
        for qt, label in [("and", "AND"), ("or", "OR")]:
            r = one(rows, keyword_count=k, keyword_band="high", query_type=qt)
            out[label].append(int(float(r["vscc_result_size"])))
    return out


def rebuild_slide_16(b: SlideBuilder) -> None:
    b.add_title("三、理论与实验分析", "3.4 关键字数量影响")
    b.text(116, 245, 240, 54, "AND", size=38, color=DARK_RED, bold=True, align="ctr", name="and-icon")
    b.line(145, 330, 330, 330, color=BLACK, width=2)
    b.text(116, 372, 240, 54, "OR", size=38, color=DARK_RED, bold=True, align="ctr", name="or-icon")
    b.text(82, 500, 330, 160, "关键字数量本身不是唯一变量，命中对象规模决定 Query/Verify/VO 的实际增长。", size=22, color=BLACK, align="ctr", line_spacing=112000, name="left-note")
    b.text(470, 160, 1180, 38, "关键实验结论", size=30, color=DARK_RED, bold=True, name="key-title")
    bullets = [
        "AND 在 2/4/8 个关键字时命中为 0，新增关键字主要增加证明路径和集合关系。",
        "OR 命中对象随关键字数量扩大，查询时间与 VO 大小更敏感。",
        "high 频率带下，VSCC 查询时间低于 vChain+，验证时间仍控制在 0.1s 内。",
    ]
    y = 222
    for c in bullets:
        b.text(505, y, 1160, 44, f"· {c}", size=22, color=BLACK, name="conclusion")
        y += 70
    eth = kw_rows("ETH")
    fsq = kw_rows("4SQ")
    table_rows = [
        ["ETH AND"] + [str(v) for v in eth["AND"]],
        ["ETH OR"] + [str(v) for v in eth["OR"]],
        ["4SQ AND"] + [str(v) for v in fsq["AND"]],
        ["4SQ OR"] + [str(v) for v in fsq["OR"]],
    ]
    b.text(470, 490, 1180, 38, "关键数据：1 / 2 / 4 / 8 个关键字下的命中对象", size=28, color=DARK_RED, bold=True, name="data-title")
    b.mini_table(470, 550, ["查询", "1", "2", "4", "8"], table_rows, col_w=[190, 160, 160, 160, 160], row_h=46, font_size=18, header_size=19, name="kw-hit")
    b.bar_chart(1320, 590, 470, 300, ["1", "2", "4", "8"], [("ETH OR", eth["OR"], DARK_RED), ("4SQ OR", fsq["OR"], BLACK)], title="OR 命中对象增长")


def range_hits(rows_key: str, query_type: str = "range_1d") -> tuple[list[str], list[int], list[float], list[float]]:
    rows = [r for r in DATA[rows_key] if r["query_type"] == query_type]
    rows.sort(key=lambda r: float(r["range_ratio"]))
    return (
        [r["range_ratio"] for r in rows],
        [int(float(r["vscc_result_size"])) for r in rows],
        [float(r["vscc_query_s"]) for r in rows],
        [float(r["vscc_vo_kb"]) for r in rows],
    )


def rebuild_slide_17(b: SlideBuilder) -> None:
    b.add_title("三、理论与实验分析", "3.4 范围选择率影响")
    b.text(95, 260, 300, 70, "[α, β]", size=44, color=DARK_RED, bold=True, align="ctr", name="range-icon")
    b.line(128, 350, 360, 350, color=BLACK, width=2.2)
    b.line(128, 350, 128, 394, color=BLACK, width=2.2)
    b.line(360, 350, 360, 394, color=BLACK, width=2.2)
    b.text(82, 500, 330, 160, "选择率决定候选对象规模，也会改变最小前缀覆盖的粗细。", size=22, color=BLACK, align="ctr", line_spacing=112000, name="left-note")
    b.text(470, 160, 1180, 38, "关键实验结论", size=30, color=DARK_RED, bold=True, name="key-title")
    bullets = [
        "一维范围命中随选择率扩大：ETH 为 2→525，4SQ 为 1→468。",
        "选择率 0.5 时前缀覆盖更粗，VSCC 查询时间与 VO 大小出现回落。",
        "4SQ 二维范围命中从 0→423，验证与 VO 成本明显高于一维。",
    ]
    y = 222
    for c in bullets:
        b.text(505, y, 1160, 44, f"· {c}", size=22, color=BLACK, name="conclusion")
        y += 70
    labels, eth_hits, _, _ = range_hits("eth_range", "range_1d")
    _, fsq_hits, _, _ = range_hits("fsq_range", "range_1d")
    b.text(470, 490, 1180, 38, "关键数据：不同范围选择率下的一维命中对象", size=28, color=DARK_RED, bold=True, name="data-title")
    b.bar_chart(500, 585, 1010, 320, labels, [("ETH", eth_hits, DARK_RED), ("4SQ", fsq_hits, BLACK)], title="命中对象数")
    b.text(500, 930, 1060, 34, "横轴为选择率；柱高为 VSCC/vChain+ 共同命中对象数。", size=18, color=BLACK, align="ctr", name="chart-note")


def data_hits(rows_key: str, query_type: str) -> tuple[list[str], list[int]]:
    rows = [r for r in DATA[rows_key] if r["query_type"] == query_type]
    rows.sort(key=lambda r: float(r["data_ratio"]))
    return [r["data_ratio"] for r in rows], [int(float(r["vscc_result_size"])) for r in rows]


def rebuild_slide_18(b: SlideBuilder) -> None:
    b.add_title("三、理论与实验分析", "3.4 数据比例影响")
    b.text(50, 250, 390, 68, "10% → 100%", size=28, color=DARK_RED, bold=True, align="ctr", name="ratio-icon")
    for i, h in enumerate([38, 70, 110]):
        b.shape(130 + i * 70, 410 - h, 42, h, kind="rect", line_color=DARK_RED if i == 2 else BLACK, fill_color=DARK_RED if i == 2 else BLACK, line_width=1, name="ratio-bar")
    b.text(82, 500, 330, 160, "数据比例改变活动样本，但实际开销仍由命中对象和证明数量共同决定。", size=22, color=BLACK, align="ctr", line_spacing=112000, name="left-note")
    b.text(470, 160, 1180, 38, "关键实验结论", size=30, color=DARK_RED, bold=True, name="key-title")
    bullets = [
        "数据比例影响不严格单调，抽样分布会改变实际命中集合。",
        "ETH 的 AND 查询在 0.5 比例处出现 125 个命中，因此开销抬升。",
        "范围查询更直接受命中对象驱动，4SQ 在 0.1 比例处命中 413 个对象。",
    ]
    y = 222
    for c in bullets:
        b.text(505, y, 1160, 44, f"· {c}", size=22, color=BLACK, name="conclusion")
        y += 70
    labels, eth_r = data_hits("eth_data", "range_1d")
    _, fsq_r = data_hits("fsq_data", "range_1d")
    _, eth_and = data_hits("eth_data", "and")
    b.text(470, 490, 1180, 38, "关键数据：数据比例变化下的命中对象", size=28, color=DARK_RED, bold=True, name="data-title")
    b.bar_chart(500, 585, 970, 320, labels, [("ETH R1D", eth_r, DARK_RED), ("4SQ R1D", fsq_r, BLACK)], title="范围查询命中对象")
    b.text(1510, 610, 250, 48, "ETH AND\n离群点", size=22, color=DARK_RED, bold=True, align="ctr", name="outlier-title")
    b.mini_table(1485, 690, ["比例", "命中"], [[labels[i], str(eth_and[i])] for i in range(len(labels))], col_w=[110, 110], row_h=40, font_size=16, header_size=16, name="and-outlier")


def rebuild_slide_19(b: SlideBuilder) -> None:
    b.add_title("三、理论与实验分析", "3.4 窗口大小影响")
    b.shape(110, 245, 260, 90, kind="rect", line_color=BLACK, line_width=2, name="window-outer")
    b.shape(155, 270, 140, 44, kind="rect", line_color=DARK_RED, line_width=2.2, name="window-inner")
    b.line(295, 292, 390, 292, color=BLACK, width=2.2, arrow=True)
    b.text(90, 390, 330, 50, "滑动窗口", size=32, color=DARK_RED, bold=True, align="ctr", name="window-icon-text")
    b.text(82, 500, 330, 160, "窗口越大，活动历史越长，命中集合、VO 与 ADS 存储会同步承压。", size=22, color=BLACK, align="ctr", line_spacing=112000, name="left-note")
    b.text(470, 160, 1180, 38, "关键实验结论", size=30, color=DARK_RED, bold=True, name="key-title")
    bullets = [
        "OR 命中随窗口扩大明显上升：ETH 为 16→262，4SQ 为 13→528。",
        "VSCC 的 OR 查询时间仍较低：ETH 最大 0.072s，4SQ 最大 0.177s。",
        "4SQ ADS 从 949.7KB 增至 13568.8KB，范围索引是大窗口下主要压力。",
    ]
    y = 222
    for c in bullets:
        b.text(505, y, 1160, 44, f"· {c}", size=22, color=BLACK, name="conclusion")
        y += 70
    eth_or = [one(DATA["eth_window"], window_size=str(w), query_type="or") for w in [2, 4, 8, 16, 32]]
    fsq_or = [one(DATA["fsq_window"], window_size=str(w), query_type="or") for w in [2, 4, 8, 16, 32]]
    eth_r = [one(DATA["eth_window"], window_size=str(w), query_type="range_1d") for w in [2, 4, 8, 16, 32]]
    fsq_r = [one(DATA["fsq_window"], window_size=str(w), query_type="range_1d") for w in [2, 4, 8, 16, 32]]
    rows = []
    for i, w in enumerate([2, 4, 8, 16, 32]):
        rows.append([
            str(w),
            eth_or[i]["vscc_result_size"],
            fsq_or[i]["vscc_result_size"],
            eth_r[i]["vscc_result_size"],
            fsq_r[i]["vscc_result_size"],
            fmt_kb(fsq_or[i]["vscc_ads_kb"]),
        ])
    b.text(470, 490, 1180, 38, "建议保留的关键表格：窗口大小 → 命中对象与 ADS 压力", size=28, color=DARK_RED, bold=True, name="data-title")
    b.mini_table(470, 560, ["w", "ETH OR", "4SQ OR", "ETH R1D", "4SQ R1D", "4SQ ADS(KB)"], rows, col_w=[90, 150, 150, 155, 155, 205], row_h=46, font_size=17, header_size=16, name="window-table")
    b.bar_chart(1345, 625, 430, 255, ["2", "4", "8", "16", "32"], [("ETH OR", [int(r["vscc_result_size"]) for r in eth_or], DARK_RED), ("4SQ OR", [int(r["vscc_result_size"]) for r in fsq_or], BLACK)], title="OR 命中对象")


def rebuild_slide_20(b: SlideBuilder) -> None:
    b.add_title("四、总结与展望", "")
    b.text(210, 160, 260, 44, "总结", size=34, color=DARK_RED, bold=True, align="ctr", name="summary-title")
    b.text(1280, 160, 260, 44, "展望", size=34, color=DARK_RED, bold=True, align="ctr", name="outlook-title")
    b.line(960, 180, 960, 900, color=BLACK, width=1.3)
    summary = [
        ("1", "设计 VSCC 方案", "面向区块链密文数据，统一支持关键字、布尔与范围查询。"),
        ("2", "构建三类认证索引", "ObjReg 控制对象编号，AttDigest / RngDigest 支撑可验证查询。"),
        ("3", "完成理论与实验评估", "给出隐私性、正确性、完备性分析，并在 ETH/4SQ 上对比 vChain+。"),
    ]
    outlook = [
        ("1", "更轻区间编码", "寻找更合适的区间编码，减少前缀向量，例如 cubeTree。"),
        ("2", "按需派生", "密文词表和前缀表从全量存储转为按需生成，降低初始化成本。"),
        ("3", "增强威胁假设", "引入查询结果审计与一致性签名，降低 DU 抵赖风险。"),
    ]
    for side_x, items in [(120, summary), (1050, outlook)]:
        for i, (num, title, body) in enumerate(items):
            y = 260 + i * 190
            b.shape(side_x, y, 58, 58, kind="ellipse", line_color=DARK_RED, line_width=2.0, name="num-circle")
            b.text(side_x, y + 4, 58, 50, num, size=26, color=DARK_RED, bold=True, align="ctr", valign="mid", name="num")
            b.text(side_x + 85, y - 5, 620, 40, title, size=24, color=BLACK, bold=True, name="item-title")
            b.text(side_x + 85, y + 45, 650, 80, body, size=20, color=BLACK, line_spacing=112000, name="item-body")
            if i < len(items) - 1:
                b.line(side_x + 29, y + 63, side_x + 29, y + 172, color=BLACK, width=1.2, arrow=True)
    b.text(250, 918, 1360, 48, "落点：VSCC 已经打通密文查询与可验证结果；后续重点是让范围索引更轻、让威胁模型更完整。", size=22, color=DARK_RED, bold=True, align="ctr", name="closing")


REBUILDERS = {
    6: rebuild_slide_6,
    8: rebuild_slide_8,
    10: rebuild_slide_10,
    11: rebuild_slide_11,
    12: rebuild_slide_12,
    13: rebuild_slide_13,
    14: rebuild_slide_14,
    15: rebuild_slide_15,
    16: rebuild_slide_16,
    17: rebuild_slide_17,
    18: rebuild_slide_18,
    19: rebuild_slide_19,
    20: rebuild_slide_20,
}


def clear_sp_tree(sp_tree: ET.Element) -> None:
    keep = []
    for child in list(sp_tree):
        if child.tag in (q(P, "nvGrpSpPr"), q(P, "grpSpPr")):
            keep.append(deepcopy(child))
    sp_tree.clear()
    for child in keep:
        sp_tree.append(child)


def rebuild_slide_xml(xml_bytes: bytes, slide_no: int) -> bytes:
    root = ET.fromstring(xml_bytes)
    sp_tree = root.find(f".//{q(P, 'spTree')}")
    if sp_tree is None:
        raise RuntimeError(f"slide {slide_no} has no spTree")
    clear_sp_tree(sp_tree)
    builder = SlideBuilder(sp_tree)
    REBUILDERS[slide_no](builder)
    xml_body = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    return xml_body.replace(b"?>", b' standalone="yes"?>', 1)


def main() -> None:
    if not DECK.exists():
        raise FileNotFoundError(DECK)
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    backup = BACKUP_DIR / f"{DECK.stem}.before-codex.pptm"
    if not backup.exists():
        shutil.copy2(DECK, backup)

    tmp = DECK.with_suffix(".codex_tmp.pptm")
    modified = set(REBUILDERS)
    with zipfile.ZipFile(DECK, "r") as zin, zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("ppt/slides/slide") and item.filename.endswith(".xml"):
                stem = Path(item.filename).stem
                try:
                    slide_no = int(stem.replace("slide", ""))
                except ValueError:
                    slide_no = -1
                if slide_no in modified:
                    data = rebuild_slide_xml(data, slide_no)
            zout.writestr(item, data)
    os.replace(tmp, DECK)
    print(f"updated={DECK}")
    print(f"backup={backup}")


if __name__ == "__main__":
    main()
