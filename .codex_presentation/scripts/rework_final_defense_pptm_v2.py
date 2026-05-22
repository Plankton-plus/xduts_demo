from __future__ import annotations

import csv
import os
import shutil
import zipfile
from copy import deepcopy
from datetime import datetime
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

EMU = 6350
BLACK = "000000"
DARK_RED = "8B0000"
WHITE = "FFFFFF"
FONT = "Microsoft YaHei"
MONO = "Consolas"
FONT_SCALE = 0.72


def q(ns: str, tag: str) -> str:
    return f"{{{ns}}}{tag}"


def emu(v: float) -> str:
    return str(int(round(v * EMU)))


def read_rows(filename: str) -> list[dict[str, str]]:
    with (DATA_DIR / filename).open("r", encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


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


def one(rows: list[dict[str, str]], **conds: str) -> dict[str, str]:
    for row in rows:
        if all(row.get(k) == str(v) for k, v in conds.items()):
            return row
    raise KeyError(conds)


def fmt(v: str | float, nd: int = 2) -> str:
    return f"{float(v):.{nd}f}"


def fmt_int(v: str | float) -> str:
    return str(int(round(float(v))))


def pct(num: str | float, den: str | float) -> str:
    d = float(den)
    return "0.0%" if d == 0 else f"{float(num) / d * 100:.1f}%"


def get_text(el: ET.Element) -> str:
    return "".join(t.text or "" for t in el.findall(f".//{q(A, 't')}"))


def set_plain_text(el: ET.Element, old: str, new: str) -> None:
    for t in el.findall(f".//{q(A, 't')}"):
        if t.text and old in t.text:
            t.text = t.text.replace(old, new)


def element_y(el: ET.Element) -> float | None:
    off = el.find(f".//{q(A, 'xfrm')}/{q(A, 'off')}")
    if off is None:
        return None
    return int(off.get("y", "0")) / EMU


def max_shape_id(sp_tree: ET.Element) -> int:
    max_id = 0
    for c_nv in sp_tree.findall(f".//{q(P, 'cNvPr')}"):
        try:
            max_id = max(max_id, int(c_nv.get("id", "0")))
        except ValueError:
            pass
    return max_id


def clear_below(sp_tree: ET.Element, min_y: float, *, preserve_pictures: bool = True) -> None:
    keep: list[ET.Element] = []
    for child in list(sp_tree):
        if child.tag in (q(P, "nvGrpSpPr"), q(P, "grpSpPr")):
            keep.append(deepcopy(child))
            continue
        if preserve_pictures and child.tag == q(P, "pic"):
            keep.append(deepcopy(child))
            continue
        y = element_y(child)
        if y is None or y < min_y:
            keep.append(deepcopy(child))
    sp_tree.clear()
    for child in keep:
        sp_tree.append(child)


class SlideBuilder:
    def __init__(self, sp_tree: ET.Element):
        self.sp_tree = sp_tree
        self.next_id = max_shape_id(sp_tree) + 50

    def _id(self) -> int:
        self.next_id += 1
        return self.next_id

    def solid_fill(self, color: str) -> ET.Element:
        solid = ET.Element(q(A, "solidFill"))
        ET.SubElement(solid, q(A, "srgbClr"), {"val": color})
        return solid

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
        size = max(size * FONT_SCALE, 8)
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
        ET.SubElement(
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
        ET.SubElement(tx, q(A, "lstStyle"))
        for para in value.split("\n"):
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
        line_color: str | None = BLACK,
        line_width: float = 1.3,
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
        if line_color is None or line_width <= 0:
            ET.SubElement(sppr, q(A, "ln")).append(ET.Element(q(A, "noFill")))
        else:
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
        width: float = 1.4,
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
        size: float = 18,
        bold: bool = False,
        ellipse: bool = False,
        name: str = "node",
    ) -> None:
        self.shape(x, y, w, h, kind="ellipse" if ellipse else "roundRect", line_color=line_color, line_width=1.2, name=name)
        self.text(x + 4, y + 4, w - 8, h - 8, label, size=size, color=color, bold=bold, align="ctr", valign="mid", name=f"{name}-text")

    def caption(self, x: float, y: float, w: float, text: str) -> None:
        self.text(x, y, w, 30, text, size=15, color=BLACK, align="ctr", name="figure-caption")

    def cover(self, x: float, y: float, w: float, h: float) -> None:
        self.shape(x, y, w, h, line_color=None, line_width=0, fill_color=WHITE, name="white-cover")

    def key_icon(self, x: float, y: float, scale: float = 1.0) -> None:
        self.shape(x, y, 38 * scale, 38 * scale, kind="ellipse", line_color=DARK_RED, line_width=2.0, name="key-ring")
        self.line(x + 35 * scale, y + 19 * scale, x + 105 * scale, y + 19 * scale, color=DARK_RED, width=2.2)
        self.line(x + 80 * scale, y + 19 * scale, x + 80 * scale, y + 38 * scale, color=DARK_RED, width=2.2)
        self.line(x + 98 * scale, y + 19 * scale, x + 98 * scale, y + 33 * scale, color=DARK_RED, width=2.2)

    def mini_table(
        self,
        x: float,
        y: float,
        cols: list[str],
        rows: list[list[str]],
        *,
        col_w: list[float],
        row_h: float = 38,
        font_size: float = 15,
        header_size: float = 15,
        name: str = "table",
    ) -> None:
        total_w = sum(col_w)
        total_h = row_h * (len(rows) + 1)
        self.shape(x, y, total_w, total_h, kind="rect", line_color=BLACK, line_width=1.0, name=f"{name}-box")
        cur = x
        for cw in col_w[:-1]:
            cur += cw
            self.line(cur, y, cur, y + total_h, color=BLACK, width=0.8)
        self.line(x, y + row_h, x + total_w, y + row_h, color=BLACK, width=1.0)
        cur = x
        for j, (c, cw) in enumerate(zip(cols, col_w)):
            self.text(cur + 2, y + 4, cw - 4, row_h - 8, c, size=header_size, color=DARK_RED, bold=True, align="ctr", valign="mid", name=f"{name}-h{j}")
            cur += cw
        for i, row in enumerate(rows):
            yy = y + row_h * (i + 1)
            if i > 0:
                self.line(x, yy, x + total_w, yy, color=BLACK, width=0.6)
            cur = x
            for j, (cell, cw) in enumerate(zip(row, col_w)):
                self.text(cur + 2, yy + 4, cw - 4, row_h - 8, cell, size=font_size, color=BLACK, align="ctr", valign="mid", name=f"{name}-r{i}c{j}")
                cur += cw

    def hit_bars(
        self,
        x: float,
        y: float,
        w: float,
        h: float,
        labels: list[str],
        series: list[tuple[str, list[int], str]],
        *,
        title: str,
        name: str = "hit-chart",
    ) -> None:
        self.text(x, y, w, 28, title, size=18, color=DARK_RED, bold=True, name=f"{name}-title")
        plot_x = x + 42
        plot_y = y + 52
        plot_w = w - 58
        plot_h = h - 96
        max_v = max(max(vals) for _, vals, _ in series) or 1
        self.line(plot_x, plot_y + plot_h, plot_x + plot_w, plot_y + plot_h, color=BLACK, width=1.0)
        self.line(plot_x, plot_y, plot_x, plot_y + plot_h, color=BLACK, width=1.0)
        n = len(labels)
        m = len(series)
        slot = plot_w / n
        bar_w = min(18, slot / (m + 1.2))
        for i, lab in enumerate(labels):
            cx = plot_x + i * slot + slot / 2
            self.text(cx - slot / 2, plot_y + plot_h + 6, slot, 24, lab, size=10, color=BLACK, align="ctr", name=f"{name}-x")
            for j, (_, vals, color) in enumerate(series):
                val = vals[i]
                bh = plot_h * val / max_v if max_v else 0
                bx = cx - (m * bar_w + (m - 1) * 6) / 2 + j * (bar_w + 6)
                by = plot_y + plot_h - bh
                self.shape(bx, by, bar_w, bh, kind="rect", line_color=color, line_width=0.8, fill_color=color, name=f"{name}-bar")
        lx = x + 36
        ly = y + h - 26
        for k, (label, _, color) in enumerate(series):
            self.shape(lx + k * 150, ly, 16, 12, kind="rect", line_color=color, line_width=0.8, fill_color=color, name=f"{name}-legend")
            self.text(lx + 22 + k * 150, ly - 5, 126, 24, label, size=11, color=BLACK, name=f"{name}-legend-label")


def add_basic_captions(slide_no: int, b: SlideBuilder) -> None:
    if slide_no == 5:
        b.cover(255, 900, 455, 42)
        b.caption(230, 902, 520, "图 2-1  VSCC 方案系统模型")
    elif slide_no == 7:
        b.caption(88, 590, 745, "图 2-2  区间 [2,6] 的最小前缀覆盖示例")
    elif slide_no == 9:
        b.caption(230, 486, 1260, "图 2-3  ObjReg 在滑动窗口内复用对象编号")


def rebuild_slide_6(sp_tree: ET.Element) -> None:
    clear_below(sp_tree, 135, preserve_pictures=False)
    b = SlideBuilder(sp_tree)
    xs = [75, 440, 805, 1170, 1535]
    algs = [
        ("SetUp", "初始化密钥与公共参数", "输入：1^λ", "输出：sk, pk\nM_W, M_P\nT_O/T_A/T_R"),
        ("GenIndex", "构建三类认证索引", "输入：D, sk/pk\n对象/关键字/数值", "输出：root_O\nroot_A, root_R"),
        ("Trapdoor", "明文查询转编号", "输入：Q, sk\nM_W, M_P", "输出：T_Q\n{id_w}, {id_p}"),
        ("Query", "服务端检索并生成 VO", "输入：T_Q\nT_O/T_A/T_R", "输出：R, VO\n集合证明+路径"),
        ("Verify", "客户端验证结果可信", "输入：R, VO, pk\nroot_O/root_A/root_R", "输出：1 / 0\n接受或拒绝"),
    ]
    for i, (x, (name, subtitle, inp, out)) in enumerate(zip(xs, algs)):
        b.shape(x, 170, 300, 335, kind="roundRect", line_color=BLACK, line_width=1.3, name="algorithm-card")
        if i == 0:
            b.key_icon(x + 22, 198, 0.55)
            b.text(x + 98, 183, 178, 42, name, size=25, color=DARK_RED, bold=True, align="ctr", name="alg-name")
        else:
            b.text(x + 26, 183, 248, 42, name, size=25, color=DARK_RED, bold=True, align="ctr", name="alg-name")
        b.text(x + 24, 230, 252, 36, subtitle, size=16, color=BLACK, align="ctr", name="alg-subtitle")
        b.line(x + 36, 285, x + 264, 285, color=BLACK, width=0.9)
        b.text(x + 28, 305, 230, 56, inp, size=14, color=BLACK, line_spacing=105000, name="alg-input")
        b.text(x + 28, 385, 230, 82, out, size=14, color=DARK_RED if i == 0 else BLACK, bold=i == 0, line_spacing=105000, name="alg-output")
        if i < len(xs) - 1:
            b.line(x + 300, 333, xs[i + 1] - 18, 333, color=BLACK, width=1.5, arrow=True)

    b.text(80, 560, 700, 34, "简单例子：查询如何从明文变成可验证结果", size=23, color=DARK_RED, bold=True, name="example-title")
    b.text(82, 612, 760, 36, 'Q = "住院记录" AND "理赔"  ∧  金额 ∈ [2,6]', size=18, color=BLACK, name="example-query")
    flow = [
        ("sk / pk", "SetUp 输出密钥\n钥匙表示私钥/公钥"),
        ("T_Q", "Trapdoor 得到\nid_住院, id_理赔\nid_01*, id_10*, id_110"),
        ("R, VO", "Query 返回\nR={o3,o8}\nVO=路径+集合证明"),
        ("Verify=1", "DU 用 pk 与区块头 root_* 验证\n对象证明一致"),
    ]
    fx = [100, 525, 960, 1390]
    for i, (x, (head, body)) in enumerate(zip(fx, flow)):
        b.node(x, 700, 270, 62, head, color=DARK_RED if i in (0, 3) else BLACK, line_color=DARK_RED if i in (0, 3) else BLACK, size=23, bold=True, name="example-node")
        if i == 0:
            b.key_icon(x + 28, 717, 0.45)
        b.text(x - 18, 782, 306, 86, body, size=15.5, color=BLACK, align="ctr", line_spacing=106000, name="example-body")
        if i < len(flow) - 1:
            b.line(x + 282, 731, fx[i + 1] - 16, 731, color=BLACK, width=1.4, arrow=True)
    b.text(80, 930, 1710, 46, "公共阐述：链上只保存三类根摘要；DU 不保存完整链下索引，只用 pk、root_* 与 VO 验证 SP 返回结果。", size=18, color=BLACK, align="ctr", name="public-explain")


def rebuild_slide_8(sp_tree: ET.Element) -> None:
    b = SlideBuilder(sp_tree)
    b.cover(60, 610, 1780, 420)
    b.caption(525, 548, 830, "图 2-4  密文词表 M_W 与密文前缀表 M_P 的统一编号")
    b.text(100, 655, 450, 38, "明文输入", size=25, color=DARK_RED, bold=True, align="ctr", name="plain-input-title")
    b.shape(95, 710, 470, 180, kind="roundRect", line_color=BLACK, line_width=1.2, name="plain-input-box")
    b.text(125, 738, 410, 52, "关键字：w = 住院记录 / 理赔\n数值：v = 4，范围 [2,6]", size=18, color=BLACK, align="ctr", line_spacing=110000, name="plain-input-body")
    b.text(125, 820, 410, 38, "只在 DO / DU 侧出现明文", size=18, color=DARK_RED, bold=True, align="ctr", name="plain-input-note")

    b.text(705, 655, 470, 38, "统一转换", size=25, color=DARK_RED, bold=True, align="ctr", name="transform-title")
    b.shape(705, 710, 470, 180, kind="roundRect", line_color=BLACK, line_width=1.2, name="transform-box")
    b.text(740, 735, 400, 48, "τ(w)=F(sk,w)  →  id_w", size=19, color=BLACK, bold=True, align="ctr", name="kw-formula")
    b.text(740, 805, 400, 48, "TR([α,β])  →  τ(p)  →  id_p", size=19, color=BLACK, bold=True, align="ctr", name="prefix-formula")

    b.text(1320, 655, 450, 38, "编号入口", size=25, color=DARK_RED, bold=True, align="ctr", name="id-entry-title")
    b.shape(1315, 710, 470, 180, kind="roundRect", line_color=BLACK, line_width=1.2, name="id-entry-box")
    b.text(1348, 738, 405, 72, "AttDigest / RngDigest\n只接收 id_w 与 id_p", size=19, color=BLACK, bold=True, align="ctr", line_spacing=108000, name="id-entry-body")
    b.text(1348, 825, 405, 36, "SP 不直接面对明文词表或明文数值", size=16.5, color=DARK_RED, bold=True, align="ctr", name="id-entry-note")
    b.line(565, 800, 700, 800, color=BLACK, width=1.5, arrow=True)
    b.line(1175, 800, 1310, 800, color=BLACK, width=1.5, arrow=True)


def rebuild_slide_10(sp_tree: ET.Element) -> None:
    b = SlideBuilder(sp_tree)
    b.cover(875, 230, 420, 470)
    entries = [
        ("叶节点", "id_w 对应对象编号集合 S_w，并保存 acc(S_w)。", 875, 275, (670, 365)),
        ("Merkle 路径", "证明该叶节点确实属于当前 AttDigest 根。", 875, 410, (675, 260)),
        ("累加器证明", "证明 AND / OR 的交并集结果没有被篡改。", 875, 545, (610, 595)),
    ]
    for title, body, x, y, target in entries:
        b.shape(x, y + 6, 10, 78, kind="rect", line_color=BLACK, line_width=0.8, fill_color=BLACK, name="black-rail")
        b.text(x + 28, y, 300, 32, title, size=21, color=DARK_RED, bold=True, name="callout-title")
        b.text(x + 28, y + 42, 350, 44, body, size=15.5, color=BLACK, line_spacing=105000, name="callout-body")
        b.line(x - 8, y + 46, target[0], target[1], color=BLACK, width=0.9, arrow=True)
    b.caption(88, 688, 760, "图 2-5  AttDigest：叶节点、Merkle 路径与集合运算证明")


def rebuild_slide_11(sp_tree: ET.Element) -> None:
    for el in list(sp_tree):
        set_plain_text(el, "2.4 RngDigest支持范围查询", "2.5 RngDigest支持范围查询")
    b = SlideBuilder(sp_tree)
    b.cover(875, 230, 420, 470)
    entries = [
        ("前缀叶节点", "区间先分解为 id_p 前缀集合，每个前缀对应一组对象。", 875, 275, (520, 325)),
        ("前缀并集", "同一维度内先对多个前缀叶节点求并集。", 875, 410, (550, 600)),
        ("维度运算证明", "再给出维度之间 AND / OR 的累加器证明。", 875, 545, (700, 600)),
    ]
    for title, body, x, y, target in entries:
        b.shape(x, y + 6, 10, 78, kind="rect", line_color=BLACK, line_width=0.8, fill_color=BLACK, name="black-rail")
        b.text(x + 28, y, 305, 32, title, size=21, color=DARK_RED, bold=True, name="callout-title")
        b.text(x + 28, y + 42, 360, 48, body, size=15.2, color=BLACK, line_spacing=105000, name="callout-body")
        b.line(x - 8, y + 46, target[0], target[1], color=BLACK, width=0.9, arrow=True)
    b.caption(78, 688, 780, "图 2-6  RngDigest：范围查询拆为前缀并集后再验证")


def rebuild_slide_12(sp_tree: ET.Element) -> None:
    clear_below(sp_tree, 135, preserve_pictures=False)
    b = SlideBuilder(sp_tree)
    panels = [
        (85, "验证结构", "叶节点结果进入集合运算 DAG"),
        (675, "VO 组成", "Merkle 路径 + Acc 证明 + 对象证明"),
        (1265, "验证结果", "与区块头根摘要一致则接受"),
    ]
    for x, title, caption in panels:
        b.shape(x, 175, 500, 690, kind="roundRect", line_color=BLACK, line_width=1.1, name="verify-panel")
        b.text(x + 28, 205, 440, 36, title, size=26, color=DARK_RED, bold=True, align="ctr", name="panel-title")
        b.text(x + 30, 815, 440, 32, caption, size=15, color=BLACK, align="ctr", name="panel-caption")
    b.text(88, 900, 1710, 38, "图 2-7  VO 从验证结构、证明组成到最终验证结果的三步演进", size=16, color=BLACK, align="ctr", name="figure-caption")

    b.node(150, 285, 160, 50, "关键字叶", size=17, name="kw-leaf")
    b.node(360, 285, 160, 50, "范围前缀叶", size=17, name="range-leaf")
    b.node(245, 405, 180, 56, "∩ / ∪", color=DARK_RED, line_color=DARK_RED, size=28, bold=True, name="set-op")
    b.node(245, 535, 180, 56, "候选对象ID", size=17, name="candidate")
    b.node(245, 660, 180, 56, "ObjReg", color=DARK_RED, line_color=DARK_RED, size=19, bold=True, name="objreg")
    b.line(230, 335, 310, 405, color=BLACK, width=1.1, arrow=True)
    b.line(440, 335, 360, 405, color=BLACK, width=1.1, arrow=True)
    b.line(335, 461, 335, 535, color=BLACK, width=1.1, arrow=True)
    b.line(335, 591, 335, 660, color=BLACK, width=1.1, arrow=True)
    b.text(125, 745, 410, 42, "范围节点例外：区间先拆为前缀关键字，再对前缀结果求并集。", size=15.5, color=DARK_RED, bold=True, align="ctr", line_spacing=105000, name="range-exception")

    b.node(735, 285, 210, 52, "Merkle 路径", size=17, name="vo-merkle")
    b.node(990, 285, 140, 52, "叶来源", color=DARK_RED, line_color=DARK_RED, size=17, bold=True, name="vo-leaf")
    b.line(945, 311, 990, 311, color=BLACK, width=1.0, arrow=True)
    b.node(735, 420, 210, 52, "Acc 证明", size=17, name="vo-acc")
    b.node(990, 420, 140, 52, "集合运算", color=DARK_RED, line_color=DARK_RED, size=17, bold=True, name="vo-set")
    b.line(945, 446, 990, 446, color=BLACK, width=1.0, arrow=True)
    b.node(735, 555, 210, 52, "对象证明", size=17, name="vo-object")
    b.node(990, 555, 140, 52, "返回对象", color=DARK_RED, line_color=DARK_RED, size=17, bold=True, name="vo-return")
    b.line(945, 581, 990, 581, color=BLACK, width=1.0, arrow=True)
    b.text(735, 690, 390, 54, "VO 按层次记录：叶节点是否真实、集合运算是否正确、对象是否存在。", size=15.5, color=BLACK, align="ctr", line_spacing=105000, name="vo-note")

    b.node(1335, 310, 190, 54, "root_A / root_R", color=DARK_RED, line_color=DARK_RED, size=17, bold=True, name="roots-ar")
    b.node(1570, 310, 140, 54, "区块头", size=17, name="block-header")
    b.line(1525, 337, 1570, 337, color=BLACK, width=1.0, arrow=True)
    b.node(1335, 450, 190, 54, "root_O", color=DARK_RED, line_color=DARK_RED, size=17, bold=True, name="root-o")
    b.node(1570, 450, 140, 54, "对象证明", size=17, name="object-proof")
    b.line(1525, 477, 1570, 477, color=BLACK, width=1.0, arrow=True)
    b.node(1440, 610, 210, 70, "Verify = 1", color=DARK_RED, line_color=DARK_RED, size=25, bold=True, name="verify-pass")
    b.line(1640, 365, 1545, 610, color=BLACK, width=1.0, arrow=True)
    b.line(1640, 505, 1545, 610, color=BLACK, width=1.0, arrow=True)
    b.text(1325, 720, 420, 42, "根摘要全部对齐，DU 才接受 R；否则输出 0。", size=15.5, color=BLACK, align="ctr", name="verify-note")

    b.line(585, 520, 670, 520, color=BLACK, width=1.2, arrow=True)
    b.line(1175, 520, 1260, 520, color=BLACK, width=1.2, arrow=True)


def rebuild_slide_13(sp_tree: ET.Element) -> None:
    clear_below(sp_tree, 135, preserve_pictures=False)
    b = SlideBuilder(sp_tree)
    b.text(105, 170, 760, 42, "正确性与完备性：反证法主线", size=26, color=DARK_RED, bold=True, name="proof-title")
    nodes = [
        (180, 255, 260, 58, "假设 Verify=1\n但 R 错误/遗漏"),
        (180, 390, 260, 58, "定位到证据层"),
        (60, 540, 220, 58, "叶节点来源\nMerkle 路径"),
        (350, 540, 220, 58, "集合运算\nAcc 证明"),
        (640, 540, 220, 58, "对象存在\nObjReg 证明"),
        (295, 705, 330, 64, "任一伪造都会破坏\n根摘要或证明关系"),
        (295, 865, 330, 64, "与 Verify=1 矛盾\n定理成立"),
    ]
    for idx, (x, y, w, h, label) in enumerate(nodes):
        red = idx in (0, 5, 6)
        b.node(x, y, w, h, label, color=DARK_RED if red else BLACK, line_color=DARK_RED if red else BLACK, size=17.5, bold=red, name="proof-node")
    b.line(310, 313, 310, 390, color=BLACK, width=1.1, arrow=True)
    b.line(310, 448, 170, 540, color=BLACK, width=1.0, arrow=True)
    b.line(310, 448, 460, 540, color=BLACK, width=1.0, arrow=True)
    b.line(310, 448, 750, 540, color=BLACK, width=1.0, arrow=True)
    b.line(170, 598, 360, 705, color=BLACK, width=1.0, arrow=True)
    b.line(460, 598, 460, 705, color=BLACK, width=1.0, arrow=True)
    b.line(750, 598, 560, 705, color=BLACK, width=1.0, arrow=True)
    b.line(460, 769, 460, 865, color=BLACK, width=1.1, arrow=True)

    b.text(1010, 185, 650, 38, "定理落点", size=26, color=DARK_RED, bold=True, name="theorem-title")
    b.shape(990, 245, 745, 220, kind="roundRect", line_color=BLACK, line_width=1.0, name="theorem-box")
    b.text(1030, 280, 660, 44, "正确性：验证通过的对象必须满足查询条件。", size=20, color=BLACK, name="correctness")
    b.text(1030, 360, 660, 44, "完备性：满足条件的对象不能被 SP 漏掉。", size=20, color=BLACK, name="completeness")

    b.text(1010, 535, 650, 38, "查询与隐私证明简述", size=26, color=DARK_RED, bold=True, name="privacy-title")
    b.shape(990, 595, 745, 250, kind="roundRect", line_color=BLACK, line_width=1.0, name="privacy-box")
    b.text(1030, 628, 660, 42, "查询隐私：Q 被 Trapdoor 转为 T_Q，SP 只见标签与编号。", size=18.5, color=BLACK, name="query-privacy")
    b.text(1030, 705, 660, 42, "数据隐私：对象密文存储，索引使用编号与摘要。", size=18.5, color=BLACK, name="data-privacy")
    b.text(1030, 785, 650, 36, "证明重心：每种伪造都必须落到可验证结构上。", size=18.5, color=DARK_RED, bold=True, name="proof-focus")


def rebuild_slide_14(sp_tree: ET.Element) -> None:
    b = SlideBuilder(sp_tree)
    b.text(240, 160, 450, 34, "VSCC：密态编号空间", size=22, color=DARK_RED, bold=True, align="ctr", name="vscc-label")
    b.text(1035, 160, 450, 34, "vChain+：明文范围索引", size=22, color=DARK_RED, bold=True, align="ctr", name="vchain-label")
    b.caption(120, 488, 660, "图 3-1  VSCC 先将查询映射到密文编号后进入 ADS")
    b.caption(940, 488, 660, "图 3-2  vChain+ 直接面向明文范围索引生成证明")
    b.text(720, 520, 520, 32, "结构差异向下对应功能差异", size=20, color=DARK_RED, bold=True, align="ctr", name="bridge")
    b.line(520, 515, 610, 610, color=BLACK, width=1.0, arrow=True)
    b.line(1260, 515, 1140, 610, color=BLACK, width=1.0, arrow=True)
    b.text(230, 870, 1300, 36, "表 3-1  VSCC 在保留布尔/范围/可验证能力的基础上，增加数据隐私与查询隐私。", size=16, color=BLACK, align="ctr", name="table-caption")


def ads_rows() -> list[list[str]]:
    eth = one(DATA["eth_window"], window_size="16", query_type="and")
    fsq = one(DATA["fsq_window"], window_size="16", query_type="and")
    return [
        ["ETH", fmt(eth["vscc_build_s"], 1), fmt(eth["vchain_build_s"], 1), fmt(eth["vscc_ads_kb"], 1), fmt(eth["vchain_ads_kb"], 1), pct(eth["vscc_range_kb"], eth["vscc_ads_kb"])],
        ["4SQ", fmt(fsq["vscc_build_s"], 1), fmt(fsq["vchain_build_s"], 1), fmt(fsq["vscc_ads_kb"], 1), fmt(fsq["vchain_ads_kb"], 1), pct(fsq["vscc_range_kb"], fsq["vscc_ads_kb"])],
    ]


def keyword_hit_rows() -> list[list[str]]:
    def collect(key: str, qt: str) -> list[str]:
        rows = DATA[key]
        return [fmt_int(one(rows, keyword_count=str(k), keyword_band="high", query_type=qt)["vscc_result_size"]) for k in (1, 2, 4, 8)]

    return [
        ["ETH AND"] + collect("eth_keyword", "and"),
        ["ETH OR"] + collect("eth_keyword", "or"),
        ["4SQ AND"] + collect("fsq_keyword", "and"),
        ["4SQ OR"] + collect("fsq_keyword", "or"),
    ]


def range_hits(key: str, qtype: str = "range_1d") -> tuple[list[str], list[int]]:
    rows = [r for r in DATA[key] if r["query_type"] == qtype]
    rows.sort(key=lambda r: float(r["range_ratio"]))
    return [r["range_ratio"] for r in rows], [int(float(r["vscc_result_size"])) for r in rows]


def data_hits(key: str, qtype: str) -> tuple[list[str], list[int]]:
    rows = [r for r in DATA[key] if r["query_type"] == qtype]
    rows.sort(key=lambda r: float(r["data_ratio"]))
    return [r["data_ratio"] for r in rows], [int(float(r["vscc_result_size"])) for r in rows]


def add_experiment_panel(b: SlideBuilder, title: str, bullets: list[str], *, x: float = 850, y: float = 155) -> float:
    b.text(x, y, 430, 34, title, size=23, color=DARK_RED, bold=True, name="exp-panel-title")
    cur_y = y + 52
    for bullet in bullets:
        b.text(x + 8, cur_y, 420, 48, f"· {bullet}", size=15.4, color=BLACK, line_spacing=108000, name="exp-bullet")
        cur_y += 58
    return cur_y


def rebuild_slide_15(sp_tree: ET.Element) -> None:
    b = SlideBuilder(sp_tree)
    y = add_experiment_panel(
        b,
        "关键实验结论",
        [
            "w=16 时 VSCC 的 ADS 构建与存储成本整体高于 vChain+。",
            "新增成本主要来自 RngDigest；范围索引占 VSCC ADS 的大部分。",
            "4SQ 的 ADS 大小增长更明显，为后续范围查询开销埋下伏笔。",
        ],
    )
    b.text(850, y + 12, 430, 30, "关键数据：w=16", size=20, color=DARK_RED, bold=True, name="exp-data-title")
    b.mini_table(850, y + 58, ["集", "VSCC(s)", "vC+(s)", "VSCC KB", "vC+ KB", "Rng%"], ads_rows(), col_w=[55, 80, 80, 92, 82, 68], row_h=36, font_size=12.5, header_size=12.5, name="ads-table")
    b.text(850, 648, 430, 40, "图 3-3  ADS 构建时间与 ADS 大小随窗口变化", size=14.5, color=BLACK, align="ctr", name="figure-caption")


def rebuild_slide_16(sp_tree: ET.Element) -> None:
    b = SlideBuilder(sp_tree)
    y = add_experiment_panel(
        b,
        "关键实验结论",
        [
            "AND 在多关键字下迅速收缩命中集合，主要增加证明路径。",
            "OR 会扩大并集结果，查询时间与 VO 大小更敏感。",
            "因此解释性能变化时，需要同时看关键字数与命中对象数。",
        ],
        x=850,
        y=150,
    )
    b.text(850, y + 8, 420, 30, "命中对象：1 / 2 / 4 / 8", size=20, color=DARK_RED, bold=True, name="kw-data-title")
    b.mini_table(850, y + 52, ["查询", "1", "2", "4", "8"], keyword_hit_rows(), col_w=[100, 52, 52, 52, 52], row_h=31, font_size=12.5, header_size=12.5, name="kw-hit-table")
    b.text(850, 642, 420, 38, "图 3-4  关键字数量对查询、验证与 VO 的影响", size=14.5, color=BLACK, align="ctr", name="figure-caption")


def rebuild_slide_17(sp_tree: ET.Element) -> None:
    b = SlideBuilder(sp_tree)
    labels, eth = range_hits("eth_range", "range_1d")
    _, fsq = range_hits("fsq_range", "range_1d")
    add_experiment_panel(
        b,
        "关键实验结论",
        [
            f"一维命中随选择率扩大：ETH {eth[0]}→{eth[-1]}，4SQ {fsq[0]}→{fsq[-1]}。",
            "0.500 处前缀覆盖更粗，部分时间和 VO 会回落。",
            "二维范围需要更多维度间集合证明，开销更高。",
        ],
        x=860,
        y=150,
    )
    b.hit_bars(850, 405, 410, 250, labels, [("ETH", eth, DARK_RED), ("4SQ", fsq, BLACK)], title="命中对象图表", name="range-hit")
    b.text(850, 660, 420, 38, "图 3-5  范围选择率影响与一维命中对象", size=14.5, color=BLACK, align="ctr", name="figure-caption")


def rebuild_slide_18(sp_tree: ET.Element) -> None:
    b = SlideBuilder(sp_tree)
    labels, eth_r = data_hits("eth_data", "range_1d")
    _, fsq_r = data_hits("fsq_data", "range_1d")
    _, eth_and = data_hits("eth_data", "and")
    add_experiment_panel(
        b,
        "关键实验结论",
        [
            "数据比例改变活动样本，但抽样分布会让命中不严格单调。",
            f"ETH AND 在 0.500 处命中 {eth_and[2]} 个对象，造成局部抬升。",
            f"范围查询仍由命中规模驱动，4SQ 起点即命中 {fsq_r[0]} 个对象。",
        ],
        x=860,
        y=150,
    )
    b.hit_bars(850, 405, 410, 250, labels, [("ETH R1D", eth_r, DARK_RED), ("4SQ R1D", fsq_r, BLACK)], title="命中对象图表", name="data-hit")
    b.text(850, 660, 420, 38, "图 3-6  数据比例影响与范围查询命中对象", size=14.5, color=BLACK, align="ctr", name="figure-caption")


def rebuild_slide_19(sp_tree: ET.Element) -> None:
    b = SlideBuilder(sp_tree)
    add_experiment_panel(
        b,
        "关键实验结论",
        [
            "窗口越大，活动历史越长，命中对象与 VO 同步增加。",
            "OR 命中随窗口增长最明显，4SQ 从 13 增至 528。",
            "建议保留“命中对象 + 4SQ ADS”表，能同时解释功能和性能。",
        ],
        x=830,
        y=145,
    )
    rows: list[list[str]] = []
    for w in (2, 4, 8, 16, 32):
        eth_or = one(DATA["eth_window"], window_size=str(w), query_type="or")
        fsq_or = one(DATA["fsq_window"], window_size=str(w), query_type="or")
        eth_r = one(DATA["eth_window"], window_size=str(w), query_type="range_1d")
        fsq_r = one(DATA["fsq_window"], window_size=str(w), query_type="range_1d")
        rows.append([
            str(w),
            fmt_int(eth_or["vscc_result_size"]),
            fmt_int(fsq_or["vscc_result_size"]),
            fmt_int(eth_r["vscc_result_size"]),
            fmt_int(fsq_r["vscc_result_size"]),
            fmt(fsq_or["vscc_ads_kb"], 0),
        ])
    b.text(830, 410, 430, 30, "关键表格：窗口大小 → 命中与 ADS", size=19, color=DARK_RED, bold=True, name="window-data-title")
    b.mini_table(830, 455, ["w", "ETH OR", "4SQ OR", "ETH R", "4SQ R", "4SQ ADS"], rows, col_w=[42, 70, 70, 65, 65, 78], row_h=30, font_size=11.5, header_size=11.2, name="window-table")
    b.text(830, 665, 430, 38, "图 3-7  窗口大小影响与关键表格补充", size=14.5, color=BLACK, align="ctr", name="figure-caption")


def rebuild_slide_20(sp_tree: ET.Element) -> None:
    clear_below(sp_tree, 150, preserve_pictures=False)
    b = SlideBuilder(sp_tree)
    b.text(250, 180, 260, 42, "总结", size=31, color=DARK_RED, bold=True, align="ctr", name="summary-title")
    b.text(1290, 180, 260, 42, "展望", size=31, color=DARK_RED, bold=True, align="ctr", name="outlook-title")
    b.line(960, 190, 960, 890, color=BLACK, width=1.1)
    summary = [
        ("1", "设计 VSCC 方案", "面向区块链密文数据，统一支持关键字、布尔与范围查询。"),
        ("2", "构建三类认证索引", "ObjReg 控制编号规模；AttDigest/RngDigest 支持可验证查询。"),
        ("3", "完成理论与实验评估", "分析隐私性、正确性与完备性，并在 ETH/4SQ 上对比 vChain+。"),
    ]
    outlook = [
        ("1", "更轻的区间编码", "减少前缀向量，例如引入更适合高维范围的 cubeTree 思路。"),
        ("2", "按需派生编号表", "密文词表和前缀表由全量存储转为按需生成，降低初始化成本。"),
        ("3", "增强威胁假设", "加入查询结果审计与一致性签名，降低 DU 抵赖风险。"),
    ]
    for side_x, items in [(145, summary), (1055, outlook)]:
        for i, (num, title, body) in enumerate(items):
            y = 285 + i * 175
            b.shape(side_x, y, 54, 54, kind="ellipse", line_color=DARK_RED, line_width=1.8, name="num-circle")
            b.text(side_x, y + 4, 54, 46, num, size=24, color=DARK_RED, bold=True, align="ctr", valign="mid", name="num")
            b.text(side_x + 78, y - 4, 650, 34, title, size=22, color=BLACK, bold=True, name="item-title")
            b.text(side_x + 78, y + 42, 650, 64, body, size=17.2, color=BLACK, line_spacing=108000, name="item-body")
            if i < len(items) - 1:
                b.line(side_x + 27, y + 60, side_x + 27, y + 158, color=BLACK, width=1.0, arrow=True)
    b.text(265, 915, 1350, 42, "落点：VSCC 已打通密文查询与可验证结果；后续重点是让范围索引更轻、让威胁模型更完整。", size=19, color=DARK_RED, bold=True, align="ctr", name="closing")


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


CAPTION_ONLY = {5, 7, 9}


def rebuild_slide_xml(xml_bytes: bytes, slide_no: int) -> bytes:
    root = ET.fromstring(xml_bytes)
    sp_tree = root.find(f".//{q(P, 'spTree')}")
    if sp_tree is None:
        raise RuntimeError(f"slide {slide_no} has no spTree")
    if slide_no in REBUILDERS:
        REBUILDERS[slide_no](sp_tree)
    if slide_no in CAPTION_ONLY:
        add_basic_captions(slide_no, SlideBuilder(sp_tree))
    xml_body = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    return xml_body.replace(b"?>", b' standalone="yes"?>', 1)


def main() -> None:
    if not DECK.exists():
        raise FileNotFoundError(DECK)
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    backup = BACKUP_DIR / f"{DECK.stem}.before-v2-{stamp}.pptm"
    shutil.copy2(DECK, backup)

    tmp = DECK.with_suffix(".codex_tmp.pptm")
    modified = set(REBUILDERS) | CAPTION_ONLY
    with zipfile.ZipFile(DECK, "r") as zin, zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("ppt/slides/slide") and item.filename.endswith(".xml"):
                try:
                    slide_no = int(Path(item.filename).stem.replace("slide", ""))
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
