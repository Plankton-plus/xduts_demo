/** @jsxRuntime automatic */
/** @jsxImportSource @oai/artifact-tool/presentation-jsx */

import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import {
  Presentation,
  PresentationFile,
  row,
  column,
  grid,
  layers,
  panel,
  text,
  image,
  shape,
  chart,
  rule,
  fill,
  hug,
  fixed,
  wrap,
  grow,
  fr,
  auto,
} from "@oai/artifact-tool";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ws = path.resolve(__dirname, "..");
const rootDir = path.resolve(ws, "..", "..");
const figDir = path.join(rootDir, "figures");
const outDir = path.join(ws, "output");
const scratchDir = path.join(ws, "scratch");
const renderDir = path.join(scratchDir, "renders");
const layoutDir = path.join(scratchDir, "layouts");
const assetDir = path.join(scratchDir, "assets");
fs.mkdirSync(outDir, { recursive: true });
fs.mkdirSync(renderDir, { recursive: true });
fs.mkdirSync(layoutDir, { recursive: true });
fs.mkdirSync(assetDir, { recursive: true });
for (const entry of fs.readdirSync(outDir)) {
  if (entry !== "output.pptx") fs.rmSync(path.join(outDir, entry), { recursive: true, force: true });
}

async function saveBlob(blob, target) {
  if (typeof blob.save === "function") {
    await blob.save(target);
    return;
  }
  if (blob.data) {
    fs.writeFileSync(target, Buffer.from(blob.data));
    return;
  }
  if (typeof blob.arrayBuffer === "function") {
    fs.writeFileSync(target, Buffer.from(await blob.arrayBuffer()));
    return;
  }
  throw new Error(`Cannot save blob-like export to ${target}`);
}

const W = 1920;
const H = 1080;
const C = {
  blue: "#4472C4",
  navy: "#1F2E46",
  orange: "#ED7D31",
  green: "#70AD47",
  red: "#C00000",
  gray: "#44546A",
  mid: "#7A8494",
  light: "#E7E6E6",
  mist: "#F5F7FB",
  white: "#FFFFFF",
  ink: "#1F2937",
};

const font = {
  title: "Microsoft YaHei",
  body: "Microsoft YaHei",
  mono: "Consolas",
};

const copiedAssets = new Map();
function fig(name) {
  if (copiedAssets.has(name)) return copiedAssets.get(name);
  const src = path.join(figDir, name);
  const safeName = name.replace(/[^a-zA-Z0-9_.-]/g, "_");
  const dest = path.join(assetDir, safeName);
  fs.copyFileSync(src, dest);
  const asset = { blob: fs.readFileSync(dest), contentType: "image/png", alt: name };
  copiedAssets.set(name, asset);
  return asset;
}

function t(value, opts = {}) {
  return text(value, {
    width: opts.width ?? fill,
    height: opts.height ?? hug,
    name: opts.name,
    style: {
      typeface: opts.typeface ?? font.body,
      fontSize: opts.size ?? 28,
      color: opts.color ?? C.ink,
      bold: opts.bold ?? false,
      alignment: opts.alignment,
      lineSpacing: opts.lineSpacing ?? 1.12,
      ...opts.style,
    },
    columnSpan: opts.columnSpan,
    rowSpan: opts.rowSpan,
  });
}

function bg(slide, color = C.mist) {
  slide.background.fill = { type: "solid", color };
}

function addNotes(slide, notes) {
  slide.speakerNotes.setText(notes.trim().replace(/\n{3,}/g, "\n\n"));
}

function pill(label, color = C.blue, opts = {}) {
  return panel(
    {
      name: opts.name,
      fill: color,
      borderRadius: "rounded-full",
      padding: { x: opts.x ?? 18, y: opts.y ?? 8 },
      width: opts.width ?? hug,
      height: hug,
      align: "center",
      justify: "center",
    },
    t(label, {
      width: opts.textWidth ?? hug,
      size: opts.size ?? 20,
      color: opts.textColor ?? C.white,
      bold: true,
      alignment: "center",
    }),
  );
}

function imageSourceProps(src) {
  return typeof src === "string"
    ? { path: src }
    : { blob: src.blob, contentType: src.contentType };
}

function imageNode(src, opts = {}) {
  return image({
    name: opts.name,
    ...imageSourceProps(src),
    width: opts.width ?? fill,
    height: opts.height ?? fill,
    fit: opts.fit ?? "contain",
    crop: opts.crop,
    alt: opts.alt ?? (typeof src === "string" ? path.basename(src) : src.alt),
  });
}

function imagePanel(src, opts = {}) {
  return panel(
    {
      name: opts.name ? `${opts.name}-panel` : undefined,
      fill: opts.fill ?? C.white,
      line: opts.line ?? { fill: "#DCE3EF", width: 1 },
      borderRadius: opts.borderRadius ?? 6,
      padding: opts.padding ?? { x: 14, y: 14 },
      width: opts.width ?? fill,
      height: opts.height ?? fill,
      align: "center",
      justify: "center",
    },
    imageNode(src, { name: opts.name, fit: opts.fit, crop: opts.crop, alt: opts.alt }),
  );
}

function page(slide, { title, section, index, notes, subtitle, children, footer }) {
  bg(slide);
  slide.compose(
    column(
      {
        name: "slide-root",
        width: fill,
        height: fill,
        padding: { x: 74, y: 54 },
        gap: 26,
      },
      [
        row(
          { name: "header", width: fill, height: hug, align: "center", justify: "between", gap: 24 },
          [
            column({ name: "title-stack", width: fill, height: hug, gap: 10 }, [
              row({ name: "eyebrow-row", width: fill, height: hug, align: "center", gap: 12 }, [
                shape({ name: "eyebrow-line", width: fixed(54), height: fixed(5), fill: C.blue }),
                t(section ?? "最终答辩", { name: "section-label", width: hug, size: 20, color: C.blue, bold: true }),
              ]),
              t(title, { name: "slide-title", width: wrap(1420), size: 46, color: C.navy, bold: true }),
              subtitle
                ? t(subtitle, { name: "slide-subtitle", width: wrap(1280), size: 22, color: C.gray })
                : null,
            ].filter(Boolean)),
            t(String(index).padStart(2, "0"), {
              name: "page-index",
              width: fixed(74),
              size: 26,
              color: C.mid,
              bold: true,
              alignment: "right",
            }),
          ],
        ),
        panel({ name: "body", width: fill, height: grow(1), materialize: false }, children),
        row(
          { name: "footer", width: fill, height: hug, align: "center", justify: "between" },
          [
            t(footer ?? "轻量化密态区块链数据库可验证查询方法设计与实现", {
              name: "footer-text",
              width: wrap(1200),
              size: 14,
              color: "#8B95A5",
            }),
            t("杨芸茜 / 王运帷", {
              name: "footer-name",
              width: wrap(320),
              size: 14,
              color: "#8B95A5",
              alignment: "right",
            }),
          ],
        ),
      ],
    ),
    { frame: { left: 0, top: 0, width: W, height: H }, baseUnit: 8 },
  );
  addNotes(slide, notes);
}

function nodeBox(label, sub, color = C.blue, opts = {}) {
  return panel(
    {
      name: opts.name,
      fill: opts.fill ?? C.white,
      line: { fill: color, width: opts.lineWidth ?? 2 },
      borderRadius: 8,
      padding: { x: 18, y: 14 },
      width: opts.width ?? fill,
      height: opts.height ?? hug,
      align: "center",
      justify: "center",
    },
    column({ width: fill, height: hug, gap: 5, align: "center" }, [
      t(label, { width: fill, size: opts.size ?? 26, color, bold: true, alignment: "center" }),
      sub ? t(sub, { width: fill, size: opts.subSize ?? 18, color: C.gray, alignment: "center" }) : null,
    ].filter(Boolean)),
  );
}

function bullet(label, detail, color = C.blue) {
  return row({ width: fill, height: hug, gap: 16, align: "start" }, [
    shape({ width: fixed(8), height: fixed(34), fill: color }),
    column({ width: fill, height: hug, gap: 4 }, [
      t(label, { size: 25, color: C.navy, bold: true }),
      t(detail, { size: 19, color: C.gray, width: wrap(900) }),
    ]),
  ]);
}

const slides = [];
const presentation = Presentation.create({ slideSize: { width: W, height: H } });

function addSlide(fn) {
  const slide = presentation.slides.add();
  slides.push(slide);
  fn(slide, slides.length);
}

addSlide((slide) => {
  bg(slide, "#F7F9FE");
  slide.compose(
    layers({ name: "cover-layers", width: fill, height: fill }, [
      grid(
        {
          name: "cover-root",
          width: fill,
          height: fill,
          columns: [fr(0.82), fr(1.18)],
          rows: [fr(1)],
          padding: { x: 88, y: 78 },
          columnGap: 48,
          alignItems: "center",
        },
        [
          column({ name: "cover-type", width: fill, height: fill, justify: "center", gap: 32 }, [
            t("毕业论文最终答辩", { name: "cover-kicker", width: hug, size: 26, color: C.blue, bold: true }),
            t("轻量化密态区块链数据库\n可验证查询方法设计与实现", {
              name: "cover-title",
              width: fill,
              size: 60,
              color: C.navy,
              bold: true,
              lineSpacing: 1.08,
            }),
            rule({ name: "cover-rule", width: fixed(280), weight: 5, stroke: C.orange }),
            t("答辩人：杨芸茜    导师：王运帷\n计算机科学与技术 / 2026 年 5 月", {
              name: "cover-meta",
              width: wrap(760),
              size: 24,
              color: C.gray,
              lineSpacing: 1.35,
            }),
          ]),
          panel(
            {
              name: "cover-visual",
              fill: C.white,
              line: { fill: "#D7E0EF", width: 1 },
              borderRadius: 8,
              padding: { x: 24, y: 24 },
              width: fill,
              height: fixed(690),
            },
            imageNode(fig("system_model.png"), { name: "cover-system-model", fit: "contain" }),
          ),
        ],
      ),
    ]),
    { frame: { left: 0, top: 0, width: W, height: H }, baseUnit: 8 },
  );
  addNotes(slide, `
各位老师好，我是杨芸茜，我的论文题目是《轻量化密态区块链数据库可验证查询方法设计与实现》，指导老师是王运帷老师。

这次汇报我会尽量不用过多专业术语，而是围绕一个简单问题展开：当数据放在区块链和链下数据库里时，用户怎样在看不到明文的情况下查到数据，并且确认服务端没有漏查、错查。
`);
});

addSlide((slide, i) =>
  page(slide, {
    index: i,
    section: "汇报路线",
    title: "这份答辩按“问题—方法—结果”展开",
    subtitle: "先讲为什么要做，再讲 VSCC 怎样做，最后说明实验结论和不足。",
    children: grid(
      { name: "agenda-grid", width: fill, height: fill, columns: [fr(1), fr(1), fr(1), fr(1)], columnGap: 24, alignItems: "stretch" },
      [
        nodeBox("01", "研究背景\n为什么链上查询不够好", C.blue),
        nodeBox("02", "方案设计\n密文索引如何支持查询", C.orange),
        nodeBox("03", "理论与实验\n结果是否可信、代价在哪", C.green),
        nodeBox("04", "总结展望\n本文做到了什么，还能改什么", C.gray),
      ],
    ),
    notes: `
我的汇报分四个部分。第一部分讲研究背景，也就是为什么区块链数据查询会同时遇到效率、隐私和可信性问题。

第二部分是本文方案 VSCC 的设计思路，重点讲三类索引：对象注册索引、关键字认证索引和范围认证索引。

第三部分介绍安全性分析和实验结果。最后总结本文贡献，并说明目前方案中最主要的不足和后续改进方向。
`,
  }),
);

addSlide((slide, i) =>
  page(slide, {
    index: i,
    section: "研究背景",
    title: "区块链“可信存数据”，但不天然“好查数据”",
    subtitle: "数据越多，顺序扫描越慢；数据越敏感，明文上链越危险。",
    children: grid(
      { name: "problem-grid", width: fill, height: fill, columns: [fr(1.05), fr(0.95)], columnGap: 48, alignItems: "center" },
      [
        column({ name: "problem-list", width: fill, height: hug, gap: 24 }, [
          bullet("查得慢", "传统链式存储偏向追加和追溯，复杂条件查询常常要扫描大量历史数据。", C.blue),
          bullet("看得见", "链上数据如果直接明文保存，医疗、金融等敏感信息容易暴露。", C.orange),
          bullet("难确认", "服务端返回结果后，用户还需要知道：有没有伪造、有没有漏掉。", C.green),
        ]),
        panel(
          { fill: C.white, line: { fill: "#DCE3EF", width: 1 }, borderRadius: 8, padding: { x: 30, y: 30 }, width: fill, height: fixed(520) },
          column({ width: fill, height: fill, gap: 18, justify: "center" }, [
            t("本文关注的不是“让区块链存更多数据”", { size: 29, color: C.gray, alignment: "center" }),
            t("而是让用户在密文环境下\n查得出、查得准、查得轻", {
              size: 46,
              color: C.navy,
              bold: true,
              alignment: "center",
              lineSpacing: 1.12,
            }),
          ]),
        ),
      ],
    ),
    notes: `
区块链的优势是数据写入后难以篡改，适合做可信记录。但如果我们真的要在链上或链下数据库里查询数据，会遇到三个问题。

第一是查询效率。数据按区块不断追加，复杂查询如果从头扫到尾，延迟会越来越高。

第二是隐私。很多场景的数据不能明文暴露，比如医疗记录、交易细节和业务凭证。

第三是结果可信。即使服务端返回了结果，用户也需要确认这些结果没有被伪造，也没有漏掉应返回的数据。
`,
  }),
);

addSlide((slide, i) =>
  page(slide, {
    index: i,
    section: "研究背景",
    title: "用一个审计查询理解需求",
    subtitle: "老师可以把它理解成：用户只想问问题，不想把所有数据都交给服务端看。",
    children: grid(
      { name: "scenario-grid", width: fill, height: fill, columns: [fr(1), fr(0.72), fr(1)], columnGap: 30, alignItems: "center" },
      [
        nodeBox("数据拥有者 DO", "加密数据\n构建认证索引", C.blue, { height: fixed(180) }),
        column({ width: fill, height: hug, gap: 14, align: "center" }, [
          pill("密文数据 + 索引摘要", C.blue, { width: fixed(260), textWidth: fixed(220) }),
          t("→", { size: 60, color: C.orange, bold: true, alignment: "center" }),
          pill("陷门", C.orange, { width: fixed(160), textWidth: fixed(120) }),
          t("← 结果 + VO", { size: 32, color: C.green, bold: true, alignment: "center" }),
        ]),
        nodeBox("服务提供者 SP", "保存索引和密文\n生成结果与证明", C.orange, { height: fixed(180) }),
        panel({ columnSpan: 3, width: fill, height: hug, materialize: false }, t("数据用户 DU 拿到结果后，只接受能通过验证的结果。", { size: 35, color: C.navy, bold: true, alignment: "center" })),
      ],
    ),
    notes: `
这里用一个审计查询来解释。数据拥有者把数据加密，并构建能够验证查询结果的索引；服务提供者负责保存密文数据和索引，并响应查询。

用户发起查询时，不直接把明文条件交给服务端，而是使用陷门。服务端根据陷门查索引，返回结果和验证对象，简称 VO。

最后，用户在本地验证。如果验证通过，说明结果来自当前链上承诺的索引，并且集合运算过程也是正确的。
`,
  }),
);

addSlide((slide, i) =>
  page(slide, {
    index: i,
    section: "研究目标",
    title: "本文目标：密文上可查，结果可验，客户端尽量轻",
    subtitle: "VSCC：Verifiable Search over Ciphertext Chain。",
    children: grid(
      { name: "goal-grid", width: fill, height: fill, columns: [fr(1), fr(1), fr(1)], columnGap: 28, alignItems: "stretch" },
      [
        panel({ fill: C.white, line: { fill: C.blue, width: 2 }, borderRadius: 8, padding: 28, width: fill, height: fixed(330) }, column({ width: fill, height: hug, gap: 18 }, [
          t("密文查询", { size: 36, color: C.blue, bold: true }),
          t("关键字和数值范围都先映射为编号，服务端只看到标签和编号。", { size: 24, color: C.gray }),
        ])),
        panel({ fill: C.white, line: { fill: C.green, width: 2 }, borderRadius: 8, padding: 28, width: fill, height: fixed(330) }, column({ width: fill, height: hug, gap: 18 }, [
          t("结果验证", { size: 36, color: C.green, bold: true }),
          t("用默克尔路径和累加器证明，检查结果是否正确、完整。", { size: 24, color: C.gray }),
        ])),
        panel({ fill: C.white, line: { fill: C.orange, width: 2 }, borderRadius: 8, padding: 28, width: fill, height: fixed(330) }, column({ width: fill, height: hug, gap: 18 }, [
          t("轻量客户端", { size: 36, color: C.orange, bold: true }),
          t("用户不维护完整链上数据和复杂索引，只保留必要密钥与公共验证信息。", { size: 24, color: C.gray }),
        ])),
      ],
    ),
    notes: `
本文设计的方案叫 VSCC，它的目标可以概括为三句话。

第一，支持密文查询。也就是说，数据和查询条件都不以明文形式暴露给服务端。

第二，支持结果验证。用户能够检查返回结果是不是正确、完整。

第三，客户端尽量轻。数据用户不需要保存完整区块链数据，也不需要维护复杂索引，只需要保存必要的密钥和验证信息。
`,
  }),
);

addSlide((slide, i) =>
  page(slide, {
    index: i,
    section: "方案模型",
    title: "系统中有三类参与方，各自负责一段工作",
    subtitle: "DO 负责生成可信状态，SP 负责查询，DU 负责验证。",
    children: grid(
      { name: "model-grid", width: fill, height: fill, columns: [fr(1.12), fr(0.88)], columnGap: 38, alignItems: "center" },
      [
        imagePanel(fig("system_model.png"), { name: "system-model", height: fixed(620), fit: "contain" }),
        column({ width: fill, height: hug, gap: 22 }, [
          bullet("DO：数据拥有者", "加密数据，构建 ObjReg、AttDigest、RngDigest，并把根摘要写入区块头。", C.blue),
          bullet("SP：服务提供者", "保存认证索引和密文数据，生成查询结果与 VO。", C.orange),
          bullet("DU：数据用户", "拿到结果后在本地验证，只接受能通过验证的结果。", C.green),
        ]),
      ],
    ),
    notes: `
这一页是本文的系统模型。系统中有三类参与方。

DO 是数据拥有者，在区块链场景下可以理解为负责发布数据和构建索引的一方。它会把三类索引的根摘要写入区块头，作为后续验证的承诺。

SP 是查询服务提供者，负责保存索引和密文数据，并在收到陷门后返回结果和验证对象。

DU 是数据用户，它不盲目信任 SP，而是用区块头中的根摘要来验证返回结果。
`,
  }),
);

addSlide((slide, i) =>
  page(slide, {
    index: i,
    section: "总体流程",
    title: "VSCC 的执行流程分成五步",
    subtitle: "先建索引，再把明文查询转换为服务端可处理的陷门。",
    children: grid(
      { name: "flow-grid", width: fill, height: fill, columns: [fr(1), auto, fr(1), auto, fr(1), auto, fr(1), auto, fr(1)], columnGap: 12, alignItems: "center" },
      [
        nodeBox("Setup", "初始化密钥\n和公共参数", C.blue, { height: fixed(170) }),
        t("→", { width: fixed(52), size: 38, color: C.mid, alignment: "center", bold: true }),
        nodeBox("GenIndex", "构建三类\n认证索引", C.blue, { height: fixed(170) }),
        t("→", { width: fixed(52), size: 38, color: C.mid, alignment: "center", bold: true }),
        nodeBox("Trapdoor", "把查询条件\n转为编号", C.orange, { height: fixed(170) }),
        t("→", { width: fixed(52), size: 38, color: C.mid, alignment: "center", bold: true }),
        nodeBox("Query", "服务端查询\n并生成 VO", C.orange, { height: fixed(170) }),
        t("→", { width: fixed(52), size: 38, color: C.mid, alignment: "center", bold: true }),
        nodeBox("Verify", "客户端验证\n结果可信", C.green, { height: fixed(170) }),
      ],
    ),
    notes: `
VSCC 的完整流程可以看作五步。

第一步 Setup 初始化密钥、密文词表、密文前缀表和三类空索引。第二步 GenIndex 把数据对象插入认证索引，并把根摘要写入区块头。

第三步 Trapdoor 把用户的明文查询转换为服务端可处理的编号化条件。第四步 Query 由服务端查询索引并生成 VO。第五步 Verify 由用户本地验证结果。
`,
  }),
);

addSlide((slide, i) =>
  page(slide, {
    index: i,
    section: "核心设计",
    title: "第一步：把明文条件变成密文编号",
    subtitle: "服务端根据编号查索引，但不知道编号背后的真实含义。",
    children: grid(
      { name: "dict-grid", width: fill, height: fill, columns: [fr(1.05), fr(0.95)], columnGap: 38, alignItems: "center" },
      [
        imagePanel(fig("encyted_table.png"), { name: "encrypted-table", height: fixed(500), fit: "contain" }),
        column({ width: fill, height: hug, gap: 28 }, [
          bullet("关键字", "明文关键字先经过伪随机函数，得到标签，再分配统一编号。", C.blue),
          bullet("数值范围", "范围先分解成前缀集合，再映射为密文前缀编号。", C.orange),
          bullet("统一入口", "后续索引只面对编号，不直接面对明文词或明文区间。", C.green),
        ]),
      ],
    ),
    notes: `
为了保护数据和查询隐私，本文没有让服务端直接看到关键字和数值范围。

对于关键字，系统先用伪随机函数把明文关键字变成标签，再给标签分配编号。对于范围条件，系统先把区间转成前缀集合，再对前缀做同样的标签和编号处理。

这样，服务端执行查询时看到的是编号和摘要，而不是 Alice、Approved 或具体金额区间这些明文含义。
`,
  }),
);

addSlide((slide, i) =>
  page(slide, {
    index: i,
    section: "核心设计",
    title: "第二步：ObjReg 让对象编号保持有界",
    subtitle: "滑动窗口只维护近期数据，避免对象域随链长无限增长。",
    children: grid(
      { name: "objreg-grid", width: fill, height: fill, columns: [fr(1.22), fr(0.78)], columnGap: 36, alignItems: "center" },
      [
        imagePanel(fig("ObjRegTree.png"), { name: "objreg-tree", height: fixed(565), fit: "contain" }),
        column({ width: fill, height: hug, gap: 30 }, [
          t("为什么需要 ObjReg？", { size: 34, color: C.navy, bold: true }),
          t("累加器对输入域规模敏感。如果对象编号无限增长，公钥和证明成本都会变重。", { size: 24, color: C.gray }),
          t("做法：只给窗口内对象分配紧凑编号；旧对象滑出窗口后，编号槽位可被复用。", { size: 24, color: C.gray }),
        ]),
      ],
    ),
    notes: `
ObjReg 是对象注册索引，它解决的是“对象编号不能无限膨胀”的问题。

如果把所有历史对象都映射到越来越大的编号域，累加器的公钥规模和证明代价会变得很重。

本文用滑动窗口维护近期数据。窗口内对象被分配紧凑编号，旧对象滑出窗口后释放槽位，新对象可以复用这些编号。这样，认证计算始终在有界对象域内进行。
`,
  }),
);

addSlide((slide, i) =>
  page(slide, {
    index: i,
    section: "核心设计",
    title: "第三步：AttDigest 支持关键字与布尔查询",
    subtitle: "每个关键字编号对应一组对象编号，并带有可验证摘要。",
    children: grid(
      { name: "att-grid", width: fill, height: fill, columns: [fr(1.22), fr(0.78)], columnGap: 36, alignItems: "center" },
      [
        imagePanel(fig("AttDigest.png"), { name: "attdigest", height: fixed(570), fit: "contain" }),
        column({ width: fill, height: hug, gap: 26 }, [
          bullet("叶节点", "维护关键字编号对应的对象编号集合。", C.blue),
          bullet("默克尔路径", "证明某个叶节点确实属于当前认证索引。", C.green),
          bullet("累加器证明", "证明 AND / OR 等集合运算没有被篡改。", C.orange),
        ]),
      ],
    ),
    notes: `
AttDigest 用来支持关键字查询和布尔查询。

可以把它理解成一个带证明能力的倒排索引。每个关键字编号对应一个叶节点，叶节点里维护包含该关键字的对象编号集合，同时保存集合的累加器摘要。

单关键字查询时，服务端返回对应集合和默克尔路径。布尔查询时，比如 AND 和 OR，还要返回集合交并运算的累加器证明，用户据此检查中间运算是否正确。
`,
  }),
);

addSlide((slide, i) =>
  page(slide, {
    index: i,
    section: "核心设计",
    title: "第四步：RngDigest 把范围查询转成前缀查询",
    subtitle: "这是支持密文范围查询的关键，也是主要性能代价来源。",
    children: grid(
      { name: "rng-grid", width: fill, height: fill, columns: [fr(0.92), fr(1.08)], columnGap: 34, alignItems: "center" },
      [
        column({ width: fill, height: fill, gap: 18 }, [
          imagePanel(fig("prefix-tree.png"), { name: "prefix-tree", height: fixed(255), fit: "contain" }),
          panel({ fill: C.white, line: { fill: "#DCE3EF", width: 1 }, borderRadius: 8, padding: 22 }, t("例如 [2, 6] 可以被分解为若干最小覆盖前缀，随后按前缀编号查询。", { size: 24, color: C.gray, alignment: "center" })),
        ]),
        imagePanel(fig("RngDigest.png"), { name: "rngdigest", height: fixed(565), fit: "contain" }),
      ],
    ),
    notes: `
RngDigest 用来支持范围查询。它的核心思路是先把数值区间转成前缀集合。

例如一个区间可以被若干个前缀精确覆盖。系统再把这些前缀映射为密文前缀编号，服务端对多个前缀叶节点分别查询，最后把结果集合并。

这个设计让范围查询可以进入和关键字查询类似的认证框架，但它也带来更多前缀路径和集合并集证明，所以后面实验中范围查询会成为主要代价来源。
`,
  }),
);

addSlide((slide, i) =>
  page(slide, {
    index: i,
    section: "查询验证",
    title: "用户验证的不是“服务端说了什么”，而是“证明能否对上根摘要”",
    subtitle: "VO 把叶节点来源、集合运算和对象结果连接起来。",
    children: grid(
      { name: "verify-grid", width: fill, height: fill, columns: [fr(1), auto, fr(1), auto, fr(1)], columnGap: 20, alignItems: "center" },
      [
        nodeBox("叶节点结果", "来自 AttDigest / RngDigest", C.blue, { height: fixed(165) }),
        t("+", { width: fixed(50), size: 42, color: C.mid, bold: true, alignment: "center" }),
        nodeBox("集合证明", "交集 / 并集运算正确", C.orange, { height: fixed(165) }),
        t("+", { width: fixed(50), size: 42, color: C.mid, bold: true, alignment: "center" }),
        nodeBox("对象证明", "结果对象来自 ObjReg", C.green, { height: fixed(165) }),
        panel({ columnSpan: 5, materialize: false, width: fill, height: hug }, column({ width: fill, gap: 22, align: "center" }, [
          t("验证通过的含义", { size: 30, color: C.navy, bold: true, alignment: "center" }),
          t("结果没有被伪造；中间集合运算没有被改写；满足条件的对象没有被服务端随意漏掉。", { width: wrap(1300), size: 32, color: C.navy, bold: true, alignment: "center" }),
        ])),
      ],
    ),
    notes: `
VSCC 的验证对象 VO 包含三类证据。

第一类是叶节点证明，用来说明关键字或前缀编号对应的结果确实来自当前 AttDigest 或 RngDigest。

第二类是集合运算证明，用来说明并集、交集等中间结果没有被服务端随意修改。

第三类是对象证明，用来说明最终返回的对象确实来自 ObjReg。用户最终只接受这些证明能和区块头根摘要对上的结果。
`,
  }),
);

addSlide((slide, i) =>
  page(slide, {
    index: i,
    section: "安全目标",
    title: "安全性分析围绕三件事展开",
    subtitle: "对非专业老师来说，可以理解为：看不懂、改不了、漏不掉。",
    children: grid(
      { name: "security-grid", width: fill, height: fill, columns: [fr(1), fr(1), fr(1)], columnGap: 28, alignItems: "stretch" },
      [
        panel({ fill: C.white, line: { fill: C.blue, width: 2 }, borderRadius: 8, padding: 32, width: fill, height: fixed(350) }, column({ width: fill, height: hug, gap: 18 }, [
          t("隐私性", { size: 37, color: C.blue, bold: true }),
          t("服务端看到的是标签、编号和摘要，不能直接恢复真实关键字或数值边界。", { size: 25, color: C.gray }),
        ])),
        panel({ fill: C.white, line: { fill: C.orange, width: 2 }, borderRadius: 8, padding: 32, width: fill, height: fixed(350) }, column({ width: fill, height: hug, gap: 18 }, [
          t("正确性", { size: 37, color: C.orange, bold: true }),
          t("如果服务端伪造不满足条件的结果，用户会在验证阶段发现。", { size: 25, color: C.gray }),
        ])),
        panel({ fill: C.white, line: { fill: C.green, width: 2 }, borderRadius: 8, padding: 32, width: fill, height: fixed(350) }, column({ width: fill, height: hug, gap: 18 }, [
          t("完备性", { size: 37, color: C.green, bold: true }),
          t("如果服务端故意遗漏合法结果，需要伪造路径或集合证明，验证无法通过。", { size: 25, color: C.gray }),
        ])),
      ],
    ),
    notes: `
安全性分析主要围绕三件事。

第一是隐私性。由于关键字和前缀都经过伪随机映射，服务端看到的是标签、编号和摘要，而不是明文语义。

第二是正确性。如果服务端返回了不满足条件的对象，用户可以结合对象内容和认证路径发现问题。

第三是完备性。如果服务端故意漏掉符合条件的对象，就必须伪造默克尔路径或累加器集合证明，这与底层密码学假设矛盾。
`,
  }),
);

addSlide((slide, i) =>
  page(slide, {
    index: i,
    section: "功能对比",
    title: "与 vChain+ 相比，核心新增是隐私保护",
    subtitle: "两者都能验证结果，但 vChain+ 主要工作在明文环境。",
    children: grid(
      { name: "feature-table", width: fill, height: fill, columns: [fr(1.2), fr(1), fr(1), fr(1), fr(1), fr(1)], rows: [auto, auto, auto], columnGap: 0, rowGap: 0, alignItems: "stretch" },
      [
        panel({ fill: C.blue, padding: 16 }, t("方案", { size: 24, color: C.white, bold: true, alignment: "center" })),
        panel({ fill: C.blue, padding: 16 }, t("布尔查询", { size: 24, color: C.white, bold: true, alignment: "center" })),
        panel({ fill: C.blue, padding: 16 }, t("范围查询", { size: 24, color: C.white, bold: true, alignment: "center" })),
        panel({ fill: C.blue, padding: 16 }, t("数据隐私", { size: 24, color: C.white, bold: true, alignment: "center" })),
        panel({ fill: C.blue, padding: 16 }, t("查询隐私", { size: 24, color: C.white, bold: true, alignment: "center" })),
        panel({ fill: C.blue, padding: 16 }, t("可验证性", { size: 24, color: C.white, bold: true, alignment: "center" })),
        ...["VSCC", "✓", "✓", "✓", "✓", "✓"].map((x, idx) => panel({ fill: C.white, line: { fill: "#DCE3EF", width: 1 }, padding: 22 }, t(x, { size: idx === 0 ? 30 : 36, color: idx > 0 ? C.green : C.navy, bold: true, alignment: "center" }))),
        ...["vChain+", "✓", "✓", "×", "×", "✓"].map((x, idx) => panel({ fill: "#F8FAFC", line: { fill: "#DCE3EF", width: 1 }, padding: 22 }, t(x, { size: idx === 0 ? 30 : 36, color: idx > 0 && x === "×" ? C.red : idx > 0 ? C.green : C.navy, bold: true, alignment: "center" }))),
      ],
    ),
    notes: `
这里将 VSCC 和 vChain+ 做功能对比。

两者都支持布尔查询、范围查询和结果可验证，这是本文继承并保留的能力。

核心差异在于隐私保护。vChain+ 主要面向明文环境，服务端可以看到数据和查询语义。VSCC 在关键字和数值范围上都引入了密文映射，因此同时支持数据隐私和查询隐私。
`,
  }),
);

addSlide((slide, i) =>
  page(slide, {
    index: i,
    section: "实验设置",
    title: "实验用两个真实数据集，比较构建、查询、验证和通信代价",
    subtitle: "所有可比实验中，两种方案返回的结果规模一致。",
    children: grid(
      { name: "experiment-setup", width: fill, height: fill, columns: [fr(1), fr(1)], columnGap: 36, alignItems: "stretch" },
      [
        panel({ fill: C.white, line: { fill: "#DCE3EF", width: 1 }, borderRadius: 8, padding: 32, width: fill, height: fill }, column({ width: fill, height: hug, gap: 22 }, [
          t("数据集", { size: 34, color: C.blue, bold: true }),
          t("4SQ：79,999 条签到记录，2,000 个区块", { size: 27, color: C.navy, bold: true }),
          t("ETH：68,000 条交易记录，2,000 个区块", { size: 27, color: C.navy, bold: true }),
          t("窗口大小、数据比例、关键词数量和范围选择率均做成配对实验。", { size: 23, color: C.gray }),
        ])),
        panel({ fill: C.white, line: { fill: "#DCE3EF", width: 1 }, borderRadius: 8, padding: 32, width: fill, height: fill }, column({ width: fill, height: hug, gap: 22 }, [
          t("指标", { size: 34, color: C.orange, bold: true }),
          t("ADS 构建时间 / ADS 大小", { size: 27, color: C.navy, bold: true }),
          t("查询时间 / 验证时间 / VO 大小", { size: 27, color: C.navy, bold: true }),
          t("其中 VO 大小表示需要随结果返回的证明性开销。", { size: 23, color: C.gray }),
        ])),
      ],
    ),
    notes: `
实验部分使用两个真实数据集。

4SQ 是签到数据集，处理后包含 79,999 条记录，组织成 2,000 个区块。ETH 是以太坊交易数据，处理后包含 68,000 条记录，也组织成 2,000 个区块。

实验比较五类指标：ADS 构建时间、ADS 大小、查询时间、验证时间和 VO 大小。其中 VO 是验证对象，用来衡量返回证明的通信开销。
`,
  }),
);

addSlide((slide, i) =>
  page(slide, {
    index: i,
    section: "实验结果",
    title: "ADS 构建：VSCC 代价更高，主要来自范围索引",
    subtitle: "窗口大小 ω = 16，全量数据实验。",
    children: grid(
      { name: "ads-grid", width: fill, height: fill, columns: [fr(1.1), fr(0.9)], columnGap: 34, alignItems: "center" },
      [
        chart({
          name: "ads-chart",
          chartType: "bar",
          width: fill,
          height: fill,
          config: {
            title: { text: "" },
            categories: ["ETH 构建时间(s)", "ETH 大小(KB)", "4SQ 构建时间(s)", "4SQ 大小(KB)"],
            series: [
              { name: "vChain+", values: [338.218, 655.006, 1421.997, 1572.047], fill: { type: "solid", color: C.gray } },
              { name: "VSCC", values: [863.462, 1185.369, 1558.286, 7483.646], fill: { type: "solid", color: C.blue } },
            ],
            hasLegend: true,
            legend: { position: "bottom", textStyle: { fontSize: 14 } },
            barOptions: { direction: "column", grouping: "clustered", gapWidth: 80 },
            yAxis: { majorGridlines: { fill: "#E4E9F1", style: "solid", width: 1 }, textStyle: { fontSize: 12 } },
            xAxis: { textStyle: { fontSize: 11 } },
            dataLabels: { showValue: false },
          },
        }),
        column({ width: fill, height: hug, gap: 26 }, [
          bullet("ETH", "VSCC 构建时间 863.462 s，vChain+ 为 338.218 s。", C.blue),
          bullet("4SQ", "VSCC ADS 大小 7483.646 KB，约为 vChain+ 的 4.8 倍。", C.orange),
          bullet("原因", "RngDigest 围绕密文前缀空间维护证明信息，范围索引更重。", C.green),
        ]),
      ],
    ),
    notes: `
第一组结果是 ADS 构建开销。可以看到，VSCC 在构建时间和存储大小上整体高于 vChain+。

以窗口大小 16 为例，ETH 数据集上 VSCC 构建时间是 863.462 秒，vChain+ 是 338.218 秒。4SQ 数据集上，VSCC 的 ADS 大小是 7483.646 KB，约为 vChain+ 的 4.8 倍。

主要原因不是 ObjReg，而是 RngDigest。为了支持密文范围查询，它需要维护密文前缀相关的认证信息，因此范围索引更重。
`,
  }),
);

addSlide((slide, i) =>
  page(slide, {
    index: i,
    section: "实验结果",
    title: "关键字 OR 查询：VSCC 的服务端查询时间明显更低",
    subtitle: "8 个高频关键词 OR 查询，VSCC 增长更平缓。",
    children: grid(
      { name: "keyword-chart-grid", width: fill, height: fill, columns: [fr(1.12), fr(0.88)], columnGap: 34, alignItems: "center" },
      [
        chart({
          name: "keyword-or-chart",
          chartType: "bar",
          width: fill,
          height: fill,
          config: {
            title: { text: "" },
            categories: ["ETH", "4SQ"],
            series: [
              { name: "VSCC", values: [0.3946, 0.4351], fill: { type: "solid", color: C.blue } },
              { name: "vChain+", values: [13.0524, 11.4366], fill: { type: "solid", color: C.gray } },
            ],
            hasLegend: true,
            legend: { position: "bottom", textStyle: { fontSize: 15 } },
            barOptions: { direction: "column", grouping: "clustered", gapWidth: 95 },
            yAxis: { title: { text: "查询时间 / s", textStyle: { fontSize: 12 } }, majorGridlines: { fill: "#E4E9F1", style: "solid", width: 1 }, textStyle: { fontSize: 12 } },
            xAxis: { textStyle: { fontSize: 14 } },
            dataLabels: { showValue: true, position: "outEnd", textStyle: { fontSize: 10 } },
          },
        }),
        column({ width: fill, height: hug, gap: 24 }, [
          t("为什么会快？", { size: 35, color: C.navy, bold: true }),
          t("VSCC 按关键字叶槽直接组织 AttDigest，OR 查询中并集结果变大时，查询增长仍较平缓。", { size: 25, color: C.gray }),
          t("说明：这个优势主要在关键字集合关系查询中体现。", { size: 25, color: C.blue, bold: true }),
        ]),
      ],
    ),
    notes: `
第二组结果看关键字 OR 查询。这里选取 8 个高频关键词的 OR 查询。

在 ETH 数据集上，VSCC 查询时间为 0.3946 秒，vChain+ 为 13.0524 秒。在 4SQ 数据集上，VSCC 为 0.4351 秒，vChain+ 为 11.4366 秒。

原因是 VSCC 的 AttDigest 按关键字叶槽直接组织，已经维护了叶节点集合摘要；而 vChain+ 在结果集扩大时，证明树组织和路径证明过程会放大服务端开销。
`,
  }),
);

addSlide((slide, i) =>
  page(slide, {
    index: i,
    section: "实验结果",
    title: "范围查询：VSCC 能做密文范围，但代价更高",
    subtitle: "一维范围查询中，vChain+ 的 B+ 树定位更适合连续范围。",
    children: grid(
      { name: "range-grid", width: fill, height: fill, columns: [fr(1.16), fr(0.84)], columnGap: 34, alignItems: "center" },
      [
        imagePanel(fig("fig_exp_range_eth.png"), { name: "eth-range", height: fixed(470), fit: "contain" }),
        column({ width: fill, height: hug, gap: 24 }, [
          bullet("VSCC", "先把区间拆成覆盖前缀，再查询多个前缀叶节点并生成并集证明。", C.blue),
          bullet("vChain+", "直接利用 B+ 树做连续范围定位，能跳过大量无关子树。", C.gray),
          bullet("结论", "VSCC 以更高范围证明成本，换取密文范围查询能力。", C.orange),
        ]),
      ],
    ),
    notes: `
范围查询体现出两种方案的结构差异。

vChain+ 的范围索引类似 B+ 树，更适合连续范围查询，可以按区间定位并剪枝。

VSCC 为了在密文环境下支持范围查询，需要先把区间拆成若干覆盖前缀，再查询多个前缀叶节点，并证明这些前缀结果的并集是正确的。因此，VSCC 能支持密文范围查询，但查询、验证和 VO 大小都会更高。
`,
  }),
);

addSlide((slide, i) =>
  page(slide, {
    index: i,
    section: "实验小结",
    title: "实验结论不是“全面更快”，而是“明确权衡”",
    subtitle: "VSCC 的价值在于把隐私保护、可验证查询和轻量客户端放在同一套框架中。",
    children: grid(
      { name: "tradeoff-grid", width: fill, height: fill, columns: [fr(1), fr(1)], columnGap: 36, alignItems: "stretch" },
      [
        panel({ fill: "#EEF5FF", line: { fill: C.blue, width: 2 }, borderRadius: 8, padding: 34, width: fill, height: fill }, column({ width: fill, height: hug, gap: 20 }, [
          t("优势", { size: 38, color: C.blue, bold: true }),
          t("支持数据隐私和查询隐私", { size: 28, color: C.navy, bold: true }),
          t("关键字布尔查询时间更低", { size: 28, color: C.navy, bold: true }),
          t("关键字查询 VO 与 vChain+ 基本相当", { size: 28, color: C.navy, bold: true }),
        ])),
        panel({ fill: "#FFF4EB", line: { fill: C.orange, width: 2 }, borderRadius: 8, padding: 34, width: fill, height: fill }, column({ width: fill, height: hug, gap: 20 }, [
          t("代价", { size: 38, color: C.orange, bold: true }),
          t("ADS 构建和存储开销更高", { size: 28, color: C.navy, bold: true }),
          t("一维范围查询慢于 vChain+", { size: 28, color: C.navy, bold: true }),
          t("RngDigest 是最主要瓶颈", { size: 28, color: C.navy, bold: true }),
        ])),
      ],
    ),
    notes: `
实验结论需要实事求是地看。VSCC 不是所有指标都比 vChain+ 更快，而是形成了明确权衡。

它的优势是，在保留布尔查询、范围查询和结果可验证能力的同时，增加了数据隐私和查询隐私。并且在关键字布尔查询，尤其是 OR 查询中，服务端查询时间明显更低。

它的代价也很明确：ADS 构建和存储更重，一维范围查询慢于 vChain+。根本原因是 RngDigest 的前缀分解和范围证明开销。
`,
  }),
);

addSlide((slide, i) =>
  page(slide, {
    index: i,
    section: "论文总结",
    title: "本文完成了三项工作",
    subtitle: "从建模、方案到验证与实验，形成一套完整流程。",
    children: column({ name: "summary-list", width: fill, height: fill, gap: 32, justify: "center" }, [
      bullet("设计 VSCC 方案", "面向区块链密文数据，统一支持关键字查询、布尔查询和范围查询。", C.blue),
      bullet("构建三类认证索引", "ObjReg 控制对象编号规模，AttDigest 支持关键字集合认证，RngDigest 支持密文范围认证。", C.orange),
      bullet("完成理论与实验评估", "分析隐私性、正确性和完备性，并在 ETH 与 4SQ 数据集上与 vChain+ 对比。", C.green),
    ]),
    notes: `
总结来看，本文主要完成了三项工作。

第一，设计了 VSCC 方案，用于密态区块链数据库上的可验证查询，能够统一支持关键字、布尔和范围查询。

第二，构建了三类认证索引。ObjReg 控制对象编号规模，AttDigest 处理关键字查询，RngDigest 处理密文范围查询。

第三，从理论和实验两个角度进行了评估，说明方案能够满足隐私性、正确性和完备性要求，同时也揭示了范围索引带来的实际代价。
`,
  }),
);

addSlide((slide, i) =>
  page(slide, {
    index: i,
    section: "不足与展望",
    title: "下一步优化重点：让范围索引更轻",
    subtitle: "RngDigest 当前能解决问题，但还不够省。",
    children: grid(
      { name: "future-grid", width: fill, height: fill, columns: [fr(1), fr(1), fr(1)], columnGap: 28, alignItems: "stretch" },
      [
        panel({ fill: C.white, line: { fill: C.orange, width: 2 }, borderRadius: 8, padding: 30, width: fill, height: fixed(350) }, column({ width: fill, height: hug, gap: 18 }, [
          t("区间编码", { size: 34, color: C.orange, bold: true }),
          t("设计更适合数值属性的编码方法，减少高维范围查询中的前缀数量。", { size: 25, color: C.gray }),
        ])),
        panel({ fill: C.white, line: { fill: C.blue, width: 2 }, borderRadius: 8, padding: 30, width: fill, height: fixed(350) }, column({ width: fill, height: hug, gap: 18 }, [
          t("按需派生", { size: 34, color: C.blue, bold: true }),
          t("密文词表和密文前缀表可从全量存储转为按需生成，降低初始化成本。", { size: 25, color: C.gray }),
        ])),
        panel({ fill: C.white, line: { fill: C.green, width: 2 }, borderRadius: 8, padding: 30, width: fill, height: fixed(350) }, column({ width: fill, height: hug, gap: 18 }, [
          t("稀疏认证", { size: 34, color: C.green, bold: true }),
          t("只显式维护活跃前缀和默认空子树摘要，减少空节点带来的存储开销。", { size: 25, color: C.gray }),
        ])),
      ],
    ),
    notes: `
后续工作的重点是让范围索引更轻。

第一，可以设计更适合数值属性的区间编码方法，减少高维场景下的前缀数量。

第二，密文词表和密文前缀表可以从全量存储改成按需派生，降低初始化和存储开销。

第三，可以继续推进稀疏认证结构，只显式维护活跃前缀，并用默认空子树摘要表示空状态，从而减少 RngDigest 的存储压力。
`,
  }),
);

addSlide((slide, i) => {
  bg(slide, "#F7F9FE");
  slide.compose(
    column(
      { name: "thanks-root", width: fill, height: fill, padding: { x: 100, y: 90 }, gap: 36, justify: "center", align: "center" },
      [
        t("敬请各位老师批评指正", { name: "thanks-title", width: fill, size: 66, color: C.navy, bold: true, alignment: "center" }),
        rule({ name: "thanks-rule", width: fixed(310), weight: 5, stroke: C.orange }),
        t("答辩人：杨芸茜    导师：王运帷\n轻量化密态区块链数据库可验证查询方法设计与实现", {
          name: "thanks-meta",
          width: wrap(1000),
          size: 26,
          color: C.gray,
          alignment: "center",
          lineSpacing: 1.35,
        }),
      ],
    ),
    { frame: { left: 0, top: 0, width: W, height: H }, baseUnit: 8 },
  );
  addNotes(slide, `
以上就是我的毕业论文最终答辩汇报。

本文尝试在密文环境下同时解决区块链数据可查、可验和轻量化使用的问题。方案还有不足，尤其是范围索引仍有较大优化空间。

恳请各位老师批评指正，谢谢大家。
`);
});

for (const [idx, slide] of slides.entries()) {
  const layout = await slide.export({ format: "layout" });
  fs.writeFileSync(path.join(layoutDir, `slide-${String(idx + 1).padStart(2, "0")}.layout.json`), JSON.stringify(layout, null, 2), "utf8");
}

const pptxBlob = await PresentationFile.exportPptx(presentation);
const outputPptx = path.join(outDir, "output.pptx");
await saveBlob(pptxBlob, outputPptx);

async function renderSlides(pres) {
  for (const [idx, slide] of pres.slides.items.entries()) {
    const png = await slide.export({ format: "png", width: W, height: H });
    await saveBlob(png, path.join(renderDir, `slide-${String(idx + 1).padStart(2, "0")}.png`));
  }
}

let renderSourceLabel = "saved-pptx-import";
try {
  const imported = await PresentationFile.importPptx(fs.readFileSync(outputPptx));
  await renderSlides(imported);
} catch (error) {
  renderSourceLabel = "source-presentation-fallback";
  fs.writeFileSync(
    path.join(scratchDir, "pptx-import-render-warning.txt"),
    String(error && error.stack ? error.stack : error),
    "utf8",
  );
  await renderSlides(presentation);
}

const notesReport = presentation.slides.items.map((slide, idx) => ({
  slide: idx + 1,
  chars: slide.speakerNotes.text.length,
  hasNotes: slide.speakerNotes.text.trim().length > 0,
}));
fs.writeFileSync(path.join(scratchDir, "notes-report.json"), JSON.stringify(notesReport, null, 2), "utf8");

console.log(JSON.stringify({
  slides: slides.length,
  outputPptx,
  renderDir,
  layoutDir,
  renderSource: renderSourceLabel,
  notesReport: path.join(scratchDir, "notes-report.json"),
}, null, 2));
