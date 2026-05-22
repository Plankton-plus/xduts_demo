from __future__ import annotations

import re
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
BUILD = ROOT / "build"
EXPORT_MD = BUILD / "word_export.md"

CHAPTERS = [
    "chapters/intro.tex",
    "chapters/preliminaries.tex",
    "chapters/system_model.tex",
    "chapters/scheme.tex",
    "chapters/theory_analyse.tex",
    "chapters/experiments.tex",
    "chapters/conclusion.tex",
]

PAGE_BREAK = """

```{=openxml}
<w:p><w:r><w:br w:type="page"/></w:r></w:p>
```

"""


def read_text(rel_path: str | Path) -> str:
    return (ROOT / rel_path).read_text(encoding="utf-8-sig")


def strip_comments(text: str) -> str:
    lines: list[str] = []
    for line in text.splitlines():
        cut = len(line)
        for i, char in enumerate(line):
            if char != "%":
                continue
            backslashes = 0
            j = i - 1
            while j >= 0 and line[j] == "\\":
                backslashes += 1
                j -= 1
            if backslashes % 2 == 0:
                cut = i
                break
        lines.append(line[:cut].rstrip())
    return "\n".join(lines)


def expand_inputs(text: str) -> str:
    pattern = re.compile(r"\\input\{([^}]+)\}")

    def repl(match: re.Match[str]) -> str:
        rel = match.group(1).strip()
        if not rel.endswith(".tex"):
            rel += ".tex"
        included = strip_comments(read_text(rel))
        return "\n" + expand_inputs(included) + "\n"

    previous = None
    while previous != text:
        previous = text
        text = pattern.sub(repl, text)
    return text


def extract_meta(main_tex: str) -> dict[str, str]:
    keys = [
        "title",
        "author",
        "department",
        "major",
        "class-id",
        "student-id",
        "supervisor",
        "keywords",
        "keywords*",
    ]
    meta: dict[str, str] = {}
    for key in keys:
        match = re.search(rf"{re.escape(key)}\s*=\s*\{{([^{{}}]*(?:\{{[^{{}}]*\}}[^{{}}]*)*)\}}", main_tex)
        if match:
            value = match.group(1).replace("\\\\", " ").strip()
            meta[key] = re.sub(r"\s+", " ", value)
    return meta


def clean_braces(text: str) -> str:
    return text.replace("{", "").replace("}", "")


def find_label(block: str) -> str | None:
    match = re.search(r"\\label\{([^}]+)\}", block)
    return match.group(1) if match else None


def find_caption(block: str) -> str | None:
    match = re.search(r"\\caption(?!\*)\{([^{}]*(?:\{[^{}]*\}[^{}]*)*)\}", block, flags=re.S)
    return clean_inline(match.group(1)) if match else None


def build_label_map(tex: str) -> dict[str, str]:
    labels: dict[str, str] = {}
    chapter = 0
    fig = 0
    table = 0
    alg = 0
    definition = 0
    theorem = 0
    i = 0
    lines = tex.splitlines()
    while i < len(lines):
        line = lines[i]
        if re.match(r"\s*\\chapter\{", line):
            chapter += 1
            fig = 0
            table = 0
            alg = 0
            i += 1
            continue

        begin_alg = re.search(r"\\BeginAlgorithmTable\{[^{}]*\}\{([^{}]+)\}\{[^{}]*\}", line)
        if begin_alg:
            alg += 1
            labels[begin_alg.group(1)] = f"{chapter}.{alg}"
            i += 1
            continue

        if re.search(r"\\begin\{figure\}", line):
            block = [line]
            i += 1
            while i < len(lines):
                block.append(lines[i])
                if re.search(r"\\end\{figure\}", lines[i]):
                    break
                i += 1
            block_text = "\n".join(block)
            block_labels = re.findall(r"\\label\{([^}]+)\}", block_text)
            if block_labels:
                fig += 1
                for label in block_labels:
                    labels[label] = f"{chapter}.{fig}"
            i += 1
            continue

        if re.search(r"\\begin\{table\}", line):
            block = [line]
            i += 1
            while i < len(lines):
                block.append(lines[i])
                if re.search(r"\\end\{table\}", lines[i]):
                    break
                i += 1
            label = find_label("\n".join(block))
            if label:
                table += 1
                labels[label] = f"{chapter}.{table}"
            i += 1
            continue

        if re.search(r"\\begin\{longtable\}", line):
            block = [line]
            i += 1
            while i < len(lines):
                block.append(lines[i])
                if re.search(r"\\end\{longtable\}", lines[i]):
                    break
                i += 1
            label = find_label("\n".join(block))
            if label:
                table += 1
                labels[label] = f"{chapter}.{table}"
            i += 1
            continue

        if re.search(r"\\begin\{definition\}", line):
            block = [line]
            i += 1
            while i < len(lines):
                block.append(lines[i])
                if re.search(r"\\end\{definition\}", lines[i]):
                    break
                i += 1
            definition += 1
            label = find_label("\n".join(block))
            if label:
                labels[label] = str(definition)
            i += 1
            continue

        if re.search(r"\\begin\{theorem\}", line):
            block = [line]
            i += 1
            while i < len(lines):
                block.append(lines[i])
                if re.search(r"\\end\{theorem\}", lines[i]):
                    break
                i += 1
            theorem += 1
            label = find_label("\n".join(block))
            if label:
                labels[label] = str(theorem)
            i += 1
            continue

        i += 1
    return labels


def parse_bibtex(text: str) -> dict[str, dict[str, str]]:
    entries: dict[str, dict[str, str]] = {}
    i = 0
    while True:
        start = text.find("@", i)
        if start == -1:
            break
        brace = text.find("{", start)
        if brace == -1:
            break
        entry_type = text[start + 1 : brace].strip().lower()
        depth = 0
        end = brace
        while end < len(text):
            if text[end] == "{":
                depth += 1
            elif text[end] == "}":
                depth -= 1
                if depth == 0:
                    break
            end += 1
        entry_body = text[brace + 1 : end]
        comma = entry_body.find(",")
        if comma == -1:
            i = end + 1
            continue
        key = entry_body[:comma].strip()
        fields_text = entry_body[comma + 1 :]
        fields = {"ENTRYTYPE": entry_type}
        j = 0
        while j < len(fields_text):
            match = re.search(r"([A-Za-z][A-Za-z0-9_-]*)\s*=", fields_text[j:])
            if not match:
                break
            name = match.group(1).lower()
            j += match.end()
            while j < len(fields_text) and fields_text[j].isspace():
                j += 1
            if j >= len(fields_text):
                break
            if fields_text[j] in "{":
                depth = 0
                val_start = j + 1
                while j < len(fields_text):
                    if fields_text[j] == "{":
                        depth += 1
                    elif fields_text[j] == "}":
                        depth -= 1
                        if depth == 0:
                            break
                    j += 1
                value = fields_text[val_start:j]
                j += 1
            elif fields_text[j] == '"':
                val_start = j + 1
                j += 1
                while j < len(fields_text) and fields_text[j] != '"':
                    j += 1
                value = fields_text[val_start:j]
                j += 1
            else:
                val_start = j
                while j < len(fields_text) and fields_text[j] != ",":
                    j += 1
                value = fields_text[val_start:j]
            fields[name] = normalize_space(clean_braces(value))
            while j < len(fields_text) and fields_text[j] != ",":
                j += 1
            if j < len(fields_text) and fields_text[j] == ",":
                j += 1
        entries[key] = fields
        i = end + 1
    return entries


def normalize_space(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def author_text(value: str) -> str:
    if not value:
        return ""
    parts = [clean_braces(p).strip() for p in re.split(r"\s+and\s+", value)]
    rendered: list[str] = []
    for part in parts:
        if part.lower() == "others":
            rendered.append("等")
            continue
        rendered.append(part)
    text = ", ".join(p for p in rendered if p)
    text = text.replace(", 等", " 等")
    return text


def format_reference(number: int, entry: dict[str, str]) -> str:
    typ = entry.get("ENTRYTYPE", "")
    authors = author_text(entry.get("author", ""))
    title = entry.get("title", "")
    year = entry.get("year") or entry.get("date", "")[:4]
    pages = entry.get("pages", "").replace("--", "-")
    url = entry.get("url", "")
    urldate = entry.get("urldate", "")

    if typ == "online":
        date = entry.get("date", year)
        return f"[{number}] {authors}. {title}[EB/OL]. {date}[{urldate}]. {url}."
    if typ == "inproceedings":
        booktitle = entry.get("booktitle", "")
        tail = f"{booktitle}, {year}"
        if pages:
            tail += f": {pages}"
        return f"[{number}] {authors}. {title}[C]//{tail}."
    if typ == "patent":
        date = entry.get("date", year)
        return f"[{number}] {authors}. {title}[P]. {date}."
    journal = entry.get("journal", "")
    volume = entry.get("volume", "")
    issue = entry.get("number", "")
    detail = year
    if volume:
        detail += f", {volume}"
        if issue:
            detail += f"({issue})"
    if pages:
        detail += f": {pages}"
    marker = "J" if typ == "article" else "M"
    return f"[{number}] {authors}. {title}[{marker}]. {journal}, {detail}."


def clean_inline(text: str) -> str:
    text = normalize_space(text)
    text = text.replace(r"\,", " ")
    text = text.replace(r"\;", " ")
    text = text.replace(r"\:", " ")
    text = text.replace(r"\quad", " ")
    text = text.replace(r"\qquad", " ")
    text = text.replace(r"~", " ")
    text = text.replace(r"\_", "_")
    text = text.replace(r"\%", "%")
    text = text.replace(r"\&", "&")
    text = re.sub(r"\\zihao\{[^}]+\}", "", text)
    text = re.sub(r"\\textbf\{([^{}]*)\}", r"**\1**", text)
    text = re.sub(r"\\emph\{([^{}]*)\}", r"*\1*", text)
    text = re.sub(r"\\textit\{([^{}]*)\}", r"*\1*", text)
    text = re.sub(r"\\ding\{51\}", "√", text)
    text = re.sub(r"\\ding\{55\}", "×", text)
    text = re.sub(r"\\multirow\{[^{}]*\}\{[^{}]*\}\{([^{}]*)\}", r"\1", text)
    text = re.sub(r"\\multicolumn\{[^{}]*\}\{[^{}]*\}\{([^{}]*)\}", r"\1", text)
    text = text.replace("\\\\", " ")
    return normalize_space(text)


def split_latex_cells(row: str) -> list[str]:
    cells: list[str] = []
    current: list[str] = []
    depth = 0
    for char in row:
        if char == "{":
            depth += 1
        elif char == "}":
            depth = max(0, depth - 1)
        if char == "&" and depth == 0:
            cells.append("".join(current).strip())
            current = []
        else:
            current.append(char)
    cells.append("".join(current).strip())
    return [clean_inline(c) for c in cells]


def extract_rows(tabular_body: str) -> list[list[str]]:
    body = re.sub(r"\\(toprule|midrule|bottomrule|endfirsthead|endhead|endfoot)", "", tabular_body)
    body = re.sub(r"\\cmidrule(?:\([^)]*\))?\{[^}]+\}", "", body)
    body = re.sub(r"\\hline", "", body)
    body = re.sub(r"\\setlength\{[^}]+\}\{[^}]+\}", "", body)
    body = re.sub(r"\\renewcommand\{[^}]+\}\{[^}]+\}", "", body)
    chunks = re.split(r"\\\\", body)
    rows: list[list[str]] = []
    for chunk in chunks:
        chunk = normalize_space(chunk)
        if not chunk:
            continue
        if chunk.startswith(r"\begin") or chunk.startswith(r"\end"):
            continue
        if "续表" in chunk or "表\\thetable" in chunk:
            continue
        if chunk.startswith(r"\parbox"):
            continue
        if "&" not in chunk:
            continue
        row = split_latex_cells(chunk)
        row = [cell for cell in row if cell != "" or len(row) > 1]
        if row:
            rows.append(row)
    return rows


def rows_to_markdown(rows: list[list[str]]) -> str:
    if not rows:
        return ""

    max_cols = max(len(row) for row in rows)
    if len(rows) >= 2 and max_cols == 5 and len(rows[0]) == 3 and len(rows[1]) == 5:
        rows = [[rows[0][0], f"{rows[0][1]} {rows[1][1]}", f"{rows[0][1]} {rows[1][2]}", f"{rows[0][2]} {rows[1][3]}", f"{rows[0][2]} {rows[1][4]}"]] + rows[2:]
        max_cols = 5
    elif len(rows) >= 2 and max_cols == 3 and len(rows[0]) == 2 and len(rows[1]) == 2:
        rows = [[rows[0][0], rows[1][0], rows[1][1]]] + rows[2:]
        max_cols = 3

    normalized: list[list[str]] = []
    for row in rows:
        row = row + [""] * (max_cols - len(row))
        normalized.append([cell.replace("|", r"\|") for cell in row[:max_cols]])

    header = normalized[0]
    body = normalized[1:]
    if body and body[0] == header:
        body = body[1:]
    lines = [
        "| " + " | ".join(header) + " |",
        "| " + " | ".join(["---"] * max_cols) + " |",
    ]
    for row in body:
        lines.append("| " + " | ".join(row) + " |")
    return "\n".join(lines)


def skip_brace_group(text: str, pos: int) -> int:
    while pos < len(text) and text[pos].isspace():
        pos += 1
    if pos >= len(text) or text[pos] != "{":
        return pos
    depth = 0
    while pos < len(text):
        if text[pos] == "{":
            depth += 1
        elif text[pos] == "}":
            depth -= 1
            if depth == 0:
                return pos + 1
        pos += 1
    return pos


def extract_latex_env_body(block: str, env: str, arg_count: int) -> str:
    begin = f"\\begin{{{env}}}"
    end = f"\\end{{{env}}}"
    start = block.find(begin)
    if start == -1:
        return ""
    pos = start + len(begin)
    for _ in range(arg_count):
        pos = skip_brace_group(block, pos)
    finish = block.find(end, pos)
    if finish == -1:
        finish = len(block)
    return block[pos:finish]


def convert_table_block(block: str, labels: dict[str, str]) -> str:
    label = find_label(block)
    caption = find_caption(block) or "表格"
    number = labels.get(label or "", "")
    title = f"**表 {number} {caption}**" if number else f"**{caption}**"
    if "\\begin{tabular*}" in block:
        tabular_body = extract_latex_env_body(block, "tabular*", 2)
    else:
        tabular_body = extract_latex_env_body(block, "tabular", 1)
    if not tabular_body:
        return title
    table_md = rows_to_markdown(extract_rows(tabular_body))
    note_match = re.search(r"注：([^}\n]+)", block)
    note = f"\n\n注：{clean_inline(note_match.group(1))}" if note_match else ""
    return f"\n\n{title}\n\n{table_md}{note}\n\n"


def convert_longtable_block(block: str, labels: dict[str, str]) -> str:
    label = find_label(block)
    number = labels.get(label or "", "")
    caption_match = re.search(r"表\\thetable\\quad\s*([^\\]+)", block)
    caption = clean_inline(caption_match.group(1)) if caption_match else "表格"
    longtable_body = extract_latex_env_body(block, "longtable", 1)
    rows = extract_rows(longtable_body or block)
    table_md = rows_to_markdown(rows)
    title = f"**表 {number} {caption}**" if number else f"**{caption}**"
    return f"\n\n{title}\n\n{table_md}\n\n"


def extract_commands(content: str, names: tuple[str, ...]) -> list[tuple[str, str]]:
    result: list[tuple[str, str]] = []
    pattern = re.compile(r"\\(" + r"|".join(re.escape(n) for n in names) + r")\{")
    pos = 0
    while True:
        match = pattern.search(content, pos)
        if not match:
            break
        name = match.group(1)
        start = match.end() - 1
        depth = 0
        end = start
        while end < len(content):
            if content[end] == "{":
                depth += 1
            elif content[end] == "}":
                depth -= 1
                if depth == 0:
                    break
            end += 1
        result.append((name, content[start + 1 : end]))
        pos = end + 1
    return result


def convert_algorithm_block(match: re.Match[str], labels: dict[str, str]) -> str:
    caption, label, desc, body = match.group(1), match.group(2), match.group(3), match.group(4)
    number = labels.get(label, "")
    heading = f"**算法 {number} {clean_inline(caption)}**" if number else f"**算法 {clean_inline(caption)}**"
    rows = [["项目", "内容"], ["说明", clean_inline(desc)]]
    step = 0
    for name, arg in extract_commands(body, ("AlgInput", "AlgOutput", "AlgStep", "AlgSubStep")):
        if name == "AlgInput":
            rows.append(["输入", clean_inline(arg)])
        elif name == "AlgOutput":
            rows.append(["输出", clean_inline(arg)])
        else:
            step += 1
            prefix = str(step) if name == "AlgStep" else f"{step}"
            rows.append([prefix, clean_inline(arg)])
    return "\n\n" + heading + "\n\n" + rows_to_markdown(rows) + "\n\n"


def width_attr(options: str) -> str:
    match = re.search(r"width\s*=\s*([0-9.]+)?\\textwidth", options)
    if match:
        pct = int(float(match.group(1) or "1") * 100)
        return f"{{width={pct}%}}"
    return ""


def convert_figure_block(match: re.Match[str], labels: dict[str, str]) -> str:
    block = match.group(0)
    label = find_label(block)
    number = labels.get(label or "", "")
    caption = find_caption(block) or "图"
    images = re.findall(r"\\(?:safe)?includegraphics(?:\[([^]]*)\])?\{([^}]+)\}", block)
    subcaps = [clean_inline(c) for c in re.findall(r"\\caption\*\{([^{}]*(?:\{[^{}]*\}[^{}]*)*)\}", block, flags=re.S)]
    if not images:
        return ""
    parts: list[str] = []
    if len(images) == 1:
        options, path = images[0]
        alt = f"图 {number} {caption}" if number else caption
        parts.append(f"![{alt}]({path}){width_attr(options)}")
    else:
        for idx, (options, path) in enumerate(images):
            alt = subcaps[idx] if idx < len(subcaps) else caption
            attr = width_attr(options)
            if attr == "{width=100%}":
                attr = "{width=48%}"
            parts.append(f"![{alt}]({path}){attr}")
            if idx < len(subcaps):
                parts.append(f"*{subcaps[idx]}*")
        figure_title = f"**图 {number} {caption}**" if number else f"**{caption}**"
        parts.append(figure_title)
    return "\n\n" + "\n\n".join(parts) + "\n\n"


def convert_equations(text: str) -> str:
    def repl(match: re.Match[str]) -> str:
        content = re.sub(r"\\label\{[^}]+\}", "", match.group(1)).strip()
        return "\n\n$$\n" + content + "\n$$\n\n"

    return re.sub(r"\\begin\{equation\}(.*?)\\end\{equation\}", repl, text, flags=re.S)


def replace_citations(text: str) -> tuple[str, list[str]]:
    order: list[str] = []
    numbers: dict[str, int] = {}
    cite_re = re.compile(r"\\cite(?:p|t|alp)?\*?(?:\[[^]]*\]){0,2}\{([^}]+)\}")

    def repl(match: re.Match[str]) -> str:
        keys = [k.strip() for k in match.group(1).split(",") if k.strip()]
        rendered: list[str] = []
        for key in keys:
            if key not in numbers:
                numbers[key] = len(order) + 1
                order.append(key)
            rendered.append(str(numbers[key]))
        return "[" + ",".join(rendered) + "]"

    return cite_re.sub(repl, text), order


def replace_refs(text: str, labels: dict[str, str]) -> tuple[str, list[str]]:
    missing: list[str] = []
    ref_re = re.compile(r"\\ref\*?\{([^}]+)\}")

    def repl(match: re.Match[str]) -> str:
        key = match.group(1)
        if key not in labels:
            missing.append(key)
            return "??"
        return labels[key]

    return ref_re.sub(repl, text), missing


def convert_theorem_like(text: str) -> str:
    text = re.sub(r"\\begin\{definition\}(?:\[([^]]+)\])?", lambda m: f"\n\n**定义（{clean_inline(m.group(1) or '')}）** ", text)
    text = re.sub(r"\\end\{definition\}", "\n\n", text)
    text = re.sub(r"\\begin\{theorem\}(?:\[([^]]+)\])?", lambda m: f"\n\n**定理（{clean_inline(m.group(1) or '')}）** ", text)
    text = re.sub(r"\\end\{theorem\}", "\n\n", text)
    text = re.sub(r"\\begin\{proof\}", "\n\n**证明** ", text)
    text = re.sub(r"\\end\{proof\}", "\n\n", text)
    return text


def convert_headings_and_lists(text: str) -> tuple[str, list[tuple[int, str]]]:
    chapter = 0
    section = 0
    subsection = 0
    subsubsection = 0
    toc: list[tuple[int, str]] = []
    list_stack: list[str] = []
    out: list[str] = []
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line:
            out.append("")
            continue
        match = re.match(r"\\chapter\{(.+)\}", line)
        if match:
            chapter += 1
            section = subsection = subsubsection = 0
            title = f"第{chapter}章 {clean_inline(match.group(1))}"
            toc.append((1, title))
            out.append(f"# {title}")
            continue
        match = re.match(r"\\section\{(.+)\}", line)
        if match:
            section += 1
            subsection = subsubsection = 0
            title = f"{chapter}.{section} {clean_inline(match.group(1))}"
            toc.append((2, title))
            out.append(f"## {title}")
            continue
        match = re.match(r"\\subsection\{(.+)\}", line)
        if match:
            subsection += 1
            subsubsection = 0
            title = f"{chapter}.{section}.{subsection} {clean_inline(match.group(1))}"
            toc.append((3, title))
            out.append(f"### {title}")
            continue
        match = re.match(r"\\subsubsection\{(.+)\}", line)
        if match:
            subsubsection += 1
            title = f"{chapter}.{section}.{subsection}.{subsubsection} {clean_inline(match.group(1))}"
            toc.append((4, title))
            out.append(f"#### {title}")
            continue
        if re.match(r"\\begin\{enumerate\}", line):
            list_stack.append("ol")
            continue
        if re.match(r"\\begin\{itemize\}", line):
            list_stack.append("ul")
            continue
        if re.match(r"\\end\{(?:enumerate|itemize)\}", line):
            if list_stack:
                list_stack.pop()
            out.append("")
            continue
        item = re.match(r"\\item\s*(.*)", line)
        if item:
            prefix = "1." if (list_stack and list_stack[-1] == "ol") else "-"
            out.append(f"{prefix} {clean_inline(item.group(1))}")
            continue
        out.append(clean_inline(line))
    return "\n".join(out), toc


def final_cleanup(text: str) -> str:
    text = re.sub(r"\\label\{[^}]+\}", "", text)
    text = re.sub(r"\\(centering|raggedright|raggedleft|small|normalsize)\b", "", text)
    text = re.sub(r"\\(toprule|midrule|bottomrule|FloatBarrier)\b", "", text)
    text = re.sub(r"\\captionsetup\{[^}]*\}", "", text)
    text = re.sub(r"\\setlength\{[^}]+\}\{[^}]+\}", "", text)
    text = re.sub(r"\\renewcommand\{[^}]+\}\{[^}]+\}", "", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip() + "\n"


def convert_body(tex: str, labels: dict[str, str]) -> tuple[str, list[tuple[int, str]], list[str], list[str]]:
    tex, citation_order = replace_citations(tex)
    tex, missing_refs = replace_refs(tex, labels)
    tex = convert_equations(tex)
    tex = re.sub(
        r"\\BeginAlgorithmTable\{([^{}]*)\}\{([^{}]*)\}\{([^{}]*)\}(.*?)\\EndAlgorithmTable",
        lambda m: convert_algorithm_block(m, labels),
        tex,
        flags=re.S,
    )
    tex = re.sub(r"\\begin\{figure\}(?:\[[^]]*\])?.*?\\end\{figure\}", lambda m: convert_figure_block(m, labels), tex, flags=re.S)
    tex = re.sub(r"\\begin\{table\}(?:\[[^]]*\])?.*?\\end\{table\}", lambda m: convert_table_block(m.group(0), labels), tex, flags=re.S)
    tex = re.sub(r"\\begingroup\s*(.*?)\\endgroup", lambda m: convert_longtable_block(m.group(1), labels) if "\\begin{longtable}" in m.group(1) else m.group(1), tex, flags=re.S)
    tex = convert_theorem_like(tex)
    md, toc = convert_headings_and_lists(tex)
    return final_cleanup(md), toc, citation_order, missing_refs


def toc_markdown(toc: list[tuple[int, str]]) -> str:
    lines = ["# 目录", ""]
    for level, title in toc:
        indent = "  " * (level - 1)
        lines.append(f"{indent}- {title}")
    return "\n".join(lines) + "\n"


def build() -> None:
    BUILD.mkdir(exist_ok=True)
    main_tex = read_text("main.tex")
    meta = extract_meta(main_tex)
    body_tex = "\n\n".join(strip_comments(read_text(path)) for path in CHAPTERS)
    body_tex = expand_inputs(body_tex)
    labels = build_label_map(body_tex)
    body_md, toc, citation_order, missing_refs = convert_body(body_tex, labels)

    bib_entries = parse_bibtex(read_text("ref.bib"))
    refs = ["# 参考文献", ""]
    for idx, key in enumerate(citation_order, 1):
        entry = bib_entries.get(key)
        if entry:
            refs.append(format_reference(idx, entry))
        else:
            refs.append(f"[{idx}] {key}.")
        refs.append("")

    abstract_zh = final_cleanup(clean_inline(strip_comments(read_text("chapters/abstract_zh.tex"))))
    abstract_en = final_cleanup(clean_inline(strip_comments(read_text("chapters/abstract_en.tex"))))
    acknowledge = final_cleanup(clean_inline(strip_comments(read_text("chapters/acknowledge.tex"))))

    title = meta.get("title", "论文")
    cover = f"""# {title}

本科毕业论文（设计）

| 项目 | 内容 |
| --- | --- |
| 作者 | {meta.get("author", "")} |
| 学院 | {meta.get("department", "")} |
| 专业 | {meta.get("major", "")} |
| 班级 | {meta.get("class-id", "")} |
| 学号 | {meta.get("student-id", "")} |
| 指导教师 | {meta.get("supervisor", "")} |

"""

    document = (
        cover
        + PAGE_BREAK
        + "# 摘要\n\n"
        + abstract_zh
        + f"\n**关键词：** {meta.get('keywords', '')}\n"
        + PAGE_BREAK
        + "# Abstract\n\n"
        + abstract_en
        + f"\n**Keywords:** {meta.get('keywords*', '')}\n"
        + PAGE_BREAK
        + toc_markdown(toc)
        + PAGE_BREAK
        + body_md
        + PAGE_BREAK
        + "# 致谢\n\n"
        + acknowledge
        + PAGE_BREAK
        + "\n".join(refs)
    )
    EXPORT_MD.write_text(document, encoding="utf-8")
    print(f"wrote {EXPORT_MD}")
    print(f"labels: {len(labels)}")
    print(f"citations: {len(citation_order)}")
    if missing_refs:
        print("missing refs: " + ", ".join(sorted(set(missing_refs))))


if __name__ == "__main__":
    build()
