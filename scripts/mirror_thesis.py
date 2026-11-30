"""Generate the five read-only thesis mirrors from their authoritative Word files."""

import argparse
from collections import Counter
from datetime import datetime
from hashlib import sha256
from html.parser import HTMLParser
import json
import os
from pathlib import Path
import re
import subprocess
import sys
from tempfile import TemporaryDirectory
from urllib.parse import quote, unquote
from xml.etree import ElementTree as ET
from zipfile import ZipFile
from io import BytesIO

SOURCES = (
    ("chapters-1-4", "送审", "论文修改稿-第一至四章-1129.docx", "第一至四章"),
    ("chapters-5-7", "送审", "论文第五至七章-撰写框架与高阶学术范文模板-1129.docx", "第五至七章"),
    ("appendix", "送审", "附录-实证研究工具汇编-1129.docx", "附录"),
    ("lesson-plan", "", "离子反应复习课_30分钟教案_细化版.docx", "教案"),
    ("worksheet", "", "离子反应复习课_随堂学习单与研究工具.docx", "学习单"),
)
MIRROR = Path("thesis/review_text")
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
IMAGE_MARKER = re.compile(r"(\ue000ASDFIMAGE[0-9]+\ue001)")
GFM = "gfm+raw_html+tex_math_dollars-emoji"
PARAGRAPHS = {"Para", "Plain", "Header"}
CHAPTER = re.compile(r"^第[一二三四五六七八九十]+章")
TOOL = re.compile(r"^[一二三四五六七八九十]+、")


def digest(data):
    return sha256(data).hexdigest()


def nodes(value):
    if isinstance(value, dict):
        yield value
        for child in value.values():
            yield from nodes(child)
    elif isinstance(value, list):
        for child in value:
            yield from nodes(child)


def heading(value):
    return "".join(node["c"] if node.get("t") == "Str" else " "
                   for node in nodes(value)
                   if node.get("t") in {"Str", "Space", "SoftBreak"}).strip()


def compact(text):
    return re.sub(r"[\s︎️]+", "", text)


def run_pandoc(pandoc, *args, data):
    result = subprocess.run([pandoc, *args], input=data, capture_output=True)
    if result.returncode:
        raise RuntimeError(result.stderr.decode("utf-8", errors="replace"))
    return result.stdout, result.stderr.decode("utf-8", errors="replace").strip()


class Rendered(HTMLParser):
    def __init__(self, html):
        super().__init__()
        self.tags = Counter()
        self.text = []
        self.feed(html)

    def handle_starttag(self, tag, attrs):
        self.tags[tag] += 1

    def handle_data(self, data):
        self.text.append(data)


def split_sections(blocks, key, label):
    if key in {"lesson-plan", "worksheet"}:
        return [(label, blocks)]
    pattern = TOOL if key == "appendix" else CHAPTER
    sections = [("卷首及说明", [])]
    for block in blocks:
        if block["t"] == "Header" and block["c"][0] == 1:
            title = heading(block["c"][2])
            if pattern.match(title):
                sections.append((title, []))
        sections[-1][1].append(block)
    if len(sections) == 1:
        raise ValueError(f"{label}未找到可用于拆分的一级标题")
    return [(title, section) for title, section in sections if section]


def audit_source(archive):
    body = ET.fromstring(archive.read("word/document.xml")).find(W + "body")
    paragraphs = ["".join(t.text or "" for t in p.iter(W + "t"))
                  for p in body.iter(W + "p")]
    counts = {
        "paragraphs_total": len(paragraphs),
        "paragraphs_with_text": sum(bool(p.strip()) for p in paragraphs),
        "tables": sum(1 for _ in body.iter(W + "tbl")),
        "math": sum(1 for _ in body.iter(M + "oMath")),
        "notes": sum(1 for e in body.iter()
                     if e.tag in {W + "footnoteReference", W + "endnoteReference"}),
        "drawings": sum(1 for e in body.iter()
                        if e.tag in {W + "drawing", W + "pict"}),
    }
    flags = (
        ("文本框", W + "txbxContent"), ("嵌入对象", W + "object"),
        ("外部内容", W + "altChunk"), ("Word 字段", W + "fldChar"),
        ("批注锚点", W + "commentRangeStart"),
        ("修订插入", W + "ins"), ("修订删除", W + "del"),
    )
    issues = [f"{label} {count} 处：请对照 Word 核验。"
              for label, tag in flags if (count := sum(1 for _ in body.iter(tag)))]
    for name in archive.namelist():
        if re.fullmatch(r"word/(header|footer)\d+\.xml", name):
            part = ET.fromstring(archive.read(name))
            if any((t.text or "").strip() for t in part.iter(W + "t")):
                issues.append(f"发现页眉或页脚文字（`{name}`），不在正文镜像内，待核验。")
    return counts, issues, compact("".join(paragraphs))


def prepare_reader_copy(data, anchor_images=False):
    """Repair reader-only table grids and, on retry, anchor pictures by their Word relationships."""
    from xml.dom import minidom

    namespace = W[1:-1]
    with ZipFile(BytesIO(data)) as source:
        xml = source.read("word/document.xml")
        dom = minidom.parseString(xml)
        repaired = 0

        def children(parent, local):
            return [child for child in parent.childNodes
                    if child.namespaceURI == namespace and child.localName == local]

        def grid_value(parent, container, local, default):
            for properties in children(parent, container):
                for node in children(properties, local):
                    return int(node.getAttributeNS(namespace, "val"))
            return default

        for table in dom.getElementsByTagNameNS(namespace, "tbl"):
            grids = children(table, "tblGrid")
            rows = children(table, "tr")
            widths = [
                grid_value(row, "trPr", "gridBefore", 0)
                + grid_value(row, "trPr", "gridAfter", 0)
                + sum(grid_value(cell, "tcPr", "gridSpan", 1) for cell in children(row, "tc"))
                for row in rows
            ]
            existing = len(children(grids[0], "gridCol")) if grids else 0
            missing = max(widths, default=0) - existing
            if missing <= 0:
                continue
            repaired += 1
            prefix = table.prefix or "w"

            def tag(local):
                return f"{prefix}:{local}"

            grid = grids[0] if grids else dom.createElementNS(namespace, tag("tblGrid"))
            if not grids:
                table.insertBefore(grid, rows[0])
            for _ in range(missing):
                column = dom.createElementNS(namespace, tag("gridCol"))
                column.setAttributeNS(namespace, tag("w"), "1000")
                grid.appendChild(column)

        anchors = {}
        if anchor_images:
            rels = ET.fromstring(source.read("word/_rels/document.xml.rels"))
            media = {rel.get("Id"): rel.get("Target") for rel in rels
                     if rel.get("Type", "").endswith("/image") and rel.get("TargetMode") != "External"}
            for drawing in list(dom.getElementsByTagNameNS(namespace, "drawing")):
                run = drawing.parentNode
                prefix = run.prefix or "w"
                paragraph = run.parentNode
                following = paragraph.nextSibling
                while following and following.nodeType != following.ELEMENT_NODE:
                    following = following.nextSibling
                label = ""
                if following and following.localName == "p":
                    caption = "".join(n.firstChild.data for n in following.getElementsByTagNameNS(namespace, "t")
                                      if n.firstChild and n.firstChild.nodeType == n.TEXT_NODE)
                    if re.match(r"^图\s*[0-9]+", caption):
                        label = caption
                refs = [media.get(node.getAttributeNS(R, "embed"))
                        for node in drawing.getElementsByTagNameNS(
                            "http://schemas.openxmlformats.org/drawingml/2006/main", "blip")]
                marker = f"\ue000ASDFIMAGE{len(anchors)}\ue001"
                anchors[marker] = (refs[0] if len(refs) == 1 else None, label)
                text = dom.createElementNS(namespace, f"{prefix}:t")
                text.appendChild(dom.createTextNode(marker))
                run.replaceChild(text, drawing)
        if not repaired and not anchors:
            return data, 0, anchors
        buffer = BytesIO()
        with ZipFile(buffer, "w") as target:
            for info in source.infolist():
                target.writestr(info, dom.toxml(encoding="utf-8")
                                if info.filename == "word/document.xml" else source.read(info))
        return buffer.getvalue(), repaired, anchors


def restore_anchored_images(value, anchors, issues):
    if isinstance(value, dict):
        for child in value.values():
            restore_anchored_images(child, anchors, issues)
    elif isinstance(value, list):
        result = []
        for child in value:
            if isinstance(child, dict) and child.get("t") == "Str" and IMAGE_MARKER.search(child["c"]):
                for token in filter(None, IMAGE_MARKER.split(child["c"])):
                    if token not in anchors:
                        result.append({"t": "Str", "c": token})
                        continue
                    path, label = anchors[token]
                    if path:
                        words = [{"t": "Str", "c": label or "原文图片"}]
                        result.append({"t": "Image", "c": [["", [], []], words, [path, ""]]})
                    else:
                        issues.append("Word 正文含无法解析的绘图；已在原位置标注待人工核验。")
                        result.append({"t": "Span", "c": [["", ["unresolved-drawing"], []],
                                        [{"t": "Str", "c": "【绘图待人工核验】"}]]})
            else:
                restore_anchored_images(child, anchors, issues)
                result.append(child)
        value[:] = result


def convert(data, key, filename, label, modified, pandoc, generated):
    with ZipFile(BytesIO(data)) as archive:
        source, issues, original = audit_source(archive)
        media = {name.removeprefix("word/"): archive.read(name)
                 for name in archive.namelist()
                 if name.startswith("word/media/") and not name.endswith("/")}
    reader_copy, repaired_grids, _ = prepare_reader_copy(data)
    ast_bytes, warning = run_pandoc(pandoc, "-f", "docx", "-t", "json", data=reader_copy)
    ast = json.loads(ast_bytes)
    blocks = ast["blocks"]
    if source["drawings"] > sum(node.get("t") == "Image" for node in nodes(blocks)):
        reader_copy, repaired_grids, anchors = prepare_reader_copy(data, anchor_images=True)
        ast_bytes, warning = run_pandoc(pandoc, "-f", "docx", "-t", "json", data=reader_copy)
        ast = json.loads(ast_bytes)
        blocks = ast["blocks"]
        restore_anchored_images(blocks, anchors, issues)
    warnings = [warning] if warning else []
    elements = list(nodes(blocks))
    kinds = Counter(n.get("t") for n in elements)
    outputs = {}
    if source["tables"] != kinds["Table"]:
        raise ValueError(f"{filename}：Word/Pandoc 表格数不符")
    if source["math"] != kinds["Math"]:
        issues.append(f"公式计数不符（Word {source['math']}、提取 {kinds['Math']}），待人工核验。")
    if source["notes"] != kinds["Note"]:
        issues.append(f"脚注/尾注计数不符（Word {source['notes']}、提取 {kinds['Note']}），待人工核验。")
    if source["drawings"] != kinds["Image"]:
        issues.append(f"绘图与图片引用计数不符（Word {source['drawings']}、提取 {kinds['Image']}），待核对原位置。")

    # Check the body character stream before adding mirror metadata or captions.
    # Math and note bodies are compared separately; Word stores these in other elements/parts.
    def body_text(value):
        if isinstance(value, list):
            return "".join(body_text(child) for child in value)
        if not isinstance(value, dict):
            return ""
        if value.get("t") in {"Note", "Image", "Math"} or (value.get("t") == "Span"
                and "unresolved-drawing" in value["c"][0][1]):
            return ""
        if value.get("t") == "Str":
            return value["c"]
        return body_text(value.get("c", []))

    extracted = compact(body_text(blocks))
    if original != extracted:
        offset = next((i for i, pair in enumerate(zip(original, extracted)) if pair[0] != pair[1]),
                      min(len(original), len(extracted)))
        raise ValueError(f"{filename}：正文字符流不符（位置 {offset}；"
                         f"Word {len(original)}，提取 {len(extracted)}）\n"
                         f"Word: {original[max(0, offset-20):offset+70]}\n"
                         f"提取: {extracted[max(0, offset-20):offset+70]}")

    extracted_paragraphs = sum(n.get("t") in PARAGRAPHS and bool(body_text(n))
                               for n in elements)
    if extracted_paragraphs != source["paragraphs_with_text"]:
        issues.append(f"含文字段落计数不一致（Word {source['paragraphs_with_text']}、"
                      f"提取 {extracted_paragraphs}）；已比对正文字符流，仍请核验段落边界。")

    linked = set()
    for node in elements:
        if node.get("t") != "Image":
            continue
        attributes, description, target = node["c"]
        path = unquote(target[0])
        if path not in media:
            issues.append(f"图片 `{path}` 未能从 Word 提取，待人工核验。")
            node.clear()
            node.update(t="Str", c=f"【图片待人工核验：{path}】")
            continue
        asset = f"assets/{key}/{Path(path).name}"
        outputs[asset] = media[path]
        linked.add(path)
        target[0] = "../" + quote(asset)
        attributes[2] = []
        if not description:
            description.append({"t": "Str", "c": "原文图片"})

    for path in sorted(media.keys() - linked):
        asset = f"assets/{key}/{Path(path).name}"
        outputs[asset] = media[path]
        issues.append(f"Word 包内资源 [`{Path(path).name}`](../{quote(asset)}) 未定位到正文引用；原图保留，待人工核验。")

    files = []
    html_tables = 0
    for number, (title, section) in enumerate(split_sections(blocks, key, label), 1):
        section_ast = {**ast, "meta": {}, "blocks": section}
        payload = json.dumps(section_ast, ensure_ascii=False).encode()
        markdown, warning = run_pandoc(pandoc, "-f", "json", "-t", GFM, "--wrap=none", data=payload)
        if warning:
            warnings.append(warning)
        html, warning = run_pandoc(pandoc, "-f", GFM, "-t", "html", "--mathjax", data=markdown)
        if warning:
            warnings.append(warning)
        parsed = Rendered(html.decode())
        expected_tables = sum(n.get("t") == "Table" for n in nodes(section))
        if parsed.tags["table"] != expected_tables:
            raise ValueError(f"{filename} / {title}：Markdown 渲染表格数不符")
        expected_images = sum(n.get("t") == "Image" for n in nodes(section))
        if compact("".join(parsed.text).replace("【绘图待人工核验】", "")) != compact(body_text(section)) and not any(
                n.get("t") in {"Math", "Note"} for n in nodes(section)):
            expected = compact(body_text(section))
            actual = compact("".join(parsed.text).replace("【绘图待人工核验】", ""))
            i = next((i for i, (a, b) in enumerate(zip(expected, actual)) if a != b),
                     min(len(expected), len(actual)))
            raise ValueError(f"{filename} / {title}：Markdown 可见文字不符：{expected[max(0,i-15):i+40]!r} != {actual[max(0,i-15):i+40]!r}")
        if parsed.tags["img"] != expected_images:
            raise ValueError(f"{filename} / {title}：Markdown 渲染图片数不符")
        html_tables += len(re.findall(rb"<table\b", markdown))
        header = (f"> 原始 Word：{filename}\n>\n"
                  f"> 原件更新时间：{modified}\n>\n"
                  f"> 对应章节：{title}\n>\n"
                  f"> 生成时间：{generated}\n\n")
        if number == 1 and issues:
            header += "## 待人工核验（镜像说明）\n\n"
            header += "".join(f"- {issue}\n" for issue in issues) + "\n"
        path = f"{key}/{number:02}.md"
        outputs[path] = header.encode() + markdown.replace(b"\r\n", b"\n")
        files.append({"path": path, "section": title})
    if warnings:
        raise ValueError(f"{filename}：转换器警告，未发布：\n" + "\n".join(warnings))

    return outputs, {
        "source": source, "extracted_paragraphs_with_text": extracted_paragraphs,
        "tables_in_markdown": kinds["Table"], "html_tables": html_tables,
        "repaired_reader_table_grids": repaired_grids,
        "math_in_markdown": kinds["Math"], "notes_in_markdown": kinds["Note"],
        "files": files, "issues": issues,
    }


def write_if_changed(path, data):
    if path.is_file() and path.read_bytes() == data:
        return
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(data)


def mirror(repo, source_root, pandoc):
    root = repo / MIRROR
    manifest_path = root / "manifest.json"
    old = json.loads(manifest_path.read_bytes()) if manifest_path.is_file() else {}
    generator = digest(Path(__file__).read_text(encoding="utf-8").encode())
    generated = datetime.now().astimezone().isoformat(timespec="seconds")
    snapshots = []
    for key, subdir, name, label in SOURCES:
        path = source_root / subdir / name
        before = path.stat()
        data = path.read_bytes()
        after = path.stat()
        if (before.st_mtime_ns, before.st_size) != (after.st_mtime_ns, after.st_size):
            raise RuntimeError(f"Word 正在保存，请稍后重试：{name}")
        modified = datetime.fromtimestamp(after.st_mtime).astimezone().isoformat(timespec="seconds")
        snapshots.append((key, name, label, path, data, modified))

    entries = {}
    pending = {}
    for key, name, label, path, data, modified in snapshots:
        identity = {"word": name, "sha256": digest(data), "modified_at": modified}
        previous = old.get("documents", {}).get(key, {})
        matched = all(previous.get(field) == value for field, value in identity.items())
        intact = all((root / rel).is_file() and digest((root / rel).read_bytes()) == checksum
                     for rel, checksum in previous.get("outputs", {}).items())
        if old.get("generator_sha256") == generator and matched and intact and previous.get("outputs"):
            entries[key] = previous
        else:
            outputs, report = convert(data, key, name, label, modified, pandoc, generated)
            entries[key] = {**identity, **report, "generated_at": generated,
                            "outputs": {rel: digest(content) for rel, content in outputs.items()}}
            pending.update(outputs)

    for _, name, _, path, data, _ in snapshots:
        if digest(path.read_bytes()) != digest(data):
            raise RuntimeError(f"转换期间 Word 已变化，请重新同步：{name}")

    index = ["# 毕业论文正文镜像", "",
             "本地 Word 是唯一正文原件。这里是供 ChatGPT 等阅读、检索和审阅的只读文本镜像，"
             "不是独立修订稿。请勿在镜像里修改研究设计或正文。", "",
             "从下面对应章节开始阅读。版本、SHA256、生成时间和结构核对见 "
             "[manifest.json](manifest.json)。", "",
             "普通表格为 Markdown 管道表格；合并单元格或块级内容不能无损放入管道表格时，"
             "以 Markdown 内嵌 HTML 保留原结构。空白占位不计入含文字段落。", ""]
    for key, _, name, label in SOURCES:
        entry = entries[key]
        index.extend([f"## {label}", "", f"- Word：[{name}](../{quote(name)})",
                      f"- 原件更新时间：{entry['modified_at']}",
                      f"- 镜像生成时间：{entry['generated_at']}",
                      f"- SHA256：`{entry['sha256']}`", ""])
        index.extend(f"- [{item['section']}]({item['path']})" for item in entry["files"])
        if entry["issues"]:
            index.extend(["", "待核验项见该文档第一份镜像。"])
        index.append("")
    pending["INDEX.md"] = "\n".join(index).encode()
    manifest = {"generator_sha256": generator, "documents": entries}
    pending["manifest.json"] = (json.dumps(manifest, ensure_ascii=False, indent=2) + "\n").encode()

    current = {rel for entry in entries.values() for rel in entry["outputs"]}
    for key, *_ in SOURCES:
        for rel in old.get("documents", {}).get(key, {}).get("outputs", {}):
            path = Path(rel)
            allowed = path.parent.as_posix() in {key, f"assets/{key}"}
            if allowed and rel not in current:
                (root / path).unlink(missing_ok=True)
    for rel, data in pending.items():
        write_if_changed(root / rel, data)
    for _, name, _, _, data, _ in snapshots:
        write_if_changed(repo / "thesis" / name, data)
    return entries


def publish(source_dir, pandoc, state_dir, force_check):
    """Publish only verified Word+Markdown snapshots, via a disposable checkout."""
    state_dir.mkdir(parents=True, exist_ok=True)
    state_file = state_dir / "last-success.json"
    signature = {
        name: {"sha256": digest((source_dir / folder / name).read_bytes()),
               "mtime_ns": (source_dir / folder / name).stat().st_mtime_ns}
        for _, folder, name, _ in SOURCES
    }
    previous = json.loads(state_file.read_bytes()) if state_file.is_file() else {}
    if not force_check and previous.get("sources") == signature:
        return

    env = {**os.environ, "GIT_TERMINAL_PROMPT": "0", "GCM_INTERACTIVE": "Never"}

    def git(*args, repo=None, capture=False, check=True):
        return subprocess.run(["git", *args], cwd=repo, env=env, check=check,
                              capture_output=capture, text=capture, encoding="utf-8" if capture else None)

    with TemporaryDirectory(prefix="publish-", dir=state_dir) as temporary:
        repo = Path(temporary) / "checkout"
        git("clone", "--quiet", "--depth=1", "--single-branch", "--branch", "main",
            "https://github.com/yyyyouqi/asdf.git", str(repo))
        subprocess.run([sys.executable, "-X", "utf8", str(repo / "scripts/mirror_thesis.py"),
                        "--source-dir", str(source_dir), "--repo", str(repo),
                        "--pandoc", str(pandoc)], check=True)
        manifest = json.loads((repo / MIRROR / "manifest.json").read_bytes())
        for _, folder, name, _ in SOURCES:
            if digest((source_dir / folder / name).read_bytes()) != signature[name]["sha256"]:
                raise RuntimeError(f"待推送时 Word 已变化，请重试：{name}")
        if {item["word"]: item["sha256"] for item in manifest["documents"].values()} != {
                name: item["sha256"] for name, item in signature.items()}:
            raise RuntimeError("生成的镜像与本轮 Word 快照不符")
        git("add", "-A", "--", MIRROR.as_posix(),
            *(f"thesis/{name}" for _, _, name, _ in SOURCES), repo=repo)
        diff = git("diff", "--cached", "--quiet", repo=repo, check=False)
        if diff.returncode == 1:
            git("diff", "--cached", "--check", repo=repo)
            git("commit", "-m", "docs: sync thesis Word and review text", repo=repo)
            git("push", "origin", "HEAD:refs/heads/main", repo=repo)
        elif diff.returncode != 0:
            diff.check_returncode()
        sha = git("rev-parse", "HEAD", repo=repo, capture=True).stdout.strip()
        print(f"Verified GitHub baseline: {sha}", flush=True)
    staging = state_file.with_suffix(".new")
    staging.write_text(json.dumps({"sources": signature, "commit": sha}, ensure_ascii=False, indent=2),
                       encoding="utf-8")
    staging.replace(state_file)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source-dir", type=Path, required=True)
    parser.add_argument("--repo", type=Path, default=Path(__file__).resolve().parents[1])
    parser.add_argument("--pandoc", default="pandoc")
    parser.add_argument("--publish-state-dir", type=Path,
                        help="sync to GitHub main and cache the last successful snapshot here")
    parser.add_argument("--force-check", action="store_true", help="verify GitHub even if local Word is unchanged")
    args = parser.parse_args()
    if args.publish_state_dir:
        publish(args.source_dir.resolve(), args.pandoc, args.publish_state_dir.resolve(), args.force_check)
        return
    for item in mirror(args.repo, args.source_dir, args.pandoc).values():
        print(item["word"], item["source"], "=>",
              item["extracted_paragraphs_with_text"], "text paragraphs;",
              item["tables_in_markdown"], "tables;", item["issues"])


if __name__ == "__main__":
    main()
