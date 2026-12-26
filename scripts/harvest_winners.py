#!/usr/bin/env python3
"""收割改十版择优：按新报告逐段挑未被标红的版本，输出干净终稿与统计。

判定按标红覆盖率：版本文本被报告标红片段覆盖的字符占比达到
RED_COVERAGE_THRESHOLD（20%）判 RED，否则判 PASS_FULL（全黑通关）；
短于 MIN_RED_FRAGMENT_CHARS（12 字）的标红片段不计入覆盖（常见短语
偶然重合不能把整版判红）。每版的覆盖率逐版输出到终端与统计 JSON。
每段取第一个通关版；十版全测全红的段落列入 stubborn，终稿暂留第一版待再改。
多报告：--report 可多次传（拆卷送检时每卷一份报告，全部传进来）。
版本文本在任何一份报告里都找不到（覆盖不足）判 UNTESTED（未测）：
某段没有通关版且还有未测版时，说明报告没传全，默认退出非 0、不写终稿，
绝不把未测当通关（人工确认后可用 --allow-untested 放行，统计里仍标未测）。
fail-closed：全部报告里一个标红片段都没抽到时默认退出非 0、不写终稿
（人工核对报告确实全黑后可用 --allow-zero-red 放行）；漏段、序号越界、
clone 不是恰好十版、meta.orig_text 与源 docx 段原文不一致时如实计数
报错、退出非 0、不写终稿。交付前做隐私清理（core/app/custom 属性、
thumbnail、批注与修订作者），清不干净不交付。

报告读法与 extract_report_red.py 共用同一套逻辑：支持 .html/.htm/.txt/
.zip（内含 html 或 pdf）/.pdf，html 自动 fallback GBK 解码，行内样式
color 的红/橙色值（#ff0000、rgb(255,0,0)、rgb(255,165,0) 等）都能认
（橙色为中风险、不算标红）；文件不存在、zip/pdf 损坏、未知后缀时
友好报错 exit 1，不抛 traceback。一个标红片段都没抽到时 stderr 警告，
勿当全部通关。
"""
import argparse
import colorsys
import functools
import copy
import difflib
import html as html_mod
import json
import math
import re
import sys
import zipfile
import zlib
from html.parser import HTMLParser
from pathlib import Path

import docx

RED_HINTS = ("span-ai", "ai-span", "highlight-red", "text-red", "red-text")
PREFIX = {"cqvip": "C", "cnki": "K"}

# 标红判定口径（覆盖率）：版本被标红片段覆盖的字符占比 >= 20% 判 RED。
# 短于 12 字的标红片段不计入覆盖——「研究结果表明」这类常见短语在别的
# 段落里偶然重合，不该把整版判红；真正被标红的句子远长于 12 字。
MIN_RED_FRAGMENT_CHARS = 12
RED_COVERAGE_THRESHOLD = 0.20
# 模糊对齐时单个匹配块至少 8 字才计入覆盖，防零碎共同字虚增覆盖率。
MIN_MATCH_BLOCK_CHARS = 8
# 未测判定：把版本切成 16 字块，某份报告里能找到的块占比 >= 60%
# 才算这一版真被那份报告测过（拆卷时别卷的版本在报告里找不到）。
TESTED_CHUNK_CHARS = 16
TESTED_COVERAGE_THRESHOLD = 0.60


def norm(text):
    return re.sub(r"\s+", "", text or "")


def fail(message):
    """友好报错：只打一行中文说明到 stderr，以 exit 1 退出，不抛 traceback。"""
    print(f"错误：{message}", file=sys.stderr)
    raise SystemExit(1)


def ensure_file(path, label):
    p = Path(path)
    if not p.exists():
        fail(f"{label}文件不存在：{p}（请检查路径是否写错，或文件是否已移动/删除）")
    if not p.is_file():
        fail(f"{label}路径不是文件：{p}")
    return p


def decode_bytes(data):
    """html/txt 字节解码：优先 utf-8，失败 fallback GBK(gb18030)。

    声明了 charset=gbk/gb2312/gb18030 时直接按 GBK 解，避免误判；
    两边都解不了时用 utf-8 replace 兜底，不让解码错误冒泡成 traceback。
    """
    head = data[:4096].decode("ascii", "ignore").lower()
    m = re.search(r"charset\s*=\s*[\"']?\s*([a-z0-9_-]+)", head)
    declared = m.group(1) if m else ""
    if declared in ("gbk", "gb2312", "gb18030", "gb_2312-80", "x-gbk"):
        encodings = ("gb18030", "utf-8-sig")
    else:
        encodings = ("utf-8-sig", "gb18030")
    for enc in encodings:
        try:
            return data.decode(enc)
        except (UnicodeDecodeError, LookupError):
            continue
    return data.decode("utf-8", "replace")


def classify_rgb(r, g, b):
    """RGB -> 'red' / 'medium'(橙) / None。按色相判，覆盖深浅不同的红橙。"""
    if not all(math.isfinite(v) for v in (r, g, b)):
        return None  # rgb(nan,...)/rgb(inf,...) 等畸形颜色不算标红，也不崩
    r, g, b = (max(0, min(255, round(v))) for v in (r, g, b))
    mx, mn = max(r, g, b), min(r, g, b)
    if mx < 100 or mx - mn < 60:
        return None
    if mx == r:
        hue = (60 * ((g - b) / (mx - mn))) % 360
    elif mx == g:
        hue = 60 * ((b - r) / (mx - mn)) + 120
    else:
        hue = 60 * ((r - g) / (mx - mn)) + 240
    if hue <= 15 or hue >= 340:
        return "red"
    if 15 < hue <= 50 and r >= 180 and g >= 70:
        return "medium"
    return None


_NAMED_COLORS = {
    "red": (255, 0, 0), "darkred": (139, 0, 0), "crimson": (220, 20, 60),
    "firebrick": (178, 34, 34), "indianred": (205, 92, 92),
    "lightcoral": (240, 128, 128), "tomato": (255, 99, 71),
    "orangered": (255, 69, 0), "coral": (255, 127, 80),
    "orange": (255, 165, 0), "darkorange": (255, 140, 0),
    "amber": (255, 191, 0),
}


def parse_css_color(value):
    """解析单个 CSS 颜色值 -> 'red'/'medium'/None。

    认：颜色名、#rgb/#rgba/#rrggbb/#rrggbbaa、rgb()/rgba()（逗号或空格写法、
    百分比）、hsl()/hsla()。完全透明（alpha=0）不算标红。
    """
    v = (value or "").strip().lower().removesuffix("!important").strip()
    if not v or v == "transparent":
        return None
    if v in _NAMED_COLORS:
        return classify_rgb(*_NAMED_COLORS[v])
    m = re.fullmatch(r"#([0-9a-f]{3,8})", v)
    if m:
        h = m.group(1)
        if len(h) in (3, 4):
            if len(h) == 4 and h[3] == "0":
                return None
            return classify_rgb(*(int(c * 2, 16) for c in h[:3]))
        if len(h) in (6, 8):
            if len(h) == 8 and h[6:8] == "00":
                return None
            return classify_rgb(*(int(h[i:i + 2], 16) for i in (0, 2, 4)))
        return None
    m = re.fullmatch(r"rgba?\(([^)]*)\)", v)
    if m:
        parts = [t for t in re.split(r"[\s,/]+", m.group(1).strip()) if t]
        if len(parts) < 3:
            return None
        try:
            if len(parts) >= 4:
                alpha = float(parts[3].rstrip("%")) / (100 if parts[3].endswith("%") else 1)
                if not math.isfinite(alpha) or alpha <= 0:
                    return None
            rgb = [float(t.rstrip("%")) * (2.55 if t.endswith("%") else 1)
                   for t in parts[:3]]
        except ValueError:
            return None
        return classify_rgb(*rgb)
    m = re.fullmatch(r"hsla?\(([^)]*)\)", v)
    if m:
        parts = [t for t in re.split(r"[\s,/]+", m.group(1).strip()) if t]
        if len(parts) < 3:
            return None
        try:
            if len(parts) >= 4:
                alpha = float(parts[3].rstrip("%")) / (100 if parts[3].endswith("%") else 1)
                if not math.isfinite(alpha) or alpha <= 0:
                    return None
            hue = float(parts[0].removesuffix("deg")) % 360
            sat = float(parts[1].rstrip("%")) / 100
            light = float(parts[2].rstrip("%")) / 100
        except ValueError:
            return None
        r, g, b = colorsys.hls_to_rgb(hue / 360, light, sat)
        return classify_rgb(r * 255, g * 255, b * 255)
    return None


def style_category(style):
    """从行内样式里取 color 声明并判红/橙；background-color 等不算文字标红。"""
    for decl in (style or "").split(";"):
        prop, sep, val = decl.partition(":")
        if sep and prop.strip().lower() == "color":
            return parse_css_color(val)
    return None


def _wrap_span(parts, text, cat):
    esc = html_mod.escape(text)
    if cat == "red":
        parts.append(f'<span class="span-ai">{esc}</span>')
    elif cat == "medium":
        parts.append(f'<span class="span-medium">{esc}</span>')
    else:
        parts.append(f'<span class="span-text" data-span-id="b{len(parts)}">{esc}</span>')


def _pdf_bytes_to_str(raw):
    if raw.startswith((b"\xfe\xff", b"\xff\xfe")):
        return raw.decode("utf-16", "replace")
    if len(raw) >= 4 and raw[1::2].count(0) >= len(raw) // 4:
        try:
            return raw.decode("utf-16-be")
        except UnicodeDecodeError:
            pass
    for enc in ("utf-8", "gb18030"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1", "replace")


def _parse_pdf_literal(data, i):
    """data[i]=='(' 时解析 PDF 字面字符串，返回 (bytes, 下一位置)。"""
    out, depth, i = bytearray(), 1, i + 1
    escapes = {ord("n"): 10, ord("r"): 13, ord("t"): 9, ord("b"): 8,
               ord("f"): 12, ord("("): 40, ord(")"): 41, ord("\\"): 92}
    while i < len(data) and depth:
        c = data[i]
        if c == 0x5C:  # backslash
            i += 1
            if i >= len(data):
                break
            e = data[i]
            if e in escapes:
                out.append(escapes[e])
                i += 1
            elif 48 <= e <= 55:  # 八进制转义，最多 3 位
                j, val = i, 0
                while j < len(data) and j < i + 3 and 48 <= data[j] <= 55:
                    val = val * 8 + (data[j] - 48)
                    j += 1
                out.append(val & 255)
                i = j
            elif e in (10, 13):  # 行续接
                i += 2 if e == 13 and i + 1 < len(data) and data[i + 1] == 10 else 1
            else:
                out.append(e)
                i += 1
        elif c == 0x28:
            depth += 1
            out.append(c)
            i += 1
        elif c == 0x29:
            depth -= 1
            if depth:
                out.append(c)
            i += 1
        else:
            out.append(c)
            i += 1
    return bytes(out), i


def _pdf_fallback_to_html(data):
    """无 PyMuPDF 时的标准库兜底：解 FlateDecode 内容流，按 rg/g/k 颜色
    算子给 Tj/TJ/'/\" 文本标红/橙。复杂 CID 字体报告仍建议装 PyMuPDF。"""
    parts = []
    for m in re.finditer(rb"stream\r?\n(.*?)endstream", data, re.S):
        raw = m.group(1).rstrip(b"\r\n")
        try:
            content = zlib.decompress(raw)
        except zlib.error:
            content = raw
        if not re.search(rb"\b(Tj|TJ)\b|['\"]\s", content):
            continue
        color, stack, i, n = (0, 0, 0), [], 0, len(content)
        while i < n:
            c = content[i]
            if c in b" \t\r\n\x0c\x00":
                i += 1
            elif c == 0x25:  # % 注释
                j = content.find(b"\n", i)
                i = n if j < 0 else j + 1
            elif c == 0x28:  # ( 字面字符串
                val, i = _parse_pdf_literal(content, i)
                stack.append(("str", val))
            elif c == 0x3C and content[i:i + 2] != b"<<":  # <hex>
                j = content.find(b">", i)
                if j < 0:
                    break
                hexs = re.sub(rb"\s+", b"", content[i + 1:j])
                if len(hexs) % 2:
                    hexs += b"0"
                try:
                    stack.append(("str", bytes.fromhex(hexs.decode("ascii"))))
                except ValueError:
                    stack.append(("str", b""))
                i = j + 1
            elif c == 0x5B:  # [ 数组，收集其中字符串供 TJ
                arr, i = [], i + 1
                while i < n and content[i] != 0x5D:
                    if content[i] == 0x28:
                        val, i = _parse_pdf_literal(content, i)
                        arr.append(val)
                    elif content[i] == 0x3C and content[i:i + 2] != b"<<":
                        j = content.find(b">", i)
                        if j < 0:
                            i = n
                            break
                        hexs = re.sub(rb"\s+", b"", content[i + 1:j])
                        if len(hexs) % 2:
                            hexs += b"0"
                        try:
                            arr.append(bytes.fromhex(hexs.decode("ascii")))
                        except ValueError:
                            pass
                        i = j + 1
                    else:
                        i += 1
                i += 1
                stack.append(("arr", arr))
            elif c == 0x2F:  # /名字
                j = i + 1
                while j < n and content[j] not in b" \t\r\n[]<>()/%":
                    j += 1
                stack.append(("name", content[i:j]))
                i = j
            else:
                j = i
                while j < n and content[j] not in b" \t\r\n[]<>()/%":
                    j += 1
                if j == i:  # 孤立分隔符
                    i += 1
                    continue
                token = content[i:j].decode("latin-1")
                i = j
                try:
                    stack.append(("num", float(token)))
                    continue
                except ValueError:
                    pass
                nums = [v for kind, v in stack if kind == "num"]
                if token == "rg" and len(nums) >= 3:
                    color = tuple(round(v * 255) for v in nums[-3:])
                elif token == "g" and nums:
                    v = round(nums[-1] * 255)
                    color = (v, v, v)
                elif token == "k" and len(nums) >= 4:
                    cc, mm, yy, kk = nums[-4:]
                    color = tuple(round(255 * (1 - x) * (1 - kk)) for x in (cc, mm, yy))
                elif token in ("Tj", "'", '"'):
                    strs = [v for kind, v in stack if kind == "str"]
                    if strs:
                        text = _pdf_bytes_to_str(strs[-1]).strip()
                        if text:
                            _wrap_span(parts, text, classify_rgb(*color))
                elif token == "TJ":
                    arrs = [v for kind, v in stack if kind == "arr"]
                    if arrs:
                        text = "".join(_pdf_bytes_to_str(s) for s in arrs[-1]).strip()
                        if text:
                            _wrap_span(parts, text, classify_rgb(*color))
                elif token == "BT":
                    color = (0, 0, 0)
                stack = []
    if not parts:
        raise ValueError("未从 PDF 中提取到任何文字（文件可能已损坏、是扫描件，"
                         "或字体编码需 PyMuPDF 才能解析：pip install PyMuPDF）")
    return "".join(parts)


def pdf_to_html(data):
    """把 PDF 字节转成带标红标记的 html：红色标 span-ai，橙色标 span-medium。

    损坏/加密/无文字时抛 ValueError，由调用方转成友好报错。
    """
    if b"%PDF-" not in data[:1024]:
        raise ValueError("不是有效的 PDF 文件（缺少 %PDF- 文件头）")
    try:
        import pymupdf as fitz
    except ImportError:
        try:
            import fitz
        except ImportError:
            return _pdf_fallback_to_html(data)
    try:
        doc = fitz.open(stream=data, filetype="pdf")
        if doc.needs_pass:
            raise ValueError("PDF 已加密，需要密码才能打开")
        if doc.page_count == 0:
            raise ValueError("PDF 没有任何页面（文件可能已损坏）")
        parts = []
        for page in doc:
            for block in page.get_text("dict")["blocks"]:
                for line in block.get("lines", []):
                    for span in line["spans"]:
                        text = span["text"].strip()
                        if not text:
                            continue
                        color = span.get("color", 0)
                        r, g, b = (color >> 16) & 255, (color >> 8) & 255, color & 255
                        if r > 150 and g < 110 and b < 110:
                            cat = "red"
                        elif r > 200 and 100 <= g <= 190 and b < 110:
                            cat = "medium"
                        else:
                            cat = None
                        _wrap_span(parts, text, cat)
    except ValueError:
        raise
    except Exception as e:
        raise ValueError(f"PDF 已损坏或无法解析（{type(e).__name__}: {e}）") from e
    if not parts:
        raise ValueError("未从 PDF 中提取到任何文字（可能是扫描件，请改用 html 版报告）")
    return "".join(parts)


SUPPORTED_SUFFIXES = (".html", ".htm", ".txt", ".zip", ".pdf")
# zip 大小上限（防 zip 炸弹/误传超大包把内存吃满）：压缩包本体、解压总
# 大小、单文件解压大小、文件个数任一超限都拒绝读取。正常检测报告远低于此。
MAX_ZIP_BYTES = 100 * 1024 * 1024
MAX_ZIP_TOTAL_UNCOMPRESSED = 200 * 1024 * 1024
MAX_ZIP_ENTRY_UNCOMPRESSED = 100 * 1024 * 1024
MAX_ZIP_ENTRIES = 1000


def _check_zip_limits(zip_path, infos):
    try:
        size = Path(zip_path).stat().st_size
    except OSError:
        size = 0
    if size > MAX_ZIP_BYTES:
        fail(f"zip 报告过大（{size / 1048576:.1f} MB，上限 "
             f"{MAX_ZIP_BYTES // 1048576} MB）：{zip_path}；请确认传的是检测报告")
    if len(infos) > MAX_ZIP_ENTRIES:
        fail(f"zip 内文件过多（{len(infos)} 个，上限 {MAX_ZIP_ENTRIES} 个）："
             f"{zip_path}；请确认传的是检测报告")
    total = sum(i.file_size for i in infos)
    if total > MAX_ZIP_TOTAL_UNCOMPRESSED:
        fail(f"zip 解压后过大（约 {total / 1048576:.1f} MB，上限 "
             f"{MAX_ZIP_TOTAL_UNCOMPRESSED // 1048576} MB）：{zip_path}；"
             "疑似 zip 炸弹或误传，已拒绝读取")
    for i in infos:
        if i.file_size > MAX_ZIP_ENTRY_UNCOMPRESSED:
            fail(f"zip 内文件 {i.filename} 解压后过大"
                 f"（约 {i.file_size / 1048576:.1f} MB，单文件上限 "
                 f"{MAX_ZIP_ENTRY_UNCOMPRESSED // 1048576} MB）：{zip_path}；"
                 "已拒绝读取")


def _read_zip_entry(z, name, zip_path):
    try:
        # 流式限量读：即使 zip 头里的大小造假，读超上限也立即停
        with z.open(name) as fh:
            data = fh.read(MAX_ZIP_ENTRY_UNCOMPRESSED + 1)
        if len(data) > MAX_ZIP_ENTRY_UNCOMPRESSED:
            fail(f"zip 内文件 {name} 解压后超过单文件上限 "
                 f"{MAX_ZIP_ENTRY_UNCOMPRESSED // 1048576} MB：{zip_path}；已拒绝读取")
        return data
    except (zipfile.BadZipFile, RuntimeError, NotImplementedError,
            zlib.error, EOFError, OSError) as e:
        fail(f"zip 报告文件已损坏、已加密或压缩方式不支持：{zip_path}"
             f"（读取内含文件 {name} 失败：{e}）；请重新下载/导出报告后重试")


def _pdf_report_html(data, label):
    try:
        return pdf_to_html(data)
    except ValueError as e:
        fail(f"报告 PDF 已损坏或无法解析：{label}（{e}）；"
             "请重新导出报告，或改用 html 版报告")


def read_report(path):
    """返回报告文本。不存在/损坏/未知后缀时友好报错 exit 1。"""
    p = ensure_file(path, "报告")
    suffix = p.suffix.lower()
    if suffix not in SUPPORTED_SUFFIXES:
        fail(f"不支持的报告文件格式：{suffix or '（无后缀）'}（{p}）；"
             f"只支持 {' / '.join(SUPPORTED_SUFFIXES)}，请换成这些格式的报告再重试")
    if suffix == ".zip":
        try:
            z = zipfile.ZipFile(p)
        except (zipfile.BadZipFile, zipfile.LargeZipFile, EOFError,
                RuntimeError, OSError) as e:
            fail(f"zip 报告文件已损坏或不是有效的 zip：{p}（{e}）；"
                 "请重新下载/导出报告后重试")
        with z:
            infos = [i for i in z.infolist()
                     if not i.is_dir()
                     and not i.filename.startswith("__MACOSX/")
                     and Path(i.filename).name != ".DS_Store"]
            _check_zip_limits(p, infos)
            html_names = [i.filename for i in infos
                          if i.filename.lower().endswith((".html", ".htm"))]
            if html_names:
                return decode_bytes(_read_zip_entry(z, html_names[0], p))
            pdf_names = [i.filename for i in infos
                         if i.filename.lower().endswith(".pdf")]
            if pdf_names:
                data = _read_zip_entry(z, pdf_names[0], p)
                return _pdf_report_html(data, f"{p} 内含的 {pdf_names[0]}")
            inner = "、".join(i.filename for i in infos[:10]) or "（空 zip）"
            fail(f"zip 里没有 html/htm 或 pdf 报告文件：{p}（内含：{inner}）；"
                 "请确认压缩包里装的是检测报告")
    if suffix == ".pdf":
        try:
            data = p.read_bytes()
        except OSError as e:
            fail(f"读取报告文件失败：{p}（{e}）")
        return _pdf_report_html(data, str(p))
    try:
        data = p.read_bytes()
    except OSError as e:
        fail(f"读取报告文件失败：{p}（{e}）")
    return decode_bytes(data)


class RedCollector(HTMLParser):
    """收集标红片段，同时收集报告全文（判版本是否真被这份报告测过）。"""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.red_texts = []
        self.text_parts = []
        self._stack = []

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        cls = (a.get("class") or "").lower()
        # 行内样式 color:#ff0000 / rgb(255,0,0) 等红色值才算标红；
        # 橙色（rgb(255,165,0) 等）是中风险，不算标红，与 extract 口径一致。
        styled = style_category(a.get("style")) or parse_css_color(a.get("color"))
        if any(h in cls for h in RED_HINTS) or styled == "red":
            self._stack.append([tag, []])

    def handle_data(self, data):
        self.text_parts.append(data)
        for frame in self._stack:
            frame[1].append(data)

    def handle_endtag(self, tag):
        for i in range(len(self._stack) - 1, -1, -1):
            if self._stack[i][0] == tag:
                _, buf = self._stack.pop(i)
                text = "".join(buf).strip()
                if text:
                    self.red_texts.append(text)
                break

    def close(self):
        # 报告 html 截断/标红标签未闭合时，残留标红不能整段丢失，
        # 否则会误判零标红、把被标红的版本当通关。
        super().close()
        while self._stack:
            _, buf = self._stack.pop()
            text = "".join(buf).strip()
            if text:
                self.red_texts.append(text)


@functools.lru_cache(maxsize=4096)
def _red_prep(red):
    """标红片段的去空白文本与 8 字 gram 集，缓存复用：每版判定都要扫
    全部标红片段，不缓存就是版本数×片段数次重复 norm+建集。"""
    cand = norm(red)
    grams = frozenset(cand[i:i + MIN_MATCH_BLOCK_CHARS]
                       for i in range(len(cand) - MIN_MATCH_BLOCK_CHARS + 1))
    return cand, grams


def red_coverage(version_text, red_texts):
    """版本文本被标红片段覆盖的比例，返回 (覆盖率, 覆盖字数, 命中片段数)。

    口径：忽略空白后逐片段对齐——片段原文出现在版本里，覆盖其区间；
    版本整体被某个标红大块包住，覆盖率 1.0；片段与版本有小出入时用
    SequenceMatcher 的匹配块（单块 >= MIN_MATCH_BLOCK_CHARS 才计）估
    覆盖区间。短于 MIN_RED_FRAGMENT_CHARS 的片段直接忽略，常见短语
    偶然重合不算标红。多个片段覆盖区间取并集，不重复计数。
    """
    target = norm(version_text)
    if not target:
        return 0.0, 0, 0
    intervals, matched = [], 0
    target_grams = {target[i:i + MIN_MATCH_BLOCK_CHARS]
                    for i in range(len(target) - MIN_MATCH_BLOCK_CHARS + 1)}
    for red in red_texts:
        cand, grams = _red_prep(red)
        if len(cand) < MIN_RED_FRAGMENT_CHARS:
            continue
        if target in cand:
            return 1.0, len(target), matched + 1
        found = []
        start = target.find(cand)
        while start >= 0:
            found.append((start, start + len(cand)))
            start = target.find(cand, start + 1)
        if not found:
            # 无 8 字共同片段就不可能有 >=8 字的匹配块，跳过模糊对齐
            if not grams & target_grams:
                continue
            matcher = difflib.SequenceMatcher(None, target, cand,
                                              autojunk=False)
            # 防串版：与版本等长的标红大块若相似度不到 0.90，多半是
            # 同段的另一版被标红（十版两两相似度上限 0.78），不是这一版
            # 本身，不能拿共同词组把这一版也算红；短句片段不受此限。
            if len(cand) >= 0.6 * len(target) and matcher.ratio() < 0.90:
                continue
            found = [(b.a, b.a + b.size) for b in matcher.get_matching_blocks()
                     if b.size >= MIN_MATCH_BLOCK_CHARS]
        if found:
            matched += 1
            intervals.extend(found)
    if not intervals:
        return 0.0, 0, 0
    intervals.sort()
    covered, cur_s, cur_e = 0, intervals[0][0], intervals[0][1]
    for s, e in intervals[1:]:
        if s > cur_e:
            covered += cur_e - cur_s
            cur_s, cur_e = s, e
        else:
            cur_e = max(cur_e, e)
    covered += cur_e - cur_s
    return covered / len(target), covered, matched


def is_red(version_text, red_texts):
    """覆盖率判定：标红覆盖占比达到阈值才判 RED（短片段不计，见上）。"""
    coverage, _, _ = red_coverage(version_text, red_texts)
    return coverage >= RED_COVERAGE_THRESHOLD


def tested_coverage(version_text, report_norm_texts):
    """版本在报告全文中的可找到比例（取各份报告的最大值）。

    把版本切成 TESTED_CHUNK_CHARS 字的块，数有多少块能在某一份报告
    全文里原样找到。拆卷送检时，本卷版本应几乎整段出现在本卷报告里；
    别卷版本找不到，占比接近 0。低于 TESTED_COVERAGE_THRESHOLD 判未测，
    不能因为「没被标红」就当通关。
    """
    target = norm(version_text)
    if not target:
        return 0.0
    if len(target) <= TESTED_CHUNK_CHARS:
        return 1.0 if any(target in rt for rt in report_norm_texts) else 0.0
    chunks = [target[i:i + TESTED_CHUNK_CHARS]
              for i in range(0, len(target) - TESTED_CHUNK_CHARS + 1,
                             TESTED_CHUNK_CHARS)]
    if not chunks:
        return 0.0
    best = 0.0
    for rt in report_norm_texts:
        hit = sum(1 for c in chunks if c in rt)
        best = max(best, hit / len(chunks))
    return best


def load_json_file(path, label):
    p = ensure_file(path, label)
    try:
        return json.loads(p.read_text(encoding="utf-8-sig"))
    except (ValueError, UnicodeDecodeError) as e:
        fail(f"{label}文件不是有效的 JSON：{p}（{e}）")
    except OSError as e:
        fail(f"读取{label}文件失败：{p}（{e}）")


def load_clones(chunks_dir, clones_json):
    merged = {}
    files = []
    if chunks_dir:
        d = Path(chunks_dir)
        if not d.exists():
            fail(f"改写分片目录不存在：{d}（请检查 --chunks-dir 路径）")
        if not d.is_dir():
            fail(f"改写分片路径不是目录：{d}")
        files = sorted(d.glob("chunk_out_*.json"))
    elif clones_json:
        files = [ensure_file(clones_json, "改写汇总 JSON")]
    for f in files:
        data = load_json_file(f, "改写分片 JSON")
        if not isinstance(data, dict):
            fail(f"改写分片 JSON 格式不对（应为对象）：{f}")
        for idx, entry in data.items():
            if str(idx) in merged:
                fail(f"段{idx} 在多个 chunk_out 里重复出现（{f}），"
                     "疑似旧 chunk 残留，请清理后重试；"
                     "静默覆盖会拿旧稿版本收割")
            merged[str(idx)] = entry
    return merged


CITATION_RE = re.compile(r"\[\d+(?:[-,，]\d+)*\]")


def _localname(tag):
    """XML 标签/属性名去掉命名空间，只留本地名。"""
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def scrub_docx_privacy(doc):
    """交付前隐私清理：清掉一切可识别身份的元数据，清不干净就抛错。

    覆盖范围：
    - core 属性（docProps/core.xml）：作者/最后修改者/标题/主题/关键词/
      类别/备注/标识/语言/版本/状态全部清空，修订号归 1，创建/修改/
      上次打印时间元素直接删掉；
    - app 属性（docProps/app.xml）：公司/经理/模板/超链接基址/应用名/
      版本/标题清单/标题对/编辑总时长元素删掉（标题清单会带章节名）；
    - custom 属性（docProps/custom.xml）与 thumbnail（docProps/thumbnail.*）：
      整个部件连同关系一起移除，不留空壳；
    - 批注作者：comments.xml 里每条批注的 author/initials 清空、date 删除；
      people.xml 里的人员条目全部删掉；
    - 修订作者：所有 XML 部件里 w:ins/w:del 等修订元素的 author 清空、
      date 删除（凡 author/initials 属性一律清空，不挑元素）；
    - settings.xml 的 docVars（自定义变量）、mailMerge（数据源路径）、
      rsids（编辑会话 id）元素删掉，各部件的 w:rsid* 属性删掉。
    任一步失败都抛 RuntimeError，调用方必须中止交付（fail-closed），
    不能警告一句就把带身份信息的稿子发出去。
    """
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    try:
        pkg = doc.part.package
        # 1) 先移除 thumbnail / custom 属性部件（关系删掉后保存时不再写出）
        drop_reltypes = {RT.THUMBNAIL, RT.CUSTOM_PROPERTIES}
        # 收集所有持有关系的部件：包本身 + 包内每个部件
        rel_holders = [pkg] + list(pkg.iter_parts())
        for holder in rel_holders:
            rels = getattr(holder, "rels", None)
            if rels is None:
                continue
            for rel in list(rels.values()):
                if rel.is_external:
                    continue
                target = str(rel.target_part.partname).lower()
                if rel.reltype in drop_reltypes or target.startswith(
                        "/docprops/thumbnail.") or target == "/docprops/custom.xml":
                    rels.pop(rel.rId)
        # 2) core 属性文本字段清空、修订号归 1
        cp = doc.core_properties
        for attr in ("author", "last_modified_by", "title", "subject",
                     "keywords", "category", "comments", "identifier",
                     "language", "version", "content_status"):
            setattr(cp, attr, "")
        cp.revision = 1
        # 3) 逐部件扫 XML：属性级清理 + 特定部件元素级清理
        from lxml import etree
        app_drop = {"Company", "Manager", "Template", "HyperlinkBase",
                    "Application", "AppVersion", "TitlesOfParts",
                    "HeadingPairs", "TotalTime"}
        core_drop = {"created", "modified", "lastPrinted"}
        settings_drop = {"docVars", "mailMerge", "rsids"}
        for part in list(pkg.iter_parts()):
            partname = str(part.partname).lower()
            if not partname.endswith(".xml"):
                continue
            root = getattr(part, "_element", None)
            from_blob = root is None
            if from_blob:
                root = etree.fromstring(part.blob)
            if partname == "/docprops/app.xml":
                for child in list(root):
                    if _localname(child.tag) in app_drop:
                        root.remove(child)
            elif partname == "/docprops/core.xml":
                for child in list(root):
                    if _localname(child.tag) in core_drop:
                        root.remove(child)
            elif partname == "/word/people.xml":
                for child in list(root):
                    root.remove(child)
            elif partname == "/word/settings.xml":
                for child in list(root):
                    if _localname(child.tag) in settings_drop:
                        root.remove(child)
            for el in root.iter():
                for attr in list(el.attrib):
                    name = _localname(attr)
                    if name in ("author", "initials"):
                        el.set(attr, "")
                    elif name == "date" and _localname(el.tag) in (
                            "comment", "ins", "del", "moveFrom", "moveTo",
                            "cellIns", "cellDel", "cellMerge",
                            "customXmlInsRangeStart", "customXmlDelRangeStart",
                            "customXmlMoveFromRangeStart",
                            "customXmlMoveToRangeStart"):
                        del el.attrib[attr]
                    elif name.startswith("rsid"):
                        del el.attrib[attr]
            if from_blob:
                part._blob = etree.tostring(
                    root, xml_declaration=True, encoding="UTF-8",
                    standalone=True)
        # 4) 复核：thumbnail/custom 部件不得残留，author/initials 不得非空
        for part in pkg.iter_parts():
            partname = str(part.partname).lower()
            if partname.startswith("/docprops/thumbnail.") \
                    or partname == "/docprops/custom.xml":
                raise RuntimeError(f"隐私部件未移除：{part.partname}")
            if not partname.endswith(".xml"):
                continue
            root = getattr(part, "_element", None)
            if root is None:
                root = etree.fromstring(part.blob)
            for el in root.iter():
                for attr, val in el.attrib.items():
                    if _localname(attr) in ("author", "initials") and val:
                        raise RuntimeError(
                            f"{part.partname} 仍残留作者信息：{val!r}")
        if cp.author or cp.last_modified_by:
            raise RuntimeError("core_properties 作者未清干净")
    except RuntimeError:
        raise
    except Exception as e:
        raise RuntimeError(f"隐私清理失败：{type(e).__name__}: {e}") from e


# 旧名保留兼容：实际执行的是完整隐私清理，不只是 core 作者
scrub_core_properties = scrub_docx_privacy


def orig_text_error(item, para_text):
    """比对 meta.orig_text 与 docx 段原文，不一致返回错误说明，一致返回 None。

    只忽略空白差异（extract 存的是 strip 后的文本，docx 段内可能有空格/
    换行）；标点、字词有任何不同都算不一致。meta 缺 orig_text 或为空时
    无法核对段号是否错位，同样按 fail-closed 报错，要求重跑 extract
    生成带 orig_text 的 meta，而不是默默按序号覆盖。
    """
    idx = item.get("idx")
    orig = item.get("orig_text")
    if not isinstance(orig, str) or not orig.strip():
        return (f"段{idx}：meta 缺 orig_text，无法核对段号与原文是否对应，"
                "拒绝写回；请重跑 extract_report_red.py 重新生成 meta")
    if re.sub(r"\s+", "", orig) != re.sub(r"\s+", "", para_text or ""):
        return (f"段{idx}：meta.orig_text 与 docx 该段原文不一致"
                f"（meta {len(orig)} 字「{orig.strip()[:30]}…」，"
                f"docx {len(para_text or '')} 字"
                f"「{(para_text or '').strip()[:30]}…」），"
                "疑似 meta 过期、段号错位或拿错论文，拒绝写回")
    return None


def set_paragraph_text(para, text):
    """写回选中版：清标黄、删本段批注锚点，尽量保留上标引文 run 格式。"""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    runs = list(para.runs)
    base = next((r for r in runs if not r.font.superscript),
                runs[0] if runs else None)
    sup = next((r for r in runs if r.font.superscript), None)
    orig_had_citation = bool(CITATION_RE.search(para.text))
    for child in list(para._p):
        if child.tag == qn("w:r") or child.tag in (
                qn("w:commentRangeStart"), qn("w:commentRangeEnd"),
                qn("w:hyperlink"), qn("w:fldSimple"), qn("w:smartTag")):
            para._p.remove(child)

    def make(template, seg, superscript=False):
        if template is not None:
            r_el = copy.deepcopy(template._r)
            for child in list(r_el):
                if child.tag != qn("w:rPr"):
                    r_el.remove(child)
        else:
            r_el = OxmlElement("w:r")
        rpr = r_el.find(qn("w:rPr"))
        if rpr is None:
            rpr = OxmlElement("w:rPr")
            r_el.insert(0, rpr)
        for hl in rpr.findall(qn("w:highlight")):
            rpr.remove(hl)
        if superscript:
            for va in rpr.findall(qn("w:vertAlign")):
                rpr.remove(va)
            va = OxmlElement("w:vertAlign")
            va.set(qn("w:val"), "superscript")
            rpr.append(va)
        t_el = OxmlElement("w:t")
        if seg[:1].isspace() or seg[-1:].isspace():
            t_el.set(qn("xml:space"), "preserve")
        t_el.text = seg
        r_el.append(t_el)
        return r_el

    pos = 0
    for m in CITATION_RE.finditer(text):
        if m.start() > pos:
            para._p.append(make(base, text[pos:m.start()]))
        template = sup if sup is not None else base
        para._p.append(make(template, m.group(0),
                            superscript=sup is None and orig_had_citation))
        pos = m.end()
    if pos < len(text):
        para._p.append(make(base, text[pos:]))


def xml_incompatible_chars(text):
    """docx(XML) 写不进去的字符码点列表（控制字符/孤代理/U+FFFE/U+FFFF）。"""
    return [f"U+{cp:04X}" for cp in sorted({ord(c) for c in text
            if (ord(c) < 0x20 and c not in "\t\n\r")
            or 0xD800 <= ord(c) <= 0xDFFF
            or ord(c) in (0xFFFE, 0xFFFF)})]


def preflight_output(path, label, forbidden):
    """写文件前核输出路径：建父目录、拒绝目录、拒绝覆盖输入文件。

    forbidden 为 {解析后路径: 说明}，命中即 fail——--out/--summary-out
    写到 meta/报告/改写稿上会把输入毁掉且事后无从恢复。
    """
    out_p = Path(path)
    if out_p.is_dir():
        fail(f"{label}路径是已存在的目录，不能写文件：{out_p}")
    try:
        resolved = str(out_p.resolve())
    except OSError:
        resolved = str(out_p)
    if resolved in forbidden:
        fail(f"{label}与{forbidden[resolved]}是同一个文件：{out_p}；"
             "写出会覆盖输入，请换一个输出路径")
    try:
        out_p.parent.mkdir(parents=True, exist_ok=True)
    except OSError as e:
        fail(f"{label}的父目录建不了：{out_p.parent}（{e}）")
    return out_p


def main():
    ap = argparse.ArgumentParser(description="收割改十版择优通关版")
    ap.add_argument("--platform", choices=["cqvip", "cnki"], required=True)
    ap.add_argument("--src-docx", required=True)
    ap.add_argument("--meta", required=True)
    ap.add_argument("--chunks-dir", help="Directory containing chunk_out_*.json")
    ap.add_argument("--clones-json", help="Combined clones JSON")
    ap.add_argument("--report", required=True, action="append",
                    help="新报告文件，可多次传：拆卷送检时每卷一份报告，"
                         "全部用 --report 逐个传进来，缺卷的段会判未测")
    ap.add_argument("--out", required=True)
    ap.add_argument("--summary-out")
    ap.add_argument("--allow-zero-red", action="store_true",
                    help="人工核对新报告确实一个标红都没有后，才放行零标红收割"
                         "（默认零标红 fail-closed：退出非 0、不写终稿）")
    ap.add_argument("--allow-untested", action="store_true",
                    help="人工确认报告已传全、未测是报告格式导致找不到版本文本后，"
                         "才放行带未测段收割（默认未测 fail-closed：退出非 0、"
                         "不写终稿；放行后统计里未测段仍标 UNTESTED，不算通关）")
    args = ap.parse_args()
    if args.chunks_dir and args.clones_json:
        ap.error("--chunks-dir 与 --clones-json 只能传一个，"
                 "两个都传会静默忽略其中一个")

    meta = load_json_file(args.meta, "目标段落清单 meta")
    clones = load_clones(args.chunks_dir, args.clones_json)
    if not clones:
        fail("没有读到十版改写：检查 --chunks-dir 或 --clones-json")
    # 多报告：逐份读，标红片段合并判覆盖，全文逐份留着判未测
    reports, red_texts, report_norm_texts = [], [], []
    seen_report_paths = set()
    for report_path in args.report:
        resolved = str(Path(report_path).resolve())
        if resolved in seen_report_paths:
            print(f"警告：报告重复传入，已忽略重复的一份：{report_path}",
                  file=sys.stderr)
            continue
        seen_report_paths.add(resolved)
        collector = RedCollector()
        collector.feed(read_report(report_path))
        collector.close()  # 冲出未闭合标签里残留的标红片段
        full_norm = norm("".join(collector.text_parts))
        if not full_norm:
            fail(f"报告里抽不到任何文字，无法判定版本是否被测过：{report_path}；"
                 "请确认传的是检测报告全文（html/pdf/zip），不是只有结论页")
        reports.append({"file": Path(report_path).name,
                        "red_count": len(collector.red_texts),
                        "text_chars": len(full_norm)})
        red_texts.extend(collector.red_texts)
        report_norm_texts.append(full_norm)
    if not red_texts and not args.allow_zero_red:
        # fail-closed：零标红多半是报告格式/标红样式没识别或拿错报告，
        # 绝不能把十版全判 PASS_FULL 写出一份假终稿。
        extra = (f"；旧文件仍在原处未被覆盖，勿误用：{args.out}"
                 if Path(args.out).exists() else "")
        fail(f"全部 {len(reports)} 份报告里一个标红片段都没抽到（red_count=0），"
             f"已拒绝收割、未写终稿{extra}。这很可能意味着报告格式/标红样式"
             "与预期不符（例如标红用了未识别的 class/颜色，或拿错了报告），"
             "请勿当作全部通关；请先人工核对报告，确认确实全黑后再加 "
             "--allow-zero-red 重跑")
    if not red_texts:
        print("警告：已按 --allow-zero-red 放行零标红收割，测过的版本判 "
              "PASS_FULL，请确认这是人工核对过的结果", file=sys.stderr)
    for rep in reports:
        if rep["red_count"] == 0 and red_texts:
            print(f"警告：报告 {rep['file']} 一个标红片段都没抽到，"
                  "若该卷本应有标红，请核对这份报告的格式/标红样式",
                  file=sys.stderr)
    prefix = PREFIX[args.platform]

    src = ensure_file(args.src_docx, "源论文 docx")
    try:
        doc = docx.Document(str(src))
    except Exception as e:
        fail(f"源论文 docx 已损坏或不是有效的 docx 文件：{src}（{type(e).__name__}: {e}）")
    if not isinstance(meta, list) or not meta:
        fail("meta 目标段清单为空或格式不对（应为非空数组），拒绝收割、未写终稿")
    selections, stubborn, untested = {}, [], []
    winrates = {}
    errors, missing, out_of_bounds = [], [], []
    seen = set()
    for item in meta:
        if not isinstance(item, dict) or not isinstance(item.get("idx"), int) \
                or isinstance(item.get("idx"), bool):
            errors.append(f"meta 条目格式不对（缺整数 idx）：{item!r:.80}")
            continue
        idx_int = item["idx"]
        idx = str(idx_int)
        if idx_int in seen:
            errors.append(f"段{idx}：meta 里重复出现")
            continue
        seen.add(idx_int)
        if not 0 <= idx_int < len(doc.paragraphs):
            out_of_bounds.append(idx_int)
            errors.append(f"段{idx}：序号越界（文档共 {len(doc.paragraphs)} 段）")
            continue
        mismatch = orig_text_error(item, doc.paragraphs[idx_int].text)
        if mismatch:
            errors.append(mismatch)
            continue
        versions = clones.get(idx)
        if not versions:
            missing.append(idx_int)
            errors.append(f"段{idx}：缺十版改写（漏段）")
            continue
        if not isinstance(versions, list) or len(versions) != 10:
            n = len(versions) if isinstance(versions, list) else "非数组"
            errors.append(f"段{idx}：clone 应为恰好 10 版，实际 {n} 版")
            continue
        verdicts = []
        for i, v in enumerate(versions):
            # 只认 {"text": str} 或纯字符串：数字/None 等被 str() 硬转
            # 会把 "12345"/"None" 当正文写进终稿，必须报错拦下
            if isinstance(v, dict):
                text, style = v.get("text"), v.get("style", f"V{i + 1:02d}")
            elif isinstance(v, str):
                text, style = v, f"V{i + 1:02d}"
            else:
                text, style = None, f"V{i + 1:02d}"
            if not isinstance(style, str):
                style = str(style)
            if not isinstance(text, str) or not text.strip():
                errors.append(f"段{idx}：第 {i + 1} 版改写为空或格式不对"
                              "（应为 {\"text\": \"...\"} 或纯字符串）")
                continue
            bad_chars = xml_incompatible_chars(text)
            if bad_chars:
                errors.append(f"段{idx}：第 {i + 1} 版含 docx 写不进去的"
                              f"字符 {bad_chars}，请删掉后重交")
                continue
            coverage, covered_chars, matched = red_coverage(text, red_texts)
            tested_cov = tested_coverage(text, report_norm_texts)
            if tested_cov < TESTED_COVERAGE_THRESHOLD:
                verdict = "UNTESTED"
            elif coverage >= RED_COVERAGE_THRESHOLD:
                verdict = "RED"
            else:
                verdict = "PASS_FULL"
            verdicts.append({
                "clone": f"{prefix}{i + 1:02d}", "style": style,
                "text": text, "verdict": verdict,
                "red_coverage": round(coverage, 4),
                "red_covered_chars": covered_chars,
                "version_chars": len(norm(text)),
                "matched_red_fragments": matched,
                "tested_coverage": round(tested_cov, 4),
            })
            bucket = winrates.setdefault(f"{prefix}{i + 1:02d}", {})
            bucket[verdict] = bucket.get(verdict, 0) + 1
        if len(verdicts) != 10:
            continue
        passed = [v for v in verdicts if v["verdict"] == "PASS_FULL"]
        untested_versions = [v for v in verdicts if v["verdict"] == "UNTESTED"]
        if passed:
            chosen, status = passed[0], "CLEARED"
        elif untested_versions:
            # 没通关版且还有版本没测到：证据不全，既不能判通关也不能判
            # 顽固，标 UNTESTED 走 fail-closed（或 --allow-untested 放行）。
            chosen, status = verdicts[0], "UNTESTED"
            untested.append(idx_int)
        else:
            chosen, status = verdicts[0], "STUBBORN"
            stubborn.append(idx_int)
        selections[idx] = {
            "status": status,
            "chosen_clone": chosen["clone"],
            "chosen_style": chosen["style"],
            "verdict": chosen["verdict"],
            "chosen_red_coverage": chosen["red_coverage"],
            "black_pct": (round(1 - chosen["red_coverage"], 4)
                          if chosen["verdict"] != "UNTESTED" else None),
            "full_pass_clones": [v["clone"] for v in passed],
            "red_clones": [v["clone"] for v in verdicts
                           if v["verdict"] == "RED"],
            "untested_clones": [v["clone"] for v in untested_versions],
            "versions": [{k: v[k] for k in
                          ("clone", "style", "verdict", "red_coverage",
                           "red_covered_chars", "version_chars",
                           "matched_red_fragments", "tested_coverage")}
                         for v in verdicts],
            "_chosen_text": chosen["text"],
        }
    # 逐版覆盖率输出：一行一段，十版判定与标红覆盖率全列出来
    for idx in sorted(selections, key=int):
        sel = selections[idx]
        cells = " | ".join(
            f"{v['clone']} {v['verdict']} 红覆盖{v['red_coverage']:.1%}"
            for v in sel["versions"])
        print(f"段{idx} [{sel['status']}] 选{sel['chosen_clone']}：{cells}")
    summary = {
        "platform": args.platform,
        "reports": reports,
        "red_count": len(red_texts),
        "red_coverage_threshold": RED_COVERAGE_THRESHOLD,
        "min_red_fragment_chars": MIN_RED_FRAGMENT_CHARS,
        "tested_coverage_threshold": TESTED_COVERAGE_THRESHOLD,
        "cleared": sum(1 for s in selections.values() if s["status"] == "CLEARED"),
        "total": len(meta),
        "processed": len(selections),
        "stubborn": stubborn,
        "untested": untested,
        "missing": missing,
        "out_of_bounds": out_of_bounds,
        "style_winrates": winrates,
        "selections": {idx: {k: v for k, v in sel.items()
                             if not k.startswith("_")}
                       for idx, sel in selections.items()},
    }
    if errors or (untested and not args.allow_untested):
        # 如实计数报错、退出非 0、不写终稿：漏段/越界/原文不一致的段若
        # 静默跳过，终稿里会留着原文还被当成收割完成；未测段同理，
        # 报告没传全时绝不把未测当通关。统计 JSON 照常写出供排查。
        if args.summary_out:
            try:
                sp = Path(args.summary_out)
                sp.parent.mkdir(parents=True, exist_ok=True)
                sp.write_text(json.dumps(summary, ensure_ascii=False, indent=2),
                              encoding="utf-8")
            except OSError as e:
                print(f"警告：收割统计写不了：{args.summary_out}（{e}）",
                      file=sys.stderr)
        print(json.dumps({
            "platform": args.platform, "red_count": len(red_texts),
            "reports": reports,
            "total": len(meta), "processed": len(selections),
            "cleared": summary["cleared"],
            "stubborn": stubborn, "untested": untested,
            "missing": missing, "out_of_bounds": out_of_bounds,
            "error_count": len(errors),
        }, ensure_ascii=False), file=sys.stderr)
        if errors:
            print(f"错误：收割校验失败，共 {len(errors)} 条，未写终稿"
                  f"（目标共 {len(meta)} 段，实际处理 {len(selections)} 段，"
                  f"漏段 {len(missing)} 段，越界 {len(out_of_bounds)} 段）：",
                  file=sys.stderr)
            for e in errors:
                print(" -", e, file=sys.stderr)
        if untested and not args.allow_untested:
            print(f"错误：{len(untested)} 段没有通关版且存在未测版本"
                  f"（段 {untested}），未写终稿。这些段的版本在传入的 "
                  f"{len(reports)} 份报告里找不到，多半是拆卷报告没传全；"
                  "请把每一卷的报告都用 --report 传进来重跑，"
                  "不要把未测当通关。人工确认报告已传全、是报告格式导致"
                  "找不到版本文本时，才加 --allow-untested 放行。",
                  file=sys.stderr)
        if Path(args.out).exists():
            print(f"注意：旧文件仍在原处未被覆盖，勿误用：{args.out}",
                  file=sys.stderr)
        sys.exit(1)
    if untested:
        print(f"警告：已按 --allow-untested 放行，段 {untested} 仍为未测、"
              "不算通关，终稿暂留第一版，请补齐报告后重新收割",
              file=sys.stderr)
    for idx, sel in selections.items():
        set_paragraph_text(doc.paragraphs[int(idx)], sel.pop("_chosen_text"))
    try:
        scrub_docx_privacy(doc)
    except RuntimeError as e:
        fail(f"{e}，未写终稿；带身份信息的稿子不能交付，请排查后重试")
    # 写出前核路径：--out 可与源论文同名（已警告、文档已在内存），
    # 但绝不能覆盖 meta/改写稿/报告等输入；--summary-out 同理，
    # 且不能与 --out/源论文同名互相覆盖。
    input_files = {str(Path(args.meta).resolve()): "meta 输入文件"}
    if args.clones_json:
        input_files[str(Path(args.clones_json).resolve())] = "改写汇总输入文件"
    if args.chunks_dir:
        for chunk_file in Path(args.chunks_dir).glob("chunk_out_*.json"):
            input_files[str(chunk_file.resolve())] = "改写分片输入文件"
    for report_path in args.report:
        input_files[str(Path(report_path).resolve())] = "报告输入文件"
    out_p = preflight_output(args.out, "--out", input_files)
    summary_p = None
    if args.summary_out:
        summary_forbidden = dict(input_files)
        summary_forbidden[str(out_p.resolve())] = "--out 终稿"
        summary_forbidden[str(Path(args.src_docx).resolve())] = "源论文"
        summary_p = preflight_output(args.summary_out, "--summary-out",
                                     summary_forbidden)
    src_p = Path(args.src_docx)
    try:
        same_as_src = out_p.resolve() == src_p.resolve()
    except OSError:
        same_as_src = False
    if same_as_src:
        print(f"警告：--out 与源文件同名，将覆盖源论文：{out_p}（请先备份原稿）",
              file=sys.stderr)
    elif out_p.exists():
        print(f"警告：输出文件已存在，将被覆盖：{out_p}", file=sys.stderr)
    try:
        doc.save(str(out_p))
    except OSError as e:
        fail(f"终稿写不了：{out_p}（{e}）；请检查路径可写、磁盘空间后重跑")
    if summary_p is not None:
        try:
            summary_p.write_text(
                json.dumps(summary, ensure_ascii=False, indent=2),
                encoding="utf-8")
        except OSError as e:
            fail(f"终稿已写出（{out_p}），但收割统计写不了："
                 f"{summary_p}（{e}）")
    print(json.dumps({k: summary[k] for k in
                      ("platform", "red_count", "cleared", "total", "processed",
                       "stubborn", "untested", "missing", "out_of_bounds")},
                     ensure_ascii=False))
    print(f"终稿：{args.out}")
    if stubborn:
        print(f"残余顽固段 {stubborn}：十版全测全红、无全黑版，终稿暂留第一版，"
              "建议再跑一轮改十版择优或转单项", file=sys.stderr)

if __name__ == "__main__":
    main()
