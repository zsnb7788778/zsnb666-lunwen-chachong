#!/usr/bin/env python3
"""从检测报告中抽出标红段落，并与论文 docx 的段落对齐。

输出（写入 --out-dir）：
  red_paragraphs.json  目标段落清单 [{idx, sec, orig_text, cat, ai_prob, final_risk, roles, ...}]
  chunk_in_N.json      按 --chunks 份数切分的同一清单，供并行改写（空 chunk 不生成）
  excluded_paragraphs.json  被排除的标题/目录/参考文献段单独报告
  diagnosis.json       计数诊断（含排除与未对上明细）

对齐口径（fail-closed）：标红片段须与正文段精确包含对齐，或模糊对齐
同时达到相似度与覆盖率阈值（见 FUZZY_* 常量），弱匹配宁可报未对上
也不猜段号；标题、目录、参考文献段默认排除、不进目标清单，单独报告
（--include-excluded 可改回纳入）。只要有标红片段未对上段落
（unmatched 非空）就退出非 0 且不写 chunk_in，下游必须停下排查，
不能把漏掉的标红段当不存在继续改。

报告支持 .html / .htm / .txt / .zip（内含 html 或 pdf）/ .pdf。
html 按 utf-8 解码，失败自动 fallback 到 GBK（gb18030）；未知后缀明确报错。
pdf 优先用 PyMuPDF（可选），未装时用标准库兜底解析带颜色算子的文本流。
标红判定：class 含 span-ai 等标记，或行内样式 color 为红色
（red / #ff0000 / #f00 / rgb(255,0,0) / rgba(...) / hsl(0,...) 等）；
橙色/中风险同理（orange / #ffa500 / rgb(255,165,0) 等）。
文件不存在、zip/pdf 损坏时友好报错并以 exit 1 退出，不抛 traceback。
"""
import argparse
import bisect
import colorsys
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
MEDIUM_HINTS = ("span-mixed", "span-medium", "medium", "orange", "text-orange")

# 对齐阈值：短于 12 字的标红片段无法可靠定位段号，直接报未对上；
# 模糊对齐（片段与段落有小出入）须同时满足相似度、片段覆盖率、段落
# 覆盖率三项高阈值才认，弱匹配报 unmatched 退出，不猜段号改错段。
MIN_SPAN_CHARS = 12
FUZZY_RATIO_MIN = 0.80
FUZZY_SPAN_COVERAGE_MIN = 0.80
FUZZY_PARA_COVERAGE_MIN = 0.50
# 片段包住多个整段时，被包住段落合计覆盖片段 >= 60% 才认多段对齐。
MULTI_PARA_COVERAGE_MIN = 0.60
# 模糊对齐最佳与次佳相似度差小于此值视为歧义，报未对上不猜。
AMBIGUITY_MARGIN = 0.03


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
    """返回 (报告文本, 模式)。不存在/损坏/未知后缀时友好报错 exit 1。"""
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
                return decode_bytes(_read_zip_entry(z, html_names[0], p)), "html"
            pdf_names = [i.filename for i in infos
                         if i.filename.lower().endswith(".pdf")]
            if pdf_names:
                data = _read_zip_entry(z, pdf_names[0], p)
                return _pdf_report_html(data, f"{p} 内含的 {pdf_names[0]}"), "pdf"
            inner = "、".join(i.filename for i in infos[:10]) or "（空 zip）"
            fail(f"zip 里没有 html/htm 或 pdf 报告文件：{p}（内含：{inner}）；"
                 "请确认压缩包里装的是检测报告")
    if suffix == ".pdf":
        try:
            data = p.read_bytes()
        except OSError as e:
            fail(f"读取报告文件失败：{p}（{e}）")
        return _pdf_report_html(data, str(p)), "pdf"
    try:
        data = p.read_bytes()
    except OSError as e:
        fail(f"读取报告文件失败：{p}（{e}）")
    return decode_bytes(data), "html"


class SpanCollector(HTMLParser):
    """收集带标记的文本片段，并记录其标红/中风险类别。"""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.spans = []          # (cat, span_id, text)
        self._stack = []         # [tag, cat, span_id, buffer]

    @staticmethod
    def _category(attrs):
        cls = (attrs.get("class") or "").lower()
        # 行内样式 color:#ff0000 / rgb(255,0,0) 等红橙值，及 <font color=...>
        styled = style_category(attrs.get("style")) or parse_css_color(attrs.get("color"))
        tokens = set(re.split(r"[^a-z0-9]+", cls))
        if any(h in cls for h in RED_HINTS) or tokens & {"high", "heavy", "severe"} or styled == "red":
            return "red"
        if any(h in cls for h in MEDIUM_HINTS) or tokens & {"mid", "warn", "moderate", "light"} or styled == "medium":
            return "medium"
        return None

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        cat = self._category(a)
        if cat or a.get("data-span-id"):
            self._stack.append([tag, cat, a.get("data-span-id"), []])

    def handle_data(self, data):
        for frame in self._stack:
            frame[3].append(data)

    def handle_endtag(self, tag):
        for i in range(len(self._stack) - 1, -1, -1):
            if self._stack[i][0] == tag:
                _, cat, span_id, buf = self._stack.pop(i)
                text = "".join(buf).strip()
                if text and (cat or span_id):
                    self.spans.append((cat or "black", span_id, text))
                break

    def close(self):
        # 报告 html 截断/标签未闭合时，已收集的标红文本不能整段丢失：
        # EOF 时把栈里残留的 frame 逐个冲出来（内层先出）。
        super().close()
        while self._stack:
            _, cat, span_id, buf = self._stack.pop()
            text = "".join(buf).strip()
            if text and (cat or span_id):
                self.spans.append((cat or "black", span_id, text))


def span_metadata(html):
    """解析报告内嵌的 span 元数据 JSON（含 ai_prob / final_risk 等字段）。

    只在 "ai_prob" 附近 200k 字符内的 `= {` 处用 JSONDecoder.raw_decode
    试解析：旧写法用非贪婪正则抓 `= {...};`，在含大量 `={` 的页面上是
    二次方回溯（6 万字构造输入要 6 秒，真实大报告可能卡死）。
    """
    meta = {}
    ai_positions = [m.start() for m in re.finditer("ai_prob", html)]
    if not ai_positions:
        return meta
    decoder = json.JSONDecoder()
    for m in re.finditer(r"=\s*(?=\{)", html):
        start = m.end()
        i = bisect.bisect_left(ai_positions, start)
        if i >= len(ai_positions) or ai_positions[i] - start > 200000:
            continue
        try:
            data, _ = decoder.raw_decode(html, start)
        except (ValueError, RecursionError):
            continue
        if isinstance(data, dict):
            for key, val in data.items():
                if isinstance(val, dict) and "ai_prob" in val:
                    meta[key] = val
    return meta


EXCLUDED_CATEGORIES = ("heading", "toc", "reference")


def _is_toc_entry(text):
    """目录条目样子：点线引导 + 页码结尾，如「第一章 绪论........3」。"""
    return bool(re.search(r"[.·…]{3,}\s*\d+\s*$", text)) and len(text) <= 120


def docx_paragraphs(path):
    """读论文段落并分类：body / heading（标题）/ toc（目录）/ reference（参考文献）。

    分类依据段落样式（Heading/标题、TOC/目录、Bibliography/参考文献）
    与章节状态：出现「目录」标题后到下一标题前为目录区，「参考文献」
    标题后到下一标题（附录/致谢等）前为参考文献区。标题/目录/参考文献
    默认不进改写目标，单独报告（见 main 的 --include-excluded）。
    """
    p = ensure_file(path, "论文 docx")
    try:
        doc = docx.Document(str(p))
    except Exception as e:
        fail(f"论文 docx 已损坏或不是有效的 docx 文件：{p}（{type(e).__name__}: {e}）")
    paras, section = [], ""
    in_toc = in_ref = False
    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        style = para.style.name or ""
        style_l = style.lower()
        compact = re.sub(r"[\s:：]+", "", text).lower()
        is_heading_style = ("heading" in style_l or "标题" in style
                            or "title" in style_l)
        is_toc_style = (style_l.startswith("toc") or "目录" in style
                        or "table of contents" in style_l)
        is_ref_style = "bibliography" in style_l or "参考文献" in style
        is_toc_head = compact in ("目录", "contents", "tableofcontents")
        is_ref_head = bool(re.fullmatch(
            r"(第[一二三四五六七八九十百\d]+章)?(参考文献|references|bibliography)",
            compact))
        is_end_head = bool(re.fullmatch(
            r"(附录|致谢|攻读.*期间.*成果|appendix|acknowledg\w*).*",
            compact)) and len(compact) <= 30
        if text and ("heading" in style_l
                     or re.match(r"^[一二三四五六七八九十]+、", text)):
            section = text
        if not text:
            category = "body"
        elif is_toc_head and (is_heading_style or len(compact) <= 16):
            category, in_toc, in_ref = "toc", True, False
        elif is_ref_head and (is_heading_style or len(compact) <= 20):
            category, in_ref, in_toc = "reference", True, False
        elif is_heading_style:
            category, in_toc, in_ref = "heading", False, False
        elif is_end_head and (in_ref or in_toc):
            # 附录/致谢等新章节开始，参考文献区/目录区到此结束
            category, in_toc, in_ref = "heading", False, False
        elif is_toc_style or _is_toc_entry(text):
            category = "toc"
        elif in_toc and len(text) <= 80:
            category = "toc"
        elif is_ref_style or in_ref:
            category = "reference"
        else:
            if in_toc:
                in_toc = False  # 目录区后出现长正文段，目录区结束
            category = "body"
        paras.append({"idx": i, "sec": section, "text": text,
                      "style": style, "category": category})
    return paras


def _para_norm(para):
    """段落去空白文本，缓存进 para 字典：每个标红片段对齐时都要扫全部
    段落，不缓存就是片段数×段数次重复 norm+建 gram 集，大论文明显卡。"""
    cached = para.get("_norm")
    if cached is None:
        cached = norm(para["text"])
        para["_norm"] = cached
    return cached


def _para_grams(para):
    cached = para.get("_grams8")
    if cached is None:
        cand = _para_norm(para)
        cached = {cand[i:i + 8] for i in range(len(cand) - 7)}
        para["_grams8"] = cached
    return cached


def match_span(span_text, paras):
    """把一个标红片段对齐到论文段落，返回 (命中段列表, 对齐信息) 或 (None, 原因)。

    对齐只认三种强证据，弱匹配一律报未对上（fail-closed，不猜段号）：
    1. 片段原文出现在某段里（exact_in_para）：恰好一段命中才认；
       多段都含同一片段时，若全是标题/目录/参考文献段则按排除处理，
       否则歧义报未对上。
    2. 片段包住多个整段（exact_multi_para）：被包住段落合计覆盖片段
       >= MULTI_PARA_COVERAGE_MIN 才认，命中段全部返回。
    3. 模糊对齐（fuzzy）：相似度、片段覆盖率、段落覆盖率同时达到
       FUZZY_* 高阈值、且与次佳拉开 AMBIGUITY_MARGIN 才认。
    对齐信息含 span_coverage（片段被对齐覆盖的比例）与 para_coverage
    （段落被片段覆盖的比例），随目标清单一并输出供核对。
    """
    target = norm(span_text)
    nonempty = [para for para in paras if _para_norm(para)]
    # 1) 片段在某段之内。短片段（< MIN_SPAN_CHARS，如「第一章 绪论」这类
    #    标题）只认两种情况：命中段全是标题/目录/参考文献（按排除报告），
    #    或片段与某段全文恰好相等；短语在正文里偶然出现不算定位证据。
    containing = [para for para in nonempty if target in _para_norm(para)]
    if len(target) < MIN_SPAN_CHARS:
        if containing and all(p["category"] in EXCLUDED_CATEGORIES
                              for p in containing):
            return containing, {"method": "exact_in_para",
                                "span_coverage": 1.0, "para_coverage": None}
        exact = [p for p in containing if _para_norm(p) == target]
        if len(exact) == 1 and len(containing) == 1:
            return exact, {"method": "exact_in_para", "span_coverage": 1.0,
                           "para_coverage": 1.0}
        return None, (f"标红片段太短（{len(target)} 字 < {MIN_SPAN_CHARS} 字）"
                      "且不能唯一对应某段全文，无法可靠定位段号")
    if containing:
        body = [p for p in containing if p["category"] not in EXCLUDED_CATEGORIES]
        if len(containing) == 1 or not body:
            chosen = containing if not body else body
            if len(chosen) == 1:
                para = chosen[0]
                return [para], {
                    "method": "exact_in_para", "span_coverage": 1.0,
                    "para_coverage": round(
                        len(target) / len(_para_norm(para)), 4)}
            # 多个排除段都含此片段（如标题与目录条目同文）：按排除报告
            return chosen, {"method": "exact_in_para", "span_coverage": 1.0,
                            "para_coverage": None}
        return None, (f"片段同时出现在 {len(containing)} 段里"
                      f"（段 {[p['idx'] for p in containing]}），无法确定是哪一段")
    # 2) 片段包住整段（可多段）
    contained = [para for para in nonempty
                 if len(_para_norm(para)) >= MIN_SPAN_CHARS
                 and _para_norm(para) in target]
    if contained:
        covered = sum(len(_para_norm(p)) for p in contained)
        if covered / len(target) >= MULTI_PARA_COVERAGE_MIN:
            return contained, {
                "method": "exact_multi_para",
                "span_coverage": round(covered / len(target), 4),
                "para_coverage": 1.0}
    # 3) 模糊对齐：三阈值同时达标 + 与次佳拉开差距
    target_grams = {target[i:i + 8] for i in range(len(target) - 7)}
    scored = []
    for para in nonempty:
        cand = _para_norm(para)
        if min(len(target), len(cand)) / max(len(target), len(cand)) < 0.5:
            continue  # 长度差一倍以上相似度不可能达标
        if not target_grams & _para_grams(para):
            continue  # 无 8 字共同片段，不可能是同一段的小出入版本
        matcher = difflib.SequenceMatcher(None, target, cand, autojunk=False)
        matched = sum(b.size for b in matcher.get_matching_blocks()
                      if b.size >= 4)
        ratio = 2 * matched / (len(target) + len(cand))
        span_cov = matched / len(target)
        para_cov = matched / len(cand)
        if ratio >= FUZZY_RATIO_MIN and span_cov >= FUZZY_SPAN_COVERAGE_MIN \
                and para_cov >= FUZZY_PARA_COVERAGE_MIN:
            scored.append((ratio, span_cov, para_cov, para))
    if not scored:
        return None, ("与任何段落都达不到对齐阈值"
                      f"（相似度>={FUZZY_RATIO_MIN}、片段覆盖率>="
                      f"{FUZZY_SPAN_COVERAGE_MIN}、段落覆盖率>="
                      f"{FUZZY_PARA_COVERAGE_MIN}），多为表格内文字或报告与论文对不上")
    scored.sort(key=lambda s: s[0], reverse=True)
    if len(scored) > 1 and scored[0][0] - scored[1][0] < AMBIGUITY_MARGIN:
        return None, (f"与段{scored[0][3]['idx']}、段{scored[1][3]['idx']} "
                      "相似度太接近，无法确定是哪一段")
    ratio, span_cov, para_cov, para = scored[0]
    return [para], {"method": "fuzzy", "span_coverage": round(span_cov, 4),
                    "para_coverage": round(para_cov, 4),
                    "similarity": round(ratio, 4)}


def split_chunks(targets, n_chunks):
    """把目标段均衡切成至多 n_chunks 份，每份非空（空 chunk 不生成）。"""
    if not targets:
        return []
    n = max(1, min(n_chunks, len(targets)))
    base, extra = divmod(len(targets), n)
    parts, start = [], 0
    for i in range(n):
        size = base + (1 if i < extra else 0)
        part = targets[start:start + size]
        start += size
        if part:  # size>=1 时恒非空，仍守一道：空 chunk 绝不生成
            parts.append(part)
    return parts


def main():
    ap = argparse.ArgumentParser(description="抽取报告标红段并对齐论文段落")
    ap.add_argument("--platform", choices=["cqvip", "cnki"], required=True)
    ap.add_argument("--docx", required=True)
    ap.add_argument("--report", required=True)
    ap.add_argument("--out-dir", required=True)
    ap.add_argument("--chunks", type=int, default=6,
                    help="目标分块份数（实际生成份数不超过目标段数，空 chunk 不生成）")
    ap.add_argument("--include-medium", action="store_true",
                    help="Also include orange/medium-suspicion paragraphs")
    ap.add_argument("--include-excluded", action="store_true",
                    help="把标题/目录/参考文献段也纳入改写目标"
                         "（默认排除并单独报告到 excluded_paragraphs.json）")
    args = ap.parse_args()
    if args.chunks < 1:
        ap.error("--chunks 必须 >= 1")

    html, mode = read_report(args.report)
    collector = SpanCollector()
    collector.feed(html)
    collector.close()  # 冲出未闭合标签里残留的标红片段
    meta = span_metadata(html)
    paras = docx_paragraphs(args.docx)

    wanted = {"red", "medium"} if args.include_medium else {"red"}
    targets_by_idx, excluded_by_idx = {}, {}
    unmatched, unmatched_details = [], []
    counts = {"red": 0, "medium": 0, "black": 0}
    match_methods = {}
    for cat, span_id, text in collector.spans:
        counts[cat] = counts.get(cat, 0) + 1
        if cat not in wanted:
            continue
        matched, info = match_span(text, paras)
        if matched is None:
            unmatched.append(text[:80])
            unmatched_details.append({"cat": cat, "text": text[:80],
                                      "reason": info})
            continue
        match_methods[info["method"]] = match_methods.get(info["method"], 0) + 1
        span_info = meta.get(span_id or "", {})
        roles = ([span_info["rhetorical_role_label"]]
                 if span_info.get("rhetorical_role_label") else [])
        for para in matched:
            is_excluded = (para["category"] in EXCLUDED_CATEGORIES
                           and not args.include_excluded)
            bucket = excluded_by_idx if is_excluded else targets_by_idx
            existing = bucket.get(para["idx"])
            if existing is not None:
                # 同一段多个标红片段：合并成一条，red 优先于 medium
                existing["span_count"] += 1
                if cat == "red":
                    existing["cat"] = "red"
                continue
            entry = {
                "idx": para["idx"],
                "sec": para["sec"],
                "orig_text": para["text"],
                "cat": cat,
                "para_category": para["category"],
                "ai_prob": span_info.get("ai_prob"),
                "final_risk": span_info.get("final_risk"),
                "roles": roles,
                "span_count": 1,
                "match_method": info["method"],
                "span_coverage": info["span_coverage"],
                "para_coverage": info["para_coverage"],
            }
            if is_excluded:
                entry["excluded_reason"] = (
                    f"{para['category']} 段默认排除（标题/目录/参考文献不改写），"
                    "如需纳入加 --include-excluded")
            bucket[para["idx"]] = entry
    targets = [targets_by_idx[k] for k in sorted(targets_by_idx)]
    excluded = [excluded_by_idx[k] for k in sorted(excluded_by_idx)]

    out_dir = Path(args.out_dir)
    try:
        out_dir.mkdir(parents=True, exist_ok=True)
    except OSError as e:
        fail(f"--out-dir 建不了（路径已是文件或无权限）：{out_dir}（{e}）")
    # 先清旧 chunk_in：上次切了 6 份、这次只切 3 份时，残留的
    # chunk_in_4..6 会被下游当成本次目标段改写，必须删干净再写新的。
    stale = sorted(out_dir.glob("chunk_in_*.json"))
    for old in stale:
        try:
            old.unlink()
        except OSError as e:
            fail(f"旧 chunk_in 清理不了（是目录或无权限），已停下避免新旧混杂："
                 f"{old}（{e}）；请手动处理后重跑")
    if stale:
        print(f"提示：已清理 {len(stale)} 个旧 chunk_in 文件", file=sys.stderr)
    stale_out = sorted(out_dir.glob("chunk_out_*.json"))
    if stale_out:
        print(f"警告：{out_dir} 里已有 {len(stale_out)} 个 chunk_out_*.json，"
              "那是上一轮的改写稿，与本次目标段可能对不上；"
              "确认无用后请手动删除，别让 apply/harvest 把旧稿混进来",
              file=sys.stderr)
    def write_json(name, payload):
        try:
            (out_dir / name).write_text(
                json.dumps(payload, ensure_ascii=False, indent=2),
                encoding="utf-8")
        except OSError as e:
            fail(f"输出文件写不了：{out_dir / name}（{e}）；"
                 "请检查 --out-dir 是否可写、磁盘是否已满后重跑")

    write_json("red_paragraphs.json", targets)
    write_json("excluded_paragraphs.json", excluded)

    # unmatched 非空或零目标时 fail-closed：不写 chunk_in，下游必须停下
    # 排查，不能把漏对齐的标红段当不存在、只改对上的那部分就交付。
    chunk_files = []
    if targets and not unmatched:
        for i, part in enumerate(split_chunks(targets, args.chunks), start=1):
            name = f"chunk_in_{i}.json"
            write_json(name, part)
            chunk_files.append(name)

    target_chars = sum(len(t["orig_text"]) for t in targets)
    diagnosis = {
        "platform": args.platform,
        "report_mode": mode,
        "red_count": counts.get("red", 0),
        "medium_count": counts.get("medium", 0),
        "black_count": counts.get("black", 0),
        "target_count": len(targets),
        "target_chars": target_chars,
        "estimated_clone10_chars": target_chars * 10,
        "chunk_files": chunk_files,
        "match_methods": match_methods,
        "medium_indices": [t["idx"] for t in targets if t["cat"] == "medium"],
        "excluded_count": len(excluded),
        "excluded_indices": [e["idx"] for e in excluded],
        "excluded_categories": {c: sum(1 for e in excluded
                                       if e["para_category"] == c)
                                for c in EXCLUDED_CATEGORIES},
        "unmatched_count": len(unmatched),
        "unmatched_red_spans_likely_tables": unmatched,
        "unmatched_details": unmatched_details,
    }
    write_json("diagnosis.json", diagnosis)
    print(json.dumps(diagnosis, ensure_ascii=False))
    if excluded:
        print(f"提示：{len(excluded)} 段标红落在标题/目录/参考文献段，"
              "已默认排除并单独报告到 excluded_paragraphs.json"
              f"（段 {[e['idx'] for e in excluded]}）；"
              "如需一并改写加 --include-excluded 重跑", file=sys.stderr)
    if unmatched:
        print(f"错误：{len(unmatched)} 个标红片段没对上论文段落，已退出且未写 "
              "chunk_in（red_paragraphs.json/diagnosis.json 已写出供排查）。"
              "这些标红若被静默漏掉，改完的稿子仍带标红却会被当成改完；"
              "请逐条核对 diagnosis.json 的 unmatched_details："
              "表格内文字需手动处理，报告与论文对不上需换对报告，"
              "确认无误后再重跑。", file=sys.stderr)
        for d in unmatched_details:
            print(f" - [{d['cat']}] {d['text']}（{d['reason']}）",
                  file=sys.stderr)
        sys.exit(1)
    if not targets:
        # fail-closed：零目标退出非 0、不写 chunk_in，下游流水线必须停在这里，
        # 不能把“没抽到”当“没标红”继续往下跑。diagnosis/red_paragraphs/
        # excluded_paragraphs 已如实写出供排查（若标红全落在排除段，
        # excluded 里有明细，那是真没有可改的正文段）。
        print(f"错误：未抽到任何目标段落（target_count=0，标红片段 red_count="
              f"{counts.get('red', 0)}，中风险片段 medium_count={counts.get('medium', 0)}，"
              f"排除段 {len(excluded)} 段），已退出且未写 chunk_in。"
              "这很可能意味着报告格式/标红样式与预期不符"
              "（例如标红用了未识别的 class/颜色、报告不是该平台导出的、或报告与论文对不上），"
              "请勿直接当作论文没有标红/已经通关；请先核对报告格式与论文是否对应，"
              "并看 excluded_paragraphs.json 是否标红全落在标题/目录/参考文献段，再重试。",
              file=sys.stderr)
        sys.exit(1)

if __name__ == "__main__":
    main()
