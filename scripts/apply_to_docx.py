#!/usr/bin/env python3
"""把改写稿写回论文 docx。

single：按 --rewrites 原位替换标红段，可加 --highlight 标黄、--comments 批注。
clone10：每段标红展开为十版（维普 C01–C10、知网 K01–K10），逐版标黄并带批注编号，
         供送检后收割；--split-max-chars 超限时按目标段拆成多卷文件。
段落定位以 --meta（red_paragraphs.json）的 idx 为准，即 docx 段落序号。

fail-closed：写文件前先整表校验（漏段、序号越界、clone 不是恰好十版、
改写为空等任一不合格就退出非 0、不写新文件），不先写一份残缺稿再报错。
每段还须比对 meta.orig_text 与源 docx 该段原文（忽略空白差异）：meta 缺
orig_text、或与 docx 段不一致（meta 过期/段号错位/拿错论文），一律拒绝
写回，避免把改写覆盖到错误段落。
拆卷字数按整卷估算：每卷都含完整论文骨架（非本卷目标段保留原文），
不是只算改写字数；拆成几卷就是几次送检，费用警告会明说。
交付前做隐私清理：core/app/custom 属性、thumbnail、批注与修订作者等
身份信息全部清除（见 scrub_docx_privacy），清不干净就报错不交付。
"""
import argparse
import copy
import json
import re
import sys
from pathlib import Path

import docx

PREFIX = {"cqvip": "C", "cnki": "K"}
CITATION_RE = re.compile(r"\[\d+(?:[-,，]\d+)*\]")


def load_clones(chunks_dir, rewrites_file):
    """合并 chunk_out_*.json（或单个 --rewrites 文件）为 {idx: 版本}。

    目录/文件不存在、无 chunk_out、JSON 不是对象、同一 idx 在多个
    chunk 里重复出现（疑似旧 chunk 残留）都直接报错退出，不静默合并。
    """
    merged = {}
    files = []
    if chunks_dir:
        d = Path(chunks_dir)
        if not d.is_dir():
            raise SystemExit(f"错误：--chunks-dir 不是存在的目录：{d}")
        files = sorted(d.glob("chunk_out_*.json"))
        if not files:
            raise SystemExit(f"错误：{d} 里没有 chunk_out_*.json，没有可写回的改写稿")
    elif rewrites_file:
        if not Path(rewrites_file).is_file():
            raise SystemExit(f"错误：--rewrites 文件不存在：{rewrites_file}")
        files = [Path(rewrites_file)]
    for f in files:
        try:
            data = json.loads(f.read_text(encoding="utf-8-sig"))
        except (ValueError, UnicodeDecodeError, OSError) as e:
            raise SystemExit(f"错误：改写稿 JSON 读不了：{f}（{e}）")
        if not isinstance(data, dict):
            raise SystemExit(f"错误：改写稿 JSON 格式不对（应为对象）：{f}")
        for idx, entry in data.items():
            if str(idx) in merged:
                raise SystemExit(
                    f"错误：段{idx} 在多个 chunk_out 里重复出现（{f}），"
                    "疑似旧 chunk 残留，请清理后重试")
            merged[str(idx)] = entry
    return merged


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


def strip_comment_anchors(p_el, strip_bookmarks=False):
    """删段落元素里的批注锚点（range start/end 与 commentReference run）。

    深拷贝段落做 clone 时若不删，十版会复制同一批注 id 的锚点，
    Word 里批注错乱/文件可能被判损坏。书签同理（id/名字重复），
    插入的 clone 段一并删。
    """
    from docx.oxml.ns import qn
    for child in list(p_el):
        if child.tag in (qn("w:commentRangeStart"), qn("w:commentRangeEnd")):
            p_el.remove(child)
        elif child.tag == qn("w:r") and child.find(qn("w:commentReference")) is not None:
            p_el.remove(child)
        elif strip_bookmarks and child.tag in (qn("w:bookmarkStart"),
                                               qn("w:bookmarkEnd")):
            p_el.remove(child)


def _make_run(template_r, text, highlight, superscript=False):
    """以 template_r 的 rPr 为模板造一个只含 text 的 run 元素。"""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    if template_r is not None:
        r_el = copy.deepcopy(template_r)
        for child in list(r_el):
            if child.tag != qn("w:rPr"):
                r_el.remove(child)
    else:
        r_el = OxmlElement("w:r")
    rpr = r_el.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        r_el.insert(0, rpr)
    # 标黄按本次要求重设，不沿用旧稿残留的高亮
    for hl in rpr.findall(qn("w:highlight")):
        rpr.remove(hl)
    if highlight:
        hl = OxmlElement("w:highlight")
        hl.set(qn("w:val"), "yellow")
        rpr.append(hl)
    if superscript:
        for va in rpr.findall(qn("w:vertAlign")):
            rpr.remove(va)
        va = OxmlElement("w:vertAlign")
        va.set(qn("w:val"), "superscript")
        rpr.append(va)
    t_el = OxmlElement("w:t")
    if text[:1].isspace() or text[-1:].isspace():
        t_el.set(qn("xml:space"), "preserve")
    t_el.text = text
    r_el.append(t_el)
    return r_el


def set_paragraph_text(para, text, highlight=False):
    """把新文本写进段落，尽量保留原格式与上标引文 run。

    正文段用原首个非上标 run 的格式；文本里的 [n] 引文若原段有上标
    run 就复用其格式，原段引文是平排的也给引文补上标（学术排版惯例，
    且与原段已有引文对应）。超链接/域等复杂元素无法原样迁移到新文本，
    会删掉并警告，不留旧文字残影。
    """
    from docx.oxml.ns import qn
    runs = list(para.runs)
    base = next((r for r in runs if not r.font.superscript),
                runs[0] if runs else None)
    sup = next((r for r in runs if r.font.superscript), None)
    orig_had_citation = bool(CITATION_RE.search(para.text))
    complex_tags = {qn("w:hyperlink"), qn("w:fldSimple"), qn("w:smartTag")}
    warned = False
    for child in list(para._p):
        if child.tag == qn("w:r"):
            para._p.remove(child)
        elif child.tag in complex_tags:
            para._p.remove(child)
            if not warned:
                print("警告：段落含超链接/域等复杂元素，改写后按纯文本重建，"
                      "链接/域本身不保留", file=sys.stderr)
                warned = True
    pos = 0
    for m in CITATION_RE.finditer(text):
        if m.start() > pos:
            para._p.append(_make_run(base._r if base else None,
                                     text[pos:m.start()], highlight))
        cite_sup = sup is not None or orig_had_citation
        template = sup if sup is not None else base
        para._p.append(_make_run(template._r if template else None,
                                 m.group(0), highlight,
                                 superscript=cite_sup and sup is None))
        pos = m.end()
    if pos < len(text):
        para._p.append(_make_run(base._r if base else None,
                                 text[pos:], highlight))


def _comments_part(doc):
    """取或建 word/comments.xml 部件（python-docx 旧版无批注 API，手工补）。"""
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.opc.packuri import PackURI
    from docx.opc.part import XmlPart
    for rel in list(doc.part.rels.values()):
        if rel.reltype == RT.COMMENTS:
            part = rel.target_part
            if hasattr(part, "_element"):
                return part
            # 源稿自带的 comments.xml 读进来是普通 Part（无 _element），
            # 转成 XmlPart 并换掉关系，否则往里加批注会直接报错
            xml_part = XmlPart.load(part.partname, part.content_type,
                                    part.blob, doc.part.package)
            doc.part.rels.pop(rel.rId)
            doc.part.relate_to(xml_part, RT.COMMENTS)
            return xml_part
    partname = PackURI("/word/comments.xml")
    content_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
    blob = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>'
            ).encode("utf-8")
    part = XmlPart.load(partname, content_type, blob, doc.part.package)
    doc.part.relate_to(part, RT.COMMENTS)
    return part


def _next_comment_id(part):
    """新批注 id 取现有最大值+1，避免与源稿已有批注撞 id（分卷各自重算）。"""
    from docx.oxml.ns import qn
    ids = []
    for comment in part._element.findall(qn("w:comment")):
        try:
            ids.append(int(comment.get(qn("w:id"))))
        except (TypeError, ValueError):
            continue
    return max(ids, default=-1) + 1


def add_comment(doc, para, text):
    """给段落加原生 Word 批注（作者留空，不带身份信息）。失败要出声。"""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    try:
        # 先删本段旧锚点，避免新旧批注锚点叠在同一段
        strip_comment_anchors(para._p)
        part = _comments_part(doc)
        cid = _next_comment_id(part)
        comment = OxmlElement("w:comment")
        comment.set(qn("w:id"), str(cid))
        comment.set(qn("w:author"), "")
        p_el = OxmlElement("w:p")
        r_el = OxmlElement("w:r")
        t_el = OxmlElement("w:t")
        t_el.text = text
        r_el.append(t_el)
        p_el.append(r_el)
        comment.append(p_el)
        part._element.append(comment)
        start = OxmlElement("w:commentRangeStart")
        start.set(qn("w:id"), str(cid))
        end = OxmlElement("w:commentRangeEnd")
        end.set(qn("w:id"), str(cid))
        ref_run = OxmlElement("w:r")
        ref = OxmlElement("w:commentReference")
        ref.set(qn("w:id"), str(cid))
        ref_run.append(ref)
        # start 放在 pPr 之后、第一个 run 之前；end/ref 挂段尾
        insert_at = 1 if (len(para._p) and para._p[0].tag == qn("w:pPr")) else 0
        para._p.insert(insert_at, start)
        para._p.append(end)
        para._p.append(ref_run)
    except Exception as e:
        print(f"警告：批注「{text}」添加失败（正文不受影响）：{e}", file=sys.stderr)


def insert_after(para, text, highlight=True):
    """在段落后插入同样式新段落，返回新段落对象。

    深拷贝只借段落样式与 run 格式模板，批注锚点与书签不复制。
    """
    new_p = copy.deepcopy(para._p)
    strip_comment_anchors(new_p, strip_bookmarks=True)
    para._p.addnext(new_p)
    from docx.text.paragraph import Paragraph
    new_para = Paragraph(new_p, para._parent)
    set_paragraph_text(new_para, text, highlight=highlight)
    return new_para


def rewrite_texts(entry, mode):
    """取一条改写的文本列表：single 一条，clone10 多版；格式不对返回 None。"""
    if mode == "single":
        if isinstance(entry, dict):
            text = entry.get("text", "")
        elif isinstance(entry, str):
            text = entry
        else:
            return None
        return [text] if isinstance(text, str) else None
    if not isinstance(entry, list):
        return None
    texts = []
    for v in entry:
        if isinstance(v, dict):
            text = v.get("text", "")
        elif isinstance(v, str):
            text = v
        else:
            return None
        if not isinstance(text, str):
            return None
        texts.append(text)
    return texts


def xml_incompatible_chars(text):
    """docx(XML) 写不进去的字符码点列表（控制字符/孤代理/U+FFFE/U+FFFF）。

    改写稿 JSON 混进这类字符时写回会在 lxml 层直接崩，校验前拦下。
    """
    return [f"U+{cp:04X}" for cp in sorted({ord(c) for c in text
            if (ord(c) < 0x20 and c not in "\t\n\r")
            or 0xD800 <= ord(c) <= 0xDFFF
            or ord(c) in (0xFFFE, 0xFFFF)})]


def prevalidate(meta, rewrites, mode, para_texts):
    """写文件前整表校验，返回错误列表（空 = 可写）。

    para_texts 为源 docx 各段原文列表：除序号越界外，每段还要比对
    meta.orig_text 与该段原文，不一致即报错（fail-closed，见
    orig_text_error），防止 meta 与论文错位时把改写覆盖到错误段落。
    """
    para_count = len(para_texts)
    errors = []
    if not isinstance(meta, list) or not meta:
        return ["meta 目标段清单为空或格式不对（应为非空数组），拒绝写回"]
    seen = set()
    for item in meta:
        if not isinstance(item, dict) or not isinstance(item.get("idx"), int) \
                or isinstance(item.get("idx"), bool):
            errors.append(f"meta 条目格式不对（缺整数 idx）：{item!r:.80}")
            continue
        idx = item["idx"]
        if idx in seen:
            errors.append(f"段{idx}：meta 里重复出现")
        seen.add(idx)
        if not 0 <= idx < para_count:
            errors.append(f"段{idx}：序号越界（文档共 {para_count} 段）")
            continue
        mismatch = orig_text_error(item, para_texts[idx])
        if mismatch:
            errors.append(mismatch)
            continue
        if str(idx) not in rewrites:
            errors.append(f"段{idx}：缺改写（漏段）")
            continue
        texts = rewrite_texts(rewrites[str(idx)], mode)
        if texts is None:
            errors.append(f"段{idx}：改写格式不对（mode={mode}）")
            continue
        if mode == "clone10" and len(texts) != 10:
            errors.append(f"段{idx}：clone 应为恰好 10 版，实际 {len(texts)} 版")
        empty = [i + 1 for i, t in enumerate(texts) if not t.strip()]
        if empty:
            errors.append(f"段{idx}：第 {empty} 版改写为空")
        for i, t in enumerate(texts):
            bad_chars = xml_incompatible_chars(t)
            if bad_chars:
                errors.append(f"段{idx}：第 {i + 1} 版含 docx 写不进去的"
                              f"字符 {bad_chars}，请删掉后重交")
    return errors


def _tables_chars(tables):
    total = 0
    for table in tables:
        for row in table.rows:
            for cell in row.cells:
                total += sum(len(p.text) for p in cell.paragraphs)
                total += _tables_chars(cell.tables)
    return total


def doc_chars(doc):
    """整卷字数估算：正文段落 + 表格 + 页眉页脚（检测平台口径的近似）。"""
    total = sum(len(p.text) for p in doc.paragraphs)
    total += _tables_chars(doc.tables)
    for section in doc.sections:
        for part in (section.header, section.footer):
            if part.is_linked_to_previous:
                continue
            total += sum(len(p.text) for p in part.paragraphs)
            total += _tables_chars(part.tables)
    return total


def warn_overwrite(out, src):
    """out 同名/已存在时警告将覆盖；与源文件同名单独强警告。"""
    out_p, src_p = Path(out), Path(src)
    try:
        same_as_src = out_p.resolve() == src_p.resolve()
    except OSError:
        same_as_src = False
    if same_as_src:
        print(f"警告：--out 与源文件同名，将覆盖源论文：{out_p}（请先备份原稿）",
              file=sys.stderr)
    elif out_p.exists():
        print(f"警告：输出文件已存在，将被覆盖：{out_p}", file=sys.stderr)


def preflight_output(out, forbidden):
    """写文件前核输出路径：建父目录、拒绝目录、拒绝覆盖输入文件。

    forbidden 为 {解析后路径: 说明}。--out 与源论文同名不在此列
    （build 先把文档读进内存、warn_overwrite 已强警告）；
    但写到 meta/改写稿上会毁掉输入，必须拒绝。
    """
    out_p = Path(out)
    if out_p.is_dir():
        raise SystemExit(f"错误：--out 路径是已存在的目录，不能写文件：{out_p}")
    try:
        resolved = str(out_p.resolve())
    except OSError:
        resolved = str(out_p)
    if resolved in forbidden:
        raise SystemExit(f"错误：--out 与{forbidden[resolved]}是同一个文件："
                         f"{out_p}；写出会覆盖输入，请换一个输出路径")
    try:
        out_p.parent.mkdir(parents=True, exist_ok=True)
    except OSError as e:
        raise SystemExit(f"错误：--out 的父目录建不了：{out_p.parent}（{e}）")
    return out_p


def save_doc(doc, out_p):
    try:
        doc.save(str(out_p))
    except OSError as e:
        raise SystemExit(f"错误：输出文件写不了：{out_p}（{e}）；"
                         "请检查路径可写、磁盘空间后重跑")


def build(src, meta, rewrites, mode, platform, highlight, comments):
    """返回 (doc, 实际替换段数)。调用前须已 prevalidate 通过。"""
    doc = docx.Document(src)
    prefix = PREFIX[platform]
    replaced = 0
    # 从后往前处理，插入新段不影响前面段落的序号
    for item in sorted(meta, key=lambda m: m["idx"], reverse=True):
        idx = str(item["idx"])
        para = doc.paragraphs[item["idx"]]
        texts = rewrite_texts(rewrites[idx], mode)
        if mode == "single":
            set_paragraph_text(para, texts[0], highlight=highlight)
            if comments:
                add_comment(doc, para, "单项改写")
        else:
            set_paragraph_text(para, texts[0], highlight=True)
            add_comment(doc, para, f"{prefix}01")
            anchor = para
            for i, text in enumerate(texts[1:], start=2):
                anchor = insert_after(anchor, text, highlight=True)
                add_comment(doc, anchor, f"{prefix}{i:02d}")
        replaced += 1
    try:
        scrub_docx_privacy(doc)
    except RuntimeError as e:
        raise SystemExit(f"错误：{e}，未写任何新文件；"
                         "带身份信息的稿子不能交付，请排查后重试")
    return doc, replaced


def main():
    ap = argparse.ArgumentParser(description="改写稿写回 docx")
    ap.add_argument("--platform", choices=["cqvip", "cnki"], required=True)
    ap.add_argument("--mode", choices=["single", "clone10"], required=True)
    ap.add_argument("--src", required=True)
    ap.add_argument("--meta", required=True)
    ap.add_argument("--rewrites", help="Single JSON file")
    ap.add_argument("--chunks-dir", help="Directory with chunk_out_*.json")
    ap.add_argument("--out", required=True)
    ap.add_argument("--highlight", action="store_true")
    ap.add_argument("--comments", action="store_true")
    ap.add_argument("--split-max-chars", type=int, default=0,
                    help="整卷估算字数上限，超限按目标段拆卷（0=不拆）")
    args = ap.parse_args()
    if args.split_max_chars < 0:
        ap.error("--split-max-chars 不能为负数")
    if args.chunks_dir and args.rewrites:
        ap.error("--chunks-dir 与 --rewrites 只能传一个，"
                 "两个都传会静默忽略其中一个")

    if not Path(args.src).is_file():
        raise SystemExit(f"错误：源论文 docx 不存在：{args.src}")
    if not Path(args.meta).is_file():
        raise SystemExit(f"错误：meta 文件不存在：{args.meta}")
    try:
        meta = json.loads(Path(args.meta).read_text(encoding="utf-8-sig"))
    except (ValueError, UnicodeDecodeError, OSError) as e:
        raise SystemExit(f"错误：meta JSON 读不了：{args.meta}（{e}）")
    rewrites = load_clones(args.chunks_dir, args.rewrites)
    if not rewrites:
        raise SystemExit("错误：没有读到改写稿：检查 --rewrites 或 --chunks-dir")

    try:
        src_doc = docx.Document(args.src)
    except Exception as e:
        raise SystemExit(f"错误：源论文 docx 打不开：{args.src}（{e}）")
    errors = prevalidate(meta, rewrites, args.mode,
                         [p.text for p in src_doc.paragraphs])
    if errors:
        print(f"错误：写回前校验失败，共 {len(errors)} 条，未写任何新文件：",
              file=sys.stderr)
        for e in errors:
            print(" -", e, file=sys.stderr)
        if Path(args.out).exists():
            print(f"注意：旧文件仍在原处未被覆盖，勿误用：{args.out}",
                  file=sys.stderr)
        sys.exit(1)
    input_files = {str(Path(args.meta).resolve()): "meta 输入文件"}
    if args.rewrites:
        input_files[str(Path(args.rewrites).resolve())] = "改写稿输入文件"
    if args.chunks_dir:
        for chunk_file in Path(args.chunks_dir).glob("chunk_out_*.json"):
            input_files[str(chunk_file.resolve())] = "改写分片输入文件"
    extra = sorted(set(rewrites) - {str(m["idx"]) for m in meta})
    if extra:
        print(f"提示：改写稿里有 {len(extra)} 段不在 meta 内，本次忽略：{extra}",
              file=sys.stderr)

    out = Path(args.out)
    base_chars = doc_chars(src_doc)
    orig_len = {m["idx"]: len(src_doc.paragraphs[m["idx"]].text) for m in meta}
    rewrite_len = {m["idx"]: sum(len(t) for t in
                                  rewrite_texts(rewrites[str(m["idx"])], args.mode))
                   for m in meta}

    def volume_chars(vol_meta):
        # 整卷 = 完整骨架 - 本卷目标段原文 + 本卷改写（非本卷目标段保留原文）
        return (base_chars
                - sum(orig_len[m["idx"]] for m in vol_meta)
                + sum(rewrite_len[m["idx"]] for m in vol_meta))

    total_est = volume_chars(meta)
    print(f"成稿整卷估算字数约 {total_est}（骨架 {base_chars} 字，"
          f"模式 {args.mode}，目标段 {len(meta)} 段）")
    if args.split_max_chars and total_est > args.split_max_chars and len(meta) > 1:
        volumes, current = [], []
        for item in meta:
            if current and volume_chars(current + [item]) > args.split_max_chars:
                volumes.append(current)
                current = []
            current.append(item)
        if current:
            volumes.append(current)
        submitted = sum(volume_chars(v) for v in volumes)
        print(f"警告：整卷估算 {total_est} 字超过上限 {args.split_max_chars}，"
              f"将拆成 {len(volumes)} 卷分别送检，即 {len(volumes)} 次检测、"
              f"按 {len(volumes)} 份计费（每卷都含完整论文骨架，骨架字数重复计）。"
              f"各卷估算字数合计约 {submitted} 字，比不拆多约 "
              f"{submitted - total_est} 字。送检前请先确认费用。",
              file=sys.stderr)
        # 先把全部卷在内存里建好再逐卷落盘：某卷文件名可能恰好等于
        # 源论文（如源叫 test_1.docx、--out test.docx 拆卷），先存
        # 第一卷再建第二卷会从被覆盖的源文件读，整卷内容全错。
        built = []
        for i, vol_meta in enumerate(volumes, start=1):
            est = volume_chars(vol_meta)
            if est > args.split_max_chars:
                print(f"警告：第 {i} 卷估算 {est} 字仍超过上限 "
                      f"{args.split_max_chars}（骨架加单段十版已超限，"
                      "按段拆无法再降），送检可能被平台拒收或按更高档计费",
                      file=sys.stderr)
            vol_out = preflight_output(
                out.with_name(f"{out.stem}_{i}{out.suffix}"), input_files)
            doc, replaced = build(args.src, vol_meta, rewrites, args.mode,
                                  args.platform, args.highlight, args.comments)
            built.append((i, vol_meta, est, vol_out, doc, replaced))
        for i, vol_meta, est, vol_out, doc, replaced in built:
            warn_overwrite(vol_out, args.src)
            save_doc(doc, vol_out)
            print(f"分卷 {i}/{len(volumes)}：{vol_out}（估算约 {est} 字，"
                  f"实际替换 {replaced}/{len(vol_meta)} 段）")
        print(f"实际替换 {len(meta)}/{len(meta)} 段，模式 {args.mode}，"
              f"共 {len(volumes)} 卷需分别送检计费")
        return
    if args.split_max_chars and total_est > args.split_max_chars:
        print(f"警告：整卷估算 {total_est} 字超过上限 {args.split_max_chars}，"
              "但只有 1 个目标段、无法按段拆卷，送检可能被平台拒收或按更高档计费",
              file=sys.stderr)

    out = preflight_output(out, input_files)
    doc, replaced = build(args.src, meta, rewrites, args.mode,
                          args.platform, args.highlight, args.comments)
    warn_overwrite(out, args.src)
    save_doc(doc, out)
    print(f"已写回：{out}（实际替换 {replaced}/{len(meta)} 段，模式 {args.mode}）")


if __name__ == "__main__":
    main()
