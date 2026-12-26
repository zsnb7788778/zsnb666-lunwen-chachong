#!/usr/bin/env python3
"""校验改写稿：禁用词与标点、数字与引文保真、长度、十版相似度。

--input   原段清单 JSON（red_paragraphs.json / chunk_in_N.json 格式）
--output  改写稿 JSON：single 为 {"<idx>": {"text": ...}}，
          clone10 为 {"<idx>": [{"style": "V01", "text": ...}, ...共10版]}
全部通过退出码 0；任一失败退出码 1 并逐条打印原因；
输入文件不存在/不是合法 JSON/结构不对退出码 2 并打印原因，不抛 traceback。
JSON 按 utf-8-sig 读，带 BOM（Windows 记事本/PowerShell 常见）也能读。

另加改后 vs 原文 n-gram 重合检查（最长连续公共子串、重合覆盖率、
containment）：禁改项先剔除再算，阈值全部可配。阈值是本包内部参照，
不是知网/维普的平台线，不预测查重或 AIGC 结果；默认只警告不拦门
（--overlap-mode fail 才拦，off 关闭），但覆盖率极端高（疑似整段照抄）
默认仍判失败。clone10 模式另输出十版送检前体检排序建议（只建议、
不自动重排版本，采纳时须记账并保留版本编号）。
"""
import argparse
import difflib
import json
import math
import re
import sys
from collections import Counter
from decimal import Decimal, InvalidOperation
from pathlib import Path

try:  # 同目录运行或被当模块导入时都能拿到体检函数；拿不到则排序只看重合
    from style_audit import audit as _style_audit
except Exception:  # pragma: no cover
    try:
        from scripts.style_audit import audit as _style_audit
    except Exception:
        _style_audit = None

# 通用套话与咨询黑话，两平台都拦
COMMON_BANNED = [
    "赋能", "痛点", "闭环", "锚点", "链路", "断层", "梗阻", "基本盘",
    "增长极", "破冰", "心智", "护城河", "打法", "裂变", "种草",
    "综上所述", "总而言之", "值得注意的是", "值得一提的是", "显而易见",
    "不可或缺", "具有重要", "提供有力支撑", "首先", "其次", "再次",
    "再者", "此外", "其一", "其二", "一方面", "另一方面",
]
# 维普额外严：设问腔、公文腔与重标点
# 维普全角与半角问号/分号/冒号都拦（半角 ? ; : 同样算设问/重标点）
CQVIP_EXTRA_BANNED = ["？", "?", "——", "—", "；", ";", "：", ":", "不过", "研究者"]
CNKI_EXTRA_BANNED = ["——", "不过", "研究者"]


# 数字：认千分位（1,234,567.89）、负号（-5 / −5 / －5）、小数、百分比、
# 科学计数法（1.5e3）与全角数字/小数点/百分号（１２３、４５％）。
# 负号只在前面不是数字/小数点时才算符号，避免把年份区间 2020-2021 的后半截
# 误读成 -2021；区间两端仍分别计为 2020 与 2021。
_NUMBER_RE = re.compile(
    r"(?<![\d.．])[-\u2212\uff0d]?"
    r"(?:\d{1,3}(?:,\d{3})+|\d+)(?:[.．]\d+)?(?:[eE][+-]?\d+)?[%％]?"
    r"|(?<![\d.,．])[-\u2212\uff0d]?[.．]\d+(?:[eE][+-]?\d+)?[%％]?")

_FULLWIDTH = str.maketrans("０１２３４５６７８９．％", "0123456789.%")


def _norm_number(raw):
    """归一化数字，使等值写法视为同一数：1,000=1000、−5=-5、１２３=123、
    ４５％=45%、.5=0.5=0.50、1.5e3=1500。百分比与纯数仍是两种数（45%≠45）。"""
    s = raw.translate(_FULLWIDTH).replace(",", "") \
        .replace("\u2212", "-").replace("\uff0d", "-")
    pct = s.endswith("%")
    body = s[:-1] if pct else s
    try:
        d = Decimal(body)
    except InvalidOperation:
        return s
    if d == 0:
        d = abs(d)  # -0 与 0 同数
    nd = d.normalize()
    # 极端指数（如 1e999999）不展开成定点串，防构造输入撑爆内存
    text = format(nd, "f") if -1000 < nd.adjusted() < 1000 else str(nd)
    return text + ("%" if pct else "")


def numbers_and_citations(text):
    citations = re.findall(r"\[\d+(?:[-,，]\d+)*\]", text)
    body = re.sub(r"\[\d+(?:[-,，]\d+)*\]", "", text)
    numbers = [_norm_number(m.group(0)) for m in _NUMBER_RE.finditer(body)]
    return Counter(citations), Counter(numbers)


def xml_incompatible_chars(text):
    """docx(XML) 写不进去的字符：控制字符、孤代理、U+FFFE/U+FFFF。

    改写稿 JSON 里混进这类字符时，apply/harvest 写回会直接崩，
    校验阶段就拦下并报清是哪几个码点。
    """
    bad = sorted({ord(c) for c in text
                  if (ord(c) < 0x20 and c not in "\t\n\r")
                  or 0xD800 <= ord(c) <= 0xDFFF
                  or ord(c) in (0xFFFE, 0xFFFF)})
    return [f"U+{cp:04X}" for cp in bad]


def check_one(idx, orig, text, banned, problems, label=""):
    tag = f"段{idx}{label}"
    if not text or len(text.strip()) < 10:
        problems.append(f"{tag}：改写为空或过短")
        return
    bad_chars = xml_incompatible_chars(text)
    if bad_chars:
        problems.append(f"{tag}：含 docx 写不进去的字符 {bad_chars}，请删掉后重交")
    for word in banned:
        if word in text:
            problems.append(f"{tag}：含禁用词/标点「{word}」")
    if re.search(r"不是[^。]{0,20}而是|并非[^。]{0,20}而是", text):
        problems.append(f"{tag}：含「不是……而是」句式")
    orig_cite, orig_num = numbers_and_citations(orig)
    new_cite, new_num = numbers_and_citations(text)
    if orig_cite != new_cite:
        problems.append(f"{tag}：引文编号不一致 原{sorted(orig_cite)} 改{sorted(new_cite)}")
    missing = orig_num - new_num
    if missing:
        problems.append(f"{tag}：数字丢失 {sorted(missing)}")
    added = new_num - orig_num
    if added:
        problems.append(f"{tag}：新增数字（原文没有，疑似多编） {sorted(added)}")
    ratio = len(text) / max(len(orig), 1)
    if ratio < 0.75 or ratio > 1.25:
        problems.append(f"{tag}：长度比 {ratio:.2f} 超出 0.75–1.25")


# ---- 改后 vs 原文 n-gram 重合检查 ----
# 口径：先剔除禁改项（引文编号、数字、用户给的禁改词/清单条目），
# 再把剩余文本压成汉字/字母/数字序列算重合。禁改项本就必须原样保留，
# 不剔除会把"保真做得好"误报成"照抄"。阈值是内部参照、非平台线。

def _strip_protected(text, protected_terms):
    """剔除禁改项，返回 (剩余文本, 实际剔除的条目数)。"""
    removed = 0
    for term in sorted({t for t in protected_terms if t and len(t) >= 2},
                       key=len, reverse=True):
        hits = text.count(term)
        if hits:
            removed += hits
            text = text.replace(term, "")
    # 引文编号与数字必须原样保留，自动剔除，不计入重合
    text, n_cite = re.subn(r"\[\d+(?:[-,，]\d+)*\]", "", text)
    text, n_num = re.subn(r"\d+(?:\.\d+)?%?", "", text)
    return text, removed + n_cite + n_num


def _normalize_seq(text):
    return "".join(re.findall(r"[一-鿿A-Za-z0-9]", text)).lower()


def _longest_common_substring_len(a, b):
    """后缀自动机求最长连续公共子串长度，O(len(a)+len(b))，不回显内容。"""
    if not a or not b:
        return 0
    link = [-1]
    length = [0]
    nxt = [{}]
    last = 0
    for ch in a:
        cur = len(length)
        length.append(length[last] + 1)
        link.append(0)
        nxt.append({})
        p = last
        while p != -1 and ch not in nxt[p]:
            nxt[p][ch] = cur
            p = link[p]
        if p == -1:
            link[cur] = 0
        else:
            q = nxt[p][ch]
            if length[p] + 1 == length[q]:
                link[cur] = q
            else:
                clone = len(length)
                length.append(length[p] + 1)
                link.append(link[q])
                nxt.append(dict(nxt[q]))
                while p != -1 and nxt[p].get(ch) == q:
                    nxt[p][ch] = clone
                    p = link[p]
                link[q] = link[cur] = clone
        last = cur
    best = run = 0
    state = 0
    for ch in b:
        if ch in nxt[state]:
            state = nxt[state][ch]
            run += 1
        else:
            while state != -1 and ch not in nxt[state]:
                state = link[state]
            if state == -1:
                state = 0
                run = 0
                continue
            run = length[state] + 1
            state = nxt[state][ch]
        best = max(best, run)
    return best


def overlap_metrics(orig, text, protected_terms=(), n=8):
    """改后 vs 原文重合三指标（禁改项剔除后计算）。

    - longest_common: 最长连续公共子串长度（字），及占改后长度比例
    - coverage: 改后文本被与原文共享的 n-gram 覆盖的位置比例
    - containment: 改后 n-gram 集合被原文 n-gram 集合包含的比例
    """
    orig_clean, removed_o = _strip_protected(orig, protected_terms)
    text_clean, removed_t = _strip_protected(text, protected_terms)
    a, b = _normalize_seq(orig_clean), _normalize_seq(text_clean)
    longest = _longest_common_substring_len(a, b)
    if len(b) < n:
        hit = bool(b) and b in a
        coverage = containment = 1.0 if hit else 0.0
    else:
        orig_grams = {a[i:i + n] for i in range(len(a) - n + 1)} if len(a) >= n else set()
        covered = [False] * len(b)
        text_grams = set()
        for i in range(len(b) - n + 1):
            gram = b[i:i + n]
            text_grams.add(gram)
            if gram in orig_grams:
                for j in range(i, i + n):
                    covered[j] = True
        coverage = sum(covered) / len(b) if b else 0.0
        containment = (len(text_grams & orig_grams) / len(text_grams)
                       if text_grams else 0.0)
    return {
        "ngram": n,
        "orig_len": len(a),
        "rewrite_len": len(b),
        "protected_removed": removed_o + removed_t,
        "longest_common": longest,
        "longest_ratio": round(longest / len(b), 3) if b else 0.0,
        "coverage": round(coverage, 3),
        "containment": round(containment, 3),
    }


def item_protected_terms(item, global_terms):
    """禁改项来源：全局参数 + 原段清单条目自带的清单字段。"""
    terms = list(global_terms)
    for key in ("protected", "keep_terms", "protected_terms", "禁改清单", "禁改项"):
        value = item.get(key)
        if isinstance(value, list):
            terms += [v for v in value if isinstance(v, str)]
        elif isinstance(value, str):
            terms += [t.strip() for t in re.split(r"[,，、;；\n]", value) if t.strip()]
    return terms


def load_protected_file(path):
    """禁改清单文件：txt 每行一条（# 开头为注释），或 JSON 数组/对象。"""
    try:
        raw = Path(path).read_text(encoding="utf-8-sig")
    except OSError as e:
        print(f"错误：禁改清单文件读不了：{path}（{e}）", file=sys.stderr)
        sys.exit(2)
    raw_stripped = raw.strip()
    if raw_stripped.startswith(("[", "{")):
        try:
            data = json.loads(raw_stripped)
        except ValueError as e:
            print(f"错误：禁改清单文件不是合法 JSON：{path}（{e}）", file=sys.stderr)
            sys.exit(2)
        if isinstance(data, list):
            return [v for v in data if isinstance(v, str) and v.strip()]
        if isinstance(data, dict):
            terms = []
            for v in data.values():
                if isinstance(v, list):
                    terms += [x for x in v if isinstance(x, str) and x.strip()]
                elif isinstance(v, str) and v.strip():
                    terms.append(v)
            return terms
        return []
    return [line.strip() for line in raw.splitlines()
            if line.strip() and not line.strip().startswith("#")]


def load_json(path, label):
    try:
        return json.loads(Path(path).read_text(encoding="utf-8-sig"))
    except (ValueError, UnicodeDecodeError) as e:
        print(f"错误：{label}不是合法 JSON：{path}（{e}）", file=sys.stderr)
        sys.exit(2)
    except OSError as e:
        print(f"错误：{label}读不了：{path}（{e}）", file=sys.stderr)
        sys.exit(2)


def entry_text(entry):
    """一条改写的文本：{"text": str} 或纯字符串才算数，其余返回 None。"""
    if isinstance(entry, dict):
        text = entry.get("text")
    elif isinstance(entry, str):
        text = entry
    else:
        return None
    return text if isinstance(text, str) else None


def main():
    ap = argparse.ArgumentParser(description="校验改写稿")
    ap.add_argument("--platform", choices=["cqvip", "cnki"], required=True)
    ap.add_argument("--mode", choices=["single", "clone10"], required=True)
    ap.add_argument("--input", required=True)
    ap.add_argument("--output", required=True)
    ap.add_argument("--max-pair-sim", type=float, default=0.78)
    # 重合检查阈值：内部参照、非平台线，可按学校/学科口径自行调整
    ap.add_argument("--overlap-mode", choices=["warn", "fail", "off"], default="warn",
                    help="改后 vs 原文重合超阈值时：warn 只警告（默认）、"
                         "fail 判校验失败、off 关闭检查。阈值非平台线")
    ap.add_argument("--overlap-ngram", type=int, default=8,
                    help="重合检查的字符 n-gram 长度（默认 8，范围 2–30）")
    ap.add_argument("--max-longest-common", type=int, default=30,
                    help="最长连续公共子串参照上限（字，默认 30，非平台线）")
    ap.add_argument("--max-overlap-coverage", type=float, default=0.50,
                    help="重合覆盖率参照上限（默认 0.50，非平台线）")
    ap.add_argument("--max-containment", type=float, default=0.50,
                    help="containment 参照上限（默认 0.50，非平台线）")
    ap.add_argument("--protected-term", action="append", default=[],
                    help="禁改项（术语/专名等），重合计算前剔除，可重复传")
    ap.add_argument("--protected-file",
                    help="禁改清单文件（txt 每行一条或 JSON 数组），重合计算前剔除")
    ap.add_argument("--rank-out",
                    help="clone10 十版体检排序建议写到此 JSON 文件（只建议不自动重排）")
    args = ap.parse_args()
    if not math.isfinite(args.max_pair_sim) or not 0 <= args.max_pair_sim <= 1:
        ap.error("--max-pair-sim 必须是 0–1 之间的数")
    if not 2 <= args.overlap_ngram <= 30:
        ap.error("--overlap-ngram 必须是 2–30 之间的整数")
    if args.max_longest_common < 0:
        ap.error("--max-longest-common 不能为负数")
    for flag, value in (("--max-overlap-coverage", args.max_overlap_coverage),
                        ("--max-containment", args.max_containment)):
        if not math.isfinite(value) or not 0 <= value <= 1:
            ap.error(f"{flag} 必须是 0–1 之间的数")
    global_protected = list(args.protected_term)
    if args.protected_file:
        if not Path(args.protected_file).is_file():
            print(f"错误：禁改清单文件不存在：{args.protected_file}", file=sys.stderr)
            sys.exit(2)
        global_protected += load_protected_file(args.protected_file)

    missing_files = [p for p in (args.input, args.output) if not Path(p).is_file()]
    if missing_files:
        for p in missing_files:
            print(f"错误：输入文件不存在：{p}", file=sys.stderr)
        sys.exit(2)
    meta = load_json(args.input, "原段清单")
    rewrites = load_json(args.output, "改写稿")
    if not isinstance(meta, list):
        print("错误：原段清单格式不对（应为数组 [{idx, orig_text}, ...]）："
              f"{args.input}", file=sys.stderr)
        sys.exit(2)
    if not isinstance(rewrites, dict):
        print("错误：改写稿格式不对（应为对象 {\"<idx>\": ...}）："
              f"{args.output}", file=sys.stderr)
        sys.exit(2)
    banned = COMMON_BANNED + (CQVIP_EXTRA_BANNED if args.platform == "cqvip"
                              else CNKI_EXTRA_BANNED)
    problems = []
    overlap_warnings = []
    overlap_reports = {}   # idx -> [每版重合指标]
    ranking = {}           # idx -> 十版排序建议（clone10）

    def check_overlap(idx, orig, text, protected, label=""):
        """算重合三指标并按模式处置；返回指标 dict（off 时返回 None）。"""
        if args.overlap_mode == "off":
            return None
        m = overlap_metrics(orig, text, protected, n=args.overlap_ngram)
        tag = f"段{idx}{label}"
        exceeded = []
        if m["longest_common"] > args.max_longest_common:
            exceeded.append(f"最长连续公共子串 {m['longest_common']} 字"
                            f" > 参照 {args.max_longest_common}")
        if m["coverage"] > args.max_overlap_coverage:
            exceeded.append(f"重合覆盖率 {m['coverage']:.2f}"
                            f" > 参照 {args.max_overlap_coverage}")
        if m["containment"] > args.max_containment:
            exceeded.append(f"containment {m['containment']:.2f}"
                            f" > 参照 {args.max_containment}")
        # 极端重合（整段照抄量级）默认判失败，warn 模式也不放行；
        # 干净句少动造成的局部重合达不到这个量级，不会被误伤。
        if m["coverage"] >= 0.90 and m["rewrite_len"] >= 30:
            problems.append(
                f"{tag}：与原文重合覆盖率 {m['coverage']:.2f}，疑似整段照抄，"
                "退回重写（禁改项已剔除后计算）")
        elif exceeded:
            msg = (f"{tag}：与原文重合偏高（{'；'.join(exceeded)}；"
                   "阈值为内部参照、非平台线）")
            if args.overlap_mode == "fail":
                problems.append(msg)
            else:
                overlap_warnings.append(msg)
        return m
    if not meta:
        problems.append("原段清单为空（0 段），无可校验对象，拒绝当作校验通过")
    # 先整表核 meta 结构：条目不是对象、idx 不是整数、orig_text 不是
    # 字符串、idx 重复，都逐条报，不让坏结构冒泡成 traceback 或假通过。
    valid_items, seen_idx, known = [], set(), set()
    for pos, item in enumerate(meta):
        if not isinstance(item, dict) \
                or not isinstance(item.get("idx"), int) \
                or isinstance(item.get("idx"), bool):
            problems.append(f"原段清单第 {pos + 1} 条格式不对（缺整数 idx）："
                            f"{item!r:.80}")
            continue
        known.add(str(item["idx"]))  # idx 本身可认，后续问题不重复报残留
        if not isinstance(item.get("orig_text"), str):
            problems.append(f"段{item['idx']}：原段清单缺 orig_text 字符串，"
                            "无法核对数字/引文/长度")
            continue
        if item["idx"] in seen_idx:
            problems.append(f"段{item['idx']}：原段清单里重复出现")
            continue
        seen_idx.add(item["idx"])
        valid_items.append(item)
    for extra in sorted(set(rewrites) - known):
        problems.append(f"段{extra}：改写稿里有、原段清单里没有（疑似旧 chunk 残留）")

    for item in valid_items:
        idx, orig = str(item["idx"]), item["orig_text"]
        entry = rewrites.get(idx)
        if entry is None:
            problems.append(f"段{idx}：缺改写")
            continue
        if args.mode == "single":
            text = entry_text(entry)
            if text is None:
                problems.append(f"段{idx}：改写格式不对（应为 {{\"text\": \"...\"}}"
                                "或纯字符串）")
                continue
            check_one(idx, orig, text, banned, problems)
            m = check_overlap(idx, orig, text,
                              item_protected_terms(item, global_protected))
            if m is not None:
                overlap_reports[idx] = [m]
        else:
            if not isinstance(entry, list):
                problems.append(f"段{idx}：改十版择优格式不对（应为 10 版数组，"
                                f"实际是 {type(entry).__name__}）")
                continue
            versions = entry
            if len(versions) != 10:
                problems.append(f"段{idx}：改十版择优应为10版，实际{len(versions)}版")
            texts = []
            version_metrics = []
            protected = item_protected_terms(item, global_protected)
            for i, v in enumerate(versions):
                text = entry_text(v)
                if text is None:
                    problems.append(f"段{idx} 第{i + 1}版：改写格式不对"
                                    "（应为 {\"text\": \"...\"} 或纯字符串）")
                    continue
                texts.append(text)
                check_one(idx, orig, text, banned, problems, label=f" 第{i + 1}版")
                m = check_overlap(idx, orig, text, protected,
                                  label=f" 第{i + 1}版")
                style = v.get("style") if isinstance(v, dict) else None
                risk = None
                if _style_audit is not None:
                    try:
                        risk = _style_audit(text)["risk_score"]
                    except Exception:
                        risk = None
                # 体检排序分：重合三项 + 风格风险分，越低越靠前。
                # 只作送检前排序建议，不自动重排、不改版本编号。
                if m is not None:
                    score = round(m["coverage"] * 0.35 + m["containment"] * 0.25
                                  + m["longest_ratio"] * 0.15
                                  + (risk / 100.0 if risk is not None else 0.0) * 0.25, 4)
                else:
                    score = round((risk / 100.0 if risk is not None else 0.0), 4)
                version_metrics.append({
                    "version": i + 1,
                    "style": style if isinstance(style, str) else f"V{i + 1:02d}",
                    "score": score,
                    "risk_score": risk,
                    "overlap": m,
                })
            if version_metrics:
                overlap_reports[idx] = [vm["overlap"] for vm in version_metrics
                                        if vm["overlap"] is not None]
                ordered = sorted(version_metrics, key=lambda vm: vm["score"])
                for rank, vm in enumerate(ordered, 1):
                    vm["suggested_rank"] = rank
                ranking[idx] = {
                    "suggested_order": [vm["version"] for vm in ordered],
                    "versions": ordered,
                    "note": ("送检前体检排序建议：分数越低越靠前（重合越低、"
                             "风格风险越低）。只建议、不自动重排；采纳时记入"
                             "逐块账本并保留原版本编号，收割仍按送检排列顺序"
                             "挑第一个未标红版。阈值与分数均为内部参照、非平台线。"),
                }
            for i in range(len(texts)):
                for j in range(i + 1, len(texts)):
                    # autojunk=False：长段落下默认启发式会把高频字当垃圾，
                    # 相似度失真，可能放过几乎一模一样的两版
                    sim = difflib.SequenceMatcher(
                        None, texts[i], texts[j], autojunk=False).ratio()
                    if sim > args.max_pair_sim:
                        problems.append(
                            f"段{idx}：第{i + 1}版与第{j + 1}版太相似（{sim:.2f} > {args.max_pair_sim}）")

    if args.overlap_mode != "off" and overlap_reports:
        print("重合检查（改后 vs 原文，禁改项已剔除；阈值为内部参照、非平台线）：")
        for idx in sorted(overlap_reports, key=lambda x: int(x) if x.isdigit() else x):
            for j, m in enumerate(overlap_reports[idx], 1):
                label = f" 第{j}版" if args.mode == "clone10" else ""
                print(f"  段{idx}{label}：最长连续公共子串 {m['longest_common']} 字"
                      f"（占改后 {m['longest_ratio']:.0%}）、重合覆盖率 "
                      f"{m['coverage']:.2f}、containment {m['containment']:.2f}"
                      f"（{m['ngram']}-gram，剔除禁改项 {m['protected_removed']} 处）")
    if ranking:
        print("十版送检前体检排序建议（分数越低越靠前，只建议不自动重排，"
              "采纳须记账并保留版本编号）：")
        for idx in sorted(ranking, key=lambda x: int(x) if x.isdigit() else x):
            order = " > ".join(
                f"第{vm['version']}版({vm['style']}, {vm['score']:.3f})"
                for vm in ranking[idx]["versions"])
            print(f"  段{idx} 建议顺序：{order}")
    if args.rank_out:
        payload = {"ranking": ranking,
                   "overlap": overlap_reports,
                   "note": ("阈值与排序分均为内部参照、非知网/维普平台线；"
                            "排序只建议、不自动重排版本。")}
        try:
            Path(args.rank_out).write_text(
                json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        except OSError as e:
            print(f"错误：排序建议写不出去：{args.rank_out}（{e}）", file=sys.stderr)
            sys.exit(2)
    for warning in overlap_warnings:
        print(f"WARN: {warning}", file=sys.stderr)
    if problems:
        print(f"校验失败，共 {len(problems)} 条：", file=sys.stderr)
        for p in problems:
            print(" -", p, file=sys.stderr)
        sys.exit(1)
    print(f"校验通过：{len(valid_items)} 段，模式 {args.mode}，平台 {args.platform}")


if __name__ == "__main__":
    main()
