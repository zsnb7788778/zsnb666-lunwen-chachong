#!/usr/bin/env python3
"""量化体检：句长变异、逗句比、套话/连接词/抽象动词/具体性密度、TTR、
句首分布、段长变异、顿号密度、n-gram 自相似，并汇总一个内部风险分。

重要口径（写死在输出里，不许读偏）：
- 所有指标只作参照、不作优化目标。盯着某个指标刷数值（堆具体数字、硬拆
  短句、轮换同义词抬 TTR）只会把文本改假，指标好看不等于检测能过。
- 风险分是本脚本内部的启发式汇总，不是知网/维普的分数、不是平台线、
  不预测标红结果；分项贡献全部摊开，最强信号单独点名，方便定位先改哪。
- 纯标准库，本地运行，不上传文本。
"""
import argparse, json, math, re, statistics, sys
from collections import Counter
from pathlib import Path

STOCK = ["值得注意的是", "综上所述", "不可否认", "首先", "其次", "最后", "此外", "然而",
         "因此", "总而言之", "不难发现", "由此可见", "具有重要意义", "发挥着重要作用",
         "随着社会的不断发展", "在当今社会", "研究表明", "众所周知"]

# 连接词：路标/转折/因果/递进类。密度高且与套话共现时才值得警惕，
# 单独高可能只是论证严密，所以风险分里只算超出参照带的部份。
CONNECTORS = ["首先", "其次", "再次", "最后", "此外", "另外", "同时", "而且", "并且",
              "以及", "或者", "然而", "但是", "不过", "因此", "所以", "由于", "因为",
              "于是", "进而", "从而", "如果", "虽然", "尽管", "一方面", "另一方面",
              "总之", "综上", "由此", "可见", "换言之", "也就是说", "具体而言",
              "与此同时", "在此基础上", "基于此", "鉴于此", "不仅", "而且还"]

# 抽象动词：只表态不落动作的那类。密度高说明句子在喊口号、没写谁做了什么。
ABSTRACT_VERBS = ["促进", "推动", "提升", "提高", "加强", "完善", "优化", "实现",
                  "构建", "形成", "发挥", "体现", "反映", "表明", "彰显", "助力",
                  "赋能", "打造", "引领", "深化", "强化", "健全", "营造", "激发",
                  "释放", "凸显", "呈现", "展现", "诠释", "承载", "蕴含"]

# 具体性锚点（代理指标）：数字、百分比、年份、量词单位、引文编号。
# 只数"有没有落到可核对的东西上"，不判断数字对不对；数字保真另有校验脚本。
_UNIT_RE = re.compile(
    r"\d+(?:\.\d+)?\s*(?:%|％|元|万元|亿元|人|次|个|项|类|种|年|月|日|天|小时|分钟|"
    r"岁|倍|分|平方米|公里|千米|米|厘米|毫米|千克|克|吨|升|毫升|家|所|台|件|户|"
    r"名|位|组|批|轮|届|版|章|节|条|款)")
_NUMBER_RE = re.compile(r"\d+(?:\.\d+)?%?")
_CITATION_RE = re.compile(r"\[\d+(?:[-,，]\d+)*\]")
_YEAR_RE = re.compile(r"(?:19|20)\d{2}\s*年")


def _count_terms(text, terms):
    """最长优先、不重叠计数，避免「此外」与子串重复计。"""
    counts = Counter()
    i = 0
    ordered = sorted(set(terms), key=len, reverse=True)
    while i < len(text):
        for term in ordered:
            if text.startswith(term, i):
                counts[term] += 1
                i += len(term)
                break
        else:
            i += 1
    return counts


def _density(count, chars):
    """每千字密度。chars 为 0 时返回 0，不抛除零。"""
    return round(count / chars * 1000, 2) if chars else 0.0


def _cv(values):
    if len(values) < 2 or not statistics.mean(values):
        return 0.0
    return round(statistics.pstdev(values) / statistics.mean(values), 3)


def _sentences(text):
    return [s.strip() for s in re.split(r"[。！？；\n]+", text) if len(s.strip()) > 2]


def _paragraphs(text):
    paras = [p.strip() for p in re.split(r"\n\s*\n|\n", text) if len(p.strip()) > 2]
    return paras


def _sentence_initials(sents):
    """句首分布：每句开头两个有效字符（跳过引号、括号、编号）。"""
    initials = []
    for s in sents:
        cleaned = re.sub(r"^[\s\"'“”‘’（(【\[]*(?:\d+[.、）)]\s*)?", "", s)
        if cleaned[:1].isdigit():
            initials.append("数字开头")
            continue
        head = re.findall(r"[一-鿿A-Za-z]", cleaned)[:2]
        if head:
            initials.append("".join(head))
    counter = Counter(initials)
    total = len(initials)
    top = counter.most_common(5)
    max_share = round(top[0][1] / total, 3) if total and top else 0.0
    entropy = 0.0
    if total:
        entropy = round(-sum((c / total) * math.log2(c / total)
                             for c in counter.values()), 3)
    return {
        "total": total,
        "unique": len(counter),
        "unique_ratio": round(len(counter) / total, 3) if total else 0.0,
        "max_share": max_share,
        "entropy_bits": entropy,
        "top": [{"initial": k, "count": v} for k, v in top],
    }


def _ttr(text):
    """TTR（类符/形符比）：汉字逐字计、英文单词与数字串整体计。

    无分词库时的近似口径，短文本天然偏高，只在同量级文本间横向参照。
    """
    tokens = re.findall(r"[一-鿿]|[A-Za-z]+|\d+(?:\.\d+)?", text)
    tokens = [t.lower() for t in tokens]
    types = len(set(tokens))
    return {
        "tokens": len(tokens),
        "types": types,
        "ttr": round(types / len(tokens), 3) if tokens else 0.0,
    }


def _ngram_self_similarity(text, n=4):
    """字符 n-gram 自相似：重复 n-gram 占全部 n-gram 的比例。

    只报计数不回显具体片段，避免把原文内容抄进日志。
    """
    seq = "".join(re.findall(r"[一-鿿A-Za-z0-9]", text)).lower()
    if len(seq) < n:
        return {"n": n, "total": 0, "unique": 0, "repeat_ratio": 0.0,
                "repeated_instances": 0}
    grams = [seq[i:i + n] for i in range(len(seq) - n + 1)]
    counter = Counter(grams)
    repeated = sum(c - 1 for c in counter.values() if c > 1)
    return {
        "n": n,
        "total": len(grams),
        "unique": len(counter),
        "repeat_ratio": round(repeated / len(grams), 3) if grams else 0.0,
        "repeated_instances": repeated,
    }


def _specificity(text):
    citations = len(_CITATION_RE.findall(text))
    body = _CITATION_RE.sub("", text)
    numbers = len(_NUMBER_RE.findall(body))
    units = len(_UNIT_RE.findall(body))
    years = len(_YEAR_RE.findall(body))
    # 锚点总数：数字本身计 1，带单位/年份/引文再各加权 1，表示落得更实。
    anchors = numbers + units + years + citations
    return {
        "numbers": numbers,
        "number_with_unit": units,
        "years": years,
        "citations": citations,
        "anchors": anchors,
    }


def _risk(metrics):
    """内部启发式风险分（0–100）与分项贡献。权重写死、全部摊开。

    这不是平台分数：参照带与权重是本包经验值，只用来排序定位先改哪段、
    哪类毛病最重。样本太小（句数/段数/字数不够）时相应分项不计分，
    并在 caveats 里说明，不拿小样本的噪声当信号。
    """
    signals = []

    def add(name, value, contribution, note):
        signals.append({"signal": name, "value": value,
                        "contribution": round(min(max(contribution, 0.0), 100.0), 1),
                        "note": note})

    chars = metrics["chars"]
    add("套话密度", metrics["stock_density_per_1000"],
        min(15.0, metrics["stock_density_per_1000"] * 3.0),
        "套话路标每千字出现次数，越密越像模板收束")
    add("连接词密度", metrics["connector_density_per_1000"],
        min(10.0, max(0.0, metrics["connector_density_per_1000"] - 8.0) * 0.8),
        "每千字连接词，参照带 8 以内不计分，超出部份计分")
    add("抽象动词密度", metrics["abstract_verb_density_per_1000"],
        min(10.0, max(0.0, metrics["abstract_verb_density_per_1000"] - 6.0) * 0.7),
        "每千字抽象动词，参照带 6 以内不计分，只表态不落动作才计")
    spec = metrics["specificity_density_per_1000"]
    add("具体性不足", spec,
        (min(10.0, (3.0 - spec) / 3.0 * 10.0) if chars >= 300 and spec < 3.0 else 0.0),
        "每千字具体锚点（数字/单位/年份/引文），低于 3 且文本够长才计分")
    cv = metrics["sentence_len_cv"]
    add("句长过于整齐", cv,
        (min(12.0, (0.25 - cv) / 0.25 * 12.0)
         if metrics["sentences"] >= 5 and cv < 0.25 else 0.0),
        "句长变异系数低于 0.25 且句数够多，说明长短句没拉开")
    ratio = metrics["comma_period_ratio"]
    add("逗句比过高", ratio,
        min(6.0, max(0.0, ratio - 4.0) * 2.0),
        "逗号/句号比超过 4，一逗到底的长串句偏多")
    add("顿号密度", metrics["dunhao_density_per_1000"],
        min(6.0, max(0.0, metrics["dunhao_density_per_1000"] - 6.0) * 0.8),
        "每千字顿号，参照带 6 以内不计分，超出多为并列堆叠")
    repeat = metrics["ngram_self_similarity"]["repeat_ratio"]
    add("n-gram自相似", repeat,
        min(13.0, max(0.0, repeat - 0.08) * 60.0),
        "字符 4-gram 重复比例超过 0.08，同一说法在段内反复出现")
    share = metrics["sentence_initial"]["max_share"]
    add("句首过于集中", share,
        (min(8.0, max(0.0, share - 0.30) * 20.0)
         if metrics["sentence_initial"]["total"] >= 5 else 0.0),
        "最常见句首占比超过三成且句数够多，切入方式雷同")
    para_cv = metrics["paragraph_len_cv"]
    add("段长过于整齐", para_cv,
        (min(5.0, (0.20 - para_cv) / 0.20 * 5.0)
         if metrics["paragraphs"] >= 4 and para_cv < 0.20 else 0.0),
        "段长变异系数低于 0.20 且段数够多，段落像一个模子切的")
    ttr = metrics["ttr"]["ttr"]
    add("用词重复(TTR偏低)", ttr,
        (min(5.0, (0.35 - ttr) / 0.35 * 5.0)
         if metrics["ttr"]["tokens"] >= 500 and ttr < 0.35 else 0.0),
        "TTR 低于 0.35 且样本够大，用词在原地打转")

    score = round(min(100.0, sum(s["contribution"] for s in signals)), 1)
    signals.sort(key=lambda s: s["contribution"], reverse=True)
    strongest = signals[0] if signals and signals[0]["contribution"] > 0 else None
    level = "高" if score >= 50 else ("中" if score >= 25 else "低")
    return score, level, signals, strongest


def audit(text, ngram=4):
    sents = _sentences(text)
    lens = [len(s) for s in sents] or [0]
    paras = _paragraphs(text)
    para_lens = [len(p) for p in paras]
    commas = text.count("，") + text.count(",")
    periods = max(sum(text.count(c) for c in "。！？；"), 1)
    chars = len(text)
    stock = _count_terms(text, STOCK)
    connectors = _count_terms(text, CONNECTORS)
    abstract = _count_terms(text, ABSTRACT_VERBS)
    specificity = _specificity(text)
    dunhao = text.count("、")

    metrics = {
        "sentences": len(sents),
        "avg_sentence_len": round(statistics.mean(lens), 1),
        "sentence_len_cv": _cv(lens),
        "comma_period_ratio": round(commas / periods, 2),
        "stock_phrases": dict(stock),
        "stock_total": sum(stock.values()),
        "stock_density_per_1000": _density(sum(stock.values()), chars),
        "dash_count": text.count("——"),
        "chars": chars,
        "connector_total": sum(connectors.values()),
        "connector_density_per_1000": _density(sum(connectors.values()), chars),
        "connectors": dict(connectors.most_common(10)),
        "abstract_verb_total": sum(abstract.values()),
        "abstract_verb_density_per_1000": _density(sum(abstract.values()), chars),
        "abstract_verbs": dict(abstract.most_common(10)),
        "specificity": specificity,
        "specificity_density_per_1000": _density(specificity["anchors"], chars),
        "ttr": _ttr(text),
        "sentence_initial": _sentence_initials(sents),
        "paragraphs": len(paras),
        "avg_paragraph_len": round(statistics.mean(para_lens), 1) if para_lens else 0.0,
        "paragraph_len_cv": _cv(para_lens),
        "dunhao_count": dunhao,
        "dunhao_density_per_1000": _density(dunhao, chars),
        "ngram_self_similarity": _ngram_self_similarity(text, n=ngram),
    }
    score, level, signals, strongest = _risk(metrics)
    caveats = [
        "指标只作参照、不作优化目标：刷数值不等于过检测，改法仍按分支规则与禁改清单走",
        "风险分是本脚本内部启发式汇总，不是知网/维普分数，不预测标红结果",
        "词表（连接词/抽象动词）与具体性锚点都是代理指标，术语密集或数据密集的段落会天然偏离参照带",
    ]
    if chars < 300:
        caveats.append("文本不足 300 字，密度类指标噪声大，只看方向不看绝对值")
    if len(sents) < 5:
        caveats.append("句数不足 5，句长变异与句首分布未计入风险分")
    if len(paras) < 4:
        caveats.append("段数不足 4，段长变异未计入风险分")
    if metrics["ttr"]["tokens"] < 500:
        caveats.append("形符不足 500，TTR 未计入风险分，短文本 TTR 天然偏高")
    metrics["risk_score"] = score
    metrics["risk_level"] = level
    metrics["risk_signals"] = signals
    metrics["strongest_signal"] = strongest
    metrics["caveats"] = caveats
    metrics["note"] = ("指标只参照、不作目标；风险分仅供内部排序定位，"
                       "不是平台分数或合格线。")
    return metrics


def read_text(path):
    """读 txt/md：utf-8（含 BOM）优先，失败 fallback GBK(gb18030)。

    不能用 errors="ignore" 静默吞字：GBK 文件会被吃掉大半，
    套话计数与句长全错还报 exit 0。两种编码都解不了就明确报错。
    """
    try:
        data = Path(path).read_bytes()
    except OSError as e:
        print(f"错误：文件读不了：{path}（{e}）", file=sys.stderr)
        raise SystemExit(2)
    for enc in ("utf-8-sig", "gb18030"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    print(f"错误：文件不是 utf-8/GBK 编码的文本，无法体检：{path}",
          file=sys.stderr)
    raise SystemExit(2)


def main():
    ap = argparse.ArgumentParser(
        description="风格量化体检（指标只作参照、不作优化目标；"
                    "风险分是内部启发式汇总，不是平台分数）")
    ap.add_argument("file")
    ap.add_argument("--compare", help="改后文件，与原文件对比")
    ap.add_argument("--ngram", type=int, default=4,
                    help="n-gram 自相似的 n（默认 4，范围 2–12）")
    a = ap.parse_args()
    if not 2 <= a.ngram <= 12:
        ap.error("--ngram 必须是 2–12 之间的整数")
    # 先校验存在性与后缀（主文件与 --compare 都查），不合格直接报错，不输出 JSON
    errors = []
    for label, p in [("主文件", a.file)] + ([("--compare 文件", a.compare)] if a.compare else []):
        if not Path(p).is_file():
            errors.append(f"错误：{label}不存在：{p}")
        if Path(p).suffix.lower() not in {".txt", ".md"}:
            errors.append(f"错误：{label}只支持 txt/md，docx 请先复制段落存成 txt：{p}")
    if errors:
        for e in errors:
            print(e, file=sys.stderr)
        return 2
    before = audit(read_text(a.file), ngram=a.ngram)
    out = {"before": before}
    if a.compare:
        after = audit(read_text(a.compare), ngram=a.ngram)
        out["after"] = after
        out["delta"] = {
            "risk_score": round(after["risk_score"] - before["risk_score"], 1),
            "stock_density_per_1000": round(
                after["stock_density_per_1000"] - before["stock_density_per_1000"], 2),
            "sentence_len_cv": round(
                after["sentence_len_cv"] - before["sentence_len_cv"], 3),
            "note": "差值只作参照：风险分下降不等于检测能过，上升先看最强信号再决定是否退回",
        }
    print(json.dumps(out, ensure_ascii=False, indent=2))
    # 语体门禁：套话密度不升、句长变异不明显下降。
    # 新指标与风险分只报告不单独拦门，避免把参照指标变成优化目标。
    if a.compare:
        bd = before["stock_total"] / max(before["chars"], 1)
        ad = out["after"]["stock_total"] / max(out["after"]["chars"], 1)
        if ad > bd:
            print("WARN: 套话密度上升，退回重改", file=sys.stderr)
            return 1
        if out["after"]["sentence_len_cv"] < before["sentence_len_cv"] * 0.8:
            print("WARN: 句长变异明显下降，长短句交替不足", file=sys.stderr)
            return 1
        if out["after"]["risk_score"] > before["risk_score"] + 15:
            print("WARN: 内部风险分明显上升，先看 after.strongest_signal 再决定是否退回"
                  "（风险分不是平台分数）", file=sys.stderr)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
