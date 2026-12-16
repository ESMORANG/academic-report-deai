#!/usr/bin/env python3
"""中文学术报告一键形态、字数、引用与降AIGC规则体检脚本（仅依赖Python标准库，.docx需python-docx）。"""
from __future__ import annotations

import math
import re
import sys
from pathlib import Path

BANNED_AI = [
    "由此可见", "综上所述", "总而言之", "不可否认", "值得注意的是", "不仅如此",
    "此外", "进一步", "赋能", "抓手", "闭环", "生态", "范式", "重构", "迭代",
    "赛道", "显著", "亟待", "夯实", "立足当下", "可执行性", "发挥着积极作用",
    "不仅在于", "尚停留在", "以……为重点", "力争完成",
]
SLANG_WORDS = [
    "套路", "底料", "脖子", "一顿一顿", "咬住", "往下挖", "挨一脚", "刷好看",
    "整套活", "做明白", "摆平", "框框", "扣血", "盯紧", "翻车", "卡壳", "卡点",
    "手艺", "顶替掉", "垫在", "硬切", "挂一个", "兜底", "啃",
]
TEMPLATE_PATTERNS = [
    r"不是.{1,15}，而是",
    r"一方面.{2,30}另一方面",
    r"进行[\u4e00-\u9fff]{2}(?:分析|探讨|研究|管理|评估|优化|处理)",
    r"对于.{2,15}而言，.{2,15}是一项",
]
RED_WORDS = ["，", "。", "、", "与", "在", "让", "我", "—", "里", "把", "着"]
GREEN_WORDS = ["和", "年", "的", "就", "发展", "《", "》", "有", "）", "“", "目前"]


def load_file(path: Path):
    if path.suffix.lower() == ".docx":
        from docx import Document
        doc = Document(str(path))
        paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
        return "\n".join(paras), paras, {}, [], []

    raw = path.read_text(encoding="utf-8")
    lines = raw.splitlines()
    all_scored = []
    body_paras = []
    chapters = {}
    cur_ch = "(无章节)"
    refs_defined = []
    fig_count = 0
    abstract_text = ""

    for line in lines:
        s = line.strip()
        if not s:
            continue
        if s.startswith("@REF "):
            key = s[5:].split("|", 1)[0].strip()
            refs_defined.append(key)
            continue
        if s.startswith("@"):
            parts = s.split(" ", 1)
            k = parts[0][1:].upper()
            v = parts[1].strip() if len(parts) > 1 else ""
            if k == "ABSTRACT":
                abstract_text = v
            if k in ("TITLE", "SUBTITLE", "ABSTRACT", "KEYWORDS"):
                all_scored.append(v)
            continue
        if s.startswith("!["):
            fig_count += 1
            m = re.match(r"!\[(.*?)\]\(.*?\)", s)
            if m:
                all_scored.append("图X " + m.group(1))
            continue
        if s.startswith("# "):
            cur_ch = s
            chapters.setdefault(cur_ch, 0)
            all_scored.append(s[2:].strip())
            continue
        if s.startswith("## "):
            all_scored.append(s[3:].strip())
            continue
        all_scored.append(s)
        body_paras.append(s)
        clean_cn = re.sub(r"\[@[a-zA-Z0-9_,\s@]+\]", "", s)
        chapters[cur_ch] = chapters.get(cur_ch, 0) + len(re.findall(r"[\u4e00-\u9fff]", clean_cn))

    meta_info = {
        "chapters": chapters,
        "abstract_cn": len(re.findall(r"[\u4e00-\u9fff]", abstract_text)),
        "fig_count": fig_count,
        "refs_defined": refs_defined,
    }
    return "\n".join(all_scored), body_paras, meta_info, refs_defined, lines


def main():
    if len(sys.argv) < 2:
        print("用法: python check_text_metrics.py <正文.md|正文.txt|正文.docx>")
        sys.exit(1)

    target = Path(sys.argv[1])
    if not target.exists():
        print(f"错误: 文件不存在 -> {target}")
        sys.exit(1)

    full_raw, body_paras, meta, refs_defined, _ = load_file(target)
    body_raw = "\n".join(body_paras)

    # 引用统计
    cited_keys = re.findall(r"@([a-zA-Z0-9_]+)", body_raw)
    cited_set = set(cited_keys)
    uncited = [k for k in refs_defined if k not in cited_set]

    full_clean = re.sub(r"\[@[a-zA-Z0-9_,\s@]+\]", "[1]", full_raw)
    body_clean = re.sub(r"\[@[a-zA-Z0-9_,\s@]+\]", "[1]", body_raw)

    total_chars = len(body_clean)
    cn_chars = len(re.findall(r"[\u4e00-\u9fff]", body_clean))
    spaces = body_clean.count(" ")
    cjk_ascii_sp = re.findall(r"[\u4e00-\u9fff] [A-Za-z0-9]|[A-Za-z0-9] [\u4e00-\u9fff]", body_clean)
    cjk_cjk_sp = re.findall(r"[\u4e00-\u9fff] [\u4e00-\u9fff]", body_clean)

    sents = [x.strip() for x in re.split(r"[。！？!?]", body_clean) if x.strip()]
    sent_lens = [len(x) for x in sents]
    avg_len = sum(sent_lens) / max(len(sent_lens), 1)
    std_len = math.sqrt(sum((x - avg_len) ** 2 for x in sent_lens) / max(len(sent_lens), 1))
    cv = std_len / avg_len if avg_len > 0 else 0
    max_len = max(sent_lens) if sent_lens else 0
    long_sents = [(len(x), x) for x in sents if len(x) > 80]

    puncts = re.findall(r"[，。、；：！？（）《》“”‘’—…,.!?;:()\[\]]", body_clean)
    periods = body_clean.count("。")
    commas = body_clean.count("，")
    dashes = full_clean.count("—")

    ai_hits = {w: full_clean.count(w) for w in BANNED_AI if full_clean.count(w) > 0}
    slang_hits = {w: full_clean.count(w) for w in SLANG_WORDS if full_clean.count(w) > 0}
    tpl_hits = []
    for pat in TEMPLATE_PATTERNS:
        tpl_hits.extend(re.findall(pat, body_clean))

    print("=" * 60)
    print(f"  学术报告四合一体检报告 | 文件: {target.name}")
    print("=" * 60)
    if meta.get("chapters"):
        print("\n[1] 篇幅与结构")
        for ch, cnt in meta["chapters"].items():
            print(f"    {ch}: {cnt} 字")
        print(f"    正文纯汉字合计: {cn_chars} 字 | 摘要纯汉字: {meta['abstract_cn']} 字")
        print(f"    附图数: {meta['fig_count']} 幅 | 定义文献: {len(refs_defined)} 篇 | 正文实引: {len(cited_keys)} 次 (覆盖 {len(cited_set)} 篇)")
        if uncited:
            print(f"    [WARN] 未被正文引用的文献: {uncited}")
    else:
        print(f"\n[1] 篇幅: 正文段落 {len(body_paras)} 段 | 纯汉字 {cn_chars} 字 | 总字符 {total_chars}")

    print("\n[2] 形态与句长节奏（对标真实中文学术样本）")
    print(f"    段落数: {len(body_paras)} | 段均字符: {total_chars/max(len(body_paras),1):.1f} (建议 180-250)")
    print(f"    半角空格: {spaces} ({spaces/max(total_chars,1)*100:.3f}%) | 中英/中数间半角空格: {len(cjk_ascii_sp)} (目标 0) | 中中间空格: {len(cjk_cjk_sp)}")
    if cjk_ascii_sp:
        print(f"      示例: {cjk_ascii_sp[:10]}")
    print(f"    句子数: {len(sents)} | 平均句长: {avg_len:.1f} 字 (建议 38-48) | 变异系数CV: {cv:.3f} | 最长句: {max_len} 字")
    print(f"    句号占比: {periods/max(total_chars,1)*100:.2f}% (目标 >=2.0%) | 标点占比: {len(puncts)/max(total_chars,1)*100:.2f}% | 逗号/句号比: {commas/max(periods,1):.2f}")
    print(f"    长破折号总数(含标题/图题): {dashes} (目标 0)")
    if long_sents:
        print(f"    超过80字的句子 ({len(long_sents)} 句):")
        for l, s in sorted(long_sents, reverse=True)[:5]:
            print(f"      [{l}字] {s[:75]}{'...' if len(s) > 75 else ''}")

    print("\n[3] 词频平衡（含标题与图题）")
    print("    偏高危词:", "  ".join(f"{w}:{full_clean.count(w)}" for w in RED_WORDS))
    print("    偏人类词:", "  ".join(f"{w}:{full_clean.count(w)}" for w in GREEN_WORDS))

    print("\n[4] 双禁区红线扫描")
    print(f"    AI八股禁词: {ai_hits if ai_hits else '0 处 (PASS)'}")
    print(f"    模板句式  : {tpl_hits if tpl_hits else '0 处 (PASS)'}")
    print(f"    网文俚语  : {slang_hits if slang_hits else '0 处 (PASS)'}")

    issues = []
    if len(cjk_ascii_sp) > 0:
        issues.append(f"存在 {len(cjk_ascii_sp)} 处中英/中数间半角空格")
    if dashes > 0:
        issues.append(f"存在 {dashes} 处长破折号")
    if ai_hits:
        issues.append(f"命中 AI 八股禁词 {list(ai_hits.keys())}")
    if slang_hits:
        issues.append(f"命中网文俚语 {list(slang_hits.keys())}")
    if uncited:
        issues.append(f"存在未引用文献 {uncited}")

    print("\n" + "=" * 60)
    if not issues:
        print("  综合体检结论: PASS（硬性红线全部通过）")
    else:
        print("  综合体检结论: WARN（建议先修复以下问题再送检）")
        for it in issues:
            print(f"    - {it}")
    print("=" * 60)


if __name__ == "__main__":
    main()
