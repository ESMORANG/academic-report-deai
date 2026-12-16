#!/usr/bin/env python3
"""本地离线中文神经网络 AIGC 逐段检测脚本（跨平台、无硬编码设备路径）。"""
from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path

DEFAULT_REPO = "yuchuantian/AIGC_detector_zhv3"
DEFAULT_CACHE_DIR = Path.home() / ".cache" / "aigc-deai" / "models"


def load_paragraphs(path: Path) -> list[str]:
    if path.suffix.lower() == ".docx":
        from docx import Document
        doc = Document(str(path))
        paras = []
        for p in doc.paragraphs:
            s = p.text.strip()
            if len(s) >= 40 and not s.startswith(("图", "表", "[", "摘要", "关键词")):
                paras.append(s)
        return paras

    lines = path.read_text(encoding="utf-8").splitlines()
    paras = []
    for line in lines:
        s = line.strip()
        if not s or s.startswith(("@", "#", "!")):
            continue
        paras.append(s)
    return paras


def score_paragraphs(repo: str, cache_dir: Path, paras: list[str], device: str, allow_download: bool) -> list[float]:
    import torch
    from transformers import AutoModelForSequenceClassification, AutoTokenizer

    local_only = not allow_download
    tok = AutoTokenizer.from_pretrained(repo, cache_dir=str(cache_dir), local_files_only=local_only)
    mdl = AutoModelForSequenceClassification.from_pretrained(
        repo, cache_dir=str(cache_dir), local_files_only=local_only
    ).to(device)
    mdl.eval()

    id2label = getattr(mdl.config, "id2label", {}) or {}
    ai_idx = 1
    for k, v in id2label.items():
        low = str(v).lower()
        if any(x in low for x in ("ai", "gpt", "machine", "1")) and "human" not in low:
            ai_idx = int(k)

    scores = []
    for p in paras:
        enc = tok(p[:500], truncation=True, max_length=512, return_tensors="pt").to(device)
        with torch.no_grad():
            prob = torch.softmax(mdl(**enc).logits, dim=1)[0, ai_idx].item()
        scores.append(prob)
    return scores


def main():
    parser = argparse.ArgumentParser(description="离线中文 AIGC 神经网络逐段检测")
    parser.add_argument("target", help="待检测文件路径（.md / .txt / .docx）")
    parser.add_argument("--repo", default=DEFAULT_REPO, help="HuggingFace 模型仓库名")
    parser.add_argument(
        "--cache-dir",
        default=os.environ.get("AIGC_MODEL_DIR", str(DEFAULT_CACHE_DIR)),
        help="本地模型缓存目录（默认 ~/.cache/aigc-deai/models 或环境变量 AIGC_MODEL_DIR）",
    )
    parser.add_argument("--device", default="cpu", choices=["cpu", "cuda", "mps"], help="推理设备，默认 cpu 最稳妥")
    parser.add_argument("--download", action="store_true", help="本地无缓存时允许从 HuggingFace 自动下载")
    args = parser.parse_args()

    target = Path(args.target)
    if not target.exists():
        print(f"错误: 文件不存在 -> {target}")
        sys.exit(1)

    cache_dir = Path(args.cache_dir).expanduser()
    cache_dir.mkdir(parents=True, exist_ok=True)
    paras = load_paragraphs(target)
    if not paras:
        print("错误: 未提取到有效正文段落")
        sys.exit(1)

    print(f"检测文件: {target.name} | 段落数: {len(paras)} | 设备: {args.device}")
    print(f"模型仓库: {args.repo} | 缓存目录: {cache_dir}\n")

    try:
        scores = score_paragraphs(args.repo, cache_dir, paras, args.device, args.download)
    except Exception as exc:
        print(f"加载或推理失败: {exc}")
        if not args.download:
            print("提示: 若首次在新设备运行且尚无本地模型缓存，请追加 --download 参数下载一次。")
        sys.exit(1)

    avg = sum(scores) / len(scores)
    high = sum(1 for s in scores if s >= 0.5)
    print(f"=> 全文平均 AI 概率: {avg*100:.1f}% | 判 AI 段落 (>=50%): {high}/{len(paras)}\n")
    print("=== 逐段得分明细 ===")
    for i, (p, s) in enumerate(zip(paras, scores), 1):
        pct = s * 100
        flag = "🔴" if pct >= 70 else ("🟡" if pct >= 40 else "🟢")
        print(f"P{i:02d} {flag} {pct:5.1f}% | ({len(p)}字) {p[:42]}...")


if __name__ == "__main__":
    main()
