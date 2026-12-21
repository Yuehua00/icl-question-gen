# -*- coding: utf-8 -*-
"""
從 Hugging Face 的任務一訓練資料（課文生成）取出課文，篩選 TBCL 等級，存成 CSV，
給 run_icl.py --texts 使用。

資料來源：ai-mp/Edu-TAIDE-IT-Data 的 task-1-2-3-241127（約 14.6 萬筆，parquet 約 76MB）
欄位：messages（role/content）、source、metadata
其中任務一（課文生成）來自 TAIDE-EDU/it-task-1-enhanced-by-scorer（經 Scorer 篩選過的課文），
user prompt 開頭有 <|task-1-indicator|>。
（需要先 hf auth login，並且帳號在 ai-mp 組織裡）

用法：
  pip install datasets
  python prepare_texts.py --out data/texts_tbcl12.csv
  python prepare_texts.py --levels 1 2 3 --out data/texts_tbcl123.csv   # 換等級
  python prepare_texts.py --local 已下載的檔案.jsonl --out data/texts.csv # 用本機檔案

輸出欄位：課文編號、TBCL等級、主題、類型、課文、原始指令
"""
import argparse
import csv
import json
import re
from collections import Counter

REPO = "ai-mp/Edu-TAIDE-IT-Data"
CONFIG = "task-1-2-3-241127"
TASK1 = "task-1-indicator"


def load_records(local=None):
    """讀入每一筆資料，回傳 list[dict]。支援 HF 資料集或本機 jsonl/json。"""
    if local:
        if local.endswith(".jsonl"):
            with open(local, encoding="utf-8") as f:
                return [json.loads(l) for l in f if l.strip()]
        with open(local, encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, list) else list(data.values())
    from datasets import load_dataset
    ds = load_dataset(REPO, CONFIG, split="train")
    return list(ds)


def to_messages(rec):
    """把一筆資料轉成 [{"role":…, "content":…}, …]；支援 messages／conversations／instruction+output。"""
    for key in ("messages", "conversations"):
        if key in rec and rec[key]:
            msgs = rec[key]
            if isinstance(msgs, str):
                msgs = json.loads(msgs)
            out = []
            for m in msgs:
                role = m.get("role") or m.get("from")
                content = m.get("content") or m.get("value") or ""
                role = {"human": "user", "gpt": "assistant"}.get(role, role)
                out.append({"role": role, "content": content})
            return out
    if "instruction" in rec and "output" in rec:
        user = rec["instruction"] + (("\n" + rec["input"]) if rec.get("input") else "")
        return [{"role": "user", "content": user}, {"role": "assistant", "content": rec["output"]}]
    # 有些資料整筆就是 [user, assistant] 的 list
    if isinstance(rec, list):
        return rec
    return []


def parse_prompt(prompt):
    """從任務一的指令中抓出 TBCL 等級、主題、類型（指令有很多種寫法，盡量都抓）。"""
    level = re.search(r"TBCL[^0-9\n]{0,8}(\d)", prompt)
    topic = (re.search(r"主題[：:]\s*([^\n]+?)(?=\s*(?:TBCL|類型|形式|分級|難度|$|\n))", prompt)
             or re.search(r"「([^」]+)」", prompt))
    kind = re.search(r"(短文|對話)", prompt)
    return (int(level.group(1)) if level else None,
            topic.group(1).strip() if topic else "",
            kind.group(1) if kind else "")


def parse_metadata(rec):
    """metadata 欄位如果是 JSON，嘗試從中取出等級／主題／類型（找不到就回傳空值）。"""
    raw = rec.get("metadata") if isinstance(rec, dict) else None
    if not raw:
        return None, "", ""
    try:
        meta = json.loads(raw) if isinstance(raw, str) else raw
    except (ValueError, TypeError):
        return None, "", ""
    if not isinstance(meta, dict):
        return None, "", ""

    def pick(*keys):
        for k, v in meta.items():
            if any(key in str(k).lower() for key in keys) and v not in (None, ""):
                return v
        return None
    level = pick("level", "tbcl", "等級", "分級")
    try:
        level = int(re.search(r"\d", str(level)).group()) if level is not None else None
    except AttributeError:
        level = None
    topic = pick("topic", "主題") or ""
    kind = pick("type", "類型", "形式") or ""
    return level, str(topic), str(kind)


def extract_texts(records):
    texts = []
    for rec in records:
        msgs = to_messages(rec)
        for k, m in enumerate(msgs):
            if m["role"] == "user" and TASK1 in m["content"] and k + 1 < len(msgs):
                answer = msgs[k + 1]
                if answer["role"] != "assistant":
                    continue
                level, topic, kind = parse_prompt(m["content"])
                m_level, m_topic, m_kind = parse_metadata(rec)
                level = level if level is not None else m_level
                topic = topic or m_topic
                kind = kind or m_kind
                texts.append({"TBCL等級": level, "主題": topic, "類型": kind,
                              "課文": answer["content"].strip(), "原始指令": m["content"].strip()})
    return texts


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default="data/texts_tbcl12.csv")
    ap.add_argument("--levels", type=int, nargs="+", default=[1, 2], help="要保留的 TBCL 等級（預設 1 2）")
    ap.add_argument("--local", help="改用本機的 jsonl/json 檔案")
    ap.add_argument("--max-chars", type=int, default=0, help="課文最長幾個字（0＝不限制）")
    ap.add_argument("--min-chars", type=int, default=0, help="課文最短幾個字（0＝不限制）")
    ap.add_argument("--require-topic", action="store_true", help="去掉沒有主題的課文")
    args = ap.parse_args()

    records = load_records(args.local)
    texts = extract_texts(records)
    # 印一筆任務一資料的 metadata，方便確認裡面有哪些欄位
    for rec in records:
        msgs = to_messages(rec)
        if msgs and TASK1 in msgs[0].get("content", ""):
            print("任務一資料的 source／metadata 範例：", rec.get("source"), "|", str(rec.get("metadata"))[:300])
            break
    print(f"任務一資料共 {len(texts)} 篇課文")
    print("各等級篇數：", dict(sorted(Counter(t["TBCL等級"] for t in texts).items(), key=lambda x: str(x[0]))))

    keep = [t for t in texts if t["TBCL等級"] in args.levels]
    # 去掉完全一樣的課文，再編號（之後的篩選不會改變編號，方便跟之前的結果對照）
    seen, uniq = set(), []
    for t in keep:
        if t["課文"] not in seen:
            seen.add(t["課文"])
            uniq.append(t)
    for i, t in enumerate(uniq, 1):
        t["課文編號"] = i
    before = len(uniq)
    if args.min_chars:
        uniq = [t for t in uniq if len(t["課文"]) >= args.min_chars]
    if args.max_chars:
        uniq = [t for t in uniq if len(t["課文"]) <= args.max_chars]
    if args.require_topic:
        uniq = [t for t in uniq if str(t.get("主題") or "").strip() not in ("", "None")]
    if len(uniq) != before:
        print(f"依長度／主題篩選：{before} → {len(uniq)} 篇")

    with open(args.out, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=["課文編號", "TBCL等級", "主題", "類型", "課文", "原始指令"])
        w.writeheader()
        w.writerows(uniq)

    print(f"篩選 TBCL {args.levels} 級後，共 {len(uniq)} 篇（已去除重複），存在 {args.out}")
    print("類型：", dict(Counter(t["類型"] for t in uniq)))
    print("主題（前 15 個）：", Counter(t["主題"] for t in uniq).most_common(15))
    if uniq:
        lens = sorted(len(t["課文"]) for t in uniq)
        print(f"課文長度：最短 {lens[0]} 字、中位數 {lens[len(lens)//2]} 字、最長 {lens[-1]} 字")


if __name__ == "__main__":
    main()