# -*- coding: utf-8 -*-
"""
用原模型 task-4（閱讀測驗）的三輪對話格式，測試 ai-mp/gemma4-26B-A4B-it-task1234-v3 的出題品質，
當作 run_icl.py 的對照組（baseline）。

兩種模式（--modes）：
  generate：原模型的標準流程。課文當 [前置文章]，模型先「另寫一篇新文章」，再對新文章出題。
  given   ：直接把你的課文當成【文章】（不讓模型先寫），再出題。最接近你現在 ICL 的設定。

三輪對話（每一輪只做一件事，跟訓練資料一致，沒有 system、沒有 task indicator）：
  第 1 輪  寫【文章】（given 模式略過，直接塞課文）
  第 2 輪  出選擇題＋參考答案
  第 3 輪  判斷題目類別＋參考解析

用法（放在 run_icl.py 同一個資料夾；--texts 用 prepare_texts.py 產生的 CSV）：
  python run_reading_baseline.py --texts texts.csv --dry-run          # 只印 prompt，不載模型
  python run_reading_baseline.py --texts texts.csv --out reading_baseline.csv
  python run_reading_baseline.py --texts texts.csv --modes given --limit 5
"""
import argparse
import csv
import difflib
import json
import re
from types import SimpleNamespace

# ---------- prompt 模板（逐字取自 ai-mp/task4_reading_* 訓練資料） ----------
TURN1_WITH_PRE = ("請思考讀者學習完以下[前置文章]後的出題方向，並以「{genre}」文本的寫法，"
                  "撰寫一篇閱讀測驗「TOCFL {level}」級裡的【文章】。\n\n[前置文章]\n{content}")
TURN1_NO_PRE = "請以「{genre}」文本的寫法，撰寫一篇閱讀測驗「TOCFL {level}」級裡的【文章】。"
TURN2 = ("請根據以上【文章】出數題選擇題，每題需提供題號、題目描述、四個選項、其中只有一個正確答案，"
         "將數題選擇題放至【題目】下方，數題參考答案放至【參考答案】後方。")
TURN3 = ("請根據以下題目類別定義判斷每題題目屬於哪種題目類別，數題題目類別依序放至【題目類別】後方。\n"
         "題目類型分為[細節抓取]、[主旨判斷]、[詞語句意]、[語境理解]:\n"
         "    [細節抓取]：要求讀者直接從文本中找到明確訊息，通常答案在文中有清楚線索。\n"
         "    [主旨判斷]：考驗讀者能否掌握文章的核心重點或整體意圖，而不是某一句的資訊。\n"
         "    [詞語句意]：針對文中某個詞語、句子或段落的字面意義進行釐清，重點在「它是什麼意思」。\n"
         "    [語境理解]：著重於從上下文推敲作者舉例、用語或段落背後的用意，重點在「為什麼要這樣說／這個例子是要說明什麼」。\n"
         "除此之外，請撰寫每題答案的參考解析，將數題參考解析依題號放至【參考解析】下方。")

VALID_TYPES = {"細節抓取", "主旨判斷", "詞語句意", "語境理解"}
GENRES = ["記敘文", "說明文", "議論文", "抒情文"]
LEVELS = ["入門基礎", "進階高階", "流利精通"]  # 你的 A2／TBCL 1～2 級 ≈ 入門基礎


def load_texts(path):
    """讀 prepare_texts.py 產生的 CSV（欄位：課文編號、主題、課文）。"""
    with open(path, encoding="utf-8-sig") as f:
        rows = [r for r in csv.DictReader(f) if (r.get("課文") or "").strip()]
    if not rows:
        raise SystemExit(f"{path} 裡沒有課文")
    return rows


def turn1_messages(mode, text, genre, level, token=""):
    if mode == "generate":
        u1 = TURN1_WITH_PRE.format(genre=genre, level=level, content=text.strip())
    else:  # given：用「不含前置文章」的問法，再把課文直接當作模型寫好的【文章】
        u1 = TURN1_NO_PRE.format(genre=genre, level=level)
    return [{"role": "user", "content": token + u1}]


# ---------- 解析與自動檢查 ----------
def parse_questions(text):
    """回傳 (題目清單, 答案清單)；題目清單每項是 {no, stem, options{A..D}}。"""
    body = text.split("【題目】", 1)[-1]
    body, _, ans_part = body.partition("【參考答案】")
    qs = []
    for blk in re.split(r"(?m)^\s*(?=\d+[\.、．]\s*)", body):
        m = re.match(r"\s*(\d+)[\.、．]\s*(.*)", blk, re.S)
        if not m:
            continue
        rest = m.group(2)
        stem = re.split(r"\n\s*[\(（][A-Da-d][\)）]", rest, 1)[0].strip()
        opts = {k.upper(): v.strip() for k, v in
                re.findall(r"[\(（]([A-Da-d])[\)）]\s*(.*?)(?=\n\s*[\(（][A-Da-d][\)）]|\Z)", rest, re.S)}
        qs.append({"no": int(m.group(1)), "stem": stem, "options": opts})
    am = re.match(r"\s*[:：]?\s*(.+)", ans_part.strip(), re.S)
    answers = [a.strip().upper() for a in re.split(r"[、，,\s]+", am.group(1).strip()) if a.strip()] if am else []
    return qs, answers


def parse_types_expl(text):
    m = re.search(r"【題目類別】\s*[:：]\s*(.+)", text)
    types = [t.strip() for t in re.split(r"[、，,]", m.group(1)) if t.strip()] if m else []
    expl = text.split("【參考解析】", 1)[-1].strip() if "【參考解析】" in text else ""
    return types, expl


def max_sim(stems, passage):
    """題幹與課文中最像的一句的相似度（越高越像直接抄課文）。"""
    sents = [s for s in re.split(r"[。！？!?\n]", passage) if s.strip()]
    if not stems or not sents:
        return ""
    return round(max(difflib.SequenceMatcher(None, st, s).ratio() for st in stems for s in sents), 3)


def check(qs, answers, types, expl, passage):
    probs = []
    if not qs:
        probs.append("解析不到題目")
    if any(len(q["options"]) != 4 or set(q["options"]) != set("ABCD") for q in qs):
        probs.append("選項不是 A～D 四個")
    if len(answers) != len(qs):
        probs.append(f"題數{len(qs)}與答案數{len(answers)}不符")
    elif any(a not in "ABCD" or len(a) != 1 for a in answers):
        probs.append("答案不是 A～D")
    if len(types) != len(qs):
        probs.append(f"題數{len(qs)}與題目類別數{len(types)}不符")
    if any(t not in VALID_TYPES for t in types):
        probs.append("題目類別不在四種內")
    if not expl:
        probs.append("缺參考解析")
    for q in qs:
        opts = list(q["options"].values())
        if len(set(opts)) < len(opts):
            probs.append(f"第{q['no']}題選項重複")
    return probs


FIELDS = ["課文編號", "課文主題", "模式", "等級", "文體", "seed", "課文", "文章",
          "題數", "題目", "參考答案", "題目類別", "參考解析", "格式問題",
          "題幹與課文最高相似度", "題幹與文章最高相似度", "答案位置", "對話"]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--texts", required=True, help="課文 CSV（prepare_texts.py 產生）")
    ap.add_argument("--out", default="reading_baseline.csv")
    ap.add_argument("--modes", nargs="+", choices=["generate", "given"], default=["generate", "given"])
    ap.add_argument("--level", choices=LEVELS, default="入門基礎", help="TOCFL 等級（預設 入門基礎）")
    ap.add_argument("--genre", choices=GENRES, default="記敘文", help="文體（預設 記敘文）")
    ap.add_argument("--limit", type=int, help="只跑前幾篇課文")
    ap.add_argument("--repeat", type=int, default=1, help="每篇課文每種模式跑幾次（不同 seed）")
    ap.add_argument("--temperature", type=float, default=0.7)
    ap.add_argument("--top-p", type=float, default=0.95)
    ap.add_argument("--max-article-tokens", type=int, default=400)
    ap.add_argument("--max-new-tokens", type=int, default=800, help="第 2、3 輪的長度上限")
    ap.add_argument("--seed", type=int, default=42)
    ap.add_argument("--task-token", default="", help="選用：加在第 1 輪 user 前面（task-4 原本沒有）")
    ap.add_argument("--dry-run", action="store_true", help="只印第一篇課文的三輪 prompt，不載模型")
    ap.add_argument("--load-4bit", action="store_true")
    args = ap.parse_args()

    texts = load_texts(args.texts)
    if args.limit:
        texts = texts[:args.limit]

    if args.dry_run:
        t = texts[0]
        for mode in args.modes:
            print(f"\n===== 模式：{mode}（課文 {t.get('課文編號', '')}）=====")
            m1 = turn1_messages(mode, t["課文"], args.genre, args.level, args.task_token)
            print(f"[user 1]\n{m1[0]['content']}\n")
            print("[assistant 1]\n" + ("（模型生成【文章】）" if mode == "generate" else f"【文章】\n{t['課文'].strip()}") + "\n")
            print(f"[user 2]\n{TURN2}\n\n[assistant 2]\n（模型生成【題目】與【參考答案】）\n")
            print(f"[user 3]\n{TURN3}\n\n[assistant 3]\n（模型生成【題目類別】與【參考解析】）")
        print(f"\n總共會跑 {len(texts) * len(args.modes) * args.repeat} 組"
              f"（每組 {3 if 'generate' in args.modes else 2}～3 次呼叫）。")
        return

    # 這兩個函式沿用 run_icl.py，確保載入方式與 chat template 設定（enable_thinking=False）相同
    from run_icl import load_model, generate
    tok, model = load_model(args.load_4bit)

    def gen(msgs, max_tokens, seed):
        ns = SimpleNamespace(max_new_tokens=max_tokens, temperature=args.temperature, top_p=args.top_p)
        return generate(tok, model, msgs, ns, seed)

    runs = [(t, mode, r) for t in texts for mode in args.modes for r in range(args.repeat)]
    with open(args.out, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=FIELDS)
        w.writeheader()
        for n_done, (t, mode, r) in enumerate(runs, 1):
            seed = args.seed + int(re.sub(r"\D", "", str(t.get("課文編號", "0"))) or 0) + 1000 * r
            msgs = turn1_messages(mode, t["課文"], args.genre, args.level, args.task_token)
            if mode == "generate":
                article = gen(msgs, args.max_article_tokens, seed)
                if not article.lstrip().startswith("【文章】"):
                    article = "【文章】\n" + article.strip()
            else:
                article = "【文章】\n" + t["課文"].strip()
            msgs.append({"role": "assistant", "content": article})
            msgs.append({"role": "user", "content": TURN2})
            out2 = gen(msgs, args.max_new_tokens, seed + 1)
            msgs.append({"role": "assistant", "content": out2})
            msgs.append({"role": "user", "content": TURN3})
            out3 = gen(msgs, args.max_new_tokens, seed + 2)
            msgs.append({"role": "assistant", "content": out3})

            passage = article.replace("【文章】", "", 1).strip()
            qs, answers = parse_questions(out2)
            types, expl = parse_types_expl(out3)
            stems = [q["stem"] for q in qs]
            probs = check(qs, answers, types, expl, passage)
            w.writerow({
                "課文編號": t.get("課文編號", ""), "課文主題": t.get("主題", ""), "模式": mode,
                "等級": args.level, "文體": args.genre, "seed": seed, "課文": t["課文"], "文章": passage,
                "題數": len(qs), "題目": out2, "參考答案": "、".join(answers),
                "題目類別": "、".join(types), "參考解析": expl, "格式問題": "、".join(probs),
                "題幹與課文最高相似度": max_sim(stems, t["課文"]),
                "題幹與文章最高相似度": max_sim(stems, passage),
                "答案位置": "".join(answers),
                "對話": json.dumps(msgs, ensure_ascii=False),
            })
            f.flush()
            print(f"[{n_done}/{len(runs)}] 課文 {t.get('課文編號', '')} {mode}: {len(qs)} 題"
                  + (f"  ⚠ {'、'.join(probs)}" if probs else ""))
    print(f"完成，結果存在 {args.out}")


if __name__ == "__main__":
    main()