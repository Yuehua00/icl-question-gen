# -*- coding: utf-8 -*-
"""
用 ai-mp/gemma4-26B-A4B-it-task1234-v3 測試 zero / one / few-shot 出題能力。

讀取範例題 Excel（工作表「範例題」，欄位：題型／題號／題目／選項／提示／參考答案），
對每個題型、每種設定生成 N 題，結果存成 CSV，並附上簡單的自動檢查欄位。

用法：
  # 先只看 prompt 長什麼樣子（不載模型）
  python run_icl.py --xlsx A2範例題.xlsx --dry-run

  # 正式跑
  python run_icl.py --xlsx A2範例題.xlsx --n 10 --out results.csv

  # 只跑某幾種題型
  python run_icl.py --xlsx A2範例題.xlsx --types 量詞填空 重組句子

  # 小實驗：在 user prompt 前面加 special token（字串請先用 tokenizer 確認）
  python run_icl.py --xlsx A2範例題.xlsx --types 選詞填空 --task-token "<task-4-2-indicator>"
"""
import argparse
import csv
import difflib
import json
import random
import re
from collections import defaultdict

import openpyxl

MODEL_ID = "ai-mp/gemma4-26B-A4B-it-task1234-v3"

# 每種題型的任務說明（zero-shot 只看得到這段，所以要寫清楚）
TYPE_DESC = {
    "選詞填空": "句子中有一個空格（______），並提供三個選項，用「／」隔開，其中只有一個正確。",
    "量詞填空": "句子中有一個或多個空格（______），要填入正確的量詞，不提供選項。"
               "題目裡不可以直接寫出答案。如果有多個可接受的量詞，請在參考答案用「（或「…」）」標註。",
    "重組句子": "把一個句子拆成 5～7 個詞語，用「／」隔開並打亂順序，請學生重組成正確的句子。",
    "完成句子": "給出句子的前半段，後半段用空格（______）表示，請學生完成句子。參考答案寫「示例：……」。",
    "問答配對": "給一個問句，並提供 (a)(b)(c) 三個回答選項，只有一個是正確的回答。"
               "選項標號一律寫成小寫的 (a)、(b)、(c)，參考答案也只寫 (a)、(b) 或 (c)。",
    "回答問題": "給一個生活化的問句，提示寫「請用完整的句子回答。」，參考答案寫「示例：……」。",
    "照樣造句": "指定一個句型（例如「因為……所以……」），提示給一個例句，請學生用這個句型造句。",
    "完成對話": "給一段 A、B 兩人的對話，其中一句用空格（______）表示，請學生補上。參考答案寫「示例：……」。",
}

SYSTEM_HINT = "你是一位華語文教師，負責為外籍學生出 A2（基礎級）程度的練習題。"

# 各題型的題目裡一定要出現的標記，用來做自動格式檢查
BLANK_RE = r"_{2,}"          # 空格：至少 2 個底線（範例用 ______，模型常寫 __ 或 __1__）


def blank_style(q):
    """記錄空格的寫法，方便分析模型是否沿用任務四的 __1__ 編號格式。"""
    if re.search(r"_+\d+_+", q):
        return "編號空格(__1__)"
    if re.search(r"_{4,}", q):
        return "長空格(______)"
    if re.search(r"_{2,}", q):
        return "短空格(__)"
    return "無空格"
REQUIRED_MARK = {
    "選詞填空": BLANK_RE,
    "量詞填空": BLANK_RE,
    "完成句子": BLANK_RE,
    "完成對話": BLANK_RE,
    "重組句子": r"／",
    "問答配對": None,
    "回答問題": None,
    "照樣造句": None,
}


def format_problems(qtype, q, h, a, has_hint, text=""):
    """回傳格式問題清單；空清單代表格式正確。text 是模型的原始輸出，用來判斷錯誤原因。"""
    probs = []
    if not q:
        probs.append("缺題目")
    if not a:
        # 有寫「參考答案」但少了冒號（例如「參考答案C」），標出具體原因
        if re.search(r"參考答案\s*[^\s:：]", text or ""):
            probs.append("缺參考答案後方的冒號")
        else:
            probs.append("缺參考答案")
    if has_hint and not h:
        probs.append("缺選項／提示")
    mark = REQUIRED_MARK.get(qtype)
    if q and mark and not re.search(mark, q):
        probs.append("題目缺空格" if mark == BLANK_RE else "題目缺「／」")
    if q and mark == BLANK_RE and filled_blanks(q, a):
        probs.append("空格內有文字")
    if qtype == "重組句子" and q and a:
        probs += reorder_problems(q, a)
    if qtype == "問答配對":
        probs += matching_problems(h, a)
    if qtype == "完成對話" and q:
        if re.search(r"_+\d+_+", q):
            probs.append("使用編號空格")
        if count_blanks(q) > 1:
            probs.append("空格超過 1 個")
    if qtype == "量詞填空" and q and count_blanks(q) > 3:
        probs.append("空格超過 3 個")
    if qtype == "完成句子" and a:
        body = _norm(re.sub(r"^示例[:：]", "", a))
        if len(body) < 4:
            probs.append("答案太短（不到 4 字）")
    return probs


# 問答配對的選項標號要用小寫 (a)(b)(c) 或大寫 (A)(B)(C)，由 --option-case 決定
OPTION_CASE = "upper"


def set_option_case(case):
    global OPTION_CASE
    OPTION_CASE = case


def apply_option_case(text):
    """把文字裡的 (a)(b)(c) 換成目前設定的大小寫；「小寫」字樣也一併換成「大寫」。"""
    if OPTION_CASE != "upper":
        return text
    for x in "abc":
        text = text.replace(f"({x})", f"({x.upper()})")
    return text.replace("小寫", "大寫")


def matching_problems(h, a):
    """問答配對專用檢查：選項標號要剛好是 (A)(B)(C)（小寫模式是 (a)(b)(c)）；答案寫 A 或 (A) 都可以。"""
    letters = ["A", "B", "C"] if OPTION_CASE == "upper" else ["a", "b", "c"]
    shown = "".join(f"({x})" for x in letters)
    probs = []
    if h:
        labels = re.findall(r"[\(（]([A-Za-z])[\)）]", h)
        if labels != letters:
            probs.append(f"選項標號不是{shown}")
    # 答案寫 (A) 或 A 都可以（平台的 prompt 本來就是要求寫 A、B、C）
    if a and not re.fullmatch(rf"\s*[\(（]?[{''.join(letters)}][\)）]?\s*", a):
        probs.append(f"答案格式不是{'、'.join(letters)}")
    return probs


def _norm(s):
    """去掉標點、空白，方便比對字是否相同。"""
    return re.sub(r"[\s，。！？、：；「」『』（）()…,.!?]", "", s)


def reorder_problems(q, a):
    """
    重組句子專用檢查：
      1. 題目拆出來的詞語，字要跟參考答案完全一樣（不多不少）
      2. 詞語順序要真的打亂（照順序接起來不能就是答案）
    參考答案括號裡的其他說法（例如「…也可以」）不列入比對。
    """
    pieces = [p.strip() for p in q.split("／") if p.strip()]
    ans = re.split(r"[（(]", a)[0]
    ans = re.sub(r"^示例[:：]", "", ans)
    joined, target = _norm("".join(pieces)), _norm(ans)
    probs = []
    if sorted(joined) != sorted(target):
        probs.append("詞語與答案不符")
    elif joined == target:
        probs.append("順序未打亂")
    return probs


def count_blanks(q):
    """計算空格數；__1__ 這種編號空格算一個（不要被拆成前後兩段底線）。"""
    numbered = len(re.findall(r"_+\d+_+", q))
    rest = re.sub(r"_+\d+_+", "", q)
    return numbered + len(re.findall(r"_{2,}", rest))


def answer_pieces(a):
    """把參考答案拆成一個個詞，例如「顆、條（或「個」）」→ {顆, 條, 個}。"""
    a = re.sub(r"^示例[:：]", "", a or "")
    a = re.sub(r"[（(]或?", "、", a)
    return {p for p in re.split(r"[、，,；;／/\s「」『』）)]+", a) if p}


def filled_blanks(q, a=""):
    """
    找出「答案直接寫在空格裡」的情況，例如 __碗__肉燥飯（答案是「碗」）。
    只有當兩段底線中間的文字「剛好就是參考答案」時才算，
    避免把「兩__蘋果和一__香蕉」這種正常的兩個空格誤判。
    """
    pieces = answer_pieces(a)
    if not pieces:
        return []
    q = re.sub(r"_+\d+_+", "〔空格〕", q)
    inside = re.findall(r"_{2,}\s*([^_\d，。！？、：；\s]{1,10})\s*_{2,}", q)
    return [x for x in inside if x in pieces]


def load_examples(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["範例題"] if "範例題" in wb.sheetnames else wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    header = [str(h).strip() if h else "" for h in rows[0]]
    idx = {h: i for i, h in enumerate(header)}
    ex = defaultdict(list)
    for r in rows[1:]:
        if not r or r[idx["題型"]] is None:
            continue
        ex[str(r[idx["題型"]]).strip()].append({
            "題目": str(r[idx["題目"]] or "").strip(),
            "選項／提示": str(r[idx["選項／提示"]] or "").strip(),
            "參考答案": str(r[idx["參考答案"]] or "").strip(),
        })
    return ex


def shot_text(qtype, item):
    """範例題的文字；問答配對的範例會跟著 --option-case 轉成大寫或小寫。"""
    if qtype == "完成對話" and DIALOG_PROGRAM_BLANK:
        full = dialog_example_full(item)
        if full:
            return full
    text = format_item(item)
    return apply_option_case(text) if qtype == "問答配對" else text


def format_item(item):
    """把一題範例排成固定輸出格式；模型也被要求照這個格式回答。"""
    lines = [f"題目：{item['題目']}"]
    if item["選項／提示"]:
        lines.append(f"選項／提示：{item['選項／提示']}")
    lines.append(f"參考答案：{item['參考答案']}")
    return "\n".join(lines)


# =========================================================
# 平台風格 prompt（參考 edu_taide_api_server 的 prompts.py 寫法）
# =========================================================
LEVEL_NAME = "1～2 級"
LEVEL_DESC = ("1 級：能理解並運用與個人生活相關的簡單字詞；"
              "2 級：能理解與個人及日常生活有關的字詞、短語及短句，並使用簡單句子與他人交流")

PLATFORM_REQS = {
    "選詞填空": [
        "題目為一個完整的句子，句中只有一個空格，以 ______ 標示。",
        "提供三個選項，以「／」分隔，放在「選項／提示」。",
        "三個選項中只有一個填入後語意與語法正確，其他兩個必須明顯不適合。",
        "題目中不可以直接寫出答案。",
        "參考答案只寫正確選項的詞語。",
    ],
    "量詞填空": [
        "題目為一個完整的句子，句中有 1～3 個空格，以 ______ 標示。",
        "空格最多 3 個。",
        "每個空格只能填入一個量詞，不提供選項。",
        "空格放在數字（或「幾」）後面、名詞前面，例如「兩 ______ 蘋果」；題目中不可以寫出量詞。",
        "題目中不可以直接寫出答案。",
        "若有多個空格，參考答案依序以「、」分隔。",
        "若有多個可接受的量詞，請在參考答案中用「（或「…」）」標註。",
    ],
    "重組句子": [
        "先構思一個完整、自然的句子作為參考答案。",
        "把這個句子拆成 5～7 個詞語，以「／」分隔並打亂順序，作為題目。",
        "題目中的詞語合起來必須和參考答案的字完全相同，不可多字或少字（標點符號除外）。",
        "打亂後的順序不可以和參考答案相同。",
        "若有其他正確的排列方式，可在參考答案後用（「…」也可以）標註。",
    ],
    "完成句子": [
        "題目為一個句子的前半段，以常用的連接詞或句型開頭，例如「雖然……，可是______。」「如果……，就______。」「因為……，所以______。」",
        "空格必須放在連接詞或句型的後半部之後，讓學生接上一個完整的分句。",
        "空格要填的內容必須是一個完整的分句（例如「我還要做功課」），不可以只是一個詞語（例如只填「散步」）。",
        "題目中不可以寫出後半段的內容。",
        "參考答案寫「示例：」加上一個完整的分句，至少 4 個字。",
    ],
    "問答配對": [
        "題目為一個日常生活中的問句。",
        "提供三個回答選項，標號一律寫成小寫的 (a)、(b)、(c)，選項之間以全形空格分隔，放在「選項／提示」。",
        "只有一個選項是這個問句的合理回答，其他兩個是回答其他問題的句子。",
        "選項內容請自行設計，正確答案的位置請隨機安排，不要總是 (a)。",
        "錯誤選項必須自己設計，不可以使用範例中出現過的句子。",
        "選項必須依照 (a)、(b)、(c) 的順序排列；要改變正確答案的位置，請調整選項內容的順序，不要更改標號。",
        "參考答案只寫 (a)、(b) 或 (c)。",
    ],
    "回答問題": [
        "題目為一個問句，學生需用完整的句子回答。",
        "「選項／提示」固定寫「請用完整的句子回答。」",
        "參考答案寫「示例：」加上一個完整的回答句。",
    ],
    "照樣造句": [
        f"指定一個 TBCL {LEVEL_NAME}常用的句型，題目寫成：用「句型」造句。",
        "「選項／提示」寫「例：」加上一個使用該句型的例句。",
        "參考答案寫「開放題：句型用對、語意合理即可。」",
        "句型不可與先前出過的題目相同。",
    ],
    "完成對話": [
        "題目為 A、B 兩人的對話，共 2～3 句，A、B 輪流說話，寫在同一行，以全形空格分隔，例如「A：…　B：…」。",
        "對話中恰好有一句（可以是 A 或 B 的話）整句以 ______ 代替；不可寫出內容，也不可只挖空句子裡的幾個字。",
        "空格只有一個，寫成 ______，不可以用 __1__、__2__ 這種編號空格。",
        "學生必須能根據前後文推測出空格的內容：如果空格是回答，前一句必須是明確的問句；如果空格是問句，後一句的回答必須能看出問的是什麼（例如「A：______？　B：我的生日是五月十號。」）。",
        "空格不可以是無法從前後文推測的自由發言，例如在對話最後讓 A 隨意接一句話。",
        "參考答案寫「示例：」加上空格那一整句。",
    ],
}

# 主題參考清單：列出來給模型參考，不強制使用（可自行增減）
# 12/7 拿掉「天氣」：列出來時模型很常挑它，天氣題反而變多
# 12/8 拿掉「飲食」：不論有沒有輪換，飲食題都佔四成左右
TOPIC_HINT = ["交通", "購物", "家庭", "學校", "休閒", "健康", "旅遊", "節慶"]
USE_TOPIC_HINT = True
ROTATE_TOPICS = False  # --rotate-topics：每題把主題清單的順序往後輪一格
TOPIC_OFFSET = 0


def set_rotate_topics(on):
    global ROTATE_TOPICS
    ROTATE_TOPICS = on


def set_topic_offset(i):
    global TOPIC_OFFSET
    TOPIC_OFFSET = i


def topic_list():
    if not ROTATE_TOPICS:
        return TOPIC_HINT
    k = TOPIC_OFFSET % len(TOPIC_HINT)
    return TOPIC_HINT[k:] + TOPIC_HINT[:k]


def set_topic_hint(on):
    global USE_TOPIC_HINT
    USE_TOPIC_HINT = on


COMMON_REQS = [
    f"詞彙、語法與情境必須符合 TBCL {LEVEL_NAME}，使用自然、符合臺灣華語習慣的表達。",
    "題目內容必須是新的，不可與先前出過的題目相同或只改幾個字。",
]


# =========================================================
# 課文（--texts）：每題分配一篇課文放進 prompt，請模型根據課文出題
# =========================================================
# 有放課文時，依題型加上的出題要求（加在原本的規則後面）
_TEXT_GROUNDED = [
    "題目內容必須符合 [課文]，不可以加入課文沒有提到的人、事、物。",
    "不可以直接照抄課文的句子，要換一種說法改寫（例如換句型、換主語或合併兩句）。",
    "題目中一定要有空格，答案不可以出現在題目裡。",
]
_TEXT_READING = [
    "題目必須是閱讀理解題：學生要讀過 [課文] 才能回答，答案必須能在課文中找到根據。",
    "題目中的人物請用課文裡的名字或「作者」稱呼，不要用「你」。",
]
TEXT_REQS = {
    "選詞填空": [
        "題目內容必須符合 [課文]，不可以加入課文沒有提到的人、事、物。",
        "題目不可以和課文中的任何一句相同或只改幾個字，要用不同的句子結構重新描述課文的內容，"
        "例如把課文中不同句子的資訊合併、說出課文內容的原因或結果，或用意思相近的說法描述。",
        "題目要讓學生讀懂課文、想一下才能選出答案，不能只靠在課文中找到同一句話就答對。",
        "題目中一定要有空格，答案不可以出現在題目裡。",
        "正確答案要能根據課文內容判斷出來。",
    ],
    "量詞填空": _TEXT_GROUNDED + ["題目中的名詞必須是課文中出現過的東西。"],
    "完成句子": _TEXT_GROUNDED + ["題目只寫句子的前半段，後半段用 ______ 留給學生寫。",
                                 "參考答案必須能從課文內容推得。"],
    "問答配對": _TEXT_READING,
    "回答問題": _TEXT_READING,
    "_default": [
        "題目必須根據上面的 [課文] 出題：使用課文中出現的詞彙、句型、人物或情境，"
        "讓學生讀完課文後可以用來練習。",
    ],
}

# 有課文時，取代原本會互相矛盾的規則（原本規則 → 新規則）
TEXT_REPLACE_REQS = {
    "選詞填空": {
        "三個選項中只有一個填入後語意與語法正確，其他兩個必須明顯不適合。":
            "三個選項放進句子裡都要通順，但只有一個符合課文內容，其他兩個與課文內容不符。",
    },
}

CURRENT_TEXT = None  # 目前這一題用的課文（dict），沒有用課文時為 None


def set_current_text(t):
    global CURRENT_TEXT
    CURRENT_TEXT = t


def load_texts(path):
    """讀 prepare_texts.py 產生的 CSV，回傳 [{"課文編號":…, "主題":…, "課文":…}, …]。"""
    with open(path, encoding="utf-8-sig") as f:
        rows = [r for r in csv.DictReader(f) if (r.get("課文") or "").strip()]
    if not rows:
        raise SystemExit(f"{path} 裡沒有課文")
    return rows


# 量詞填空只用「有數字＋量詞」的課文，模型才有出題依據
MEASURE_WORDS = "個本張杯碗件條隻雙支枝輛台臺間家位片塊顆瓶盤包份部封頂把棵朵盒罐套種堂場頭架座層段首串袋口"
MEASURE_RE = re.compile(r"(?:[一二兩三四五六七八九十百千幾半]+|\d+)\s*[" + MEASURE_WORDS + r"]")


def text_measures(text):
    """找出課文中的「數字＋量詞」，例如 兩杯、一本、三張。"""
    return [m.group(0).replace(" ", "") for m in MEASURE_RE.finditer(text or "")]


def pick_text(texts, order, idx):
    """第 idx 次呼叫用的課文：依照打亂後的順序輪流使用（不同題型的同一個樣本編號會用同一篇）。"""
    return texts[order[idx % len(order)]]


# =========================================================
# 語法點（--grammars）：照樣造句每題指定一個 TBCL 語法點
# =========================================================
CURRENT_GRAMMAR = None  # 目前這一題用的語法點（dict），沒有用時為 None
GRAMMAR_TYPES = ("照樣造句",)  # 只有這些題型會放語法點

# 有語法點時，原本「指定一個 TBCL 1～2 級常用的句型」改成用指定的語法點（避免兩條規則互相矛盾）
GRAMMAR_FIRST_REQ = "使用上面 [語法點] 指定的語法作為句型，題目寫成：用「句型」造句。"
GRAMMAR_REQS = [
    "例句也必須使用這個語法點。",
    "語法點名稱後面的數字只是編號，題目中不要寫出來（例如「會1」寫成「會」）。",
    "如果語法點名稱是文法術語（例如「繫動詞」「時量補語」），請改寫成學生看得懂的句型（例如「……是……」）。",
]


def set_current_grammar(g):
    global CURRENT_GRAMMAR
    CURRENT_GRAMMAR = g


def load_grammars(path, levels):
    """讀語法點 jsonl（grammar_id, grammar_name, level, way_to_use_zh, …），只留指定等級。"""
    rows = []
    with open(path, encoding="utf-8") as f:
        for line in f:
            if line.strip():
                g = json.loads(line)
                if float(g.get("level", 0)) in levels:
                    g["grammar_name"] = str(g["grammar_name"]).strip()
                    rows.append(g)
    if not rows:
        raise SystemExit(f"{path} 裡沒有等級 {levels} 的語法點")
    return rows


def grammar_block(qtype):
    if not CURRENT_GRAMMAR or qtype not in GRAMMAR_TYPES:
        return ""
    g = CURRENT_GRAMMAR
    return (f"[語法點]\n- 名稱：{g['grammar_name']}\n"
            f"- 說明：{str(g.get('way_to_use_zh', '')).strip()}\n\n")


# 一次呼叫要生成幾題（--per-call），預設 1 題
PER_CALL = 1


def set_per_call(k):
    global PER_CALL
    PER_CALL = k


# =========================================================
# 完成對話「程式挖空」模式（--dialog-program-blank）
# 模型寫完整對話並指定要挖空第幾句；程式負責把那一句換成 ______、原句當參考答案
# =========================================================
DIALOG_PROGRAM_BLANK = False


def set_dialog_program_blank(on):
    global DIALOG_PROGRAM_BLANK
    DIALOG_PROGRAM_BLANK = on


DIALOG_FULL_REQS = [
    "寫一段 A、B 兩人的完整對話，共 2～3 句，A、B 輪流說話，每句換一行，句首標上「A：」或「B：」。",
    "所有句子都要完整寫出來，不要留空格。",
    "從對話中選出一句作為學生要填寫的句子，並在最後寫「挖空：第 N 句」。",
    "被選出的句子必須能根據前後文推測出來：如果它是回答，前一句必須是明確的問句；如果它是問句，後一句的回答必須能看出問的是什麼。",
    "不要選對話最後一句隨意接的話作為挖空的句子。",
]
DIALOG_FULL_FORMAT = "對話：\nA：…\nB：…\n挖空：第 N 句"

_DIALOG_LINE = re.compile(r"([AB])\s*[:：]\s*(.+?)(?=\s*[AB]\s*[:：]|$)", re.S)


def _dialog_lines(text):
    return [(who, re.sub(r"\s+", "", c).strip()) for who, c in _DIALOG_LINE.findall(text)]


def dialog_example_full(item):
    """把 Excel 裡「已挖空」的範例還原成完整對話＋挖空第幾句，給程式挖空模式的範例使用。"""
    lines = _dialog_lines(item["題目"])
    ans = re.sub(r"^示例[:：]", "", item["參考答案"] or "").strip()
    k = next((i for i, (_, c) in enumerate(lines) if re.search(r"_{2,}", c)), None)
    if k is None:
        return None
    who, c = lines[k]
    rest = re.sub(r"_{2,}", "", c).strip("？?。.！! ")
    lines[k] = (who, ans if not rest else re.sub(r"_{2,}", ans, c))
    body = "\n".join(f"{w}：{t}" for w, t in lines)
    return f"對話：\n{body}\n挖空：第 {k + 1} 句"


_CN_NUM = {"一": 1, "二": 2, "兩": 2, "三": 3, "四": 4, "五": 5, "六": 6}


def dialog_program_blank(text):
    """
    把模型的完整對話轉成題目：第 N 句換成 ______，原句當參考答案。
    回傳 (轉換後的輸出文字, 說明)；格式不符時原樣回傳。
    """
    m = re.search(r"挖空\s*[:：]?\s*第\s*([0-9一二兩三四五六])\s*句", text)
    body = re.split(r"挖空\s*[:：]?", text)[0]
    body = re.sub(r"^\s*(對話|題目)\s*[:：]", "", body.strip())
    lines = _dialog_lines(body)
    if not m or len(lines) < 2:
        return text, "無法挖空（找不到對話或「挖空：第 N 句」）"
    n = m.group(1)
    k = (int(n) if n.isdigit() else _CN_NUM[n]) - 1
    if not 0 <= k < len(lines):
        return text, f"無法挖空（第 {k + 1} 句不存在）"
    who, ans = lines[k]
    if re.search(r"_{2,}", ans) or not re.sub(r"[\s？?。.！!，,]", "", ans):
        return text, "無法挖空（被選的句子沒有寫出內容）"
    # 保留原句結尾的問號，讓學生知道空格是一個問句（例如「A：______？」）
    blank = "______？" if ans.endswith(("？", "?")) else "______"
    shown = "　".join(f"{w}：{blank if i == k else c}" for i, (w, c) in enumerate(lines))
    return f"題目：{shown}\n參考答案：示例：{ans}", f"挖空第 {k + 1} 句（共 {len(lines)} 句）"


# 輸出格式裡「題目：」後面的樣板，讓模型清楚看到空格要留在題目裡
TITLE_TEMPLATE = {
    "完成句子": "雖然……，可是 ______。（連接詞可以換成其他句型，但空格一定要留在題目裡）",
    "完成對話": "A：……？　B：______（或「A：______？　B：……」；對話共 2～3 句，空格只有一句）",
}


def platform_request_text(qtype, has_hint):
    one = (f"題目：{TITLE_TEMPLATE.get(qtype, '…')}\n" + ("選項／提示：…\n" if has_hint else "")
           + "參考答案：…")
    program_blank = DIALOG_PROGRAM_BLANK and qtype == "完成對話"
    if program_blank:
        one = DIALOG_FULL_FORMAT
    if PER_CALL > 1:
        fmt = f"第 1 題\n{one}\n\n第 2 題\n{one}\n\n……（依此類推，共 {PER_CALL} 題）"
        ask = f"請依照以下設定出 {PER_CALL} 題華語練習題，{PER_CALL} 題的情境與問法必須各不相同。"
        last = f"最終只輸出 {PER_CALL} 題的題目與參考答案，每題前面標上「第 N 題」，不要輸出分析、說明或其他文字。"
    else:
        fmt = one
        ask = "請依照以下設定出一題華語練習題。"
        last = "最終只輸出一題的題目與參考答案，不要輸出分析、說明或其他文字。"
        if program_blank:
            last = "最終只輸出對話和「挖空：第 N 句」，不要輸出分析、說明或其他文字。"
    extra = []
    if CURRENT_TEXT:
        extra += TEXT_REQS.get(qtype, TEXT_REQS["_default"])
    if CURRENT_GRAMMAR and qtype in GRAMMAR_TYPES:
        extra += GRAMMAR_REQS
    if USE_TOPIC_HINT and not CURRENT_TEXT:  # 有課文時，主題由課文決定
        extra.append("題目情境可參考以下主題，也可以選擇其他適合的日常主題：" + "、".join(topic_list()) + "。")
    if PER_CALL > 1:
        if CURRENT_TEXT:  # 同一篇課文出多題：改成考課文中不同的地方
            extra.append(f"{PER_CALL} 題都根據同一篇 [課文]，但要考課文中不同的內容或詞語，不要重複。")
        else:
            extra.append(f"{PER_CALL} 題的主題盡量不要相同。")
    base_reqs = DIALOG_FULL_REQS if program_blank else PLATFORM_REQS.get(qtype, [])
    if CURRENT_TEXT and qtype in TEXT_REPLACE_REQS:
        base_reqs = [TEXT_REPLACE_REQS[qtype].get(r, r) for r in base_reqs]
    if CURRENT_GRAMMAR and qtype in GRAMMAR_TYPES and base_reqs:
        base_reqs = [GRAMMAR_FIRST_REQ] + list(base_reqs[1:])
    reqs = "\n".join(f"- {r}" for r in base_reqs + COMMON_REQS + extra)
    return (
        "你是一位熟悉臺灣華語文能力基準（TBCL）的華語測驗出題者。\n\n"
        f"{ask}\n\n"
        "[基本設定]\n"
        f"- 題型：{qtype}\n"
        f"- TBCL 等級：{LEVEL_NAME}（{LEVEL_DESC}）\n\n"
        + (f"[課文]\n{CURRENT_TEXT['課文'].strip()}\n\n" if CURRENT_TEXT else "")
        + grammar_block(qtype)
        + "[出題要求]\n"
        f"{reqs}\n\n"
        "[輸出格式]\n"
        f"{fmt}\n\n"
        f"{last}"
    )


def request_text(qtype, has_hint, task_token="", style="platform"):
    if style == "platform":
        text = platform_request_text(qtype, has_hint)
    else:  # 第一版的簡短 prompt
        fmt = "題目：…\n" + ("選項／提示：…\n" if has_hint else "") + "參考答案：…"
        desc = TYPE_DESC.get(qtype, "")
        text = (f"{SYSTEM_HINT}\n請出一題新的「{qtype}」題。{desc}\n"
                f"請只輸出一題，並嚴格依照以下格式，不要加其他說明：\n{fmt}")
    if qtype == "問答配對":
        text = apply_option_case(text)
    return f"{task_token}{text}" if task_token else text


PREVIOUS_MAX = 50  # 「已出題目」最多列幾題（--previous-max）


def set_previous_max(k):
    global PREVIOUS_MAX
    PREVIOUS_MAX = k


def previous_block(previous, qtype=""):
    """
    把同一組（同題型、同設定）已經出過的題目列出來，請模型避開。
    previous 是 [{"題目":…, "參考答案":…}, …]；最多列最近 50 題，避免 prompt 太長。
    問答配對另外附上已出題目的正確答案位置分布，讓模型自己決定這題放哪裡。
    """
    items = [p for p in previous if p.get("題目")][-PREVIOUS_MAX:]
    if not items:
        return ""
    if qtype == "問答配對":
        lines = []
        count = {}
        letters = ["A", "B", "C"] if OPTION_CASE == "upper" else ["a", "b", "c"]
        for k, p in enumerate(items, 1):
            m = re.search(r"[A-Ca-c]", p.get("參考答案") or "")
            pos = m.group().upper() if m else ""
            if OPTION_CASE != "upper":
                pos = pos.lower()
            if pos:
                count[pos] = count.get(pos, 0) + 1
            lines.append(f"{k}. {p['題目']}（正確答案：{pos or '？'}）")
        dist = "、".join(f"({x}) {count.get(x, 0)} 題" for x in letters)
        return ("\n\n[已出題目]\n以下是先前已經出過的題目，新題目的情境、主題、人物與問法都必須和它們不同（例如不要一直使用同一個人物）：\n"
                + "\n".join(lines)
                + f"\n\n目前已出題目的正確答案位置：{dist}。"
                "請參考這個分布，讓正確答案的位置盡量平均，這一題的正確答案放在哪個位置由你決定。")
    lines = "\n".join(f"{k}. {p['題目']}" for k, p in enumerate(items, 1))
    return ("\n\n[已出題目]\n以下是先前已經出過的題目，新題目的情境、主題、人物與問法都必須和它們不同（例如不要一直使用同一個人物）：\n"
            f"{lines}")


def build_messages(qtype, shots, has_hint, task_token="", style="platform", shot_format="single",
                   previous=None):
    """
    組出要給模型的 messages。zero-shot（沒有範例）時兩種格式完全一樣。

    shot_format="single"（預設，做法 1）：
        只有一則 user 訊息：出題要求 + [範例] 區塊 + 「請參考範例出一題新的題目」。
    shot_format="multi"（做法 2）：
        多輪對話：每個範例 = (user 出題要求, assistant 範例題)，最後一輪才是真正的請求。

    兩種都不使用 system role，跟學長的訓練與推論程式一致。
    """
    req = request_text(qtype, has_hint, task_token, style)
    prev = previous_block(previous or [], qtype)
    if not shots:
        return [{"role": "user", "content": req + prev}]

    if shot_format == "multi":
        msgs = []
        for s in shots:
            msgs.append({"role": "user", "content": req})
            msgs.append({"role": "assistant", "content": shot_text(qtype, s)})
        msgs.append({"role": "user", "content": req + prev})
        return msgs

    examples = "\n\n".join(f"範例 {k}：\n{shot_text(qtype, s)}" for k, s in enumerate(shots, 1))
    if PER_CALL > 1:
        closing = (f"請參考以上範例的格式，出 {PER_CALL} 題新的「{qtype}」題，不要與範例相同，"
                   f"{PER_CALL} 題之間也不可重複。每題前面標上「第 N 題」，只輸出題目與參考答案。")
    else:
        closing = f"請參考以上範例的格式，出一題新的「{qtype}」題，不要與範例相同。只輸出題目與參考答案。"
        if qtype == "完成對話" and DIALOG_PROGRAM_BLANK:
            closing = (f"請參考以上範例的格式，寫一段新的對話並指定挖空的句子，不要與範例相同。"
                       "只輸出對話和「挖空：第 N 句」。")
    if prev:
        closing = closing.replace("不要與範例相同", "不要與範例和已出題目相同")
    content = f"{req}\n\n[範例]\n{examples}{prev}\n\n{closing}"
    return [{"role": "user", "content": content}]


def parse_output(text):
    def grab(key):
        m = re.search(rf"{key}[:：]\s*(.+)", text)
        return m.group(1).strip() if m else ""
    # 模型有時把「選項／提示」寫成「選項」或「提示」，也一併接受
    hint = grab("選項／提示") or grab("選項") or grab("提示")
    if not hint:
        # 模型偶爾漏掉冒號，寫成「選項／白天／窗戶／桌子」
        m = re.search(r"選項[／/](?!提示)\s*(.+)", text)
        hint = m.group(1).strip() if m else ""
    # 選項換行寫（(A)…\n(B)…\n(C)…）時，把後面幾行的選項也接上
    if hint and re.match(r"\(?[A-Ca-c]\)", hint):
        m = re.search(r"選項(?:／提示)?[:：]?\s*(.+?)(?=\n\s*參考答案|\Z)", text, re.S)
        if m:
            lines = [x.strip() for x in m.group(1).splitlines() if x.strip()]
            if all(re.match(r"\(?[A-Ca-c]\)", x) for x in lines):
                hint = "　".join(lines)
    return grab("題目"), hint, grab("參考答案")


def max_similarity(q, examples):
    if not q:
        return 0.0
    return max(difflib.SequenceMatcher(None, q, e["題目"]).ratio() for e in examples)


def split_batch(text):
    """
    把一次生成多題的輸出切成一題一題：以每個「題目：」作為一題的開頭，
    並去掉夾在題目之間的「第 N 題」標題。
    """
    parts = re.split(r"(?=題目\s*[:：])", text)
    out = []
    for p in parts:
        if not re.match(r"題目\s*[:：]", p):
            continue
        p = re.sub(r"\s*第\s*\d+\s*題\s*[:：]?\s*$", "", p.strip())
        out.append(p.strip())
    return out


def plan_runs(examples, types, n, seed, settings=("zero-shot", "one-shot", "few-shot")):
    """
    回傳要跑的清單：(題型, 設定, 用到的範例編號, 呼叫編號)
    一次一題時，呼叫編號＝樣本編號；一次多題時，每次呼叫產生 PER_CALL 題。
    one-shot 讓 3 題範例輪流當範例，避免結果只反映某一題。
    few-shot 每次把範例順序打亂，減少順序效應。
    """
    rng = random.Random(seed)
    runs = []
    calls = -(-n // PER_CALL)  # 無條件進位
    for t in types:
        k = len(examples[t])
        for i in range(calls):
            order = list(range(k))
            rng.shuffle(order)  # 不論有沒有跑 few-shot 都打亂，讓 few-shot 的範例順序跟以前一致
            if "zero-shot" in settings:
                runs.append((t, "zero-shot", [], i))
            if "one-shot" in settings:
                runs.append((t, "one-shot", [i % k], i))
            if "few-shot" in settings:
                runs.append((t, "few-shot", order, i))
    return runs


def load_model(load_4bit=False):
    import torch
    from transformers import AutoTokenizer
    tok = AutoTokenizer.from_pretrained(MODEL_ID)
    kw = dict(torch_dtype=torch.bfloat16, device_map="auto")
    if load_4bit:
        # 需要：pip install bitsandbytes；26B 量化後約 15GB，可放進一張 24GB 的 3090
        from transformers import BitsAndBytesConfig
        kw["quantization_config"] = BitsAndBytesConfig(
            load_in_4bit=True, bnb_4bit_quant_type="nf4",
            bnb_4bit_compute_dtype=torch.bfloat16,
        )
    try:
        from transformers import AutoModelForCausalLM
        model = AutoModelForCausalLM.from_pretrained(MODEL_ID, **kw)
    except Exception:
        # Gemma 系列有些版本是多模態架構
        from transformers import AutoModelForImageTextToText
        model = AutoModelForImageTextToText.from_pretrained(MODEL_ID, **kw)
    model.eval()
    return tok, model


def generate(tok, model, msgs, args, seed):
    import torch
    torch.manual_seed(seed)
    # enable_thinking=False：跟學長的訓練與推論程式一致，關閉 Gemma 4 的思考模式
    inputs = tok.apply_chat_template(
        msgs, add_generation_prompt=True, return_tensors="pt", return_dict=True,
        enable_thinking=False,
    ).to(model.device)
    with torch.no_grad():
        out = model.generate(
            **inputs, max_new_tokens=args.max_new_tokens, do_sample=True,
            temperature=args.temperature, top_p=args.top_p,
        )
    return tok.decode(out[0][inputs["input_ids"].shape[1]:], skip_special_tokens=True).strip()


FIELDS = ["題型", "設定", "範例編號", "範例題目", "樣本編號", "批次編號", "批內序號", "seed",
          "課文編號", "課文主題", "課文", "課文數量詞", "語法編號", "語法點", "語法等級", "原始輸出",
          "選項打亂", "程式挖空", "模型原始輸出",
          "題目", "選項／提示", "參考答案", "格式正確", "格式問題", "空格寫法", "答案在課文中", "與課文最高相似度",
          "與範例最高相似度", "完全照抄範例", "與同組重複", "批次原始輸出"]


def shuffle_options(text, rng, target=None):
    """
    問答配對專用：選項內容和正確答案都是模型決定的，這裡只把三個選項的順序隨機打亂，
    再把參考答案換成對應的新字母。回傳 (新的輸出文字, 說明)；無法解析時原樣回傳。
    """
    q, h, a = parse_output(text)
    opts = re.findall(r"[\(（]([A-Ca-c])[\)）]\s*(.*?)(?=\s*[\(（][A-Ca-c][\)）]|$)", h or "")
    m = re.search(r"[A-Ca-c]", a or "")
    if len(opts) != 3 or not m or [o[0].upper() for o in opts] != ["A", "B", "C"]:
        return text, "無法打亂（選項或答案格式不符）"
    upper = opts[0][0].isupper()
    contents = [o[1].strip() for o in opts]
    correct = "ABC".index(m.group().upper())
    wrong = [i for i in range(3) if i != correct]
    rng.shuffle(wrong)
    new_correct = target if target is not None else rng.randrange(3)
    order = wrong[:new_correct] + [correct] + wrong[new_correct:]
    letters = ["A", "B", "C"] if upper else ["a", "b", "c"]
    new_h = "　".join(f"({letters[k]}) {contents[i]}" for k, i in enumerate(order))
    new_a = f"({letters[new_correct]})"
    new_text = f"題目：{q}\n選項／提示：{new_h}\n參考答案：{new_a}"
    return new_text, f"{letters[correct]} → {letters[new_correct]}"


def normalize_blanks(q):
    """把 __、__1__、________ 等各種空格寫法統一成 ______（只改「題目」欄，原始輸出不變）。"""
    q = re.sub(r"_+\d+_+", "______", q)
    return re.sub(r"_{2,}", "______", q)


def answer_in_text(qtype, a, text):
    """選詞填空：參考答案是否出現在課文中（✓ 全部出現、部分、✗ 都沒有）。
    量詞通常不會出現在課文裡，所以量詞填空不檢查。"""
    if not text or qtype != "選詞填空":
        return ""
    pieces = [p for p in answer_pieces(a) if not re.fullmatch(r"\d+", p)]
    if not pieces:
        return ""
    hit = sum(p in text for p in pieces)
    return "✓" if hit == len(pieces) else ("部分" if hit else "✗")


def text_similarity(q, lesson):
    """題目（去掉空格）與課文中最像的那一句的相似度，用來找「直接照抄課文」的題目。"""
    if not q or not lesson:
        return ""
    qq = re.sub(r"_+\d*_*|\s", "", q)
    sents = [x for x in re.split(r"[。！？!?\n]", re.sub(r"[A-Z]\s*[:：]", "", lesson)) if x.strip()]
    if not sents:
        return ""
    return round(max(difflib.SequenceMatcher(None, qq, re.sub(r"\s", "", x)).ratio() for x in sents), 3)


def analyze_output(qtype, text, exs, lesson=""):
    """從模型原始輸出算出所有自動檢查欄位（run_icl.py 和 make_report.py 共用）。"""
    has_hint = any(e["選項／提示"] for e in exs)
    q, h, a = parse_output(text)
    probs = format_problems(qtype, q, h, a, has_hint, text)
    needs_blank = REQUIRED_MARK.get(qtype) == BLANK_RE
    style = blank_style(q) if needs_blank else ""  # 記錄模型原本的空格寫法
    if needs_blank:
        q = normalize_blanks(q)
    return {
        "題目": q, "選項／提示": h, "參考答案": a,
        "格式正確": not probs,
        "格式問題": "、".join(probs),
        "空格寫法": style,
        "答案在課文中": answer_in_text(qtype, a, lesson),
        "與課文最高相似度": text_similarity(q, lesson) if needs_blank else "",
        "與範例最高相似度": round(max_similarity(q, exs), 3),
        "完全照抄範例": bool(q) and q.strip() in {e["題目"].strip() for e in exs},
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--xlsx", required=True)
    ap.add_argument("--out", default="results.csv")
    ap.add_argument("--n", type=int, default=10, help="每個題型、每種設定生成幾題")
    ap.add_argument("--types", nargs="*", help="只跑這些題型（預設全部）")
    ap.add_argument("--settings", nargs="*", choices=["zero-shot", "one-shot", "few-shot"],
                    default=["zero-shot", "one-shot", "few-shot"],
                    help="只跑這些設定，例如 --settings few-shot（預設三種都跑）")
    ap.add_argument("--temperature", type=float, default=0.7)
    ap.add_argument("--top-p", type=float, default=0.95)
    ap.add_argument("--max-new-tokens", type=int, default=256)
    ap.add_argument("--seed", type=int, default=42)
    ap.add_argument("--task-token", default="", help="選用：加在 user prompt 前的 special token")
    ap.add_argument("--prompt-style", choices=["platform", "simple"], default="platform",
                    help="platform＝平台風格（預設）；simple＝第一版的簡短 prompt")
    ap.add_argument("--shot-format", choices=["single", "multi"], default="single",
                    help="single＝範例放在同一則訊息裡（預設）；multi＝範例包裝成多輪對話")
    ap.add_argument("--no-topic-hint", action="store_true",
                    help="不在 prompt 裡列出主題參考清單（重現 12/4 以前的 prompt 時使用）")
    ap.add_argument("--option-case", choices=["lower", "upper"], default="upper",
                    help="問答配對的選項標號：upper＝(A)(B)(C)（預設）；lower＝(a)(b)(c)")
    ap.add_argument("--per-call", type=int, default=1,
                    help="一次呼叫模型生成幾題（預設 1）；例如 5 代表每次出 5 題")
    ap.add_argument("--grammars", help="語法點 jsonl（例如 grammars.jsonl）；照樣造句每題指定一個語法點")
    ap.add_argument("--grammar-levels", type=float, nargs="+", default=[1, 1.5, 2],
                    help="要用的語法點等級（預設 1 1.5 2，也就是 1～2 級）")
    ap.add_argument("--measure-filter", action="store_true",
                    help="量詞填空只用有「數字＋量詞」的課文（預設不篩選）")
    ap.add_argument("--measure-min", type=int, default=2,
                    help="量詞填空用的課文至少要有幾個「數字＋量詞」（預設 2）")
    ap.add_argument("--texts", help="課文 CSV（prepare_texts.py 產生）；每題分配一篇課文，請模型根據課文出題")
    ap.add_argument("--rotate-topics", action="store_true",
                    help="每題把主題參考清單的順序輪換（仍然只是參考，不強制）")
    ap.add_argument("--shuffle-options", action="store_true",
                    help="問答配對：生成後由程式打亂選項順序並更新答案（內容不變）")
    ap.add_argument("--dialog-program-blank", action="store_true",
                    help="完成對話：模型寫完整對話並指定挖空第幾句，由程式挖空並產生參考答案")
    ap.add_argument("--avoid-previous", action="store_true",
                    help="把同一組已經出過的題目放進 prompt，請模型避開（依序生成）")
    ap.add_argument("--previous-max", type=int, default=50,
                    help="搭配 --avoid-previous：已出題目最多列出最近幾題（預設 50）")
    ap.add_argument("--previous-ok-only", action="store_true",
                    help="搭配 --avoid-previous：只列出通過程式檢查（格式正確）的題目")
    ap.add_argument("--dry-run", action="store_true", help="只印出 prompt，不載入模型")
    ap.add_argument("--load-4bit", action="store_true", help="用 4-bit 量化載入（顯存不夠時用）")
    args = ap.parse_args()
    set_option_case(args.option_case)
    set_topic_hint(not args.no_topic_hint)
    set_per_call(max(1, args.per_call))
    set_rotate_topics(args.rotate_topics)
    set_dialog_program_blank(args.dialog_program_blank)
    set_previous_max(max(1, args.previous_max))
    if PER_CALL > 1:
        if args.shot_format == "multi" or args.prompt_style != "platform":
            raise SystemExit("--per-call 大於 1 時，只支援 --shot-format single 和 --prompt-style platform")
        if args.dialog_program_blank:
            raise SystemExit("--dialog-program-blank 目前只支援一次一題（--per-call 1）")
        # 一次多題需要比較長的輸出空間
        args.max_new_tokens = max(args.max_new_tokens, 220 * PER_CALL)

    texts = load_texts(args.texts) if args.texts else None
    text_order = None
    measure_texts = measure_order = None
    if texts:
        text_order = list(range(len(texts)))
        random.Random(args.seed).shuffle(text_order)
        print(f"使用課文：{args.texts}（共 {len(texts)} 篇）")
        if args.measure_filter:
            measure_texts = [x for x in texts if len(text_measures(x["課文"])) >= args.measure_min]
            measure_order = list(range(len(measure_texts)))
            random.Random(args.seed).shuffle(measure_order)
            print(f"量詞填空只用有「數字＋量詞」（至少 {args.measure_min} 個）的課文：共 {len(measure_texts)} 篇")
            if not measure_texts:
                raise SystemExit("沒有符合條件的課文可以給量詞填空使用")

    def text_for(qtype, idx):
        if not texts:
            return None
        if qtype == "量詞填空" and measure_texts:
            return pick_text(measure_texts, measure_order, idx)
        return pick_text(texts, text_order, idx)
    grammars = load_grammars(args.grammars, set(args.grammar_levels)) if args.grammars else None
    grammar_order = None
    if grammars:
        grammar_order = list(range(len(grammars)))
        random.Random(args.seed + 1).shuffle(grammar_order)
        print(f"使用語法點：{args.grammars}（等級 {args.grammar_levels}，共 {len(grammars)} 個；只用在 {'、'.join(GRAMMAR_TYPES)}）")
    examples = load_examples(args.xlsx)
    types = args.types or list(examples.keys())
    runs = plan_runs(examples, types, args.n, args.seed, args.settings)

    if args.dry_run:
        shown = set()
        for t, setting, ids, i in runs:
            if (t, setting) in shown:
                continue
            shown.add((t, setting))
            exs = examples[t]
            has_hint = any(e["選項／提示"] for e in exs)
            set_topic_offset(i)
            set_current_text(text_for(t, i))
            set_current_grammar(pick_text(grammars, grammar_order, i) if grammars else None)
            demo_prev = ([{"題目": "（示意：第 1 題生成的題目）", "參考答案": "A"},
                          {"題目": "（示意：第 2 題生成的題目）", "參考答案": "B"}]
                         if args.avoid_previous else None)
            msgs = build_messages(t, [exs[j] for j in ids], has_hint, args.task_token, args.prompt_style,
                                  args.shot_format, demo_prev)
            print(f"\n===== {t} / {setting} =====" + ("（假設已經出過 2 題）" if args.avoid_previous else ""))
            for m in msgs:
                print(f"[{m['role']}]\n{m['content']}\n")
        print(f"\n總共會生成 {args.n * len(args.settings) * len(types)} 題（呼叫模型 {len(runs)} 次，每次 {PER_CALL} 題）。")
        return

    tok, model = load_model(args.load_4bit)
    seen = defaultdict(list)  # (題型, 設定) -> 已生成題目，用來檢查重複
    history = defaultdict(list)  # (題型, 設定) -> 已生成題目（含答案、是否通過檢查），給 --avoid-previous 用
    with open(args.out, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=FIELDS)
        w.writeheader()
        for n_done, (t, setting, ids, i) in enumerate(runs, 1):
            exs = examples[t]
            has_hint = any(e["選項／提示"] for e in exs)
            set_topic_offset(i)
            set_current_text(text_for(t, i))
            set_current_grammar(pick_text(grammars, grammar_order, i) if grammars else None)
            previous = None
            if args.avoid_previous:
                previous = [p for p in history[(t, setting)] if p["ok"] or not args.previous_ok_only]
            msgs = build_messages(t, [exs[j] for j in ids], has_hint, args.task_token, args.prompt_style,
                                  args.shot_format, previous)
            seed = args.seed + i
            text = generate(tok, model, msgs, args, seed)
            if PER_CALL > 1:
                items = split_batch(text)
                want = min(PER_CALL, args.n - i * PER_CALL)
                if len(items) < want:
                    print(f"  ⚠ 這一批要 {want} 題，模型輸出了 {len(items)} 題")
                items = (items + [""] * want)[:want]  # 不足的補空白（會被標成缺題目）
            else:
                items = [text]
            for j, item in enumerate(items):
                shuffle_note, model_raw, blank_note = "", "", ""
                if args.dialog_program_blank and t == "完成對話":
                    model_raw = item
                    item, blank_note = dialog_program_blank(item)
                if args.shuffle_options and t == "問答配對":
                    # 正確答案的新位置：每 3 題輪一次 A、B、C（順序隨機），讓位置平均分布
                    idx = i * PER_CALL + j
                    perm = [0, 1, 2]
                    random.Random(f"{args.seed}-{setting}-{idx // 3}").shuffle(perm)
                    model_raw = item
                    item, shuffle_note = shuffle_options(item, random.Random(f"{seed}-{setting}-{j}"),
                                                         target=perm[idx % 3])
                row = analyze_output(t, item, exs, CURRENT_TEXT["課文"] if CURRENT_TEXT else "")
                q = row["題目"]
                row["與同組重複"] = q in seen[(t, setting)] if q else False
                seen[(t, setting)].append(q)
                history[(t, setting)].append({"題目": q, "參考答案": row["參考答案"], "ok": row["格式正確"]})
                row.update({
                    "題型": t, "設定": setting,
                    "範例編號": ",".join(str(x + 1) for x in ids),
                    "範例題目": "\n\n".join(f"範例 {x + 1}：\n{shot_text(t, exs[x])}" for x in ids),
                    "樣本編號": i * PER_CALL + j + 1, "seed": seed, "原始輸出": item,
                    "選項打亂": shuffle_note, "程式挖空": blank_note, "模型原始輸出": model_raw,
                    "課文編號": CURRENT_TEXT["課文編號"] if CURRENT_TEXT else "",
                    "課文主題": CURRENT_TEXT.get("主題", "") if CURRENT_TEXT else "",
                    "課文": CURRENT_TEXT["課文"] if CURRENT_TEXT else "",
                    "課文數量詞": ("、".join(dict.fromkeys(text_measures(CURRENT_TEXT["課文"])))
                               if CURRENT_TEXT and t == "量詞填空" else ""),
                })
                if CURRENT_GRAMMAR and t in GRAMMAR_TYPES:
                    row.update({"語法編號": CURRENT_GRAMMAR.get("grammar_id", ""),
                                "語法點": CURRENT_GRAMMAR["grammar_name"],
                                "語法等級": CURRENT_GRAMMAR.get("level", "")})
                if PER_CALL > 1:
                    row.update({"批次編號": i + 1, "批內序號": j + 1, "批次原始輸出": text})
                w.writerow(row)
                print(f"[{n_done}/{len(runs)}] {t} {setting} #{i * PER_CALL + j + 1}: {q[:30]}")
            f.flush()
    print(f"完成，結果存在 {args.out}")
    # 順便產生「每種題型一個工作表」的 Excel 報表
    try:
        from make_report import build_report
        xlsx_out = args.out.rsplit(".", 1)[0] + ".xlsx"
        build_report(args.out, args.xlsx, xlsx_out, args.option_case)
        print(f"Excel 報表存在 {xlsx_out}")
    except Exception as e:
        print(f"（Excel 報表沒有產生：{e}；可以之後手動執行 make_report.py）")


if __name__ == "__main__":
    main()