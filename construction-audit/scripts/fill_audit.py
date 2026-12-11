# -*- coding: utf-8 -*-
"""查核委員紀錄表套版程式（公開版） v1.13 2026-12-11

用法：python fill_audit.py 輸入.json 輸出.docx
JSON 欄位見 SKILL.md。範本：../templates/audit-record-form-112.9.docx（行政院公共工程委員會公開表單），
各段落位置以該範本結構為準（範本換版要重新對位）。
功能：套版前檢查括號內代號都在代號表內、情節只能是 [L]／[M]／[S]；進度與分數的欄位名也檢查；（❓…）轉紅字請人工確認；各欄可填優點；未給進度時清掉範本示範數字；拒收不認得的欄位。
"""
import copy
import json
import re
import sys
from pathlib import Path

import docx
from docx.oxml.ns import qn
from docx.shared import RGBColor

_TPL = Path(__file__).resolve().parent.parent / "templates"
# 公開版只附工程會查核委員紀錄表（112.9版）
TEMPLATES = {"查核": _TPL / "audit-record-form-112.9.docx"}
REFS = Path(__file__).resolve().parent.parent / "references"
# 拿不準的代號寫成（❓建議1／建議2），套版時轉成紅字「請人工確認」
UNSURE = re.compile(r"（❓([^）]*)）")
RED = RGBColor(0xFF, 0x00, 0x00)


def check_codes(data):
    """括號內的代號（含❓建議代號）都要在 references 代號表查得到，情節只能是 [L]／[M]／[S]，否則中止。"""
    known = set()
    for f in REFS.glob("deduction-codes-*.md"):
        known |= set(re.findall(r"^- `([\d.]+)`", f.read_text(encoding="utf-8"), re.M))
    texts = [s for v in data.values() if isinstance(v, list) for s in v if isinstance(s, str)]
    texts.append(str(data.get("進度", {}).get("異常說明", "")))  # 6.01 進度缺失寫在這裡

    def problem(tok):
        m = re.match(r"^([4-7](?:\.\d{1,3})+)(.*)$", tok)
        if not m:
            return f"{tok}（代號格式不符）"
        code, sev = m.groups()
        if code not in known:
            return f"{tok}（代號表查無）"
        if code.startswith("7."):
            return f"{tok}（規劃設計 7.xx 不加情節）" if sev else None
        return None if sev in ("[L]", "[M]", "[S]") else f"{tok}（情節只能是 [L]／[M]／[S]）"

    bad = []
    for s in texts:
        for m in re.finditer(r"（([^（）]*)）", s):
            inner = m.group(1).strip()
            if inner.startswith("❓"):  # 待人工確認的建議代號也要真的存在
                toks = [x.strip() for x in inner[1:].split("／") if x.strip()]
            elif re.match(r"[4-7]\.\d", inner):
                toks = [inner]
            else:
                continue
            bad += [e for e in map(problem, toks) if e]
    if bad:
        sys.exit(f"代號有問題，不套版：{bad}")


def check_nested(data):
    """進度、分數裡的欄位名也要檢查，打錯字不能默默漏掉。"""
    pg = data.get("進度", {})
    if not isinstance(pg, dict) or set(pg) - {"預定", "實際", "異常說明"}:
        sys.exit(f"進度只能有 預定、實際、異常說明：{pg}")
    for k in ("預定", "實際"):
        if k in pg and not isinstance(pg[k], (int, float)):
            sys.exit(f"進度.{k} 要是數字：{pg[k]!r}")
    sc = data.get("分數")
    caps = {"QA1", "QA2", "QB", "W1", "W2", "W3", "P"}
    if sc and (not isinstance(sc, dict) or set(sc) != caps):
        sys.exit(f"分數要剛好七項 {sorted(caps)}，收到：{sc}")

# 各單位缺失清單在範本中的編號清單 numId（範本固定，換版要重查）
KEYS = {"列管計畫名稱", "標案名稱", "稽核日期", "QA1", "QA2", "QB", "W1", "W2", "W3", "進度",
        "規劃設計問題及建議", "其他建議", "重點檢核異常", "稽核委員", "分數", "優點",
        "表別", "查核日期", "查核委員"}
SECTION_NUMID = {"QA1": "19", "QA2": "20", "QB": "17", "W1": "21", "W2": "22", "W3": "24"}

# 重點項目檢核：key → 表格列號
CHECK_ROWS = {"設計1": 18}
CHECK_ROWS.update({f"機關{i}": 18 + i for i in range(1, 5)})
CHECK_ROWS.update({f"監造{i}": 22 + i for i in range(1, 6)})
CHECK_ROWS.update({f"廠商{i}": 27 + i for i in range(1, 6)})


# 分數文字方塊在文件中的出現順序（每格有 Choice/VML 兩份，程式兩份一起改）
SCORE_BOXES = {
    "稽核": ["Q", "QA", "QA1", "QA2", "QB", "W", "W1", "W2", "W3", "P", "T", "Q", "W", "等級", "P"],
    # 查核表第四項的「品管制度」與「總計」兩框順序跟稽核表相反（Word 轉圖實測）
    "查核": ["Q", "QA", "QA1", "QA2", "QB", "W", "W1", "W2", "W3", "P", "Q", "T", "W", "等級", "P"],
}


def grade(total):
    return "優" if total >= 90 else "甲" if total >= 80 else "乙" if total >= 70 else "丙"


def fill_scores(doc, s, kind):
    """s 為 QA1/QA2/QB/W1/W2/W3/P 七項細分；未提供則全部留白。"""
    order = SCORE_BOXES[kind]
    v = {}
    if s:
        caps = {"QA1": 5, "QA2": 5, "QB": 10, "W1": 40, "W2": 10, "W3": 10, "P": 20}
        v = {k: int(s[k]) for k in caps}
        over = [f"{k}={v[k]}>{c}" for k, c in caps.items() if not 0 <= v[k] <= c]
        if over:
            sys.exit(f"分數超出範圍：{over}")
        v["QA"] = v["QA1"] + v["QA2"]
        v["Q"] = v["QA"] + v["QB"]
        v["W"] = v["W1"] + v["W2"] + v["W3"]
        v["T"] = v["Q"] + v["W"] + v["P"]
        v["等級"] = grade(v["T"])
    boxes = list(doc.element.body.iter(qn("w:txbxContent")))
    per = len(boxes) // len(order)  # 稽核表每格 2 份（含 VML 備援），查核表 1 份
    if per not in (1, 2) or len(boxes) != per * len(order):
        sys.exit(f"範本分數文字方塊數量不符（{len(boxes)}），範本可能換版")
    for i, box in enumerate(boxes):
        ts = list(box.iter(qn("w:t")))
        if not ts:  # 查核表的分數框是空段落，補一個置中、14 點的 run 放分數
            p = docx.text.paragraph.Paragraph(box.find(qn("w:p")), None)
            p.alignment = 1
            r = p.add_run(" ")
            r.font.size = docx.shared.Pt(14)
            ts = [r._r.find(qn("w:t"))]
        ts[0].text = str(v.get(order[i // per], ""))
        for t in ts[1:]:
            t.text = ""
    return v


def set_para_text(p, text):
    """保留第一個有字 run 的格式，其餘 run 清空；（❓…）段改成紅字請人工確認。"""
    runs = [r for r in p.runs if r.text] or p.runs
    if not runs:
        runs = [p.add_run("")]
    first = runs[0]
    for r in p.runs:
        if r._r is not first._r:
            r.text = ""
    parts = UNSURE.split(text)  # 偶數位置是一般文字，奇數位置是 ❓ 括號內容
    first.text = parts[0]
    anchor = first._r
    for i, seg in enumerate(parts[1:], 1):
        if i % 2:
            seg = f"（請人工確認，建議：{seg}）" if seg.strip() else "（請人工確認代號）"
        if not seg:
            continue
        el = copy.deepcopy(first._r)
        anchor.addnext(el)
        anchor = el
        r = docx.text.run.Run(el, p)
        r.text = seg
        if i % 2:
            r.font.color.rgb = RED


def numid_of(p_el):
    n = p_el.find(".//" + qn("w:numPr"))
    return None if n is None else n.find(qn("w:numId")).get(qn("w:val"))


def fill_list(cell, numid, items, pros=()):
    """把 numId 對應的缺失段落換成 items；items 空則填「無。」（不編號）。
    有 pros（優點）時在前面加「優點：1.… 缺點：」，照委員實際寫法。"""
    olds = [p for p in cell.paragraphs if numid_of(p._p) == numid]
    proto = olds[0]._p
    anchor = proto.getprevious()
    parent = proto.getparent()
    for p in olds:
        parent.remove(p._p)

    def add(text, numbered):
        el = copy.deepcopy(proto)
        if not numbered:
            ppr = el.find(qn("w:pPr"))
            ppr.remove(ppr.find(qn("w:numPr")))
            for ind in ppr.findall(qn("w:ind")):  # 不編號就靠左，各欄一致（樣式帶的縮排也蓋掉）
                ppr.remove(ind)
            ind = ppr.makeelement(qn("w:ind"), {qn("w:left"): "0", qn("w:firstLine"): "0"})
            ppr.append(ind)
        anchor.addnext(el)  # 都插在 anchor 後面，所以要倒著加
        set_para_text(docx.text.paragraph.Paragraph(el, cell), text)

    news = items or ["無。"]
    for text in reversed(news):
        add(text, bool(items))
    if pros:
        add("缺點：", False)
        for i, text in reversed(list(enumerate(pros, 1))):
            add(f"{i}.{text}", False)
        add("優點：", False)


def fill_labeled(cell, idx, items, pros):
    """查核表：沒有自動編號清單，靠第 idx 個「優點：」「缺點：」標題定位，條目手動編 1. 2.。"""
    ps = cell.paragraphs
    pro_i = [i for i, p in enumerate(ps) if p.text.strip() == "優點："][idx]
    con_i = next(i for i in range(pro_i + 1, len(ps)) if ps[i].text.strip() == "缺點：")
    end_i = next((i for i in range(con_i + 1, len(ps)) if ps[i].text.strip()), len(ps))
    for i in list(range(pro_i + 1, con_i)) + list(range(con_i + 1, end_i)):
        if not ps[i].text.strip():
            ps[i]._p.getparent().remove(ps[i]._p)
    for label_p, lst, blank_after in ((ps[con_i], items, True), (ps[pro_i], pros, False)):
        news = [f"{i}.{s}" for i, s in enumerate(lst, 1)] or ["無。"]
        if blank_after:
            news.append("")
        for text in reversed(news):
            el = copy.deepcopy(label_p._p)
            label_p._p.addnext(el)
            set_para_text(docx.text.paragraph.Paragraph(el, cell), text)


def fill_plain(cell, items):
    """五、六欄：純文字段落，多條時加 1. 2. 編號。"""
    paras = cell.paragraphs
    items = items or ["無。"]
    if len(items) > 1:
        items = [f"{i}.{s}" for i, s in enumerate(items, 1)]
    proto = paras[0]._p
    for p in paras[1:]:
        p._p.getparent().remove(p._p)
    set_para_text(paras[0], items[0])
    anchor = proto
    for text in items[1:]:
        el = copy.deepcopy(proto)
        anchor.addnext(el)
        set_para_text(docx.text.paragraph.Paragraph(el, cell), text)
        anchor = el


def set_check(row, abnormal):
    ok, ng = row.cells[4], row.cells[5]
    src, dst = (ok, ng) if abnormal else (ng, ok)
    if "█" not in src.text and "█" not in dst.text:  # 查核表是空白格：直接在該勾的格子寫 █
        p = dst.paragraphs[0]
        p.alignment = 1  # 置中
        set_para_text(p, "█")
        return
    if "█" not in src.text:
        return
    mark = next(p for p in src.paragraphs if "█" in p.text)
    for p in dst.paragraphs[1:]:
        p._p.getparent().remove(p._p)
    dst.paragraphs[0]._p.addnext(copy.deepcopy(mark._p))
    dst.paragraphs[0]._p.getparent().remove(dst.paragraphs[0]._p)
    for r in mark.runs:
        r.text = ""


def main(json_path, out_path):
    data = json.loads(Path(json_path).read_text(encoding="utf-8"))
    unknown = set(data) - KEYS
    if unknown:
        sys.exit(f"JSON 有程式不認得的欄位（內容會被漏掉）：{unknown}，可用：{sorted(KEYS)}")
    bad_pros = set(data.get("優點", {})) - SECTION_NUMID.keys()
    if bad_pros:
        sys.exit(f"優點的欄位名錯誤：{bad_pros}，可用：{list(SECTION_NUMID)}")
    kind = data.get("表別", "查核")
    if kind not in TEMPLATES:
        sys.exit(f"表別只能是：{list(TEMPLATES)}")
    # 查核表的日期／委員可寫「查核日期」「查核委員」，兩種名稱都收
    date = data.get("查核日期") or data.get("稽核日期", "")
    member = data.get("查核委員") or data.get("稽核委員", "")
    check_nested(data)
    check_codes(data)
    d = docx.Document(TEMPLATES[kind])
    t = d.tables[0]

    set_para_text(t.rows[0].cells[-1].paragraphs[0], data["列管計畫名稱"])
    set_para_text(t.rows[1].cells[-1].paragraphs[0], data["標案名稱"])
    set_para_text(t.rows[2].cells[-1].paragraphs[0], date)

    for idx, (key, numid) in enumerate(SECTION_NUMID.items()):
        cell = t.rows[5].cells[0] if key.startswith("Q") else t.rows[7].cells[0]
        pros = data.get("優點", {}).get(key, [])
        if kind == "查核":
            fill_labeled(cell, idx % 3, data.get(key, []), pros)
        else:
            fill_list(cell, numid, data.get(key, []), pros)

    # 沒給進度也要覆寫，否則範本示範數字（34.42／39.31）會留著；6.01 進度缺失放在 異常說明
    pg = data.get("進度", {})
    plan, act = pg.get("預定"), pg.get("實際")
    num = lambda v: "　　" if v is None else f"{float(v):.2f}"
    auto = f"{float(act) - float(plan):+.2f}％" if plan is not None and act is not None else ""
    note = "；".join(x for x in (auto, pg.get("異常說明", "")) if x)  # 差值與異常說明都顯示
    set_para_text(t.rows[9].cells[0].paragraphs[1],
                  f"預定進度：{num(plan)}％    ；實際進度：{num(act)}％   ；異常說明：{note}")

    fill_plain(t.rows[12].cells[0], data.get("規劃設計問題及建議", []))
    fill_plain(t.rows[14].cells[0], data.get("其他建議", []))

    abn = set(data.get("重點檢核異常", []))
    bad = abn - CHECK_ROWS.keys()
    if bad:
        sys.exit(f"重點檢核代碼錯誤：{bad}，可用：{list(CHECK_ROWS)}")
    for key, ri in CHECK_ROWS.items():
        set_check(t.rows[ri], key in abn)

    sign = t.rows[33].cells[0].paragraphs[0]
    if sign.runs[-1].text.endswith("簽名："):  # 查核表簽名欄只有標題，名字另加
        sign.add_run(member)
    else:
        sign.runs[-1].text = member

    v = fill_scores(d, data.get("分數"), kind)

    d.save(out_path)
    print(f"已輸出：{out_path}")
    if v:
        print(f"Q={v['Q']} W={v['W']} P={v['P']} T={v['T']} {v['等級']}等")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    if len(sys.argv) != 3:
        sys.exit("用法：python fill_audit.py 輸入.json 輸出.docx")
    main(sys.argv[1], sys.argv[2])
