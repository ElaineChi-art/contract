#!/usr/bin/env python3
"""驗證 lib/clauses.json 的每段範本文字都是原文逐字（只差空白）且出現在標示的頁碼上。

規則
- 原文：_in/txt/<doc>.txt，以 `=== pN ===` 分頁；比對前把所有空白壓成一個空格。
- text 以同樣方式正規化後，必須是該頁（或 page..page_end 範圍）的子字串。
- text 中的 "[...]" 代表省略原文中間內容（多為雙語 PDF 夾在英文之間的中文行或換頁頁首）；
  每一段都必須逐字存在，且依序出現在標示的頁面範圍內。
- 中文 PDF 的換行會在字與字之間留下空白；若「壓成一個空格」比對不到，
  再以「移除全部空白」比對（仍然只差空白），並在輸出中註明。
- zh 欄位：zh_src 為 "txt" 時同樣驗證；為 "image" 時不做逐字驗證（只列出）。
- checklists：每個 item 必須逐字出現在講義所標示的頁面。
- 另檢查：每主題最多 3 段、text 長度 60–1500 字元。

用法：python3 lib/verify.py [clauses.json]   全部通過時 exit 0。
"""
import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
TXT = ROOT / "_in" / "txt"
OMIT = re.compile(r"\s*\[\.\.\.\]\s*")

_pages = {}


def ws(s):
    return re.sub(r"\s+", " ", s).strip()


def nows(s):
    return re.sub(r"\s+", "", s)


def pages(doc):
    if doc not in _pages:
        f = TXT / f"{doc}.txt"
        if not f.exists():
            raise FileNotFoundError(f"找不到原文：{f}")
        raw = f.read_text(encoding="utf-8")
        parts = re.split(r"=== p(\d+) ===", raw)
        _pages[doc] = {int(parts[i]): ws(parts[i + 1]) for i in range(1, len(parts), 2)}
    return _pages[doc]


def find_in_order(segments, hay, norm):
    """每段依序出現在 hay 中；回傳 None 表示通過，否則回傳失敗的段落。"""
    h = norm(hay)
    pos = 0
    for seg in segments:
        s = norm(seg)
        i = h.find(s, pos)
        if i < 0:
            return seg
        pos = i + len(s)
    return None


def check_text(doc, page, page_end, text):
    """回傳 (ok, mode, detail)。"""
    P = pages(doc)
    rng = list(range(page, (page_end or page) + 1))
    missing = [p for p in rng if p not in P]
    if missing:
        return False, "", f"頁碼不存在：p{missing}"
    hay = " ".join(P[p] for p in rng)
    segments = [s for s in OMIT.split(text) if s.strip()]
    if not segments:
        return False, "", "空白 text"
    short = [s for s in segments if len(s.strip()) < 3]
    if short:
        return False, "", f"省略號之間的片段過短：{short}"
    bad = find_in_order(segments, hay, ws)
    if bad is None:
        return True, "strict", ""
    bad2 = find_in_order(segments, hay, nows)
    if bad2 is None:
        return True, "ws-insensitive", ""
    # 診斷：是否在別頁
    whole = " ".join(P[p] for p in sorted(P))
    where = [p for p in sorted(P) if nows(bad2)[:40] in nows(P[p])]
    hint = f"（此段開頭40字見於 p{where}）" if where else ("（全文也找不到）" if nows(bad2) not in nows(whole) else "")
    return False, "", f"找不到片段{hint}：{bad2[:90]!r}"


def main():
    path = Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / "lib" / "clauses.json"
    data = json.loads(path.read_text(encoding="utf-8"))
    ok = fail = loose = 0
    zh_ok = zh_fail = zh_image = 0
    fails = []

    for topic, entries in data.get("topics", {}).items():
        if len(entries) > 3:
            fails.append(f"[{topic}] 超過 3 段（{len(entries)}）")
            fail += 1
        for i, e in enumerate(entries):
            tag = f"[{topic}#{i}] {e.get('doc')} p{e.get('page')}{'-' + str(e['page_end']) if e.get('page_end') else ''} {e.get('ref', '')}"
            text = e.get("text", "")
            n = len(text)
            if not (60 <= n <= 1500):
                fails.append(f"{tag}：長度 {n} 不在 60–1500")
                fail += 1
                continue
            try:
                good, mode, detail = check_text(e["doc"], e["page"], e.get("page_end"), text)
            except FileNotFoundError as ex:
                good, mode, detail = False, "", str(ex)
            if good:
                ok += 1
                loose += mode == "ws-insensitive"
            else:
                fail += 1
                fails.append(f"{tag}：{detail}")
            if "zh" in e:
                if e.get("zh_src") == "image":
                    zh_image += 1
                else:
                    zg, _, zd = check_text(e["doc"], e.get("zh_page", e["page"]), e.get("zh_page_end"), e["zh"])
                    if zg:
                        zh_ok += 1
                    else:
                        zh_fail += 1
                        fails.append(f"{tag} zh：{zd}")

    ck_ok = ck_fail = 0
    for key, ck in data.get("checklists", {}).items():
        groups = []
        if ck.get("items"):
            groups.append((ck["doc"], ck["pages"], ck["items"]))
        head = [ck[k] for k in ("title", "note") if ck.get(k)]
        if head:
            groups.append((ck["doc"], ck["pages"], head))
        for sec in ck.get("sections", []):
            groups.append((sec.get("doc", ck["doc"]), sec.get("pages", ck["pages"]), sec["items"]))
            if "title" in sec:
                groups.append((sec.get("doc", ck["doc"]), sec.get("pages", ck["pages"]), [sec["title"]]))
        for doc, pgs, items in groups:
            P = pages(doc)
            hay = " ".join(P[p] for p in pgs if p in P)
            for it in items:
                if ws(it) in hay or nows(it) in nows(hay):
                    ck_ok += 1
                else:
                    ck_fail += 1
                    fails.append(f"[checklist {key}] {doc} p{pgs}：找不到 {it!r}")

    total = ok + fail
    print(f"條款：通過 {ok} / {total}，失敗 {fail}（其中 {loose} 段以『忽略空白』模式通過）")
    print(f"zh 對照：通過 {zh_ok}，失敗 {zh_fail}，圖片來源未驗證 {zh_image}")
    print(f"清單條目：通過 {ck_ok}，失敗 {ck_fail}")
    empty = [t for t, v in data.get("topics", {}).items() if not v]
    if empty:
        print("原文無對應範本（留空）：" + ", ".join(empty))
    for f in fails:
        print("  ✗ " + f)
    sys.exit(0 if not fails else 1)


if __name__ == "__main__":
    main()
