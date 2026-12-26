# -*- coding: utf-8 -*-
"""結果をHTML1ファイルにする。外部の部品は読み込まない。"""
import html, os, difflib, datetime
from collections import Counter
from engine import FULL, NEAR, SOSO, DIFF, UNK, NONE
from pdfread import norm
CLS = {FULL: "full", NEAR: "near", SOSO: "soso", DIFF: "diff", UNK: "unk", NONE: "none"}
e = lambda s: html.escape(str(s))

def hl(a, b):
    """違う文字に色を付ける"""
    if not a or not b or len(a) > 700 or len(b) > 700: return e(a), e(b)
    x = [(c, norm(c)) for c in a]; y = [(c, norm(c)) for c in b]
    m = difflib.SequenceMatcher(None, [q[1] for q in x if q[1]], [q[1] for q in y if q[1]], autojunk=False)
    if m.ratio() < 0.5: return e(a), e(b)
    def mk(z, sp):
        out, k = [], 0
        for c, n in z:
            if not n: out.append(e(c)); continue
            out.append("<mark>%s</mark>" % e(c) if any(p <= k < q for p, q in sp) else e(c)); k += 1
        return "".join(out).replace("</mark><mark>", "")
    op = [o for o in m.get_opcodes() if o[0] != "equal"]
    return mk(x, [(o[1], o[2]) for o in op]), mk(y, [(o[3], o[4]) for o in op])

def rows(items):
    out, cat = [], None
    for o in items:
        if o["cat"] != cat:
            cat = o["cat"]; out.append('<tr class="cat"><th colspan="5">%s</th></tr>' % e(cat))
        a, b = hl(o["ex"], o["px"]) if o["lv"] in (SOSO, DIFF) and "・" not in o["name"][:0] else (e(o["ex"]), e(o["px"]))
        out.append('<tr class="r %s" data-k="%d"><td><span class="lv">%s</span>%s</td><td>%s</td><td>%s%s</td><td>%s%s</td><td>%s</td></tr>' % (
            CLS[o["lv"]], o["key"], o["lv"], '<b class="key">重要</b>' if o["key"] else "", e(o["name"]),
            a or '<i>（なし）</i>', '<small>%s</small>' % e(o["ref"]) if o["ref"] else "", b or '<i>（なし）</i>', '<small>%s</small>' % e(o["page"]) if o["page"] else "", e(o["note"])))
    return "".join(out)

def table(items):
    if not items: return "<p>該当はありません。</p>"
    return '<div class="w"><table><thead><tr><th>一致度</th><th>項目</th><th>EXCELデータ</th><th>PDFデータ</th><th>差分・確認すること</th></tr></thead><tbody>%s</tbody></table></div>' % rows(items)

CSS = """*{box-sizing:border-box}body{font:15px/1.6 "Yu Gothic UI","Meiryo",sans-serif;margin:0;color:#1d2530;background:#f3f5f7}
main{max-width:1280px;margin:auto;padding:24px}h1{font-size:24px;margin:0 0 4px}h2{font-size:18px;margin:32px 0 8px}p{margin:6px 0}
.info{color:#55606e;font-size:13px;overflow-wrap:anywhere}.sum{display:flex;flex-wrap:wrap;gap:8px;margin:16px 0}
.sum button{font:inherit;border:1px solid #c5cdd6;background:#fff;border-radius:6px;padding:6px 14px;cursor:pointer}.sum button[aria-pressed=true]{outline:3px solid #1f5fa8}
.sum b{font-size:20px;margin-left:6px}.w{overflow-x:auto;background:#fff;border:1px solid #d5dbe2;border-radius:6px}
table{border-collapse:collapse;width:100%;min-width:900px;table-layout:fixed}th,td{padding:8px 10px;border-bottom:1px solid #e3e8ed;text-align:left;vertical-align:top;overflow-wrap:anywhere;white-space:pre-line}
thead th{background:#26374a;color:#fff;font-weight:600}th:nth-child(1){width:156px}th:nth-child(2){width:180px}th:nth-child(5){width:230px}
.cat th{background:#e8edf2;font-size:13px;width:auto!important}small{display:block;color:#66717e;font-size:12px}i{color:#7b8590;font-style:normal}
.lv{display:inline-block;padding:1px 8px;border-radius:4px;font-size:13px;font-weight:600;white-space:nowrap}.key{color:#b3261e;font-size:12px;margin-left:4px;white-space:nowrap}
.full .lv{background:#dcefe2;color:#14532d}.near .lv{background:#e2edf9;color:#123f73}.soso .lv{background:#fdeec4;color:#6b4700}.diff .lv{background:#fbd9d5;color:#8c1d13}.unk .lv{background:#e9e0f5;color:#4b2a80}.none .lv{background:#e1e4e8;color:#353f4a}
mark{background:#ffd54d;color:inherit;padding:0 1px}.warn{background:#fff4d6;border:1px solid #e0b84a;border-radius:6px;padding:10px 14px;margin:12px 0}
details{margin:14px 0}summary{cursor:pointer;font-weight:600;font-size:16px;padding:6px 0}li{margin:4px 0;overflow-wrap:anywhere}.hide{display:none}
@media print{body{background:#fff;font-size:11px}main{padding:0;max-width:none}.sum button{border:0}table{min-width:0}tr{break-inside:avoid}}"""
JS = """const B=[...document.querySelectorAll('.sum button')];B.forEach(b=>b.onclick=()=>{const on=b.getAttribute('aria-pressed')!=='true';B.forEach(x=>x.setAttribute('aria-pressed','false'));b.setAttribute('aria-pressed',on);const f=on?b.dataset.f:'';
document.querySelectorAll('tr.r').forEach(r=>r.classList.toggle('hide',!!f&&!(f==='key'?r.dataset.k==='1':r.classList.contains(f))));
document.querySelectorAll('tr.cat').forEach(c=>{let n=c.nextElementSibling,s=false;while(n&&!n.classList.contains('cat')){if(!n.classList.contains('hide'))s=true;n=n.nextElementSibling}c.classList.toggle('hide',!s)});
if(f==='near'||f==='full'){document.getElementById(f).open=true}})"""

def write(path, ck, xl, pdf):
    o = ck.out; main = [x for x in o if x["sec"] == "main"]; deal = [x for x in o if x["sec"] == "deal" and x["lv"] not in (FULL, NEAR)]
    pt = [x for x in main if x["lv"] not in (FULL, NEAR)]
    near = [x for x in o if x["lv"] == NEAR]; full = [x for x in o if x["lv"] == FULL]
    shown = pt + deal + near + full; c = Counter(x["lv"] for x in shown); key = sum(x["key"] for x in shown)
    w = []
    if ck.p.empty_pages: w.append("PDFの %s ページ目は画像だけで、文字を読めません。この部分は照合できていないため、目視してください。" % "、".join(map(str, ck.p.empty_pages)))
    if ck.x.lost and len(ck.x.lost) > len(ck.d["anchors"]) * 0.15: w.append("EXCELの見出しが定型と大きく違います（%d件見つからず）。別の書式の可能性があり、結果は信頼できません。" % len(ck.x.lost))
    if not ck.x.org: w.append("前案件のシート（%s）がないため、消し忘れの検出は一部しか働きません。" % ck.d["org"])
    un = ck.unmatched()
    btn = "".join('<button data-f="%s" aria-pressed="false" class="%s"><span class="lv">%s</span><b>%d</b></button>' % (CLS[l], CLS[l], l, c[l]) for l in (DIFF, SOSO, UNK, NONE, NEAR, FULL))
    h = """<!DOCTYPE html><html lang="ja"><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; script-src 'unsafe-inline'">
<meta name="viewport" content="width=device-width"><title>重説チェック結果</title><style>%s</style></head><body><main><h1>重要事項説明書 チェック結果</h1>
<p class="info">EXCEL：%s（シート「%s」）<br>PDF：%s（%dページ）<br>作成：%s</p>%s<div class="sum"><button data-f="key" aria-pressed="false"><span class="key">重要</span><b>%d</b></button>%s</div>
<p class="info">件数を押すと、その一致度だけに絞り込みます。もう一度押すと戻ります。機械的な照合のため、見落としや誤った指摘が含まれます。最終確認は必ず人が行ってください。</p>
<h2>1. 修正・確認が必要な箇所（%d件）</h2>%s<h2>2. 仕入れと販売など、取引の違いで異なる可能性がある項目（%d件）</h2>%s
<details id="near"><summary>3. ほぼ一致（表記の違いだけ・%d件）</summary>%s</details><details id="full"><summary>4. 完全一致（%d件）</summary>%s</details>
<details><summary>5. PDFにあって、EXCELに似た文がないもの（参考・%d件）</summary><ul>%s</ul></details>
<details open><summary>6. 照合していないもの</summary><ul>%s</ul></details></main><script>%s</script></body></html>""" % (
        CSS, e(xl), e(ck.x.name), e(pdf), ck.p.pages, datetime.datetime.now().strftime("%Y年%m月%d日 %H:%M"), "".join('<p class="warn">%s</p>' % e(t) for t in w), key, btn,
        len(pt), table(pt), len(deal), table(deal), len(near), table(near), len(full), table(full), len(un), "".join("<li><small>%s</small>%s</li>" % (e(p), e(s)) for p, s in un),
        "".join("<li>%s</li>" % e(s) for s in ck.d["unchecked"]) + "".join("<li>%s</li>" % e(s if "：" in s else s + "：EXCEL・PDFとも記載や選択が読み取れない") for s in dict.fromkeys(ck.skipped)), JS)
    with open(path, "w", encoding="utf-8") as f: f.write(h)
    return dict(c), key, len(pt)
