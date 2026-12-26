# -*- coding: utf-8 -*-
"""EXCELとPDFの照合。通信は一切しない。"""
import re, json, zipfile, datetime, posixpath
import xml.etree.ElementTree as ET
import openpyxl, warnings
warnings.filterwarnings("ignore", module="openpyxl")
from rapidfuzz import fuzz
from pdfread import Pdf, norm

FULL, NEAR, SOSO, DIFF, UNK, NONE = "完全一致", "ほぼ一致", "まぁまぁ一致", "完全に不一致", "一致度不明", "項目不存在"
MARK = r"■|□|\(○\)|\(\)(?=[a-zア-ン]\.)|○"

class Excel:
    def __init__(self, path, d):
        self.path = path
        self.wb = openpyxl.load_workbook(path, data_only=True)
        names = self.wb.sheetnames
        name = d["sheet"] if d["sheet"] in names else next((n for n in names if "重要事項" in n and "ORG" not in n.upper()), None)
        if not name:
            raise ValueError("EXCELに「%s」シートがありません。" % d["sheet"])
        self.name, self.ws = name, self.wb[name]
        self.org = self.wb[d["org"]] if d["org"] in names else None
        self.shift, self.lost = [], []
        col = {}
        for c, r, t in d["anchors"]:
            if c not in col:
                col[c] = [(x.row, norm(x.value)) for x in self.ws[c] if x.value is not None]
            hit = [a for a, v in col[c] if v == t]
            if hit: self.shift.append((r, min(hit, key=lambda a: abs(a-r)) - r))
            else: self.lost.append(t)
        self.shift.sort()

    def addr(self, a):
        m = re.fullmatch(r"([A-Z]+)(\d+)", a); r = int(m[2]); s = 0
        for q, v in self.shift:
            if q <= r: s = v
            else: break
        return "%s%d" % (m[1], max(1, r+s))

    def v(self, a, ws=None):
        x = (ws or self.ws)[self.addr(a)].value
        if x is None: return ""
        if isinstance(x, (datetime.datetime, datetime.date)): return "%d年%d月%d日" % (x.year, x.month, x.day)
        if isinstance(x, float) and x == int(x): x = int(x)
        return str(x).strip()

    def fill(self, tpl, ws=None):
        return re.sub(r"\{([A-Z]+\d+)\}", lambda m: self.v(m[1], ws), tpl)

    def refs(self, tpl):
        return "・".join(self.addr(a) for a in re.findall(r"\{([A-Z]+\d+)\}", tpl))

    def on(self, a):
        if "~" in a:
            c, r = a.split("~"); return bool(re.search(r, norm(self.v(c))))
        return norm(self.v(a)) == "■"

    def shapes(self):
        """シート上に置かれた図形の文字(作業メモの消し忘れ)を拾う"""
        out = []
        try:
            z = zipfile.ZipFile(self.path); R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
            rel = lambda p: {e.get("Id"): e for e in ET.fromstring(z.read(p))} if p in z.namelist() else {}
            wbx = ET.fromstring(z.read("xl/workbook.xml")); wr = rel("xl/_rels/workbook.xml.rels")
            rid = next(s.get(R+"id") for s in wbx.iter() if s.tag.endswith("}sheet") and s.get("name") == self.name)
            sp = posixpath.normpath(posixpath.join("xl", wr[rid].get("Target"))) if not wr[rid].get("Target").startswith("/") else wr[rid].get("Target")[1:]
            for e in rel(posixpath.join(posixpath.dirname(sp), "_rels", posixpath.basename(sp)+".rels")).values():
                if not e.get("Type").endswith("/drawing"): continue
                t = e.get("Target"); dp = t[1:] if t.startswith("/") else posixpath.normpath(posixpath.join(posixpath.dirname(sp), t))
                for an in ET.fromstring(z.read(dp)):
                    tx = "".join(x.text or "" for x in an.iter() if x.tag.endswith("/main}t"))
                    rows = [int(x.text) for x in an.iter() if x.tag.endswith("}row")]
                    if tx.strip() and rows: out.append((rows[0]+1, tx.strip()))
        except (KeyError, StopIteration, ET.ParseError):
            pass
        return out

ERA = {"明治": 1867, "大正": 1911, "昭和": 1925, "平成": 1988, "令和": 2018, "M": 1867, "T": 1911, "S": 1925, "H": 1988, "R": 2018}
DATE = re.compile(r"(?:(明治|大正|昭和|平成|令和|[MTSHR])(\d{1,2}|元)|(\d{4}))[年./-](\d{1,2})[月./-](\d{1,2})日?")
def dates(s):
    out = []
    for m in DATE.finditer(s):
        y = int(m[3]) if m[3] else ERA[m[1]] + (1 if m[2] == "元" else int(m[2]))
        out.append(((y, int(m[4]), int(m[5])), m.start(), m.end()))
    return out
def num(s):
    m = re.search(r"\d[\d,]*(?:\.\d+)?", s); return float(m[0].replace(",", "")) if m else None
def digits(s): return re.findall(r"\d+(?:\.\d+)?", s)

class Checker:
    def __init__(self, xl, pdf, defs):
        self.d = json.load(open(defs, encoding="utf-8"))
        self.x, self.p = Excel(xl, self.d), Pdf(pdf)
        self.S, self.out, self.skipped = self.p.S, [], []
        self.M = self.p.text(range(len(self.S)))
        self.Mi, k = [], 0                                   # 囲み記号つき文字列 → 索引
        for ch in self.M:
            self.Mi.append(min(k, len(self.S)-1)); k += ch not in "〔〕"
        self.R = re.sub(r"\(?2m以上の?接道[^)]{0,10}\)?", lambda m: "＃"*len(m[0]), self.S)

    def add(self, it, lv, ex, px, note="", key=False, ref="", at=None, sec=None):
        self.out.append(dict(cat=it["cat"], name=it["name"], lv=lv, ex=str(ex), px=str(px), note=note, key=key, ref=ref,
                             page=self.p.where(at) if at is not None else "", sec=sec or ("deal" if it.get("deal") else "main")))

    def run(self):
        for it in self.d["items"]:
            getattr(self, "k_" + it["kind"])(it)
        self.conflicts()
        for r, t in self.x.shapes():
            self.add(dict(cat="Ⅲ〜Ⅴ 容認事項・添付書類", name="シート上の図形・メモ"), NONE, t, "", "図形の文字が残っています。作業メモなら提出前に削除", True, "%d行付近" % r)
        return self.out

    # ---- PDFの範囲を決める ----
    def occ(self, labels, idx=None):
        """見出しの出現位置。行頭にあるものを優先"""
        s = self.S if idx is None else self.p.text(idx, False)
        hit = {}
        for l in labels:
            for m in re.finditer(l, s): hit.setdefault(m.start(), m.end())
        res = [(a, b) for a, b in sorted(hit.items()) if b > a]
        if idx is None: res.sort(key=lambda t: t[0] not in self.p.linestart)
        return res

    def regions(self, it):
        win = it.get("win", 120); scope = it.get("scope", "both"); out = []
        if it.get("within"):
            for a, b in self.occ([it["within"]]):
                for idx in (self.p.band(a, b), list(range(b, min(len(self.S), b+200)))):
                    if not idx: continue
                    for q, r in self.occ(it["labels"], idx):
                        out.append((idx[q], idx[q:r], idx[r:r+win]))
            return out
        for a, b in self.occ(it["labels"]):
            if scope in ("both", "band"):
                g = self.p.band(a, b)
                if g: out.append((a, list(range(a, b)), g[:400]))
            if scope in ("both", "win"):
                out.append((a, list(range(a, b)), list(range(b, min(len(self.S), b+win)))))
        return out

    # ---- 値 ----
    def k_value(self, it):
        ex = self.x.fill(it["xl"]); n = norm(ex); vt = it["vt"]; ref = self.x.refs(it["xl"])
        if vt == "date":
            q = dates(n); ev = q[0][0] if q else None
        elif vt == "num": ev = num(n)
        elif vt == "md": ev = tuple(int(v) for v in re.findall(r"\d+", n)) or None
        else: ev = re.sub(r"^番$|^[-ー]+$", "", n) or None
        if ev in (None, ""): ex = ""
        elif vt == "num": ex = re.search(r"\d[\d,]*(?:\.\d+)?", n)[0]
        off = it.get("box") and not self.x.on(it["box"])
        cand = []                                            # (値, 表示, 索引)
        for r in it.get("re", []):
            if it.get("within"):
                for a, b in self.occ([it["within"]]):
                    idx = self.p.band(a, b) or list(range(b, min(len(self.S), b+200)))
                    for m in re.finditer(r, self.p.text(idx, False)): cand.append((m[1], m[1], idx[m.start(1)], idx[m.start(1):m.end(1)]))
                    if cand: break
            else:
                for m in re.finditer(r, self.S): cand.append((m[1], m[1], m.start(1), range(m.start(1), m.end(1))))
            if cand: break
        c2 = []
        for v, s, i, g in cand:
            w = dates(v)[0][0] if vt == "date" and dates(v) else num(v) if vt == "num" else tuple(int(k) for k in re.findall(r"\d+", v)) if vt == "md" else v
            c2.append((w, self.p.text(g, False, True), i))
        if it["labels"]:
            for a, lab, idx in self.regions(it):
                t = self.p.text(idx, False)
                if vt == "date":
                    ds = [(q[0], idx[q[1]], idx[q[1]:q[2]], q[1]) for q in dates(t)]
                    if it.get("both"):
                        lo = max(0, a-it.get("win", 40)); t2 = self.S[lo:a]
                        ds += [(q[0], lo+q[1], range(lo+q[1], lo+q[2]), len(t2)-q[2]) for q in dates(t2)]
                    ds.sort(key=lambda q: q[3]); c2 += [(q[0], self.p.text(q[2], False, True), q[1]) for q in ds[:2]]
                elif vt == "num":
                    for m in re.finditer(r"([\d,]+(?:\.\d+)?)" + it.get("unit", ""), t): c2.append((num(m[1]), self.p.text(idx[m.start():m.end()], False, True), idx[m.start()]))
                elif vt == "chiban":
                    for m in re.finditer(r"\d+番(?:地)?\d*", t): c2.append((m[0], self.p.text(idx[m.start():m.end()], False, True), idx[m.start()]))
                elif t:
                    if ev:
                        k = t.find(ev)
                        if k >= 0: c2.insert(0, (ev, self.p.text(idx[k:k+len(ev)], False, True), idx[k])); break
                        if it.get("mode") == "company":
                            f = lambda s: re.findall(r"[一-龥]{2}電力", s)
                            if f(ev) and f(ev)[0] in f(t):
                                k = t.find(f(ev)[0]); c2.insert(0, (ev, self.p.text(idx[k:k+7], False, True), idx[k])); break
                    al = fuzz.partial_ratio_alignment(ev, t) if ev and len(t) >= len(ev) else None
                    if al and al.score >= 60: g = idx[al.dest_start:al.dest_end+6]
                    else: g = idx[:30]
                    c2.append((self.p.text(g, False), self.p.text(g, False, True), g[0]))
        if vt == "chiban": c2.sort(key=lambda c: 0)
        if not c2:
            if off and not ex: return self.skipped.append(it["name"])
            if it.get("optional") and not ex: return
            if not ex: return self.skipped.append(it["name"])
            return self.add(it, NONE, ex, "", "PDFに対応する記載が見つかりません", False, ref)
        hit = next((c for c in c2 if c[0] == ev), None) if ev is not None else None
        if hit:
            same = re.sub(r"\s", "", ex) == re.sub(r"\s", "", hit[1]) or (vt == "num" and num(ex) is not None and ex.replace(",", "") == hit[1].replace(",", ""))
            if off: return self.add(it, DIFF, ex + "（□ 未選択）", hit[1], "値は同じだが、EXCELのチェックが入っていない", True, self.x.addr(it["box"]), hit[2])
            return self.add(it, FULL if same else NEAR, ex, hit[1], "" if same else "表記の違いのみ", False, ref, hit[2])
        w = c2[0]
        if ev is None:
            if it.get("optional"): return
            return self.add(it, DIFF, "（空欄）", w[1], "EXCELが空欄（転記漏れの可能性）", True, ref, w[2])
        if vt in ("text",):
            best = max(c2, key=lambda c: fuzz.partial_ratio(ev, c[0])); r = fuzz.ratio(ev, best[0]); pr = fuzz.partial_ratio(ev, best[0])
            lv = SOSO if pr >= 60 else DIFF
            return self.add(it, lv, ex, best[1], "文言が違う", True, ref, best[2])
        a, b = norm(ex), norm(w[1])
        self.add(it, SOSO if (vt == "date" and sum(p == q for p, q in zip(ev, w[0])) == 2) or (vt != "date" and fuzz.ratio(a, b) >= 70) else DIFF, ex, w[1],
                 {"date": "日付が違う", "num": "数字が違う", "md": "日付が違う"}.get(vt, "番号が違う"), True, ref, w[2])

    # ---- 選択 ----
    def marked(self, idx, opts):
        """範囲内で選択されている項目と、書かれている項目"""
        t0, last = [], None
        for i in idx:                                        # 行の変わり目に改行を入れる
            if last is not None and self.p.meta[i][6] != last: t0.append([])
            if not t0: t0.append([])
            t0[-1].append(i); last = self.p.meta[i][6]
        t = "\n".join(self.p.text(g) for g in t0); sel, seen = [], []
        inner = re.findall(r"〔([^〕]*)〕", t); parts = re.split("(" + MARK + ")", t.replace("〔", "").replace("〕", ""))
        on = [parts[i+1] for i in range(1, len(parts)-1, 2) if parts[i] in ("■", "○", "(○)")]
        for name, _, rx in opts:
            one = len(rx) == 1
            f = (lambda s: re.match(r"[(\[]?" + rx + r"(?![一-龥])", s)) if one else (lambda s: re.search(rx, s.replace("\n", "")[:70]))
            if any((re.sub(r"[^一-龥]", "", s) == rx) if one else re.search(rx, s) for s in inner) or any(f(s) for s in on): sel.append(name)
            if re.search(rx, re.sub("[〔〕\n]", "", t)): seen.append(name)
        if len(sel) > 1 and all(len(o[2]) == 1 for o in opts if o[0] in sel):   # 有/無は最初の印だけを見る(次の項目を拾わない)
            pos = {o[0]: min([m.start() for m in re.finditer(r"〔[^〕]*%s[^〕]*〕|(?:■|○\)?)[(]?%s" % (o[2], o[2]), t)] or [9999]) for o in opts if o[0] in sel}
            sel = [min(pos, key=pos.get)]
        return sel, seen

    def k_choice(self, it):
        opts = it["opts"]; ex = [o[0] for o in opts if any(self.x.on(b) for b in o[1])]
        ref = "・".join(self.x.addr(b.split("~")[0]) for o in opts if o[0] in ex for b in o[1] if self.x.on(b)) or self.x.addr(opts[0][1][0].split("~")[0])
        sel, at, seen, ctx, struck = [], None, [], "", False
        for a, lab, idx in self.regions(it):
            if it.get("self"):
                pre = self.p.text(range(max(0, lab[0]-5), lab[0]), False)
                if self.p.meta[lab[0]][7] or re.search(r"(?:■|○\)?)[^□■]{0,3}$", pre): sel, at = ["有"], a; break
                g, _ = self.marked(idx, opts)
                if g: sel, at = g, a; break
                if at is None: at = a; seen = ["無印"]
                continue
            if it.get("mode") == "keyword":
                t = self.p.text(idx, False); g = [o[0] for o in opts if re.search(o[2], t)]
                if g: sel, at = g[:1], a; break
                continue
            g, s = self.marked(idx, opts)
            if g:
                sel, at = g, a; struck = any(self.p.meta[i][8] for i in idx[:20]); break
            if at is None or (s and not seen):
                at, seen, ctx = a, s, self.p.text(idx[:45], False, True)
                h = re.search(it["hint"], self.S[a:a+300]) if it.get("hint") else None
                if h: ctx = self.p.text(range(a+h.start(), a+h.end()), False, True)
        if not sel and it.get("whole"):                      # 見出しで見つからない時は全文から
            g, _ = self.marked(range(len(self.S)), opts)
            if g:
                sel = g; rx = next(o[2] for o in opts if o[0] == g[0])
                at = next((m.start() for m in re.finditer(rx, self.S) if self.p.meta[m.start()][7] or self.S[max(0, m.start()-1)] == "■"), None)
        e = "・".join(ex)
        if it.get("self") and not sel and at is not None: sel = ["無"]; auto = True
        else: auto = False
        if sel:
            q = "・".join(sel)
            if set(sel) == set(ex): return self.add(it, FULL, e, q + ("（印なし）" if auto else ""), "", False, ref, at)
            if not ex: return self.add(it, DIFF, "（選択なし）", q, "EXCELの選択漏れ", True, ref, at)
            near = it.get("near") and set(ex + sel) <= set(it["near"])
            return self.add(it, SOSO if near or set(sel) & set(ex) else DIFF, e, q, "選択が違う", True, ref, at)
        if not ex:
            return self.skipped.append(it["name"])
        if at is None: return self.add(it, NONE, e, "", "PDFに対応する項目が見つかりません", False, ref)
        self.add(it, UNK, e, ctx, "PDFでどれが選択されているか読み取れません。原本を目視", True, ref, at)

    def k_flags(self, it):
        miss = 0
        for n, box in it["opts"]:
            ex = self.x.on(box); st = None; at = None
            for m in re.finditer(n, self.S):
                pre = self.S[max(0, m.start()-1):m.start()]
                if self.p.meta[m.start()][7] or pre == "■": st, at = True, m.start(); break
                if pre == "□": st, at = False, m.start()
            if st is None:
                if ex: self.add(dict(it, name=n), NONE, "該当", "", "PDFに対応する項目が見つかりません", True, self.x.addr(box))
                continue
            if st != ex: self.add(dict(it, name=n), DIFF, "該当" if ex else "該当なし", "該当" if st else "該当なし", "選択が違う", True, self.x.addr(box), at)
            else: self.add(dict(it, name=n), FULL, "該当" if ex else "該当なし", "該当" if st else "該当なし", "", False, self.x.addr(box), at)

    def k_anywhere(self, it):
        ex = self.x.fill(it["xl"]); n = norm(ex); k = self.S.find(n)
        if not n: return self.skipped.append(it["name"])
        if k >= 0: return self.add(it, FULL if n == re.sub(r"\s", "", ex) else NEAR, ex, self.p.text(range(k, k+len(n)), False, True), "PDF内に同じ記載あり", False, self.x.refs(it["xl"]), k)
        al = fuzz.partial_ratio_alignment(n, self.S)
        if al and al.score >= 85: self.add(it, SOSO, ex, self.p.text(range(al.dest_start, al.dest_end), False, True), "一部の文字が違う", True, self.x.refs(it["xl"]), al.dest_start)
        else: self.add(it, NONE, ex, "", "PDFに同じ記載がありません（売主側の情報が違う取引なら問題なし）", False, self.x.refs(it["xl"]), sec="deal")

    def k_extra(self, it):
        for r in it["rows"]:
            v = [self.x.v(c + str(r)) for c in it["cols"]]
            if any(v):
                t = norm("%s番%s" % (v[1], v[2]).strip()) if v[1] else norm(v[0]); k = self.S.find(t)
                self.add(it, NEAR if k >= 0 else NONE, " ".join(v), t if k >= 0 else "", "" if k >= 0 else "PDFに同じ地番がありません", k < 0, self.x.addr("D%d" % r), k if k >= 0 else None)

    # ---- 文章 ----
    @staticmethod
    def sents(t):
        out = []
        for l in re.split(r"\n+", t):
            for s in re.findall(r"[^。]+。?(?:[)）」』])*", l):
                if len(norm(s)) >= 7 and not re.fullmatch(r"\(?以下余白\)?。?", norm(s)): out.append(s.strip())
        return out

    def find(self, s):
        """(一致度%, 開始, 終了)"""
        n = re.sub(r"\(?以下余白\)?。?$", "", norm(s)); q = re.sub(r"^(?:\d{1,2}[.．]?|・|[○※])(?=[^\d.,年月日mM%号条])", "", n)
        q = re.sub(r"^・?本物件(?=[東西南北]{1,2}側約)", "", q)
        k = self.S.find(q)
        if k >= 0: return 100.0, k, k+len(q), q
        al = fuzz.partial_ratio_alignment(q, self.S)
        if not al: return 0, 0, 0, q
        return al.score, al.dest_start, al.dest_end, q

    def k_long(self, it):
        t = self.x.fill(it["xl"]); ref = self.x.refs(it["xl"]); ok = 0; ss = self.sents(t)
        if not ss: return self.skipped.append(it["name"])
        for s in ss:
            r, a, b, q = self.find(s); g = self.S[a:b]
            if r >= 97 and digits(q) == digits(g): ok += 1; continue
            if r >= 70: self.add(it, SOSO if digits(q) != digits(g) or r < 90 else NEAR, s, self.p.text(range(a, b), False, True), "文中の数字が違う" if digits(q) != digits(g) else "文言が一部違う", digits(q) != digits(g), ref, a)
            else: self.add(it, NONE, s, "", "PDFに同じ文が見つかりません", False, ref)
        if ok: self.add(it, FULL, "%d文が一致" % ok, "%d文中" % len(ss), "", False, ref)

    def k_tpl(self, it):
        """定型文。PDFと似ているのに違う文と、前案件の雛形と同じままの固有情報だけを指摘"""
        t = self.x.fill(it["xl"]); ref = self.x.refs(it["xl"]); ok = rest = 0
        city = lambda s: re.sub(r"[一-龥]{2,4}市", "〇市", norm(s))
        old = {city(s) for s in self.sents(self.x.fill(it["xl"], self.x.org))} if self.x.org else set()
        for s in self.sents(t):
            r, a, b, q = self.find(s); g = self.S[a:b]
            if r >= 97 and digits(q) == digits(g): ok += 1; continue
            if r >= 85 and len(q) >= 15:
                self.add(it, SOSO, s, self.p.text(range(a, b), False, True), "PDFと一部違う", digits(q) != digits(g), ref, a); continue
            rx = next((p for p in self.d["remnant"] if re.search(p, norm(s))), None)
            if rx and city(s) in old:
                self.add(it, UNK, s, "", "PDFに根拠がなく、ORGシート（前案件）と同じ内容。消し忘れでないか確認", True, ref)
            elif rx: self.add(it, NONE, s, "", "PDFに記載がない固有情報。根拠資料を確認", False, ref)
            else: rest += 1
        if ok: self.add(it, FULL, "%d文が一致" % ok, "", "", False, ref)
        if rest: self.skipped.append("%s：PDFにない定型文 %d文" % (it["name"], rest))

    # ---- 専用 ----
    def k_roads(self, it):
        T = it["types"]; used = set()
        for r in it["rows"]:
            d = norm(self.x.v("D%d" % r)); w, l, ty = (self.x.v(c + str(r)) for c in ("X", "AE", "T"))
            if not d: continue
            used.add(d); base = dict(it, name=d + "側道路"); hits = [m.start() for m in re.finditer("(?<![東西南北])" + d + "側", self.S)]
            if not hits: self.add(base, NONE, "幅員%s 接道%s" % (w, l), "", "PDFにこの方向の道路が見つかりません", True, self.x.addr("D%d" % r)); continue
            wi = lg = None; code = None
            for h in hits:
                t = self.R[h:h+75]; e = re.search(r"(?<=.{3})[東西南北]{1,2}側", t); t2 = t[:e.start()] if e else t
                m = re.search(r"([\d.]+)m(?:~約?([\d.]+)m)?", t2)
                if m and wi is None and "先" not in t2[:m.end()+2]:
                    wi = (m[0], h+m.start(), [float(v) for v in m.groups() if v])
                    m2 = re.search(r"([\d.]+)m", t2[m.end():])
                    if m2: lg = (m2[1], h+m.end()+m2.start())
                m = re.search(r"側:?(?:([A-D])(?:-?\(?([ア-エ])\)?)?)", t2)
                if m and code is None: code = ({"ア": 1, "イ": 2, "ウ": 3, "エ": 4}.get(m[2]) if m[1] == "A" else {"B": 5, "C": 6, "D": 8}[m[1]], m[0][1:], h)
                m = re.search(r"42条(?:第?1項(?:第?([1-5])号)|第?(2)項)", t2)
                if m and code is None: code = (int(m[1]) if m[1] else 6, m[0], h)
            law = {1: "42条1項1号", 2: "42条1項2号", 3: "42条1項3号", 4: "42条1項4号", 5: "42条1項5号", 6: "42条2項", 8: "建築基準法外"}
            ref = self.x.addr("X%d" % r)
            if wi:
                en = [float(v) for v in re.findall(r"\d+(?:\.\d+)?", norm(w))]
                if en == wi[2]: self.add(dict(base, name=d+"側道路の幅員"), NEAR, w, wi[0], "表記の違いのみ", False, ref, wi[1])
                else: self.add(dict(base, name=d+"側道路の幅員"), SOSO if set(en) & set(wi[2]) else DIFF, w or "（空欄）", wi[0], "範囲の片方が抜けている" if en and set(en) < set(wi[2]) else "数字が違う", True, ref, wi[1])
            else: self.add(dict(base, name=d+"側道路の幅員"), UNK, w, "", "PDFの幅員を読み取れません", True, ref)
            if lg:
                same = num(norm(l)) == float(lg[0])
                self.add(dict(base, name=d+"側の接道の長さ"), NEAR if same else DIFF, l or "（空欄）", lg[0]+"m", "表記の違いのみ" if same else "数字が違う", not same, self.x.addr("AE%d" % r), lg[1])
            n = num(norm(ty)); n = int(n) if n else None; el = "%s番（%s）" % (ty, law.get(n, "?")) if ty else "（空欄）"
            if code and code[0]:
                ok = code[0] == n
                self.add(dict(base, name=d+"側道路の種類"), FULL if ok else DIFF, el, "%s（%s）" % (code[1], law[code[0]]), "" if ok else "道路の種類が違う", not ok, self.x.addr("T%d" % r), code[2])
                if n and not any(self.x.on(b) for b, v in T.items() if v == n):
                    self.add(dict(base, name=d+"側道路の種類の□欄"), DIFF, "%d番が未選択" % n, el, "接面道路欄と種類欄が合わない（EXCEL内の矛盾）", True, "445〜469行")
            else: self.add(dict(base, name=d+"側道路の種類"), UNK, el, "", "PDFの道路種類を読み取れません", True, self.x.addr("T%d" % r))
        for m in re.finditer(r"([東西南北]{1,2})側(?:が|の)?幅員約?[\d.]+m", self.S):
            if m[1] not in used: used.add(m[1]); self.add(dict(it, name=m[1]+"側道路"), NONE, "", m[0], "EXCELにこの方向の道路がありません", True, "", m.start())

    def k_laws(self, it):
        ex = {}
        clean = lambda s: re.sub(r"\(.*$", "", re.sub(r"^\d+\.", "", norm(s)))
        a, b = it["rows"]
        for r in range(a, b):
            for c in it["cols"]:
                if norm(self.x.v(c+str(r))) not in ("■", "□"): continue
                i = openpyxl.utils.column_index_from_string(c); n = self.x.v(openpyxl.utils.get_column_letter(i+1)+str(r))
                if n: ex[clean(n)] = (self.x.on(c+str(r)), self.x.addr(c+str(r)), n)
        got = {}
        lo = min([self.S.find(k) for k in ex if self.S.find(k) >= 0] or [0]); hits = 0
        for i, t in self.p.checked_cells():
            for k in ex:
                if t.startswith(k) or (len(t) >= 4 and fuzz.ratio(k, t) >= 85): got[k] = i; hits += 1; break
        if not hits: return self.add(it, UNK, "・".join(k for k in ex if ex[k][0]), "", "PDFの法令欄の印を読み取れません", True)
        for k, (on, ad, n) in ex.items():
            if on and k in got: self.add(dict(it, name="法令："+k), FULL, "該当", "該当", "", False, ad, got[k])
            elif on: self.add(dict(it, name="法令："+k), DIFF, "該当", "印なし", "選択が違う", True, ad)
            elif k in got: self.add(dict(it, name="法令："+k), DIFF, "該当なし", "該当", "EXCELの選択漏れ", True, ad, got[k])

    def k_docs(self, it):
        h = [m.end() for m in re.finditer(it["head"], self.S)]
        a, b = it["rows"]; ex = [(self.x.v(c+str(r)), self.x.addr(c+str(r))) for c in it["cols"] for r in range(a, b+1, 2) if self.x.v(c+str(r))]
        best = []
        for s in h:
            g = [(m[1], s+m.start(1)) for m in re.finditer(r"\d{1,2}\.([^\d]{2,30}?)(?=\d{1,2}\.|\d*$)", self.S[s:s+700])]
            if len(g) > len(best): best = g
        if len(best) < 3: return self.add(it, UNK, "%d件" % len(ex), "", "PDFの添付書類一覧を読み取れません", False)
        f = lambda s: re.sub(r"[()し]", "", norm(s)); left = dict((f(n), (n, i)) for n, i in best); al = "|".join(left)
        for n, ad in ex:
            parts = [f(p) for p in re.split(r"、(?!中間|検査)", n)]; bad = [p for p in parts if p not in left]
            for p in parts: 
                if p in left: self.seen = True
            if not bad: self.add(dict(it, name="添付書類"), FULL, n, "・".join(left[p][0] for p in parts), "", False, ad, left[parts[0]][1])
            for p in bad:
                k = max(left, key=lambda q: fuzz.ratio(p, q))
                if fuzz.ratio(p, k) >= 75: self.add(it, SOSO, n, left[k][0], "書類名の文字が違う", True, ad, left[k][1]); parts.append(k)
                else: self.add(it, NONE, n, "", "PDFの一覧にない書類", False, ad)
            for p in parts: al = al.replace(p, "", 1) if p in left else al
        for p in al.split("|"):
            if p: self.add(it, NONE, "", left[p][0], "EXCELの一覧にない書類", True, "", left[p][1])

    def k_pdfonly(self, it):
        if not hasattr(self, "XT"):
            self.XT = "".join(norm(c.value) for r in self.x.ws.iter_rows() for c in r if c.value is not None)
        m = re.search(it["re"], self.S) or re.search(it["re"], self.M)
        if not m or re.search(it["kw"], self.XT): return
        k = re.search(it["re"], self.S)
        self.add(it, NONE, "", re.sub("[〔〕]", "", m[1]), "EXCELに対応する記載がありません", False, "", k.start(1) if k else self.Mi[m.start(1)])

    def conflicts(self):
        for c in self.d["conflicts"]:
            t = self.x.fill(c["xl"]) if c["xl"] else ""
            m = re.search(c["xre"], t) if c["xre"] else None
            if c["xre"] and not m: continue
            q = re.search(c["pre"], self.M)
            if not q or (c.get("pre2") and not re.search(c["pre2"], self.S)): continue
            if m: self.out = [o for o in self.out if not (o["lv"] == UNK and len(o["ex"]) > 12 and (o["ex"][:25] in m[0] or m[0][:25] in o["ex"]))]
            self.add(dict(cat="矛盾・消し忘れの検出", name=c["name"]), DIFF if c["xre"] else UNK, m[0][:160] if m else "", re.sub("[〔]", "【", q[0]).replace("〕", "】"), c["msg"], True, self.x.refs(c["xl"]) if c["xl"] else "", self.Mi[q.start()])

    def unmatched(self):
        """PDFの文のうちEXCELに似た文がないもの(参考)"""
        if not hasattr(self, "XT"): self.k_pdfonly(dict(re="(?!)", kw=""))
        out, pos = [], 0
        for m in re.finditer(r"[^。]{18,}?。", self.S):
            s = m[0]
            if len(s) > 260 or "□" in s or self.p.meta[m.start()][:2] != self.p.meta[m.end()-1][:2]: continue
            if re.search(r"[一-龥ぁ-ん]", s) and (fuzz.partial_ratio(s, self.XT) < 72): out.append((self.p.where(m.end()-1), s))
        return out
