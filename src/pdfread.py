# -*- coding: utf-8 -*-
"""PDFの文字・四角囲み・斜線を読み取り、1本の文字列(索引付き)にする。"""
import re, bisect, unicodedata
import pymupdf

ON = "■☑☒✓✔●◉"
OFF = "□☐"
CIRC = "○〇◯"

def norm(s):
    """全角半角・空白・ダッシュ・第一種/第1種などの表記差をならす"""
    s = unicodedata.normalize("NFKC", str(s))
    s = re.sub(r"[\s\u200b\u3000]", "", s)
    s = re.sub(r"[〜∼～]", "~", s)
    s = re.sub(r"[−‐‑–—―]", "-", s)
    s = re.sub(r"[〇◯]", "○", s)
    s = re.sub(r"[☑☒✓✔●◉]", "■", s).replace("☐", "□")
    for a, b in zip("一二三", "123"):
        s = s.replace("第%s種" % a, "第%s種" % b)
    return s

class Pdf:
    def __init__(self, path):
        self.doc = pymupdf.open(path)
        if self.doc.needs_pass:
            raise ValueError("PDFにパスワードがかかっています。解除したPDFを指定してください。")
        self.ch, self.raw, self.meta = [], [], []   # 正規化文字 / 元文字 / (page,half,x0,y0,x1,y1,line,box,struck)
        self.h, self.v = {}, {}
        self.linestart = set()
        self.empty_pages = []
        self._line = 0
        for pn, p in enumerate(self.doc):
            self._page(pn, p)
        self.S = re.sub(r"第([一二三])種", lambda m: "第%d種" % ("一二三".index(m[1])+1), "".join(self.ch))
        self.ch = list(self.S)
        self.pages = len(self.doc)

    def _page(self, pn, p):
        chars = []
        for b in p.get_text("rawdict")["blocks"]:
            for l in b.get("lines", []):
                for s in l["spans"]:
                    for c in s["chars"]:
                        if c["c"].strip():
                            chars.append((c["c"],) + tuple(c["bbox"]) + (s["size"],))
        if len(chars) < 30 and p.get_images():
            self.empty_pages.append(pn + 1)
        hs, vs, boxes, diag = self._lines(p)
        self.h[pn], self.v[pn] = hs, vs
        W, H = p.rect.width, p.rect.height
        halves = [(0, W)]
        if W > H * 1.2 and not any(c[1] < W/2 - 1 and c[3] > W/2 + 1 for c in chars):
            halves = [(0, W/2), (W/2, W)]
        boxes += self._assemble(hs, vs)
        for hi, (a, b) in enumerate(halves):
            cs = [c for c in chars if a <= (c[1]+c[3])/2 < b]
            cs.sort(key=lambda c: (c[2]+c[4])/2)
            rows = []
            for c in cs:
                y = (c[2]+c[4])/2
                if rows and abs(rows[-1][0]-y) < max(2.5, c[5]*0.35):
                    rows[-1][1].append(c)
                else:
                    rows.append([y, [c]])
            for y, r in rows:
                r.sort(key=lambda c: c[1])
                self._line += 1
                self.linestart.add(len(self.ch))
                bx = self._hug(r, boxes)
                for k, c in enumerate(r):
                    cx, cy = (c[1]+c[3])/2, (c[2]+c[4])/2
                    st = any(d[0] <= cx <= d[2] and d[1] <= cy <= d[3] for d in diag)
                    m = (pn, hi, c[1], c[2], c[3], c[4], self._line, bx.get(k), st)
                    n = norm(c[0])
                    for j, q in enumerate(n):
                        self.ch.append(q); self.raw.append(c[0] if j == 0 else ""); self.meta.append(m)

    def _lines(self, p):
        hs, vs, boxes, diag = [], [], [], []
        def seg(x0, y0, x1, y1):
            if abs(y1-y0) <= 1.6 and x1-x0 > 3: hs.append((x0, x1, (y0+y1)/2))
            elif abs(x1-x0) <= 1.6 and y1-y0 > 3: vs.append((y0, y1, (x0+x1)/2))
        for g in p.get_drawings():
            curve = any(i[0] == "c" for i in g["items"])
            r = g["rect"]
            if curve and 8 < r.width < 260 and 7 < r.height < 34 and g["type"] != "f":
                boxes.append((r.x0, r.y0, r.x1, r.y1, 7)); continue
            for i in g["items"]:
                if i[0] == "re":
                    q = i[1]
                    if q.width <= 1.6 or q.height <= 1.6: seg(q.x0, q.y0, q.x1, q.y1)
                    elif g["type"] != "f":
                        seg(q.x0, q.y0, q.x1, q.y0); seg(q.x0, q.y1, q.x1, q.y1)
                        seg(q.x0, q.y0, q.x0, q.y1); seg(q.x1, q.y0, q.x1, q.y1)
                elif i[0] == "l":
                    a, b = i[1], i[2]
                    x0, x1, y0, y1 = min(a.x, b.x), max(a.x, b.x), min(a.y, b.y), max(a.y, b.y)
                    if x1-x0 > 25 and y1-y0 > 6: diag.append((x0, y0, x1, y1))
                    else: seg(x0, y0, x1, y1)
        return hs, vs, boxes, diag

    @staticmethod
    def _assemble(hs, vs):
        """縦線の組と上下の横線から小さな四角を組み立てる"""
        out = []
        vv = sorted([v for v in vs if 8 <= v[1]-v[0] <= 30], key=lambda v: v[2])
        for i, l in enumerate(vv):
            for r in vv[i+1:]:
                w = r[2]-l[2]
                if w > 260: break
                if w < 6 or abs(l[0]-r[0]) > 1.5 or abs(l[1]-r[1]) > 1.5: continue
                if all(any(h[0] <= l[2]+2 and h[1] >= r[2]-2 and abs(h[2]-y) <= 1.8 for h in hs) for y in (l[0], l[1])):
                    out.append((l[2], l[0], r[2], l[1], 0))
        return out

    @staticmethod
    def _hug(row, boxes):
        """文字にぴったり沿った囲みだけを「選択」とみなす(表の枠は除く)"""
        res = {}
        for bi, b in enumerate(boxes):
            ks = [k for k, c in enumerate(row) if b[0]-1 <= (c[1]+c[3])/2 <= b[2]+1 and b[1]-2 <= (c[2]+c[4])/2 <= b[3]+2]
            if not ks: continue
            size = row[ks[0]][5]; pad = max(3.2, size*0.32) + b[4]
            if row[ks[0]][1]-b[0] <= pad and b[2]-row[ks[-1]][3] <= pad and b[3]-b[1] <= size*1.9 + b[4]:
                for k in ks: res[k] = bi + 1
        return res

    # ---- 取り出し ----
    def text(self, idx, marks=True, raw=False):
        out, cur = [], None
        for i in idx:
            m = self.meta[i]; key = (m[6], m[7]) if m[7] else None
            if marks and key != cur:
                if cur: out.append("〕")
                if key: out.append("〔")
                cur = key
            out.append(self.raw[i] if raw else self.ch[i])
        if marks and cur: out.append("〕")
        return "".join(out)

    def where(self, i):
        m = self.meta[i]
        return "p.%d%s" % (m[0]+1, "左" if m[1] == 0 and self._split(m[0]) else ("右" if m[1] == 1 else ""))

    def _split(self, pn):
        r = self.doc[pn].rect
        return r.width > r.height*1.2

    def band(self, a, b):
        """見出し(索引a..b)が入っている表の行を横線から求め、その中の文字索引を返す"""
        m = self.meta[a]; x = (m[2]+self.meta[b-1][4])/2 if self.meta[b-1][6] == m[6] else m[2]+3
        y = (m[3]+m[5])/2
        up = [h[2] for h in self.h[m[0]] if h[0]-1 <= x <= h[1]+1 and h[2] < y-3]
        dn = [h[2] for h in self.h[m[0]] if h[0]-1 <= x <= h[1]+1 and h[2] > y+3]
        if not up or not dn: return None
        t, d = max(up), min(dn)
        if d-t > 230: return None
        lo = a
        while lo > 0 and self.meta[lo-1][:2] == m[:2] and self.meta[lo-1][5] > t-2: lo -= 1
        out, i = [], lo
        while i < len(self.ch) and self.meta[i][:2] == m[:2]:
            q = self.meta[i]; yc = (q[3]+q[5])/2
            if yc > d+2: break
            if t <= yc <= d and q[2] >= m[2]-2 and not (a <= i < b): out.append(i)
            i += 1
        return out

    def checked_cells(self):
        """○や■の印と、その右のセルの文言を返す(法令一覧など)"""
        res = []
        for i, c in enumerate(self.ch):
            if c not in "○■": continue
            m = self.meta[i]; y = (m[3]+m[5])/2; x = m[4]+8
            hs = [h[2] for h in self.h[m[0]] if h[0]-1 <= x+8 <= h[1]+1]
            t = max([v for v in hs if v < y-3], default=y-7); d = min([v for v in hs if v > y+3], default=y+7)
            if d-t > 90: t, d = y-7, y+7
            right = min([v[2] for v in self.v[m[0]] if v[2] > x+20 and v[0]-1 <= y <= v[1]+1], default=m[4]+170)
            j, s = max(0, i-400), []
            for k in range(j, min(len(self.ch), i+400)):
                q = self.meta[k]
                if q[:2] == m[:2] and t <= (q[3]+q[5])/2 <= d and m[4] <= (q[2]+q[4])/2 <= right and k != i:
                    s.append(self.ch[k])
            res.append((i, "".join(s)))
        return res
