# -*- coding: utf-8 -*-
"""重説チェッカー 画面。使い方: 重説チェッカー.exe [EXCEL PDF [-o 出力.html] [--no-open]]"""
import sys, os, threading, datetime, traceback

def _block(ev, args):                       # このアプリからの通信をすべて止める
    if ev in ("socket.connect", "socket.bind", "socket.getaddrinfo", "socket.gethostbyname", "socket.sendto", "socket.sendmsg", "urllib.Request"):
        raise PermissionError("通信は禁止されています: " + ev)
sys.addaudithook(_block)

HERE = os.path.dirname(os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__))
def defs():
    p = os.path.join(HERE, "項目定義.json")
    return p if os.path.exists(p) else os.path.join(getattr(sys, "_MEIPASS", HERE), "項目定義.json")

def check(xl, pdf, out=None, folder=None):
    from engine import Checker
    import report
    if not out:
        n = os.path.splitext(os.path.basename(xl))[0]
        out = os.path.join(folder or os.path.dirname(os.path.abspath(xl)), "チェック結果_%s_%s.html" % (n, datetime.datetime.now().strftime("%Y%m%d_%H%M%S")))
    ck = Checker(xl, pdf, defs()); ck.run()
    return (out,) + report.write(out, ck, xl, pdf)

def message(ex):
    if isinstance(ex, PermissionError) and "通信" not in str(ex): return "ファイルを開けないか、保存先に書き込めません。\n%s" % (ex.filename or ex)
    if isinstance(ex, ValueError): return str(ex)
    return "読み取れませんでした。EXCELは .xlsx / .xlsm、PDFは破損のないものを指定してください。\n\n%s: %s" % (type(ex).__name__, ex)

def gui():
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox
    try:
        import ctypes; ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception: pass
    r = tk.Tk(); r.title("重説チェッカー（オフライン）"); r.minsize(720, 330)
    try: r.iconbitmap(default=os.path.join(getattr(sys, "_MEIPASS", HERE), "app.ico"))
    except tk.TclError: pass
    r.columnconfigure(0, weight=1)
    ttk.Style().configure(".", font=("Yu Gothic UI", 11))
    f = ttk.Frame(r, padding=20); f.grid(sticky="nsew"); f.columnconfigure(1, weight=1)
    ttk.Label(f, text="重要事項説明書のPDFとEXCELを照合します", font=("Yu Gothic UI", 15, "bold")).grid(columnspan=3, sticky="w")
    ttk.Label(f, text="インターネットには接続しません。元のファイルは変更しません。").grid(columnspan=3, sticky="w", pady=(0, 14))
    xv, pv, ov = tk.StringVar(), tk.StringVar(), tk.StringVar()
    def pick(v, t):
        d = os.path.dirname(xv.get() or pv.get()) or None
        p = filedialog.askdirectory(initialdir=d) if t is None else filedialog.askopenfilename(filetypes=t, initialdir=d)
        if p:
            v.set(os.path.normpath(p))
            if v is xv and not ov.get(): ov.set(os.path.dirname(os.path.normpath(p)))
    for i, (l, v, t) in enumerate((("EXCEL（成果物）", xv, [("EXCEL", "*.xlsx *.xlsm")]), ("PDF（元の書類）", pv, [("PDF", "*.pdf")]), ("結果の保存先", ov, None)), 2):
        ttk.Label(f, text=l).grid(row=i, column=0, sticky="w", pady=5); ttk.Entry(f, textvariable=v).grid(row=i, column=1, sticky="ew", padx=10)
        ttk.Button(f, text="選ぶ…", command=lambda v=v, t=t: pick(v, t)).grid(row=i, column=2)
    st = tk.StringVar(value="EXCELとPDFを選んで「チェック開始」を押してください。"); bar = ttk.Progressbar(f, mode="indeterminate")
    b = ttk.Button(f, text="チェック開始"); b.grid(row=5, column=0, columnspan=3, sticky="ew", ipady=6, pady=(16, 8)); bar.grid(row=6, columnspan=3, sticky="ew")
    ttk.Label(f, textvariable=st, wraplength=660).grid(row=7, columnspan=3, sticky="w", pady=8)
    res = {}
    def poll():
        if not res: return r.after(150, poll)
        bar.stop(); b.state(["!disabled"])
        if "err" in res: st.set("チェックできませんでした。"); messagebox.showerror("重説チェッカー", res["err"])
        else:
            out, c, k, n = res["ok"]; st.set("完了：修正・確認が必要な箇所 %d件（重要の合計 %d件）\n%s" % (n, k, out)); os.startfile(out)
    def go():
        x, p, o = xv.get().strip(), pv.get().strip(), ov.get().strip()
        if not (os.path.isfile(x) and os.path.isfile(p)): return messagebox.showwarning("重説チェッカー", "EXCELとPDFを選んでください。")
        if o and not os.path.isdir(o): return messagebox.showwarning("重説チェッカー", "結果の保存先が見つかりません。")
        res.clear(); b.state(["disabled"]); bar.start(12); st.set("照合しています…（10秒ほどかかります）")
        def run():
            try: res["ok"] = check(x, p, folder=o or None)
            except Exception as ex: res["err"] = message(ex)
        threading.Thread(target=run, daemon=True).start(); poll()
    b.configure(command=go)
    if "--selftest" in sys.argv: r.after(800, r.destroy)
    r.mainloop()

if __name__ == "__main__":
    a = [v for v in sys.argv[1:] if not v.startswith("--")]
    out = None
    if "-o" in a: i = a.index("-o"); out = os.path.abspath(a[i+1]); del a[i:i+2]
    if len(a) >= 2:
        try:
            r = check(a[0], a[1], out)
            if sys.stdout: print(r)
            if "--no-open" not in sys.argv: os.startfile(r[0])
        except Exception as ex:
            if sys.stderr: traceback.print_exc()
            sys.exit(1)
    else: gui()
