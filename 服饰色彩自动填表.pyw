import json, os, re, shutil, subprocess, sys, tempfile, threading
import tkinter as tk
from tkinter import filedialog, messagebox

import customtkinter as ctk
from PIL import Image

try:
    from tkinterdnd2 import TkinterDnD, DND_FILES
    HAS_DND = True
except Exception:
    HAS_DND = False

HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPT = os.path.join(HERE, "textile_color_extract.py")
ICON_ICO = os.path.join(HERE, "assets", "icon.ico")
ICON_PNG = os.path.join(HERE, "assets", "icon.png")

if sys.platform == "win32":
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("TextileTrace.ColorFill")
    except Exception:
        pass
IMG_EXT = (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp")
IMG_TYPES = [("图片", "*.png *.jpg *.jpeg *.bmp *.tif *.tiff *.webp"), ("所有文件", "*.*")]

FONT = {"win32": "Microsoft YaHei UI", "darwin": "PingFang SC"}.get(sys.platform, "Noto Sans CJK SC")


SETTINGS = os.path.join(os.path.expanduser("~"), ".textiletrace.json")


def load_settings():
    try:
        with open(SETTINGS, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def save_settings(**kw):
    data = load_settings()
    data.update(kw)
    try:
        with open(SETTINGS, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except OSError:
        pass


def open_path(p):
    if sys.platform == "win32":
        os.startfile(p)
    elif sys.platform == "darwin":
        subprocess.Popen(["open", p])
    else:
        subprocess.Popen(["xdg-open", p])


def worker_cmd():
    if getattr(sys, "frozen", False):
        return [sys.executable, "--worker"]
    return [sys.executable.replace("pythonw.exe", "python.exe"), "-u", SCRIPT]
INDIGO = "#1F3A93"
INDIGO_HOVER = "#2B4FBF"
INK = "#1C2333"
MUTED = "#7A8499"
CARD = ("#FFFFFF", "#1E2433")
BG = ("#EEF1F7", "#141824")
LINE = ("#DDE2EC", "#2A3142")

ROW_RE = re.compile(r"^\[完成\] 第(\d+)行 (.+?): (.*)$")
COLOR_RE = re.compile(r"(主色|纹样色|点缀色):(\S+?)(#[0-9A-Fa-f]{6})\(([\d.]+)%,([^)]*)\)")

ctk.set_appearance_mode("light")


def text_on(hex_):
    r, g, b = (int(hex_[i:i + 2], 16) for i in (1, 3, 5))
    return "#111111" if (0.299 * r + 0.587 * g + 0.114 * b) > 150 else "#FFFFFF"


def F(size=13, weight="normal"):
    return ctk.CTkFont(family=FONT, size=size, weight=weight)


Base = ctk.CTk
if HAS_DND:
    class Base(ctk.CTk, TkinterDnD.DnDWrapper):
        def __init__(self, *a, **k):
            super().__init__(*a, **k)
            self.TkdndVersion = TkinterDnD._require(self)


class Card(ctk.CTkFrame):
    def __init__(self, master, title=None, **kw):
        super().__init__(master, fg_color=CARD, corner_radius=14, border_width=1, border_color=LINE, **kw)
        if title:
            ctk.CTkLabel(self, text=title, font=F(14, "bold"), text_color=(INK, "#E6EAF2"),
                         anchor="w").pack(fill="x", padx=18, pady=(14, 6))


class App(Base):
    def __init__(self):
        super().__init__()
        self.title("织迹 TextileTrace · 服饰色彩自动填表")
        self.after(300, self.set_icon)
        self.geometry("1180x760")
        self.minsize(1000, 640)
        self.configure(fg_color=BG)
        self.items, self.thumbs, self.out_path, self.inbox = [], [], None, None

        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        self._build_side()
        self._build_main()

        last = load_settings().get("target", "")
        default = os.path.join(HERE, "33副本近代蓝色系服饰数据库(3).xlsx")
        for p in (last, default):
            if p and os.path.exists(p):
                self.set_target(p)
                break

    def set_icon(self):
        try:
            if sys.platform == "win32" and os.path.exists(ICON_ICO):
                self.iconbitmap(ICON_ICO)
            elif os.path.exists(ICON_PNG):
                self._icon_img = tk.PhotoImage(file=ICON_PNG)
                self.iconphoto(True, self._icon_img)
        except tk.TclError:
            pass

    # ---------------- 左侧 ----------------
    def _build_side(self):
        side = ctk.CTkFrame(self, fg_color=INDIGO, corner_radius=0, width=330)
        side.grid(row=0, column=0, sticky="nsew")
        side.pack_propagate(False)

        ctk.CTkLabel(side, text="织迹", font=F(30, "bold"), text_color="white").pack(anchor="w", padx=26, pady=(28, 0))
        ctk.CTkLabel(side, text="近代蓝色系服饰 · 色彩与纹样自动填表", font=F(12),
                     text_color="#C9D4F5").pack(anchor="w", padx=26)
        strip = ctk.CTkFrame(side, fg_color="transparent", height=8)
        strip.pack(fill="x", padx=26, pady=(14, 18))
        for c in ("#0B2A5B", "#1F3A93", "#2E6DB4", "#4D96B9", "#87BDCA", "#D6ECF0"):
            ctk.CTkFrame(strip, fg_color=c, width=40, height=8, corner_radius=4).pack(side="left", fill="x", expand=True, padx=1)

        box = ctk.CTkFrame(side, fg_color="#18307A", corner_radius=12)
        box.pack(fill="x", padx=20)
        ctk.CTkLabel(box, text="目标表格", font=F(12, "bold"), text_color="#C9D4F5").pack(anchor="w", padx=14, pady=(12, 2))
        self.target_lbl = ctk.CTkLabel(box, text="未选择", font=F(13), text_color="white",
                                       anchor="w", justify="left", wraplength=260)
        self.target_lbl.pack(fill="x", padx=14)
        ctk.CTkButton(box, text="选择表格…", font=F(12), height=30, fg_color="#FFFFFF", text_color=INDIGO,
                      hover_color="#E3E9FA", corner_radius=8, command=self.pick_target).pack(anchor="w", padx=14, pady=12)

        opt = ctk.CTkFrame(side, fg_color="transparent")
        opt.pack(fill="x", padx=20, pady=(18, 0))
        ctk.CTkLabel(opt, text="选项", font=F(12, "bold"), text_color="#C9D4F5").pack(anchor="w", pady=(0, 6))
        saved = load_settings()
        self.inplace = ctk.BooleanVar(value=saved.get("inplace", False))
        self.replace = ctk.BooleanVar(value=saved.get("replace", False))
        self.force = ctk.BooleanVar(value=saved.get("force", False))
        self.keep = ctk.BooleanVar(value=saved.get("keep", False))
        for key, var in (("inplace", self.inplace), ("replace", self.replace),
                         ("force", self.force), ("keep", self.keep)):
            var.trace_add("write", lambda *_, k=key, v=var: save_settings(**{k: v.get()}))
        for text, var in (("直接写入目标表格（自动备份）", self.inplace),
                          ("已有图片的行换成新抠图", self.replace),
                          ("已填写的行重新计算", self.force),
                          ("保留 WPS 单元格图片格式", self.keep)):
            ctk.CTkSwitch(opt, text=text, variable=var, font=F(12), text_color="white",
                          progress_color="#6FA8FF", button_color="white",
                          fg_color="#3550A8").pack(anchor="w", pady=4)

        ctk.CTkLabel(opt, text="统一馆藏名（留空 = 用文件夹名）", font=F(12),
                     text_color="#C9D4F5").pack(anchor="w", pady=(12, 4))
        self.museum = ctk.CTkEntry(opt, font=F(12), height=32, corner_radius=8, border_width=0,
                                   fg_color="#18307A", text_color="white",
                                   placeholder_text="例如：故宫博物院", placeholder_text_color="#8FA0D6")
        self.museum.pack(fill="x")
        if saved.get("museum"):
            self.museum.insert(0, saved["museum"])
        self.museum.bind("<FocusOut>", lambda _: save_settings(museum=self.museum.get().strip()))

        bottom = ctk.CTkFrame(side, fg_color="transparent")
        bottom.pack(side="bottom", fill="x", padx=20, pady=24)
        self.status = ctk.CTkLabel(bottom, text="就绪", font=F(12), text_color="#C9D4F5", anchor="w")
        self.status.pack(fill="x")
        self.pb = ctk.CTkProgressBar(bottom, height=6, progress_color="#6FA8FF", fg_color="#18307A")
        self.pb.set(0)
        self.pb.pack(fill="x", pady=(6, 12))
        self.run_btn = ctk.CTkButton(bottom, text="开始自动填写", font=F(16, "bold"), height=48,
                                     corner_radius=12, fg_color="white", text_color=INDIGO,
                                     hover_color="#E3E9FA", command=self.run)
        self.run_btn.pack(fill="x")
        row = ctk.CTkFrame(bottom, fg_color="transparent")
        row.pack(fill="x", pady=(10, 0))
        self.open_btn = ctk.CTkButton(row, text="打开结果表格", font=F(12), height=32, corner_radius=8,
                                      fg_color="#18307A", hover_color="#22409A", state="disabled",
                                      command=self.open_out)
        self.open_btn.pack(side="left", fill="x", expand=True, padx=(0, 4))
        ctk.CTkButton(row, text="输出文件夹", font=F(12), height=32, corner_radius=8,
                      fg_color="#18307A", hover_color="#22409A",
                      command=self.open_dir).pack(side="left", fill="x", expand=True, padx=(4, 0))

    # ---------------- 右侧 ----------------
    def _build_main(self):
        main = ctk.CTkFrame(self, fg_color="transparent")
        main.grid(row=0, column=1, sticky="nsew", padx=22, pady=20)
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(1, weight=1)

        head = ctk.CTkFrame(main, fg_color="transparent")
        head.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        self.seg = ctk.CTkSegmentedButton(head, values=["图片", "结果", "日志"], font=F(13),
                                          selected_color=INDIGO, selected_hover_color=INDIGO_HOVER,
                                          command=self.show_page)
        self.seg.pack(side="left")
        self.seg.set("图片")
        self.count_lbl = ctk.CTkLabel(head, text="", font=F(12), text_color=MUTED)
        self.count_lbl.pack(side="left", padx=14)
        for t, cmd in (("清空", self.clear), ("添加文件夹", self.add_dir), ("添加图片", self.add_files)):
            primary = t == "添加图片"
            ctk.CTkButton(head, text=t, font=F(12), height=32, width=96, corner_radius=8,
                          fg_color=INDIGO if primary else CARD, hover_color=INDIGO_HOVER if primary else LINE,
                          text_color="white" if primary else (INK, "#E6EAF2"),
                          border_width=0 if primary else 1, border_color=LINE,
                          command=cmd).pack(side="right", padx=4)

        self.pages = {}
        # 图片页
        p = Card(main)
        self.drop = ctk.CTkFrame(p, fg_color=("#F5F7FC", "#1A2030"), corner_radius=12,
                                 border_width=2, border_color=("#C5CEE0", "#3A4358"))
        self.drop.pack(fill="x", padx=16, pady=16)
        ctk.CTkLabel(self.drop, text="⬇", font=F(26), text_color=INDIGO).pack(pady=(14, 0))
        ctk.CTkLabel(self.drop, text="把图片或文件夹拖到这里" if HAS_DND else "点击右上角「添加图片」",
                     font=F(15, "bold"), text_color=(INK, "#E6EAF2")).pack()
        ctk.CTkLabel(self.drop, text="文件名用服饰名称；馆藏默认取图片所在文件夹名。不添加图片则只处理表中已有图片但未填写的行",
                     font=F(11), text_color=MUTED).pack(pady=(2, 14))
        self.grid_area = ctk.CTkScrollableFrame(p, fg_color="transparent")
        self.grid_area.pack(fill="both", expand=True, padx=8, pady=(0, 10))
        self.pages["图片"] = p
        if HAS_DND:
            for w in (self, self.drop):
                w.drop_target_register(DND_FILES)
                w.dnd_bind("<<Drop>>", self.on_drop)

        # 结果页
        p = Card(main)
        self.result_area = ctk.CTkScrollableFrame(p, fg_color="transparent")
        self.result_area.pack(fill="both", expand=True, padx=8, pady=10)
        self.empty_result = ctk.CTkLabel(self.result_area, text="运行后在这里预览每件服饰的配色",
                                         font=F(13), text_color=MUTED)
        self.empty_result.pack(pady=60)
        self.pages["结果"] = p

        # 日志页
        p = Card(main)
        self.log = ctk.CTkTextbox(p, font=ctk.CTkFont(family="Consolas", size=12), fg_color="transparent",
                                  wrap="word")
        self.log.pack(fill="both", expand=True, padx=10, pady=10)
        self.pages["日志"] = p

        self.main = main
        self.show_page("图片")
        self.refresh_count()

    def show_page(self, name):
        for n, w in self.pages.items():
            w.grid_forget()
        self.pages[name].grid(row=1, column=0, sticky="nsew")
        self.seg.set(name)

    # ---------------- 图片管理 ----------------
    def on_drop(self, e):
        for p in self.tk.splitlist(e.data):
            self._add(os.path.normpath(p))
        self.show_page("图片")

    def add_files(self):
        for p in filedialog.askopenfilenames(title="选择图片", filetypes=IMG_TYPES):
            self._add(os.path.normpath(p))

    def add_dir(self):
        p = filedialog.askdirectory(title="选择图片文件夹")
        if p:
            self._add(os.path.normpath(p))

    def _expand(self, p):
        if os.path.isdir(p):
            for dp, _, fs in os.walk(p):
                if "__MACOSX" in dp:
                    continue
                for f in sorted(fs):
                    if f.lower().endswith(IMG_EXT) and not f.startswith("._"):
                        yield os.path.join(dp, f)
        elif p.lower().endswith(IMG_EXT):
            yield p

    def _add(self, p):
        for f in self._expand(p):
            if f not in self.items:
                self.items.append(f)
        self.render_thumbs()

    def remove(self, f):
        self.items.remove(f)
        self.render_thumbs()

    def clear(self):
        self.items.clear()
        self.render_thumbs()

    def render_thumbs(self):
        for w in self.grid_area.winfo_children():
            w.destroy()
        self.thumbs = []
        cols = 5
        for c in range(cols):
            self.grid_area.grid_columnconfigure(c, weight=1)
        for i, f in enumerate(self.items):
            cell = ctk.CTkFrame(self.grid_area, fg_color=("#F5F7FC", "#1A2030"), corner_radius=10)
            cell.grid(row=i // cols, column=i % cols, padx=6, pady=6, sticky="nsew")
            try:
                im = Image.open(f)
                im.thumbnail((140, 120))
                ci = ctk.CTkImage(im, size=im.size)
                self.thumbs.append(ci)
                ctk.CTkLabel(cell, image=ci, text="", height=124).pack(padx=6, pady=(8, 2))
            except Exception:
                ctk.CTkLabel(cell, text="无法预览", height=124, text_color=MUTED).pack()
            name = os.path.splitext(os.path.basename(f))[0]
            ctk.CTkLabel(cell, text=name if len(name) <= 14 else name[:13] + "…", font=F(11),
                         text_color=(INK, "#E6EAF2")).pack(padx=6)
            ctk.CTkLabel(cell, text=os.path.basename(os.path.dirname(f)), font=F(10),
                         text_color=MUTED).pack()
            ctk.CTkButton(cell, text="移除", font=F(10), height=22, width=54, corner_radius=6,
                          fg_color="transparent", text_color="#C0392B", hover_color=("#FBE9E7", "#3A2224"),
                          command=lambda f=f: self.remove(f)).pack(pady=(2, 8))
        self.refresh_count()

    def refresh_count(self):
        self.count_lbl.configure(text=f"已添加 {len(self.items)} 张图片" if self.items else "尚未添加图片")

    # ---------------- 目标 ----------------
    def set_target(self, p):
        self.target = os.path.normpath(p)
        self.target_lbl.configure(text=os.path.basename(self.target))

    def pick_target(self):
        p = filedialog.askopenfilename(title="选择目标表格", filetypes=[("Excel", "*.xlsx")])
        if p:
            self.set_target(p)
            save_settings(target=self.target)

    # ---------------- 运行 ----------------
    def stage_images(self):
        inbox = tempfile.mkdtemp(prefix="textile_")
        museum = self.museum.get().strip()
        for f in self.items:
            name = museum or os.path.basename(os.path.dirname(f))
            os.makedirs(os.path.join(inbox, name), exist_ok=True)
            shutil.copy2(f, os.path.join(inbox, name))
        return inbox

    def run(self):
        tgt = getattr(self, "target", "")
        if not os.path.isfile(tgt):
            messagebox.showwarning("提示", "请先选择目标表格")
            return
        save_settings(museum=self.museum.get().strip())
        out = tgt if self.inplace.get() else os.path.splitext(tgt)[0] + "_自动填写.xlsx"
        src = out if os.path.exists(out) else tgt
        cmd = worker_cmd() + ["--src", src, "--out", out]
        self.inbox = self.stage_images() if self.items else None
        if self.inbox:
            cmd += ["--import", self.inbox]
        for flag, var in (("--replace-img", self.replace), ("--force", self.force), ("--keep-dispimg", self.keep)):
            if var.get():
                cmd.append(flag)
        self.out_path = out
        self.run_btn.configure(state="disabled", text="处理中…")
        self.pb.configure(mode="indeterminate")
        self.pb.start()
        self.status.configure(text="正在抠图、取色、生成线稿…")
        self.log.delete("1.0", "end")
        for w in self.result_area.winfo_children():
            w.destroy()
        self.n_done = 0
        self.log.insert("end", f"目标：{tgt}\n输出：{out}\n\n")
        threading.Thread(target=self._worker, args=(cmd, os.path.dirname(tgt)), daemon=True).start()

    def _worker(self, cmd, cwd):
        env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONWARNINGS="ignore")
        try:
            p = subprocess.Popen(cmd, cwd=cwd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, env=env,
                                 creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            for line in iter(p.stdout.readline, b""):
                s = line.decode("utf-8", "replace")
                if "%|" in s or "Warning" in s or "_open_to_write" in s:
                    continue
                self.after(0, self.on_line, s)
            code = p.wait()
        except Exception as e:
            self.after(0, self.on_line, f"启动失败：{e}\n")
            code = 1
        if self.inbox:
            shutil.rmtree(self.inbox, ignore_errors=True)
        self.after(0, self._done, code)

    def on_line(self, s):
        self.log.insert("end", s)
        self.log.see("end")
        m = ROW_RE.match(s.strip())
        if m:
            self.n_done += 1
            self.status.configure(text=f"已完成 {self.n_done} 件 · {m.group(2)}")
            self.add_result(int(m.group(1)), m.group(2), COLOR_RE.findall(m.group(3)))

    def add_result(self, row, name, colors):
        if self.n_done == 1:
            self.show_page("结果")
        card = ctk.CTkFrame(self.result_area, fg_color=("#F7F9FD", "#1A2030"), corner_radius=12)
        card.pack(fill="x", padx=6, pady=6)
        top = ctk.CTkFrame(card, fg_color="transparent")
        top.pack(fill="x", padx=14, pady=(12, 6))
        ctk.CTkLabel(top, text=name, font=F(14, "bold"), text_color=(INK, "#E6EAF2")).pack(side="left")
        ctk.CTkLabel(top, text=f"第 {row} 行", font=F(11), text_color=MUTED).pack(side="left", padx=10)

        bar = ctk.CTkFrame(card, fg_color="transparent", height=26, corner_radius=8)
        bar.pack(fill="x", padx=14)
        bar.pack_propagate(False)
        total = sum(float(c[3]) for c in colors) or 1
        x = 0.0
        for role, cname, hx, pct, part in colors:
            w = float(pct) / total
            tk.Frame(bar, bg=hx).place(relx=x, rely=0, relwidth=w + 0.002, relheight=1)
            x += w

        chips = ctk.CTkFrame(card, fg_color="transparent")
        chips.pack(fill="x", padx=10, pady=(8, 12))
        for i, (role, cname, hx, pct, part) in enumerate(colors):
            ctk.CTkLabel(chips, text=f"{role[:2]} · {cname}  {hx}  {pct}%", font=F(11),
                         fg_color=hx, text_color=text_on(hx), corner_radius=6, height=24
                         ).grid(row=i // 3, column=i % 3, padx=4, pady=3, sticky="w")

    def _done(self, code):
        self.pb.stop()
        self.pb.configure(mode="determinate")
        self.pb.set(1 if code == 0 else 0)
        self.run_btn.configure(state="normal", text="开始自动填写")
        if code == 0:
            self.open_btn.configure(state="normal")
            self.status.configure(text=f"完成 ✓  共处理 {self.n_done} 件")
            if self.n_done == 0:
                self.empty_result.configure(text="没有需要处理的新内容") if self.empty_result.winfo_exists() else None
            if self.items:
                self.clear()
        else:
            self.status.configure(text="出错 ✗  请查看日志")
            self.show_page("日志")

    def open_out(self):
        if self.out_path and os.path.exists(self.out_path):
            open_path(self.out_path)

    def open_dir(self):
        d = os.path.join(os.path.dirname(getattr(self, "target", "") or HERE), "输出")
        os.makedirs(d, exist_ok=True)
        open_path(d)


if __name__ == "__main__":
    App().mainloop()
