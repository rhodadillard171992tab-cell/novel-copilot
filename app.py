"""小说续写助手 —— Word 侧边栏
定时读取 Word 当前文档光标前的内容，调用大模型给出一段续写推荐。
"""
import ctypes
import json
import os
import queue
import threading
import time
import tkinter as tk
from tkinter import ttk, messagebox

import word_bridge
import llm

APP_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(APP_DIR, "config.json")

DEFAULT_CONFIG = {
    "api_base": "https://api.deepseek.com/v1",
    "api_key": "",
    "model": "deepseek-flash",
    "interval_sec": 120,
    "context_chars": 3000,
    "paragraph_length": 200,
    "temperature": 0.9,
    "max_tokens": 4000,
    "min_change_chars": 10,
    "story_notes": "",
    "extra_instruction": "",
    "sidebar_width": 400,
    "dock": "right",
    "topmost": True,
}

PRESETS = {
    "DeepSeek Flash(快/便宜)": ("https://api.deepseek.com/v1", "deepseek-flash"),
    "DeepSeek V4 Pro(文笔更好)": ("https://api.deepseek.com/v1", "deepseek-v4-pro"),
    "通义千问": ("https://dashscope.aliyuncs.com/compatible-mode/v1", "qwen-plus"),
    "Kimi(月之暗面)": ("https://api.moonshot.cn/v1", "moonshot-v1-8k"),
    "智谱GLM": ("https://open.bigmodel.cn/api/paas/v4", "glm-4-flash"),
    "硅基流动": ("https://api.siliconflow.cn/v1", "deepseek-ai/DeepSeek-V3"),
    "OpenAI": ("https://api.openai.com/v1", "gpt-4o-mini"),
    "Ollama(本地)": ("http://localhost:11434/v1", "qwen2.5:7b"),
}

# ---------- 配色 ----------
BG = "#1f2227"
PANEL = "#272b31"
FG = "#e6e6e6"
SUB = "#9aa0a6"
ACCENT = "#4f8cff"
OK = "#3fb950"
WARN = "#d29922"
ERR = "#f85149"
FONT = "Microsoft YaHei UI"


def load_config():
    cfg = dict(DEFAULT_CONFIG)
    if os.path.exists(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                cfg.update(json.load(f))
        except Exception:
            pass
    return cfg


def save_config(cfg):
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


def log_error(detail):
    try:
        with open(os.path.join(APP_DIR, "error.log"), "a", encoding="utf-8") as f:
            f.write(f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {detail}\n")
    except Exception:
        pass


def friendly_error(d):
    s = d.lower()
    if "401" in s or "authentication" in s or "api key" in s:
        return "❌ API Key 无效或已过期，请在设置里重新填写。"
    if "402" in s or "insufficient balance" in s or "余额" in s:
        return "❌ 账户余额不足，请到模型平台充值。"
    if "content" in s and ("risk" in s or "sensitive" in s or "filter" in s):
        return "⚠ 内容触发了平台的安全审核（小说里的暴力/情色等描写常见）。可以换个模型，或把光标移到别处再试。"
    if "429" in s or "rate limit" in s:
        return "⚠ 请求太频繁，被限流了，稍后会自动重试。"
    if "timeout" in s or "timed out" in s:
        return "⚠ 网络超时，请检查网络/代理。"
    if "connectionerror" in s or "proxy" in s or "ssl" in s or "max retries" in s:
        return "⚠ 连接不到模型服务器，请检查网络、代理或 API 地址。"
    if "model" in s and ("not exist" in s or "supported" in s or "not found" in s):
        return "❌ 模型名称不对，请在设置里修改。"
    return "❌ 模型调用失败。"


def work_area():
    """屏幕可用区域（不含任务栏）"""
    class RECT(ctypes.Structure):
        _fields_ = [("l", ctypes.c_long), ("t", ctypes.c_long), ("r", ctypes.c_long), ("b", ctypes.c_long)]
    r = RECT()
    ctypes.windll.user32.SystemParametersInfoW(0x30, 0, ctypes.byref(r), 0)
    return r.l, r.t, r.r, r.b


class App:
    def __init__(self):
        self.cfg = load_config()
        self.q = queue.Queue()
        self.gen_id = 0
        self.generating = False
        self.paused = False
        self.countdown = 5  # 启动后 5 秒先来一次
        self.last_key = None
        self.last_len = None
        self.last_tail = ""
        self.history = []   # [(doc_name, text)]
        self.hist_idx = -1

        self.root = tk.Tk()
        self.root.title("✍ 续写助手")
        self.root.configure(bg=BG)
        self.root.attributes("-topmost", self.cfg["topmost"])
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        self._build_ui()
        self.dock()

        self.root.after(50, self._poll_queue)
        self.root.after(1000, self._tick)
        if not self.cfg["api_key"] and "localhost" not in self.cfg["api_base"]:
            self.root.after(300, self.open_settings)

    # ================= UI =================
    def _build_ui(self):
        st = ttk.Style()
        st.theme_use("clam")
        st.configure("TButton", background=PANEL, foreground=FG, borderwidth=0,
                     focuscolor=PANEL, font=(FONT, 10), padding=(8, 5))
        st.map("TButton", background=[("active", "#353a42"), ("disabled", BG)],
               foreground=[("disabled", "#555")])
        st.configure("Accent.TButton", background=ACCENT, foreground="white", font=(FONT, 10, "bold"))
        st.map("Accent.TButton", background=[("active", "#3a75e0")])
        st.configure("Horizontal.TProgressbar", troughcolor=PANEL, background=ACCENT,
                     bordercolor=BG, lightcolor=ACCENT, darkcolor=ACCENT, thickness=3)

        top = tk.Frame(self.root, bg=BG)
        top.pack(fill="x", padx=12, pady=(10, 2))
        self.lbl_doc = tk.Label(top, text="📄 等待 Word…", bg=BG, fg=FG, font=(FONT, 11, "bold"), anchor="w")
        self.lbl_doc.pack(fill="x")
        self.lbl_status = tk.Label(top, text="", bg=BG, fg=SUB, font=(FONT, 9), anchor="w", justify="left", wraplength=340)
        self.lbl_status.pack(fill="x")

        self.progress = ttk.Progressbar(self.root, style="Horizontal.TProgressbar", mode="determinate")
        self.progress.pack(fill="x", padx=12, pady=(4, 6))

        head = tk.Frame(self.root, bg=BG)
        head.pack(fill="x", padx=12)
        tk.Label(head, text="续写推荐（可直接修改）", bg=BG, fg=SUB, font=(FONT, 9)).pack(side="left")
        self.lbl_hist = tk.Label(head, text="", bg=BG, fg=SUB, font=(FONT, 9))
        self.lbl_hist.pack(side="right")
        ttk.Button(head, text="▶", width=2, command=lambda: self.nav_history(1)).pack(side="right")
        ttk.Button(head, text="◀", width=2, command=lambda: self.nav_history(-1)).pack(side="right")

        box = tk.Frame(self.root, bg=PANEL)
        box.pack(fill="both", expand=True, padx=12, pady=6)
        self.txt = tk.Text(box, wrap="char", bg=PANEL, fg=FG, insertbackground=FG, relief="flat",
                           font=(FONT, 12), spacing1=4, spacing2=6, spacing3=4, padx=10, pady=10,
                           selectbackground="#3a4a66", undo=True)
        sb = ttk.Scrollbar(box, command=self.txt.yview)
        self.txt.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.txt.pack(fill="both", expand=True)
        self._set_text("打开 Word 写作即可。每隔约 %d 秒，我会根据光标前的内容给出一段续写建议。\n\n"
                       "· 「插入」把建议写入 Word 光标处\n· 「换一个」重新生成\n· 内容没变化时不会重复调用模型"
                       % self.cfg["interval_sec"], hint=True)

        row1 = tk.Frame(self.root, bg=BG)
        row1.pack(fill="x", padx=12, pady=(0, 4))
        self.btn_insert = ttk.Button(row1, text="⤵ 插入到光标处", style="Accent.TButton", command=self.insert)
        self.btn_insert.pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(row1, text="复制", command=self.copy).pack(side="left", padx=(0, 4))
        self.btn_regen = ttk.Button(row1, text="↻ 换一个", command=lambda: self.trigger(force=True))
        self.btn_regen.pack(side="left")

        row2 = tk.Frame(self.root, bg=BG)
        row2.pack(fill="x", padx=12, pady=(0, 10))
        self.btn_pause = ttk.Button(row2, text="⏸ 暂停自动", command=self.toggle_pause)
        self.btn_pause.pack(side="left", padx=(0, 4))
        self.btn_stop = ttk.Button(row2, text="■ 停止", command=self.stop_gen, state="disabled")
        self.btn_stop.pack(side="left", padx=(0, 4))
        ttk.Button(row2, text="⚙ 设置", command=self.open_settings).pack(side="right")
        self.btn_pin = ttk.Button(row2, text="📌" if self.cfg["topmost"] else "📍", width=3, command=self.toggle_pin)
        self.btn_pin.pack(side="right", padx=(0, 4))
        ttk.Button(row2, text="⇆", width=3, command=self.switch_side).pack(side="right", padx=(0, 4))

        self.root.bind("<Control-Return>", lambda e: self.insert())
        self.root.bind("<F5>", lambda e: self.trigger(force=True))

    def dock(self):
        l, t, r, b = work_area()
        scale = self.root.winfo_fpixels("1i") / 96.0
        w = int(self.cfg["sidebar_width"] * scale)
        x = r - w if self.cfg["dock"] == "right" else l
        # 预留标题栏高度
        self.root.geometry(f"{w}x{b - t - int(40 * scale)}+{x}+{t}")

    def switch_side(self):
        self.cfg["dock"] = "left" if self.cfg["dock"] == "right" else "right"
        save_config(self.cfg)
        self.dock()

    def toggle_pin(self):
        self.cfg["topmost"] = not self.cfg["topmost"]
        self.root.attributes("-topmost", self.cfg["topmost"])
        self.btn_pin.configure(text="📌" if self.cfg["topmost"] else "📍")
        save_config(self.cfg)

    def status(self, text, color=SUB):
        self.lbl_status.configure(text=text, fg=color)

    def _set_text(self, s, hint=False):
        self.txt.delete("1.0", "end")
        self.txt.insert("1.0", s)
        self.txt.configure(fg=SUB if hint else FG)

    def _get_text(self):
        return self.txt.get("1.0", "end").strip()

    # ================= 调度 =================
    def _tick(self):
        iv = max(10, int(self.cfg["interval_sec"]))
        if not self.paused and not self.generating:
            self.countdown -= 1
            if self.countdown <= 0:
                self.countdown = iv
                self.trigger(force=False)
        self.progress["value"] = 0 if self.paused else (iv - self.countdown) / iv * 100
        if not self.generating and not self.paused and self.countdown > 0:
            cur = self.lbl_status.cget("text").split("｜")[0]
            self.lbl_status.configure(text=f"{cur}｜{self.countdown}s 后检查" if cur else f"{self.countdown}s 后检查")
        self.root.after(1000, self._tick)

    def trigger(self, force):
        if self.generating:
            return
        self.generating = True
        self.gen_id += 1
        gid = self.gen_id
        self._busy(True)
        self.status("读取 Word 中…", SUB)
        threading.Thread(target=self._worker, args=(gid, force, dict(self.cfg)), daemon=True).start()

    def _worker(self, gid, force, cfg):
        try:
            snap = word_bridge.read_active(int(cfg["context_chars"]))
        except Exception as e:
            self.q.put(("done", gid, f"读取 Word 失败：{e}", ERR))
            return
        if snap is None:
            self.q.put(("doc", gid, None))
            self.q.put(("done", gid, "未检测到打开的 Word 文档", WARN))
            return
        self.q.put(("doc", gid, snap.name))
        if len(snap.before.strip()) < 20:
            self.q.put(("done", gid, "正文太少（<20字），先写几句吧", SUB))
            return
        if not force:
            if snap.key == self.last_key:
                self.q.put(("done", gid, "内容无变化，已跳过", SUB))
                return
            if (self.last_key is not None and snap.name == self.last_key[0]
                    and abs(snap.total_len - self.last_len) < int(cfg["min_change_chars"])
                    and snap.before[-50:] == self.last_tail):
                self.q.put(("done", gid, "改动很少，已跳过", SUB))
                return
        self.last_key, self.last_len, self.last_tail = snap.key, snap.total_len, snap.before[-50:]

        self.q.put(("start", gid, snap.name))
        out = []
        try:
            msgs = llm.build_messages(snap, cfg)
            for piece in llm.stream_completion(msgs, cfg, stop_flag=lambda: gid != self.gen_id):
                out.append(piece)
                self.q.put(("chunk", gid, piece))
        except Exception as e:
            self.last_key = None  # 失败了下次允许重试
            detail = f"{type(e).__name__}: {e}"
            log_error(detail)
            self.q.put(("error", gid, friendly_error(detail) + "\n\n【原始错误】\n" + detail))
            self.q.put(("done", gid, "模型调用失败（详情见下方，已写入 error.log）", ERR))
            return
        text = "".join(out).strip()
        if gid == self.gen_id and not text:
            self.last_key = None
            log_error("模型返回为空（可能思考耗尽了 max_tokens）")
            self.q.put(("error", gid, "⚠ 模型没有返回正文，可能思考过长。可在 config.json 调大 max_tokens，或点「换一个」重试。"))
            self.q.put(("done", gid, "模型返回为空", WARN))
            return
        if gid == self.gen_id and text:
            self.q.put(("result", gid, snap.name, text))
        self.q.put(("done", gid, f"已生成 · {time.strftime('%H:%M:%S')}", OK))

    def _poll_queue(self):
        try:
            while True:
                msg = self.q.get_nowait()
                kind, gid = msg[0], msg[1]
                if gid != self.gen_id and kind != "done":
                    continue
                if kind == "doc":
                    self.lbl_doc.configure(text=f"📄 {msg[2]}" if msg[2] else "📄 等待 Word…")
                elif kind == "start":
                    self.status("✍ 正在构思…", ACCENT)
                    self._set_text("")
                elif kind == "error":
                    self._set_text(msg[2])
                    self.txt.configure(fg=ERR)
                elif kind == "chunk":
                    self.txt.insert("end", msg[2])
                    self.txt.see("end")
                elif kind == "result":
                    self.history.append((msg[2], msg[3]))
                    self.history = self.history[-30:]
                    self.hist_idx = len(self.history) - 1
                    self._update_hist_label()
                elif kind == "done":
                    if gid == self.gen_id:
                        self.generating = False
                        self._busy(False)
                        self.status(msg[2], msg[3])
        except queue.Empty:
            pass
        self.root.after(50, self._poll_queue)

    def _busy(self, b):
        self.btn_regen.configure(state="disabled" if b else "normal")
        self.btn_stop.configure(state="normal" if b else "disabled")

    def stop_gen(self):
        if self.generating:
            self.gen_id += 1  # 让旧线程失效
            self.generating = False
            self._busy(False)
            self.status("已停止", WARN)

    def toggle_pause(self):
        self.paused = not self.paused
        self.btn_pause.configure(text="▶ 继续自动" if self.paused else "⏸ 暂停自动")
        if self.paused:
            self.status("自动续写已暂停（可手动「换一个」）", WARN)
        else:
            self.countdown = max(10, int(self.cfg["interval_sec"]))

    # ================= 操作 =================
    def nav_history(self, d):
        if not self.history:
            return
        self.hist_idx = max(0, min(len(self.history) - 1, self.hist_idx + d))
        self._set_text(self.history[self.hist_idx][1])
        self._update_hist_label()

    def _update_hist_label(self):
        self.lbl_hist.configure(text=f"{self.hist_idx + 1}/{len(self.history)} " if self.history else "")

    def insert(self):
        text = self._get_text()
        if not text or self.txt.cget("fg") in (SUB, ERR):
            return
        def job():
            ok = word_bridge.insert_at_cursor(text)
            self.root.after(0, lambda: self.status("已插入到 Word ✔" if ok else "插入失败：请确认 Word 已打开", OK if ok else ERR))
        threading.Thread(target=job, daemon=True).start()
        # 插入后重新计时，给作者留出修改时间
        self.countdown = max(10, int(self.cfg["interval_sec"]))

    def copy(self):
        self.root.clipboard_clear()
        self.root.clipboard_append(self._get_text())
        self.status("已复制到剪贴板", OK)

    # ================= 设置 =================
    def open_settings(self):
        SettingsDialog(self)

    def apply_settings(self, new):
        old_iv = self.cfg["interval_sec"]
        self.cfg.update(new)
        save_config(self.cfg)
        if self.cfg["interval_sec"] != old_iv:
            self.countdown = int(self.cfg["interval_sec"])
        self.last_key = None
        self.dock()
        self.status("设置已保存", OK)

    def on_close(self):
        self.gen_id += 1
        self.root.destroy()

    def run(self):
        self.root.mainloop()


class SettingsDialog:
    NUM_FIELDS = [
        ("interval_sec", "自动间隔(秒)", int),
        ("context_chars", "读取上文字数", int),
        ("paragraph_length", "续写字数", int),
        ("temperature", "创造性(0-1.5)", float),
        ("min_change_chars", "最少改动字数", int),
        ("sidebar_width", "侧边栏宽度", int),
    ]

    def __init__(self, app: App):
        self.app = app
        cfg = app.cfg
        w = self.w = tk.Toplevel(app.root)
        w.title("设置")
        w.configure(bg=BG)
        w.attributes("-topmost", True)
        w.transient(app.root)
        w.grab_set()

        def label(parent, text, r, c=0):
            tk.Label(parent, text=text, bg=BG, fg=SUB, font=(FONT, 9)).grid(row=r, column=c, sticky="w", pady=3, padx=(0, 6))

        def entry(parent, value, r, c=1, show=None, width=34):
            e = tk.Entry(parent, bg=PANEL, fg=FG, insertbackground=FG, relief="flat", font=(FONT, 10), width=width, show=show)
            e.insert(0, str(value))
            e.grid(row=r, column=c, sticky="we", pady=3, ipady=3)
            return e

        f = tk.Frame(w, bg=BG)
        f.pack(fill="both", expand=True, padx=14, pady=12)
        f.columnconfigure(1, weight=1)

        label(f, "快速预设", 0)
        self.preset = ttk.Combobox(f, values=list(PRESETS), state="readonly")
        self.preset.grid(row=0, column=1, sticky="we", pady=3)
        self.preset.bind("<<ComboboxSelected>>", self._apply_preset)

        label(f, "API 地址", 1); self.e_base = entry(f, cfg["api_base"], 1)
        label(f, "API Key", 2); self.e_key = entry(f, cfg["api_key"], 2, show="•")
        label(f, "模型名", 3); self.e_model = entry(f, cfg["model"], 3)

        nf = tk.Frame(f, bg=BG)
        nf.grid(row=4, column=0, columnspan=2, sticky="we", pady=(6, 0))
        self.num = {}
        for i, (k, name, _) in enumerate(self.NUM_FIELDS):
            r, c = divmod(i, 2)
            label(nf, name, r, c * 2)
            self.num[k] = entry(nf, cfg[k], r, c * 2 + 1, width=8)

        label(f, "作品设定 / 人物 / 大纲（会一起发给模型）", 5)
        self.t_notes = self._text(f, cfg["story_notes"], 6, 7)
        label(f, "额外要求（如：多写对话、节奏紧凑、古风文笔）", 8)
        self.t_extra = self._text(f, cfg["extra_instruction"], 9, 3)

        bf = tk.Frame(f, bg=BG)
        bf.grid(row=10, column=0, columnspan=2, sticky="e", pady=(10, 0))
        ttk.Button(bf, text="测试连接", command=self._test).pack(side="left", padx=4)
        ttk.Button(bf, text="取消", command=w.destroy).pack(side="left", padx=4)
        ttk.Button(bf, text="保存", style="Accent.TButton", command=self._save).pack(side="left")
        w.update_idletasks()
        w.geometry(f"+{app.root.winfo_rootx() - w.winfo_width() - 10}+{app.root.winfo_rooty()}"
                   if app.cfg["dock"] == "right" else f"+{app.root.winfo_rootx() + app.root.winfo_width() + 10}+{app.root.winfo_rooty()}")

    def _text(self, parent, value, r, h):
        t = tk.Text(parent, height=h, bg=PANEL, fg=FG, insertbackground=FG, relief="flat", font=(FONT, 10), wrap="char", width=50)
        t.insert("1.0", value)
        t.grid(row=r, column=0, columnspan=2, sticky="we", pady=3)
        return t

    def _apply_preset(self, _):
        base, model = PRESETS[self.preset.get()]
        self.e_base.delete(0, "end"); self.e_base.insert(0, base)
        self.e_model.delete(0, "end"); self.e_model.insert(0, model)

    def _collect(self):
        new = {
            "api_base": self.e_base.get().strip(),
            "api_key": self.e_key.get().strip(),
            "model": self.e_model.get().strip(),
            "story_notes": self.t_notes.get("1.0", "end").strip(),
            "extra_instruction": self.t_extra.get("1.0", "end").strip(),
        }
        for k, name, typ in self.NUM_FIELDS:
            try:
                new[k] = typ(self.num[k].get().strip())
            except ValueError:
                raise ValueError(f"「{name}」不是有效数字")
        return new

    def _save(self):
        try:
            new = self._collect()
        except ValueError as e:
            messagebox.showerror("设置", str(e), parent=self.w)
            return
        self.app.apply_settings(new)
        self.w.destroy()

    def _test(self):
        try:
            cfg = dict(self.app.cfg, **self._collect())
        except ValueError as e:
            messagebox.showerror("设置", str(e), parent=self.w)
            return
        cfg["max_tokens"] = 500  # 推理模型会先消耗 token 思考，不能太小
        try:
            out = "".join(llm.stream_completion([{"role": "user", "content": "回复“连接成功”四个字"}], cfg))
            messagebox.showinfo("测试连接", f"✔ 成功：{out[:50]}", parent=self.w)
        except Exception as e:
            messagebox.showerror("测试连接", f"✘ 失败：{e}", parent=self.w)


if __name__ == "__main__":
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    App().run()
