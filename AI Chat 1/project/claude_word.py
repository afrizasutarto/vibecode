"""
Claude Word - Chat dengan Claude bergaya MS Word klasik (Office 97/2003).
"""
import os
import json
import threading
import queue
import base64
import tkinter as tk
from tkinter import ttk, messagebox, simpledialog, filedialog, font as tkfont
from pathlib import Path

try:
    from anthropic import Anthropic
except ImportError:
    Anthropic = None

APP_TITLE = "Claude Word"
APP_VERSION = "1.0"
CONFIG_PATH = Path.home() / ".claude_word_config.json"
DEFAULT_MODEL = "claude-opus-4-7"

# Palet warna klasik Windows 95/98/2000
CLR_FACE = "#C0C0C0"           # tombol/panel
CLR_FACE_LIGHT = "#DFDFDF"
CLR_SHADOW = "#808080"
CLR_DARK_SHADOW = "#000000"
CLR_HIGHLIGHT = "#FFFFFF"
CLR_WINDOW = "#FFFFFF"
CLR_TEXT = "#000000"
CLR_TITLE_BG = "#000080"
CLR_TITLE_FG = "#FFFFFF"
CLR_CLAUDE_ORANGE = "#D97757"   # warna khas Claude
CLR_USER = "#000080"
CLR_ASSISTANT = "#7A3E1D"

# Ikon Claude Code (asterisk/sparkle) sebagai XBM 16x16 - sederhana
# Akan dibangun sebagai bitmap PhotoImage agar tampak seperti ikon program MS Word jaman dulu.

ICON_PIXELS = [
    "................",
    ".......##.......",
    ".......##.......",
    "...##..##..##...",
    "....##.##.##....",
    ".....#####......",
    "..#########..##.",
    "##############..",
    "..#########..##.",
    ".....#####......",
    "....##.##.##....",
    "...##..##..##...",
    ".......##.......",
    ".......##.......",
    "................",
    "................",
]


def make_icon_photo(size=32, fg=CLR_CLAUDE_ORANGE, bg=CLR_FACE):
    """Buat ikon Claude Code (asterisk 8-arah) sebagai PhotoImage."""
    img = tk.PhotoImage(width=size, height=size)
    img.put(bg, to=(0, 0, size, size))
    scale = size // 16
    for y, row in enumerate(ICON_PIXELS):
        for x, c in enumerate(row):
            if c == "#":
                x0, y0 = x * scale, y * scale
                img.put(fg, to=(x0, y0, x0 + scale, y0 + scale))
    return img


def make_toolbar_icon(kind):
    """Bitmap mungil 16x16 untuk tombol toolbar bergaya jadul."""
    img = tk.PhotoImage(width=16, height=16)
    img.put(CLR_FACE, to=(0, 0, 16, 16))
    patterns = {
        "new":  ["..#######......",
                 "..#......#.....",
                 "..#......#.....",
                 "..#......#.....",
                 "..#......#.....",
                 "..#......#.....",
                 "..#......#.....",
                 "..########....."],
        "open": [".....#####......",
                 "....#.....#.....",
                 "###########.....",
                 "#.........#.....",
                 "#.........#.....",
                 "#.........#.....",
                 "###########....."],
        "save": ["################",
                 "#.....####.....#",
                 "#.....####.....#",
                 "#..............#",
                 "#..##########..#",
                 "#..#........#..#",
                 "#..#........#..#",
                 "################"],
        "send": ["#...............",
                 "##..............",
                 "###.............",
                 "####............",
                 "#####...........",
                 "######..........",
                 "#######.........",
                 "########........",
                 "#######.........",
                 "######..........",
                 "#####...........",
                 "####............",
                 "###.............",
                 "##..............",
                 "#..............."],
        "clear":["................",
                 ".####.....####..",
                 "..####...####...",
                 "...####.####....",
                 "....#######.....",
                 ".....#####......",
                 "....#######.....",
                 "...####.####....",
                 "..####...####...",
                 ".####.....####.."],
        "key":  ["................",
                 ".....######.....",
                 "....##....##....",
                 "....##....##....",
                 ".....######.....",
                 "......##........",
                 "......##........",
                 "......####......",
                 "......##........",
                 "......####......"],
    }
    fg = "#000000" if kind != "send" else CLR_CLAUDE_ORANGE
    pattern = patterns.get(kind, [])
    for y, row in enumerate(pattern):
        for x, c in enumerate(row):
            if c == "#":
                img.put(fg, to=(x, y, x + 1, y + 1))
    return img


def classic_button(parent, text=None, image=None, command=None, width=None):
    """Tombol 3D klasik bergaya Win95."""
    b = tk.Button(
        parent,
        text=text or "",
        image=image,
        command=command,
        relief="raised",
        bd=2,
        bg=CLR_FACE,
        activebackground=CLR_FACE_LIGHT,
        font=("MS Sans Serif", 8),
        padx=6,
        pady=2,
        width=width,
    )
    if image is not None:
        b.image = image
    return b


def load_config():
    if CONFIG_PATH.exists():
        try:
            return json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {}


def save_config(cfg):
    try:
        CONFIG_PATH.write_text(json.dumps(cfg, indent=2), encoding="utf-8")
    except Exception as e:
        print("save config failed:", e)


class ClaudeWord(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"Document1 - {APP_TITLE}")
        self.geometry("900x650")
        self.configure(bg=CLR_FACE)
        self.minsize(640, 480)

        self.config_data = load_config()
        self.api_key = self.config_data.get("api_key") or os.environ.get("ANTHROPIC_API_KEY", "")
        self.model = self.config_data.get("model", DEFAULT_MODEL)
        self.history = []
        self.stream_queue = queue.Queue()
        self.busy = False

        # Ikon program (judul jendela)
        self.app_icon = make_icon_photo(32)
        try:
            self.iconphoto(True, self.app_icon)
        except Exception:
            pass

        self._build_menu()
        self._build_toolbar()
        self._build_body()
        self._build_statusbar()

        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(80, self._drain_queue)

        self._set_status("Siap.")
        if not self.api_key:
            self.after(200, self._prompt_api_key_first_time)

    # ---------------- UI ----------------
    def _build_menu(self):
        menubar = tk.Menu(self, bg=CLR_FACE, fg=CLR_TEXT,
                          activebackground=CLR_TITLE_BG, activeforeground=CLR_TITLE_FG,
                          font=("MS Sans Serif", 8))

        m_file = tk.Menu(menubar, tearoff=0, bg=CLR_FACE, fg=CLR_TEXT,
                         activebackground=CLR_TITLE_BG, activeforeground=CLR_TITLE_FG,
                         font=("MS Sans Serif", 8))
        m_file.add_command(label="New Chat            Ctrl+N", command=self.new_chat)
        m_file.add_command(label="Open...             Ctrl+O", command=self.open_chat)
        m_file.add_command(label="Save As...          Ctrl+S", command=self.save_chat)
        m_file.add_separator()
        m_file.add_command(label="Exit", command=self._on_close)
        menubar.add_cascade(label="File", menu=m_file, underline=0)

        m_edit = tk.Menu(menubar, tearoff=0, bg=CLR_FACE, fg=CLR_TEXT,
                         activebackground=CLR_TITLE_BG, activeforeground=CLR_TITLE_FG,
                         font=("MS Sans Serif", 8))
        m_edit.add_command(label="Copy                Ctrl+C", command=lambda: self.focus_get().event_generate("<<Copy>>"))
        m_edit.add_command(label="Paste               Ctrl+V", command=lambda: self.focus_get().event_generate("<<Paste>>"))
        m_edit.add_command(label="Select All          Ctrl+A", command=self._select_all)
        menubar.add_cascade(label="Edit", menu=m_edit, underline=0)

        m_view = tk.Menu(menubar, tearoff=0, bg=CLR_FACE, fg=CLR_TEXT,
                         activebackground=CLR_TITLE_BG, activeforeground=CLR_TITLE_FG,
                         font=("MS Sans Serif", 8))
        m_view.add_command(label="Clear Conversation", command=self.clear_chat)
        menubar.add_cascade(label="View", menu=m_view, underline=0)

        m_tools = tk.Menu(menubar, tearoff=0, bg=CLR_FACE, fg=CLR_TEXT,
                          activebackground=CLR_TITLE_BG, activeforeground=CLR_TITLE_FG,
                          font=("MS Sans Serif", 8))
        m_tools.add_command(label="API Key...", command=self._prompt_api_key)
        m_tools.add_command(label="Model...", command=self._prompt_model)
        menubar.add_cascade(label="Tools", menu=m_tools, underline=0)

        m_help = tk.Menu(menubar, tearoff=0, bg=CLR_FACE, fg=CLR_TEXT,
                         activebackground=CLR_TITLE_BG, activeforeground=CLR_TITLE_FG,
                         font=("MS Sans Serif", 8))
        m_help.add_command(label="About Claude Word...", command=self._about)
        menubar.add_cascade(label="Help", menu=m_help, underline=0)

        self.config(menu=menubar)

        # Pintasan keyboard
        self.bind_all("<Control-n>", lambda e: self.new_chat())
        self.bind_all("<Control-o>", lambda e: self.open_chat())
        self.bind_all("<Control-s>", lambda e: self.save_chat())
        self.bind_all("<Control-a>", lambda e: self._select_all())

    def _build_toolbar(self):
        bar = tk.Frame(self, bg=CLR_FACE, bd=1, relief="raised")
        bar.pack(side="top", fill="x")

        self.icon_new = make_toolbar_icon("new")
        self.icon_open = make_toolbar_icon("open")
        self.icon_save = make_toolbar_icon("save")
        self.icon_clear = make_toolbar_icon("clear")
        self.icon_key = make_toolbar_icon("key")
        self.icon_send = make_toolbar_icon("send")

        for img, tip, cmd in [
            (self.icon_new, "New Chat", self.new_chat),
            (self.icon_open, "Open", self.open_chat),
            (self.icon_save, "Save As", self.save_chat),
            (self.icon_clear, "Clear", self.clear_chat),
            (self.icon_key, "API Key", self._prompt_api_key),
        ]:
            b = classic_button(bar, image=img, command=cmd)
            b.pack(side="left", padx=1, pady=2)
            self._add_tooltip(b, tip)

        tk.Frame(bar, bg=CLR_SHADOW, width=2).pack(side="left", fill="y", padx=4, pady=3)

        tk.Label(bar, text="Model:", bg=CLR_FACE, font=("MS Sans Serif", 8)).pack(side="left", padx=(4, 2))
        self.model_var = tk.StringVar(value=self.model)
        models = ["claude-opus-4-7", "claude-sonnet-4-6", "claude-haiku-4-5-20251001"]
        self.model_combo = ttk.Combobox(bar, textvariable=self.model_var, values=models,
                                        width=28, state="readonly", font=("MS Sans Serif", 8))
        self.model_combo.pack(side="left", padx=2)
        self.model_combo.bind("<<ComboboxSelected>>", lambda e: self._set_model(self.model_var.get()))

    def _build_body(self):
        # Bingkai utama dengan bevel klasik (sunken)
        outer = tk.Frame(self, bg=CLR_FACE, bd=0)
        outer.pack(fill="both", expand=True, padx=4, pady=2)

        # area transkrip
        chat_frame = tk.Frame(outer, bg=CLR_FACE, bd=2, relief="sunken")
        chat_frame.pack(fill="both", expand=True, padx=2, pady=2)

        self.chat = tk.Text(
            chat_frame, wrap="word", bg=CLR_WINDOW, fg=CLR_TEXT,
            font=("Times New Roman", 11), bd=0, padx=8, pady=8,
            state="disabled",
        )
        sb = tk.Scrollbar(chat_frame, command=self.chat.yview)
        self.chat.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.chat.pack(side="left", fill="both", expand=True)

        # Tag warna untuk role berbeda
        self.chat.tag_configure("user_label", foreground=CLR_USER,
                                font=("MS Sans Serif", 9, "bold"))
        self.chat.tag_configure("assistant_label", foreground=CLR_ASSISTANT,
                                font=("MS Sans Serif", 9, "bold"))
        self.chat.tag_configure("system", foreground=CLR_SHADOW,
                                font=("MS Sans Serif", 9, "italic"))
        self.chat.tag_configure("body", font=("Times New Roman", 11))
        self.chat.tag_configure("hr", foreground=CLR_SHADOW)

        # Input bawah
        input_outer = tk.Frame(outer, bg=CLR_FACE, bd=2, relief="sunken")
        input_outer.pack(fill="x", padx=2, pady=(0, 2))

        self.input_box = tk.Text(input_outer, height=4, wrap="word",
                                 bg=CLR_WINDOW, fg=CLR_TEXT,
                                 font=("MS Sans Serif", 10), bd=0, padx=6, pady=4)
        self.input_box.pack(side="left", fill="both", expand=True)

        btn_col = tk.Frame(outer, bg=CLR_FACE)
        btn_col.pack(fill="x", padx=2, pady=(0, 4))

        self.send_btn = classic_button(btn_col, text=" Send ", image=self.icon_send,
                                       command=self.send_message)
        self.send_btn.configure(compound="left", padx=10)
        self.send_btn.pack(side="right", padx=2)

        stop_btn = classic_button(btn_col, text="Clear Input", command=lambda: self.input_box.delete("1.0", "end"))
        stop_btn.pack(side="right", padx=2)

        hint = tk.Label(btn_col,
                        text="Tekan Ctrl+Enter untuk mengirim",
                        bg=CLR_FACE, fg=CLR_SHADOW,
                        font=("MS Sans Serif", 8, "italic"))
        hint.pack(side="left", padx=4)

        self.input_box.bind("<Control-Return>", lambda e: (self.send_message(), "break"))
        self.input_box.focus_set()

        self._append_system(f"{APP_TITLE} {APP_VERSION} - Document1\n"
                            f"Ketik pesan di kotak bawah, lalu tekan Send (atau Ctrl+Enter).\n")
        self._append_hr()

    def _build_statusbar(self):
        sb = tk.Frame(self, bg=CLR_FACE, bd=1, relief="sunken")
        sb.pack(side="bottom", fill="x")

        self.status_var = tk.StringVar(value="Siap.")
        tk.Label(sb, textvariable=self.status_var, bg=CLR_FACE, anchor="w",
                 font=("MS Sans Serif", 8), bd=1, relief="sunken", padx=6
                 ).pack(side="left", fill="x", expand=True, padx=1, pady=1)

        self.model_status = tk.StringVar(value=self.model)
        tk.Label(sb, textvariable=self.model_status, bg=CLR_FACE,
                 font=("MS Sans Serif", 8), bd=1, relief="sunken", padx=6, width=28
                 ).pack(side="left", padx=1, pady=1)

        self.key_status = tk.StringVar(value="")
        tk.Label(sb, textvariable=self.key_status, bg=CLR_FACE,
                 font=("MS Sans Serif", 8), bd=1, relief="sunken", padx=6, width=14
                 ).pack(side="left", padx=1, pady=1)
        self._refresh_key_status()

    # -------------- Helper UI --------------
    def _add_tooltip(self, widget, text):
        tip = {"win": None}

        def enter(_):
            x = widget.winfo_rootx() + 20
            y = widget.winfo_rooty() + widget.winfo_height() + 2
            w = tk.Toplevel(widget)
            w.wm_overrideredirect(True)
            w.wm_geometry(f"+{x}+{y}")
            tk.Label(w, text=text, bg="#FFFFE1", fg="black",
                     font=("MS Sans Serif", 8), bd=1, relief="solid", padx=4
                     ).pack()
            tip["win"] = w

        def leave(_):
            if tip["win"] is not None:
                tip["win"].destroy()
                tip["win"] = None

        widget.bind("<Enter>", enter)
        widget.bind("<Leave>", leave)

    def _append(self, text, tag=None):
        self.chat.configure(state="normal")
        if tag:
            self.chat.insert("end", text, tag)
        else:
            self.chat.insert("end", text)
        self.chat.see("end")
        self.chat.configure(state="disabled")

    def _append_system(self, text):
        self._append(text + "\n", "system")

    def _append_hr(self):
        self._append("-" * 80 + "\n", "hr")

    def _set_status(self, msg):
        self.status_var.set(msg)

    def _refresh_key_status(self):
        self.key_status.set("Key: OK" if self.api_key else "Key: -")

    def _select_all(self):
        w = self.focus_get()
        if isinstance(w, (tk.Text,)):
            w.tag_add("sel", "1.0", "end-1c")
        return "break"

    # -------------- Aksi --------------
    def _prompt_api_key_first_time(self):
        messagebox.showinfo(
            APP_TITLE,
            "Selamat datang di Claude Word!\n\n"
            "Untuk mulai chatting, Anda perlu memasukkan API Key Anthropic.\n"
            "Anda bisa mendapatkannya dari console.anthropic.com")
        self._prompt_api_key()

    def _prompt_api_key(self):
        current = self.api_key
        masked = ("*" * (len(current) - 4) + current[-4:]) if current else ""
        new = simpledialog.askstring(
            "API Key",
            f"Masukkan ANTHROPIC_API_KEY:\n(saat ini: {masked or 'belum diset'})",
            show="*",
            parent=self,
        )
        if new is not None:
            new = new.strip()
            if new:
                self.api_key = new
                self.config_data["api_key"] = new
                save_config(self.config_data)
                self._refresh_key_status()
                self._set_status("API key disimpan.")

    def _prompt_model(self):
        new = simpledialog.askstring("Model",
                                     "Masukkan nama model:",
                                     initialvalue=self.model, parent=self)
        if new:
            self._set_model(new.strip())

    def _set_model(self, m):
        self.model = m
        self.model_var.set(m)
        self.model_status.set(m)
        self.config_data["model"] = m
        save_config(self.config_data)
        self._set_status(f"Model diubah ke {m}.")

    def new_chat(self):
        if self.history and not messagebox.askyesno(APP_TITLE, "Mulai chat baru? Riwayat saat ini akan dihapus."):
            return
        self.history = []
        self.chat.configure(state="normal")
        self.chat.delete("1.0", "end")
        self.chat.configure(state="disabled")
        self._append_system("Chat baru dimulai.\n")
        self._append_hr()
        self._set_status("Chat baru.")

    def clear_chat(self):
        self.new_chat()

    def save_chat(self):
        if not self.history:
            messagebox.showinfo(APP_TITLE, "Belum ada percakapan untuk disimpan.")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".txt",
            filetypes=[("Text", "*.txt"), ("JSON", "*.json"), ("All", "*.*")],
            initialfile="conversation.txt",
        )
        if not path:
            return
        try:
            if path.lower().endswith(".json"):
                Path(path).write_text(json.dumps(self.history, indent=2, ensure_ascii=False),
                                      encoding="utf-8")
            else:
                lines = []
                for m in self.history:
                    role = "You" if m["role"] == "user" else "Claude"
                    lines.append(f"=== {role} ===\n{m['content']}\n")
                Path(path).write_text("\n".join(lines), encoding="utf-8")
            self._set_status(f"Tersimpan: {path}")
        except Exception as e:
            messagebox.showerror(APP_TITLE, f"Gagal menyimpan: {e}")

    def open_chat(self):
        path = filedialog.askopenfilename(
            filetypes=[("JSON", "*.json"), ("All", "*.*")],
        )
        if not path:
            return
        try:
            data = json.loads(Path(path).read_text(encoding="utf-8"))
            if not isinstance(data, list):
                raise ValueError("Format tidak dikenali")
            self.history = data
            self.chat.configure(state="normal")
            self.chat.delete("1.0", "end")
            self.chat.configure(state="disabled")
            for m in self.history:
                if m["role"] == "user":
                    self._append("You: ", "user_label")
                else:
                    self._append("Claude: ", "assistant_label")
                self._append(m["content"] + "\n\n", "body")
            self._set_status(f"Dibuka: {path}")
        except Exception as e:
            messagebox.showerror(APP_TITLE, f"Gagal membuka: {e}")

    def _about(self):
        messagebox.showinfo(
            f"About {APP_TITLE}",
            f"{APP_TITLE} {APP_VERSION}\n\n"
            "Klien chat untuk Claude dengan tampilan\n"
            "MS Word jaman dulu (Office 97/2003).\n\n"
            "Powered by Anthropic API.\n"
            "Model: " + self.model,
        )

    # -------------- Kirim pesan --------------
    def send_message(self):
        if self.busy:
            return
        text = self.input_box.get("1.0", "end").strip()
        if not text:
            return
        if Anthropic is None:
            messagebox.showerror(APP_TITLE,
                                 "Modul 'anthropic' belum terpasang.\n\n"
                                 "Buka Command Prompt lalu jalankan:\n"
                                 "  pip install anthropic")
            return
        if not self.api_key:
            self._prompt_api_key()
            if not self.api_key:
                return

        self.input_box.delete("1.0", "end")
        self._append("You: ", "user_label")
        self._append(text + "\n\n", "body")
        self.history.append({"role": "user", "content": text})

        self._append("Claude: ", "assistant_label")
        self.busy = True
        self.send_btn.configure(state="disabled")
        self._set_status("Mengirim ke Claude...")

        threading.Thread(target=self._worker_send, args=(list(self.history),), daemon=True).start()

    def _worker_send(self, msgs):
        try:
            client = Anthropic(api_key=self.api_key)
            with client.messages.stream(
                model=self.model,
                max_tokens=4096,
                messages=msgs,
            ) as stream:
                buf = []
                for chunk in stream.text_stream:
                    buf.append(chunk)
                    self.stream_queue.put(("chunk", chunk))
                self.stream_queue.put(("done", "".join(buf)))
        except Exception as e:
            self.stream_queue.put(("error", str(e)))

    def _drain_queue(self):
        try:
            while True:
                kind, payload = self.stream_queue.get_nowait()
                if kind == "chunk":
                    self._append(payload, "body")
                elif kind == "done":
                    self._append("\n\n", "body")
                    self.history.append({"role": "assistant", "content": payload})
                    self.busy = False
                    self.send_btn.configure(state="normal")
                    self._set_status("Siap.")
                elif kind == "error":
                    self._append("\n[ERROR] " + payload + "\n\n", "system")
                    self.busy = False
                    self.send_btn.configure(state="normal")
                    self._set_status("Error: " + payload[:60])
        except queue.Empty:
            pass
        self.after(80, self._drain_queue)

    def _on_close(self):
        try:
            save_config(self.config_data)
        except Exception:
            pass
        self.destroy()


if __name__ == "__main__":
    app = ClaudeWord()
    app.mainloop()
