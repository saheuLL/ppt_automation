"""CustomTkinter GUI: paste a name list, press the button, watch the result."""
from __future__ import annotations

import ctypes
import json
import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk

from . import __version__
from .downloader import WebCandidate, download_candidate, search_web
from .finder import Match, match_all, parse_names

CONFIG = Path.home() / ".ppt_merger.json"
APP_ICON = Path(__file__).resolve().parent / "public" / "app.ico"
APP_ID = "saheull.ppt_merger.app"

LIST_PLACEHOLDER = (
    "예시) 한 줄에 한 곡씩 붙여넣으세요\n"
    "1. 은혜\n"
    "2. 감사\n"
    "3. 꽃들도(G)"
)


def _load_config() -> dict:
    try:
        return json.loads(CONFIG.read_text(encoding="utf-8"))
    except Exception:
        return {}


def _save_config(data: dict) -> None:
    try:
        CONFIG.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    except Exception:
        pass


def _initial_dir(raw_path: str) -> str | None:
    """Return an existing directory for filedialog initialdir from a file or folder path."""
    s = raw_path.strip()
    if not s:
        return None
    p = Path(s)
    if p.is_dir():
        return str(p)
    if p.parent.is_dir():
        return str(p.parent)
    return None


def _apply_icon(win: tk.Misc) -> None:
    """Apply custom .ico to window titlebar and taskbar (overrides CTk's 200ms default)."""
    if not APP_ICON.is_file():
        return
    icon_str = str(APP_ICON)

    def _set() -> None:
        try:
            win.iconbitmap(icon_str)
        except Exception:
            pass

    _set()
    win.after(250, _set)


def _open_in_explorer(target: Path) -> None:
    """Open Windows Explorer with the output PPT selected.

    Uses abspath/normpath (not resolve(), which can mangle virtual drives like G:)
    and passes /select,"path" as a raw command string so spaces in paths work.
    """
    abs_path = os.path.normpath(os.path.abspath(str(target)))
    parent = os.path.dirname(abs_path)
    if sys.platform == "win32":
        if os.path.isfile(abs_path):
            subprocess.Popen(f'explorer /select,"{abs_path}"')
        elif os.path.isdir(parent):
            os.startfile(parent)
    elif os.path.isdir(parent):
        os.startfile(parent)


class _PickerDialog(ctk.CTkToplevel):
    """Modal list dialog for picking one candidate item, or skipping."""

    def __init__(
        self,
        parent: tk.Misc,
        title: str,
        prompt: str,
        labels: list[str],
        ok_text: str,
        width: int = 640,
    ) -> None:
        super().__init__(parent)
        self.title(title)
        self.geometry(f"{width}x420")
        self.resizable(True, True)
        self.selected_index: int | None = None
        _apply_icon(self)

        is_dark = ctk.get_appearance_mode().lower() == "dark"
        lb_bg = "#2b2b2b" if is_dark else "#ffffff"
        lb_fg = "#f0f0f0" if is_dark else "#1a1a1a"
        sel_bg = "#1f6aa5"

        ctk.CTkLabel(
            self,
            text=prompt,
            font=("Malgun Gothic", 13, "bold"),
            anchor="w",
        ).pack(fill="x", padx=16, pady=(16, 8))

        frame = ctk.CTkFrame(self, corner_radius=10)
        frame.pack(fill="both", expand=True, padx=16, pady=(0, 12))

        scroll = ctk.CTkScrollbar(frame)
        scroll.pack(side="right", fill="y", padx=(0, 4), pady=4)

        self.lb = tk.Listbox(
            frame,
            font=("Malgun Gothic", 10),
            bg=lb_bg,
            fg=lb_fg,
            selectbackground=sel_bg,
            selectforeground="#ffffff",
            relief="flat",
            borderwidth=0,
            highlightthickness=0,
            activestyle="none",
            yscrollcommand=scroll.set,
        )
        for label in labels:
            self.lb.insert("end", " " + label)
        if labels:
            self.lb.selection_set(0)
        self.lb.pack(side="left", fill="both", expand=True, padx=(8, 0), pady=8)
        scroll.configure(command=self.lb.yview)
        self.lb.bind("<Double-Button-1>", lambda _e: self._ok())
        self.lb.bind("<Return>", lambda _e: self._ok())

        btn_row = ctk.CTkFrame(self, fg_color="transparent")
        btn_row.pack(pady=(0, 16))
        ctk.CTkButton(
            btn_row, text=ok_text, width=120, corner_radius=8, command=self._ok
        ).pack(side="left", padx=6)
        ctk.CTkButton(
            btn_row,
            text="건너뛰기",
            width=100,
            corner_radius=8,
            fg_color=("gray75", "gray30"),
            hover_color=("gray65", "gray40"),
            text_color=("gray10", "gray95"),
            command=self.destroy,
        ).pack(side="left", padx=6)

        self.transient(parent)
        self.grab_set()
        self.lb.focus_set()
        parent.wait_window(self)

    def _ok(self) -> None:
        sel = self.lb.curselection()
        if sel:
            self.selected_index = sel[0]
        self.destroy()


class ChoiceDialog(_PickerDialog):
    """Modal list: pick one of several local candidate files, or skip."""

    def __init__(self, parent: tk.Misc, match: Match):
        super().__init__(
            parent,
            title="후보 선택",
            prompt=f"'{match.name}' 후보가 {len(match.candidates)}개입니다:",
            labels=[p.name for p in match.candidates],
            ok_text="선택",
            width=600,
        )
        self.result: Path | None = (
            match.candidates[self.selected_index]
            if self.selected_index is not None
            else None
        )


class WebChoiceDialog(_PickerDialog):
    """Modal list: pick one of several online candidates to download, or skip."""

    def __init__(self, parent: tk.Misc, name: str, candidates: list[WebCandidate]):
        super().__init__(
            parent,
            title="온라인 다운로드 후보 선택",
            prompt=f"'{name}' 로컬에 없어 온라인에서 {len(candidates)}개 찾았습니다:",
            labels=[c.label for c in candidates],
            ok_text="다운로드 선택",
            width=720,
        )
        self.result: WebCandidate | None = (
            candidates[self.selected_index]
            if self.selected_index is not None
            else None
        )


class SettingsDialog(ctk.CTkToplevel):
    """Modal settings popup for PPT folder, output path, and merge options."""

    def __init__(self, app: App) -> None:
        super().__init__(app)
        self.app = app
        self.title("설정")
        self.geometry("660x300")
        self.resizable(False, False)
        _apply_icon(self)

        self.folder = tk.StringVar(value=app.folder.get())
        self.out = tk.StringVar(value=app.out.get())
        self.in_place = tk.BooleanVar(value=app.in_place.get())
        self.web_download = tk.BooleanVar(value=app.web_download.get())

        body = ctk.CTkFrame(self, corner_radius=12)
        body.pack(fill="both", expand=True, padx=16, pady=(16, 10))
        body.columnconfigure(1, weight=1)

        ctk.CTkLabel(
            body, text="경로 및 동작 설정", font=("Malgun Gothic", 14, "bold")
        ).grid(row=0, column=0, columnspan=3, sticky="w", padx=14, pady=(12, 8))

        self._ro_path_row(body, 1, "PPT 폴더", self.folder, self._pick_folder)
        self._out_widgets = self._ro_path_row(body, 2, "결과 저장", self.out, self._pick_save)

        ctk.CTkCheckBox(
            body,
            text="베이스 PPT에 직접 추가 (이름 유지, 성공 시 백업 자동 삭제)",
            variable=self.in_place,
            font=("Malgun Gothic", 12),
            checkbox_width=20,
            checkbox_height=20,
            command=self._toggle_out,
        ).grid(row=3, column=0, columnspan=3, sticky="w", padx=14, pady=(10, 4))

        ctk.CTkCheckBox(
            body,
            text="없는 파일 인터넷에서 검색 후 다운로드 (찬송가 배경O / PPT악보 Wide 우선)",
            variable=self.web_download,
            font=("Malgun Gothic", 12),
            checkbox_width=20,
            checkbox_height=20,
        ).grid(row=4, column=0, columnspan=3, sticky="w", padx=14, pady=(4, 12))

        self._toggle_out()

        btn_row = ctk.CTkFrame(self, fg_color="transparent")
        btn_row.pack(pady=(0, 14))
        ctk.CTkButton(
            btn_row, text="저장", width=110, corner_radius=8, command=self._save
        ).pack(side="left", padx=6)
        ctk.CTkButton(
            btn_row,
            text="취소",
            width=90,
            corner_radius=8,
            fg_color=("gray75", "gray30"),
            hover_color=("gray65", "gray40"),
            text_color=("gray10", "gray95"),
            command=self.destroy,
        ).pack(side="left", padx=6)

        self.transient(app)
        self.grab_set()
        app.wait_window(self)

    def _ro_path_row(self, parent, row, label, var, cmd):
        ctk.CTkLabel(
            parent, text=label, font=("Malgun Gothic", 12), width=76, anchor="w"
        ).grid(row=row, column=0, sticky="w", padx=(14, 4), pady=5)
        entry = ctk.CTkEntry(
            parent,
            textvariable=var,
            height=32,
            corner_radius=8,
            font=("Malgun Gothic", 11),
            state="readonly",
        )
        entry.grid(row=row, column=1, sticky="ew", padx=6, pady=5)
        btn = ctk.CTkButton(
            parent,
            text="찾기",
            width=70,
            height=32,
            corner_radius=8,
            fg_color=("gray82", "gray28"),
            hover_color=("gray72", "gray38"),
            text_color=("gray10", "gray95"),
            font=("Malgun Gothic", 11),
            command=cmd,
        )
        btn.grid(row=row, column=2, padx=(4, 14), pady=5)
        return entry, btn

    def _toggle_out(self) -> None:
        entry, btn = self._out_widgets
        if self.in_place.get():
            entry.configure(state="disabled")
            btn.configure(state="disabled")
        else:
            entry.configure(state="readonly")
            btn.configure(state="normal")

    def _pick_folder(self) -> None:
        d = filedialog.askdirectory(parent=self, initialdir=_initial_dir(self.folder.get()))
        if d:
            self.folder.set(d)

    def _pick_save(self) -> None:
        f = filedialog.asksaveasfilename(
            parent=self,
            initialdir=_initial_dir(self.out.get()),
            defaultextension=".pptx",
            filetypes=[("PowerPoint", "*.pptx")],
        )
        if f:
            self.out.set(f)

    def _save(self) -> None:
        self.app.folder.set(self.folder.get())
        self.app.out.set(self.out.get())
        self.app.in_place.set(self.in_place.get())
        self.app.web_download.set(self.web_download.get())
        self.app._persist_config()
        self.app._refresh_summary()
        self.destroy()


class HelpDialog(ctk.CTkToplevel):
    """Quick user guide popup."""

    def __init__(self, parent: tk.Misc) -> None:
        super().__init__(parent)
        self.title("도움말")
        self.geometry("540x380")
        self.resizable(False, False)
        _apply_icon(self)

        card = ctk.CTkFrame(self, corner_radius=12)
        card.pack(fill="both", expand=True, padx=16, pady=(16, 10))

        ctk.CTkLabel(
            card,
            text=f"PPT 만들기 사용 안내  (v{__version__})",
            font=("Malgun Gothic", 15, "bold"),
        ).pack(anchor="w", padx=16, pady=(14, 8))

        guide = (
            "1. 최초 1회 [설정]에서 찬양 PPT가 모여 있는 'PPT 폴더'를 선택하세요.\n"
            "2. 메인 화면에서 이번 예배에 쓸 '베이스 PPT'를 [찾기]로 고르세요.\n"
            "3. 파일명 리스트에 곡 이름을 한 줄에 하나씩 붙여넣으세요.\n"
            "   · '1. 꽃들도(G)'처럼 번호나 코드가 붙어 있어도 자동으로 정리해 찾습니다.\n"
            "4. [PPT 만들기]를 누르면 베이스의 1번 슬라이드만 남기고 곡들을 순서대로 합칩니다.\n"
            "   · 로컬 폴더에 없는 곡은 찬송가(배경 O) / PPT악보(Wide 우선)에서 자동 검색합니다.\n"
            "5. 완료 후 [폴더 열기]를 누르면 완성된 파일이 선택된 상태로 폴더가 열립니다.\n\n"
            "※ Windows + Microsoft PowerPoint가 설치된 환경에서 동작합니다."
        )
        ctk.CTkLabel(
            card,
            text=guide,
            font=("Malgun Gothic", 12),
            justify="left",
            wraplength=476,
            anchor="w",
        ).pack(fill="both", expand=True, padx=16, pady=(0, 12))

        ctk.CTkButton(
            self, text="확인", width=100, corner_radius=8, command=self.destroy
        ).pack(pady=(0, 14))

        self.transient(parent)
        self.grab_set()
        parent.wait_window(self)


class App(ctk.CTk):
    def __init__(self) -> None:
        cfg = _load_config()
        self._theme = "dark" if cfg.get("theme") == "dark" else "light"
        ctk.set_appearance_mode(self._theme)
        ctk.set_default_color_theme("blue")

        super().__init__()
        self.title("PPT 만들기")
        self.geometry("860x720")
        self.minsize(700, 580)
        _apply_icon(self)

        self.folder = tk.StringVar(value=cfg.get("folder", ""))
        self.base = tk.StringVar(value=cfg.get("base", ""))
        self.out = tk.StringVar(value=cfg.get("out", ""))
        self.in_place = tk.BooleanVar(value=cfg.get("in_place", True))
        self.web_download = tk.BooleanVar(value=cfg.get("web_download", True))
        self._last_saved: Path | None = None
        self._has_placeholder = False
        self.q: queue.Queue[tuple[str, object] | None] = queue.Queue()

        # ---- Header bar
        header = ctk.CTkFrame(self, corner_radius=12)
        header.pack(fill="x", padx=16, pady=(14, 8))

        ctk.CTkLabel(
            header, text="PPT 만들기", font=("Malgun Gothic", 17, "bold")
        ).pack(side="left", padx=16, pady=10)

        nav_btn_style = dict(
            height=30,
            corner_radius=8,
            fg_color=("gray84", "gray26"),
            hover_color=("gray74", "gray36"),
            text_color=("gray10", "gray95"),
            font=("Malgun Gothic", 11),
        )
        self.theme_btn = ctk.CTkButton(
            header, text="", width=88, command=self._toggle_theme, **nav_btn_style
        )
        self.theme_btn.pack(side="right", padx=(4, 12), pady=10)
        ctk.CTkButton(
            header, text="도움말", width=68, command=self._open_help, **nav_btn_style
        ).pack(side="right", padx=4, pady=10)
        ctk.CTkButton(
            header, text="설정", width=68, command=self._open_settings, **nav_btn_style
        ).pack(side="right", padx=4, pady=10)

        # ---- Base PPT & read-only settings summary card
        top = ctk.CTkFrame(self, corner_radius=12)
        top.pack(fill="x", padx=16, pady=(0, 8))
        top.columnconfigure(1, weight=1)

        ctk.CTkLabel(
            top, text="베이스 PPT", font=("Malgun Gothic", 12, "bold"), width=78, anchor="w"
        ).grid(row=0, column=0, sticky="w", padx=(14, 4), pady=(12, 4))
        self.base_entry = ctk.CTkEntry(
            top,
            textvariable=self.base,
            height=32,
            corner_radius=8,
            font=("Malgun Gothic", 11),
            state="readonly",
        )
        self.base_entry.grid(row=0, column=1, sticky="ew", padx=6, pady=(12, 4))
        ctk.CTkButton(
            top,
            text="찾기",
            width=70,
            height=32,
            corner_radius=8,
            fg_color=("gray82", "gray28"),
            hover_color=("gray72", "gray38"),
            text_color=("gray10", "gray95"),
            font=("Malgun Gothic", 11),
            command=self._pick_base,
        ).grid(row=0, column=2, padx=(4, 14), pady=(12, 4))

        self.summary_label = ctk.CTkLabel(
            top, text="", font=("Malgun Gothic", 11), anchor="w"
        )
        self.summary_label.grid(row=1, column=0, columnspan=3, sticky="ew", padx=14, pady=(2, 10))
        self._refresh_summary()

        # ---- Middle card: pasted song list with placeholder
        list_card = ctk.CTkFrame(self, corner_radius=12)
        list_card.pack(fill="both", expand=True, padx=16, pady=(0, 8))
        ctk.CTkLabel(
            list_card,
            text="파일명 리스트 (한 줄에 하나씩 붙여넣기)",
            font=("Malgun Gothic", 12, "bold"),
        ).pack(anchor="w", padx=14, pady=(10, 4))
        self.text = ctk.CTkTextbox(
            list_card, height=170, corner_radius=8, font=("Malgun Gothic", 12)
        )
        self.text.pack(fill="both", expand=True, padx=14, pady=(0, 12))
        self.text.bind("<FocusIn>", self._clear_placeholder)
        self.text.bind("<FocusOut>", self._restore_placeholder)

        # ---- Action row: Create + Open Folder
        action_row = ctk.CTkFrame(self, fg_color="transparent")
        action_row.pack(pady=4)
        self.btn = ctk.CTkButton(
            action_row,
            text="PPT 만들기",
            width=190,
            height=40,
            corner_radius=10,
            font=("Malgun Gothic", 14, "bold"),
            command=self.on_run,
        )
        self.btn.pack(side="left", padx=6)
        self.open_folder_btn = ctk.CTkButton(
            action_row,
            text="폴더 열기",
            width=120,
            height=40,
            corner_radius=10,
            font=("Malgun Gothic", 13, "bold"),
            fg_color=("gray80", "gray28"),
            hover_color=("gray70", "gray38"),
            text_color=("gray10", "gray95"),
            state="disabled",
            command=self._open_result_folder,
        )
        self.open_folder_btn.pack(side="left", padx=6)

        # ---- Bottom card: Result viewer
        log_card = ctk.CTkFrame(self, corner_radius=12)
        log_card.pack(fill="both", expand=True, padx=16, pady=(4, 14))
        ctk.CTkLabel(
            log_card, text="결과창", font=("Malgun Gothic", 12, "bold")
        ).pack(anchor="w", padx=14, pady=(10, 4))
        self.log_box = ctk.CTkTextbox(
            log_card, height=180, corner_radius=8, state="disabled", font=("Consolas", 11)
        )
        self.log_box.pack(fill="both", expand=True, padx=14, pady=(0, 12))

        self._sync_theme_ui()
        self._show_placeholder()
        self.after(100, self._drain)

    # ---- Placeholder helpers
    def _placeholder_color(self) -> str:
        return "#777777" if self._theme == "dark" else "#999999"

    def _text_color(self) -> str:
        return "#f0f0f0" if self._theme == "dark" else "#1a1a1a"

    def _show_placeholder(self) -> None:
        self._has_placeholder = True
        self.text.delete("1.0", "end")
        self.text.insert("1.0", LIST_PLACEHOLDER)
        self.text.configure(text_color=self._placeholder_color())

    def _clear_placeholder(self, _event=None) -> None:
        if self._has_placeholder:
            self._has_placeholder = False
            self.text.delete("1.0", "end")
            self.text.configure(text_color=self._text_color())

    def _restore_placeholder(self, _event=None) -> None:
        if not self.text.get("1.0", "end").strip():
            self._show_placeholder()

    def _get_list_text(self) -> str:
        if self._has_placeholder:
            return ""
        return self.text.get("1.0", "end")

    # ---- Theme & config helpers
    def _persist_config(self) -> None:
        _save_config(
            {
                "folder": self.folder.get(),
                "base": self.base.get(),
                "out": self.out.get(),
                "in_place": self.in_place.get(),
                "web_download": self.web_download.get(),
                "theme": self._theme,
            }
        )

    def _refresh_summary(self) -> None:
        folder = self.folder.get().strip()
        if not folder:
            self.summary_label.configure(
                text="⚠ PPT 폴더가 설정되지 않았습니다. 우측 상단 [설정]에서 먼저 지정해 주세요.",
                text_color=("#d32f2f", "#ff6b6b"),
            )
            return
        save_mode = "베이스에 직접 저장" if self.in_place.get() else f"새 파일({Path(self.out.get()).name or '미지정'})"
        web_mode = "켜짐" if self.web_download.get() else "꺼짐"
        self.summary_label.configure(
            text=f"PPT 폴더: {folder}   |   저장: {save_mode}   |   온라인 검색: {web_mode}",
            text_color=("gray35", "gray70"),
        )

    def _sync_theme_ui(self) -> None:
        is_dark = self._theme == "dark"
        self.theme_btn.configure(text="라이트 모드" if is_dark else "다크 모드")
        self.log_box.tag_config("error", foreground="#ff6b6b" if is_dark else "#d32f2f")
        self.text.configure(
            text_color=self._placeholder_color() if self._has_placeholder else self._text_color()
        )

    def _toggle_theme(self) -> None:
        self._theme = "light" if self._theme == "dark" else "dark"
        ctk.set_appearance_mode(self._theme)
        self._sync_theme_ui()
        self._persist_config()

    def _open_settings(self) -> None:
        SettingsDialog(self)

    def _open_help(self) -> None:
        HelpDialog(self)

    def _pick_base(self) -> None:
        f = filedialog.askopenfilename(
            parent=self,
            initialdir=_initial_dir(self.base.get()),
            filetypes=[("PowerPoint", "*.pptx *.ppt")],
        )
        if f:
            self.base.set(f)
            self._persist_config()

    def _open_result_folder(self) -> None:
        if self._last_saved:
            _open_in_explorer(self._last_saved)

    # ---- Thread-safe log queue
    def log(self, msg: str) -> None:
        self.q.put(("log", msg))

    @staticmethod
    def _is_error_log(msg: str) -> bool:
        prefixes = ("[실패]", "[오류]", "[없음]", "[웹 없음]", "[경고]", "찾지 못했거나 건너뛴 항목:")
        return msg.lstrip().startswith(prefixes)

    def _drain(self) -> None:
        try:
            while True:
                item = self.q.get_nowait()
                if item is None:
                    self.btn.configure(state="normal")
                    continue
                kind, payload = item
                if kind == "done" and isinstance(payload, Path):
                    self._last_saved = payload
                    self.open_folder_btn.configure(state="normal")
                    continue
                msg = str(payload)
                self.log_box.configure(state="normal")
                if self._is_error_log(msg):
                    self.log_box.insert("end", msg + "\n", "error")
                else:
                    self.log_box.insert("end", msg + "\n")
                self.log_box.see("end")
                self.log_box.configure(state="disabled")
        except queue.Empty:
            pass
        self.after(100, self._drain)

    # ---- main flow
    def on_run(self) -> None:
        folder, base, out = Path(self.folder.get()), Path(self.base.get()), Path(self.out.get())
        if not self.folder.get().strip() or not folder.is_dir():
            messagebox.showerror("오류", "PPT 폴더를 먼저 설정하세요. (우측 상단 [설정])")
            self._open_settings()
            return
        if not self.base.get().strip() or not base.is_file():
            return messagebox.showerror("오류", "베이스 PPT를 선택하세요.")
        in_place = self.in_place.get()
        if not in_place and not self.out.get().strip():
            messagebox.showerror("오류", "결과 저장 경로를 [설정]에서 지정하세요.")
            self._open_settings()
            return
        names = parse_names(self._get_list_text())
        if not names:
            return messagebox.showerror("오류", "파일명 리스트를 입력하세요.")
        web_dl = self.web_download.get()
        self._persist_config()

        self.log(f"--- 검색 시작 ({len(names)}개) ---")
        plan: list[Path | WebCandidate | None] = []
        not_found: list[tuple[int, str]] = []
        missing: list[str] = []
        for m in match_all(names, folder):
            if not m.candidates:
                self.log(f"[없음] {m.name}")
                if web_dl:
                    not_found.append((len(plan), m.name))
                    plan.append(None)
                else:
                    missing.append(m.name)
            elif len(m.candidates) == 1:
                self.log(f"[확인] {m.name} -> {m.candidates[0].name}")
                plan.append(m.candidates[0])
            else:
                picked = ChoiceDialog(self, m).result
                if picked:
                    self.log(f"[선택] {m.name} -> {picked.name}")
                    plan.append(picked)
                else:
                    self.log(f"[건너뜀] {m.name}")
                    missing.append(m.name)

        target = None if in_place else out
        if not_found:
            self.btn.configure(state="disabled")
            threading.Thread(
                target=self._search_web_worker,
                args=(folder, base, target, plan, not_found, missing),
                daemon=True,
            ).start()
            return

        self._confirm_and_merge(folder, base, target, plan, missing)

    def _search_web_worker(
        self,
        folder: Path,
        base: Path,
        target: Path | None,
        plan: list[Path | WebCandidate | None],
        not_found: list[tuple[int, str]],
        missing: list[str],
    ) -> None:
        self.log(f"--- 온라인 검색 시작 ({len(not_found)}개) ---")
        web_results: list[tuple[int, str, list[WebCandidate]]] = []
        for idx, name in not_found:
            cands = search_web(name, log=self.log)
            web_results.append((idx, name, cands))
        self.after(
            0, self._on_web_search_done, folder, base, target, plan, web_results, missing
        )

    def _on_web_search_done(
        self,
        folder: Path,
        base: Path,
        target: Path | None,
        plan: list[Path | WebCandidate | None],
        web_results: list[tuple[int, str, list[WebCandidate]]],
        missing: list[str],
    ) -> None:
        self.btn.configure(state="normal")
        for idx, name, cands in web_results:
            if not cands:
                self.log(f"[웹 없음] {name}")
                missing.append(name)
                continue
            picked = WebChoiceDialog(self, name, cands).result
            if picked:
                self.log(f"[웹 선택] {name} -> {picked.label}")
                plan[idx] = picked
            else:
                self.log(f"[웹 건너뜀] {name}")
                missing.append(name)
        self._confirm_and_merge(folder, base, target, plan, missing)

    def _confirm_and_merge(
        self,
        folder: Path,
        base: Path,
        target: Path | None,
        plan: list[Path | WebCandidate | None],
        missing: list[str],
    ) -> None:
        items = [x for x in plan if x is not None]
        if missing:
            self.log(f"찾지 못했거나 건너뛴 항목: {', '.join(missing)}")
        if not items:
            return self.log("합칠 파일이 없습니다.")

        dl_count = sum(1 for x in items if isinstance(x, WebCandidate))
        msg = f"{len(items)}개 파일을 합칠까요?"
        if dl_count:
            msg += f" (온라인 다운로드 {dl_count}개 포함)"
        if not messagebox.askyesno("확인", msg):
            return self.log("취소했습니다.")

        self.btn.configure(state="disabled")
        self.open_folder_btn.configure(state="disabled")
        threading.Thread(
            target=self._work, args=(folder, base, items, target), daemon=True
        ).start()

    def _work(
        self,
        folder: Path,
        base: Path,
        items: list[Path | WebCandidate],
        out: Path | None,
    ) -> None:
        import pythoncom  # COM must be initialised in every thread that uses it

        pythoncom.CoInitialize()
        try:
            sources: list[Path] = []
            for item in items:
                if isinstance(item, WebCandidate):
                    downloaded = download_candidate(
                        item, folder, prefer_wide=True, log=self.log
                    )
                    if downloaded:
                        sources.append(downloaded)
                else:
                    sources.append(item)
            if not sources:
                self.log("합칠 파일이 없습니다.")
                return

            from .merger import merge

            merge(base, sources, out, log=self.log)
            saved_path = base if out is None else out
            self.q.put(("done", saved_path))
            self.log("=== 완료 ===")
        except Exception as e:  # show any failure in the log instead of dying silently
            self.log(f"[오류] {type(e).__name__}: {e}")
        finally:
            pythoncom.CoUninitialize()
            self.q.put(None)


def main() -> None:
    if sys.platform == "win32":
        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_ID)
        except Exception:
            pass
    App().mainloop()


if __name__ == "__main__":
    main()
