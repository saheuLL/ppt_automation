"""CustomTkinter GUI: paste a name list, press the button, watch the log."""
from __future__ import annotations

import ctypes
import json
import queue
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk

from .downloader import WebCandidate, download_candidate, search_web
from .finder import Match, match_all, parse_names

CONFIG = Path.home() / ".ppt_merger.json"
APP_ICON = Path(__file__).resolve().parent / "public" / "app.ico"
APP_ID = "saheull.ppt_merger.app"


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


class App(ctk.CTk):
    def __init__(self) -> None:
        cfg = _load_config()
        self._theme = "dark" if cfg.get("theme") == "dark" else "light"
        ctk.set_appearance_mode(self._theme)
        ctk.set_default_color_theme("blue")

        super().__init__()
        self.title("피피티 생성")
        self.geometry("880x760")
        self.minsize(720, 620)
        _apply_icon(self)

        self.folder = tk.StringVar(value=cfg.get("folder", ""))
        self.base = tk.StringVar(value=cfg.get("base", ""))
        self.out = tk.StringVar(value=cfg.get("out", ""))
        self.in_place = tk.BooleanVar(value=cfg.get("in_place", True))
        self.web_download = tk.BooleanVar(value=cfg.get("web_download", True))
        self.q: queue.Queue[str | None] = queue.Queue()

        # ---- Top card: title + paths + options
        top = ctk.CTkFrame(self, corner_radius=12)
        top.pack(fill="x", padx=16, pady=(14, 8))
        top.columnconfigure(1, weight=1)

        header = ctk.CTkFrame(top, fg_color="transparent")
        header.grid(row=0, column=0, columnspan=3, sticky="ew", padx=14, pady=(10, 6))
        ctk.CTkLabel(
            header, text="PPT 자동 생성", font=("Malgun Gothic", 16, "bold")
        ).pack(side="left")
        self.theme_btn = ctk.CTkButton(
            header,
            text="",
            width=96,
            height=28,
            corner_radius=8,
            fg_color=("gray82", "gray28"),
            hover_color=("gray72", "gray38"),
            text_color=("gray10", "gray95"),
            font=("Malgun Gothic", 11),
            command=self._toggle_theme,
        )
        self.theme_btn.pack(side="right")

        self._path_row(top, 1, "PPT 폴더", self.folder, self._pick_folder)
        self._path_row(top, 2, "베이스 PPT", self.base, lambda: self._pick_open(self.base))
        self._out_widgets = self._path_row(top, 3, "결과 저장", self.out, self._pick_save)

        ctk.CTkCheckBox(
            top,
            text="베이스 PPT에 직접 추가 (이름 유지, 성공 시 백업 자동 삭제)",
            variable=self.in_place,
            font=("Malgun Gothic", 12),
            checkbox_width=20,
            checkbox_height=20,
            command=self._toggle_out,
        ).grid(row=4, column=1, columnspan=2, sticky="w", padx=8, pady=(8, 4))

        ctk.CTkCheckBox(
            top,
            text="없는 파일 인터넷에서 검색 후 다운로드 (찬송가 배경O / PPT악보 Wide 우선)",
            variable=self.web_download,
            font=("Malgun Gothic", 12),
            checkbox_width=20,
            checkbox_height=20,
        ).grid(row=5, column=1, columnspan=2, sticky="w", padx=8, pady=(2, 12))
        self._toggle_out()

        # ---- Middle card: pasted song list
        list_card = ctk.CTkFrame(self, corner_radius=12)
        list_card.pack(fill="both", expand=True, padx=16, pady=(0, 8))
        ctk.CTkLabel(
            list_card,
            text="파일명 리스트 (한 줄에 하나씩 붙여넣기)",
            font=("Malgun Gothic", 12, "bold"),
        ).pack(anchor="w", padx=14, pady=(10, 4))
        self.text = ctk.CTkTextbox(
            list_card, height=160, corner_radius=8, font=("Malgun Gothic", 12)
        )
        self.text.pack(fill="both", expand=True, padx=14, pady=(0, 12))

        # ---- Run button
        self.btn = ctk.CTkButton(
            self,
            text="PPT 생성",
            width=200,
            height=40,
            corner_radius=10,
            font=("Malgun Gothic", 14, "bold"),
            command=self.on_run,
        )
        self.btn.pack(pady=4)

        # ---- Bottom card: log viewer
        log_card = ctk.CTkFrame(self, corner_radius=12)
        log_card.pack(fill="both", expand=True, padx=16, pady=(4, 14))
        ctk.CTkLabel(
            log_card, text="로그", font=("Malgun Gothic", 12, "bold")
        ).pack(anchor="w", padx=14, pady=(10, 4))
        self.log_box = ctk.CTkTextbox(
            log_card, height=180, corner_radius=8, state="disabled", font=("Consolas", 11)
        )
        self.log_box.pack(fill="both", expand=True, padx=14, pady=(0, 12))

        self._sync_theme_ui()
        self.after(100, self._drain)

    # ---- UI helpers
    def _path_row(self, parent, row, label, var, cmd):
        ctk.CTkLabel(
            parent, text=label, font=("Malgun Gothic", 12), width=76, anchor="w"
        ).grid(row=row, column=0, sticky="w", padx=(14, 4), pady=4)
        entry = ctk.CTkEntry(
            parent, textvariable=var, height=32, corner_radius=8, font=("Malgun Gothic", 11)
        )
        entry.grid(row=row, column=1, sticky="ew", padx=6, pady=4)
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
        btn.grid(row=row, column=2, padx=(4, 14), pady=4)
        return entry, btn

    def _sync_theme_ui(self) -> None:
        is_dark = self._theme == "dark"
        self.theme_btn.configure(text="라이트 모드" if is_dark else "다크 모드")
        self.log_box.tag_config("error", foreground="#ff6b6b" if is_dark else "#d32f2f")

    def _toggle_theme(self) -> None:
        self._theme = "light" if self._theme == "dark" else "dark"
        ctk.set_appearance_mode(self._theme)
        self._sync_theme_ui()
        cfg = _load_config()
        cfg["theme"] = self._theme
        _save_config(cfg)

    def _toggle_out(self) -> None:
        """Output path is only needed when not appending to the base in place."""
        state = "disabled" if self.in_place.get() else "normal"
        for w in self._out_widgets:
            w.configure(state=state)

    def _pick_folder(self) -> None:
        d = filedialog.askdirectory()
        if d:
            self.folder.set(d)

    def _pick_open(self, var: tk.StringVar) -> None:
        f = filedialog.askopenfilename(filetypes=[("PowerPoint", "*.pptx *.ppt")])
        if f:
            var.set(f)

    def _pick_save(self) -> None:
        f = filedialog.asksaveasfilename(
            defaultextension=".pptx", filetypes=[("PowerPoint", "*.pptx")]
        )
        if f:
            self.out.set(f)

    def log(self, msg: str) -> None:
        """Thread-safe: worker threads call this, the main loop prints."""
        self.q.put(msg)

    @staticmethod
    def _is_error_log(msg: str) -> bool:
        prefixes = ("[실패]", "[오류]", "[없음]", "[웹 없음]", "[경고]", "찾지 못했거나 건너뛴 항목:")
        return msg.lstrip().startswith(prefixes)

    def _drain(self) -> None:
        try:
            while True:
                msg = self.q.get_nowait()
                if msg is None:
                    self.btn.configure(state="normal")
                    continue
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
        if not folder.is_dir():
            return messagebox.showerror("오류", "PPT 폴더를 선택하세요.")
        if not base.is_file():
            return messagebox.showerror("오류", "베이스 PPT를 선택하세요.")
        in_place = self.in_place.get()
        if not in_place and not self.out.get().strip():
            return messagebox.showerror("오류", "결과 저장 경로를 지정하세요.")
        names = parse_names(self.text.get("1.0", "end"))
        if not names:
            return messagebox.showerror("오류", "파일명 리스트를 입력하세요.")
        web_dl = self.web_download.get()
        _save_config(
            {
                "folder": str(folder),
                "base": str(base),
                "out": str(out),
                "in_place": in_place,
                "web_download": web_dl,
                "theme": self._theme,
            }
        )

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
