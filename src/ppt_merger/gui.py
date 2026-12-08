"""Tkinter GUI: paste a name list, press the button, watch the log."""
from __future__ import annotations

import json
import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk

from .downloader import WebCandidate, download_candidate, search_web
from .finder import Match, match_all, parse_names

CONFIG = Path.home() / ".ppt_merger.json"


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


class ChoiceDialog(tk.Toplevel):
    """Modal list: pick one of several candidate files, or skip."""

    def __init__(self, parent: tk.Misc, match: Match):
        super().__init__(parent)
        self.title("후보 선택")
        self.result: Path | None = None
        self.match = match
        ttk.Label(self, text=f"'{match.name}' 후보가 {len(match.candidates)}개입니다:").pack(
            padx=10, pady=(10, 4), anchor="w"
        )
        self.lb = tk.Listbox(self, width=70, height=min(12, len(match.candidates)))
        for p in match.candidates:
            self.lb.insert("end", p.name)
        self.lb.selection_set(0)
        self.lb.pack(padx=10)
        self.lb.bind("<Double-Button-1>", lambda _e: self._ok())
        row = ttk.Frame(self)
        row.pack(pady=10)
        ttk.Button(row, text="선택", command=self._ok).pack(side="left", padx=4)
        ttk.Button(row, text="건너뛰기", command=self.destroy).pack(side="left", padx=4)
        self.transient(parent)
        self.grab_set()
        parent.wait_window(self)

    def _ok(self) -> None:
        sel = self.lb.curselection()
        if sel:
            self.result = self.match.candidates[sel[0]]
        self.destroy()


class WebChoiceDialog(tk.Toplevel):
    """Modal list: pick one of several online candidates to download, or skip."""

    def __init__(self, parent: tk.Misc, name: str, candidates: list[WebCandidate]):
        super().__init__(parent)
        self.title("온라인 다운로드 후보 선택")
        self.result: WebCandidate | None = None
        self.candidates = candidates
        ttk.Label(
            self, text=f"'{name}' 로컬에 없어 온라인에서 {len(candidates)}개 찾았습니다:"
        ).pack(padx=10, pady=(10, 4), anchor="w")
        self.lb = tk.Listbox(self, width=85, height=min(14, len(candidates)))
        for c in candidates:
            self.lb.insert("end", c.label)
        self.lb.selection_set(0)
        self.lb.pack(padx=10)
        self.lb.bind("<Double-Button-1>", lambda _e: self._ok())
        row = ttk.Frame(self)
        row.pack(pady=10)
        ttk.Button(row, text="다운로드 선택", command=self._ok).pack(side="left", padx=4)
        ttk.Button(row, text="건너뛰기", command=self.destroy).pack(side="left", padx=4)
        self.transient(parent)
        self.grab_set()
        parent.wait_window(self)

    def _ok(self) -> None:
        sel = self.lb.curselection()
        if sel:
            self.result = self.candidates[sel[0]]
        self.destroy()


class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("PPT 합치기")
        self.geometry("820x680")
        cfg = _load_config()
        self.folder = tk.StringVar(value=cfg.get("folder", ""))
        self.base = tk.StringVar(value=cfg.get("base", ""))
        self.out = tk.StringVar(value=cfg.get("out", ""))
        self.in_place = tk.BooleanVar(value=cfg.get("in_place", True))
        self.web_download = tk.BooleanVar(value=cfg.get("web_download", True))
        self.q: queue.Queue[str | None] = queue.Queue()

        top = ttk.Frame(self, padding=10)
        top.pack(fill="x")
        self._path_row(top, 0, "PPT 폴더", self.folder, self._pick_folder)
        self._path_row(top, 1, "베이스 PPT", self.base, lambda: self._pick_open(self.base))
        self._out_widgets = self._path_row(top, 2, "결과 저장", self.out, self._pick_save)
        ttk.Checkbutton(
            top,
            text="베이스 PPT에 직접 추가 (이름 유지, 성공 시 백업 자동 삭제)",
            variable=self.in_place,
            command=self._toggle_out,
        ).grid(row=3, column=1, sticky="w", pady=2)
        ttk.Checkbutton(
            top,
            text="없는 파일 인터넷에서 검색 후 다운로드 (찬송가 배경O / PPT악보 Wide 우선)",
            variable=self.web_download,
        ).grid(row=4, column=1, sticky="w", pady=2)
        self._toggle_out()
        top.columnconfigure(1, weight=1)

        ttk.Label(self, text="파일명 리스트 (한 줄에 하나씩 붙여넣기)").pack(anchor="w", padx=10)
        self.text = scrolledtext.ScrolledText(self, height=12, font=("Malgun Gothic", 10))
        self.text.pack(fill="both", expand=True, padx=10, pady=(2, 6))

        self.btn = ttk.Button(self, text="생성", command=self.on_run)
        self.btn.pack(pady=4)

        ttk.Label(self, text="로그").pack(anchor="w", padx=10)
        self.log_box = scrolledtext.ScrolledText(
            self, height=14, state="disabled", font=("Consolas", 9)
        )
        self.log_box.tag_config("error", foreground="#d32f2f")
        self.log_box.pack(fill="both", expand=True, padx=10, pady=(2, 10))
        self.after(100, self._drain)

    # ---- UI helpers
    def _path_row(self, parent, row, label, var, cmd) -> None:
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", pady=2)
        entry = ttk.Entry(parent, textvariable=var)
        entry.grid(row=row, column=1, sticky="ew", padx=6)
        btn = ttk.Button(parent, text="찾기", command=cmd)
        btn.grid(row=row, column=2)
        return entry, btn

    def _toggle_out(self) -> None:
        """Output path is only needed when not appending to the base in place."""
        state = "disabled" if self.in_place.get() else "normal"
        for w in self._out_widgets:
            w.config(state=state)

    def _pick_folder(self) -> None:
        d = filedialog.askdirectory()
        if d:
            self.folder.set(d)

    def _pick_open(self, var: tk.StringVar) -> None:
        f = filedialog.askopenfilename(filetypes=[("PowerPoint", "*.pptx *.ppt")])
        if f:
            var.set(f)

    def _pick_save(self) -> None:
        f = filedialog.asksaveasfilename(defaultextension=".pptx", filetypes=[("PowerPoint", "*.pptx")])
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
                    self.btn.config(state="normal")
                    continue
                self.log_box.config(state="normal")
                if self._is_error_log(msg):
                    self.log_box.insert("end", msg + "\n", "error")
                else:
                    self.log_box.insert("end", msg + "\n")
                self.log_box.see("end")
                self.log_box.config(state="disabled")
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
            self.btn.config(state="disabled")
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
        self.btn.config(state="normal")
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

        self.btn.config(state="disabled")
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
    App().mainloop()


if __name__ == "__main__":
    main()
