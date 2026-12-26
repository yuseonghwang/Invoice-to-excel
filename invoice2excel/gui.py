"""한 손으로도 쓰기 쉬운 tkinter 화면.

- 버튼을 크게 만들고, 파일 추가(Ctrl+O)·삭제(Delete)·실행(F5) 단축키를 넣었다.
- tkinter가 없는 환경(서버용 파이썬 등)에서도 이 모듈은 import만 되고,
  화면을 열 때만 tkinter를 사용한다.
"""
from __future__ import annotations

import datetime as dt
import os
import queue
import subprocess
import sys
import threading

from . import __app_name__, __version__
from .core import ConversionError, ConversionResult, convert_files, default_output_path, describe_file_filter
from .parser import SUPPORTED_EXTENSIONS

try:  # tkinter는 표준 설치에 포함되지만, 일부 리눅스 서버 환경에는 빠져 있을 수 있다
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    TK_AVAILABLE = True
except Exception:  # pragma: no cover - 헤드리스 환경
    tk = None  # type: ignore
    filedialog = None  # type: ignore
    messagebox = None  # type: ignore
    ttk = None  # type: ignore
    TK_AVAILABLE = False


# ---------------------------------------------------------------------------
# 화면과 무관한 도우미 (테스트하기 쉬운 부분)
# ---------------------------------------------------------------------------


def human_size(num_bytes: float) -> str:
    n = float(num_bytes or 0)
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            if unit == "B":
                return f"{int(n)} B"
            return f"{n:.1f} {unit}"
        n /= 1024
    return f"{n:.1f} GB"


def samples_dir() -> str:
    """샘플 폴더 위치(PyInstaller onefile로 묶였을 때도 찾는다)."""
    candidates = []
    frozen_base = getattr(sys, "_MEIPASS", None)
    if frozen_base:
        candidates.append(os.path.join(frozen_base, "samples"))
    here = os.path.dirname(os.path.abspath(__file__))
    candidates.append(os.path.join(os.path.dirname(here), "samples"))
    if hasattr(sys, "frozen"):
        candidates.append(os.path.join(os.path.dirname(sys.executable), "samples"))
    for c in candidates:
        if os.path.isdir(c):
            return c
    return ""


def list_sample_files() -> list[str]:
    d = samples_dir()
    if not d:
        return []
    out = []
    for name in sorted(os.listdir(d)):
        if os.path.splitext(name)[1].lower() in SUPPORTED_EXTENSIONS:
            out.append(os.path.join(d, name))
    return out


def suggest_output_name() -> str:
    return f"거래명세서_정리_{dt.datetime.now():%Y%m%d_%H%M%S}.xlsx"


def ensure_xlsx_extension(path: str) -> str:
    p = (path or "").strip()
    if not p:
        return p
    if not p.lower().endswith(".xlsx"):
        p += ".xlsx"
    return p


def build_result_text(result: ConversionResult) -> str:
    lines = []
    lines.append("■ 정리 완료")
    lines.extend(result.summary_lines())
    lines.append(f"걸린 시간: {result.elapsed_sec:.1f}초")
    # 파일별 결과
    ok = [r for r in result.file_results if r.items]
    bad = [r for r in result.file_results if not r.items]
    if ok:
        lines.append("")
        lines.append("■ 파일별 품목 수")
        for r in ok[:30]:
            lines.append(f"  · {r.source_file} — {len(r.items)}건")
        if len(ok) > 30:
            lines.append(f"  · … 외 {len(ok) - 30}개 파일")
    if bad:
        lines.append("")
        lines.append("■ 읽지 못한 파일 (자세한 내용은 '파싱_오류_확인' 시트)")
        for r in bad[:15]:
            msg = next((i.message for i in r.issues if i.level == "오류"), "품목을 찾지 못했습니다.")
            lines.append(f"  · {r.source_file} — {msg}")
    warns = [i for i in result.issues if i.level == "주의"]
    if warns:
        lines.append("")
        lines.append(f"■ 주의 {len(warns)}건 (금액 불일치·누락 등 — '파싱_오류_확인' 시트에서 확인)")
        for i in warns[:8]:
            lines.append(f"  · {i.source_file} / {i.location}: {i.message}")
        if len(warns) > 8:
            lines.append(f"  · … 외 {len(warns) - 8}건")
    return "\n".join(lines)


def open_path(path: str) -> bool:
    """파일을 기본 프로그램으로 연다."""
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
        return True
    except Exception:
        return False


def open_folder(path: str) -> bool:
    folder = path if os.path.isdir(path) else os.path.dirname(os.path.abspath(path))
    return open_path(folder)


# ---------------------------------------------------------------------------
# tkinter 화면
# ---------------------------------------------------------------------------


def _enable_windows_dpi() -> None:
    if not sys.platform.startswith("win"):
        return
    try:
        import ctypes

        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass


class InvoiceToExcelApp:
    def __init__(self, root, initial_files: list[str] | None = None):
        self.root = root
        self.files: list[str] = []
        self.queue: "queue.Queue[tuple]" = queue.Queue()
        self._running = False
        self._last_output: str = ""
        self._busy_widgets: list = []

        root.title(f"{__app_name__} v{__version__}")
        root.geometry("880x760")
        root.minsize(760, 640)
        try:
            root.call("tk", "scaling", 1.15)
            style = ttk.Style(root)
            style.theme_use("clam")
            style.configure("Treeview", font=("Malgun Gothic", 11), rowheight=28)
            style.configure("Treeview.Heading", font=("Malgun Gothic", 11, "bold"))
            style.configure("TLabel", font=("Malgun Gothic", 11))
        except Exception:
            pass
        root.protocol("WM_DELETE_WINDOW", self._on_close)

        self._build_ui()
        if initial_files:
            self.add_files(initial_files)

    # ---- UI ----
    def _build_ui(self) -> None:
        root = self.root
        root.columnconfigure(0, weight=1)
        root.rowconfigure(1, weight=3)
        root.rowconfigure(5, weight=2)

        # 0) 안내
        top = ttk.Frame(root, padding=(16, 14, 16, 4))
        top.grid(row=0, column=0, sticky="ew")
        top.columnconfigure(0, weight=1)
        title = tk.Label(top, text="거래명세서·영수증 PDF → 엑셀 정리기", font=("Malgun Gothic", 17, "bold"), fg="#1F4E78")
        title.grid(row=0, column=0, sticky="w")
        sub = tk.Label(
            top,
            text="PDF·CSV·TXT를 한 번에 골라 날짜·거래처·품목·수량·단가·공급가액·부가세·합계금액을 엑셀로 정리합니다.\n"
            "100% 내 컴퓨터에서만 처리하며 인터넷으로 보내지 않습니다. (글자 없는 스캔 이미지 PDF는 읽지 못합니다)",
            font=("Malgun Gothic", 10),
            fg="#4B5563",
            justify="left",
        )
        sub.grid(row=1, column=0, sticky="w", pady=(4, 0))

        # 1) 파일 목록
        files_frame = ttk.LabelFrame(root, text=" 1. 정리할 파일 (PDF·CSV·TXT) ", padding=10)
        files_frame.grid(row=1, column=0, sticky="nsew", padx=16, pady=(8, 6))
        files_frame.columnconfigure(0, weight=1)
        files_frame.rowconfigure(0, weight=1)

        columns = ("name", "type", "size", "path")
        self.tree = ttk.Treeview(files_frame, columns=columns, show="headings", selectmode="extended", height=7)
        self.tree.heading("name", text="파일명")
        self.tree.heading("type", text="형식")
        self.tree.heading("size", text="크기")
        self.tree.heading("path", text="폴더")
        self.tree.column("name", width=300, anchor="w")
        self.tree.column("type", width=60, anchor="center", stretch=False)
        self.tree.column("size", width=80, anchor="e", stretch=False)
        self.tree.column("path", width=300, anchor="w")
        self.tree.grid(row=0, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(files_frame, orient="vertical", command=self.tree.yview)
        scroll.grid(row=0, column=1, sticky="ns")
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.bind("<Delete>", lambda e: self.remove_selected())

        btn_row = ttk.Frame(files_frame)
        btn_row.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(10, 0))
        bfont = ("Malgun Gothic", 12)
        self.btn_add = tk.Button(btn_row, text="＋ 파일 추가 (Ctrl+O)", font=bfont, padx=16, pady=10, command=self.add_dialog)
        self.btn_add.pack(side="left")
        self.btn_remove = tk.Button(btn_row, text="선택 삭제 (Del)", font=bfont, padx=16, pady=10, command=self.remove_selected)
        self.btn_remove.pack(side="left", padx=(8, 0))
        self.btn_clear = tk.Button(btn_row, text="전체 비우기", font=bfont, padx=16, pady=10, command=self.clear_files)
        self.btn_clear.pack(side="left", padx=(8, 0))
        self.btn_sample = tk.Button(btn_row, text="샘플 불러오기", font=bfont, padx=16, pady=10, command=self.add_samples)
        self.btn_sample.pack(side="right")

        # 2) 저장 위치
        out_frame = ttk.LabelFrame(root, text=" 2. 저장할 엑셀 파일 ", padding=10)
        out_frame.grid(row=2, column=0, sticky="ew", padx=16, pady=6)
        out_frame.columnconfigure(0, weight=1)
        self.out_var = tk.StringVar(value="")
        self.out_entry = ttk.Entry(out_frame, textvariable=self.out_var, font=("Malgun Gothic", 11))
        self.out_entry.grid(row=0, column=0, sticky="ew")
        self.btn_browse = tk.Button(out_frame, text="다른 이름으로…", font=("Malgun Gothic", 11), padx=14, pady=8, command=self.browse_output)
        self.btn_browse.grid(row=0, column=1, padx=(8, 0))

        # 3) 실행 버튼
        run_frame = ttk.Frame(root, padding=(16, 4, 16, 4))
        run_frame.grid(row=3, column=0, sticky="ew")
        run_frame.columnconfigure(0, weight=1)
        self.btn_run = tk.Button(
            run_frame,
            text="▶  엑셀로 정리하기  (F5)",
            font=("Malgun Gothic", 16, "bold"),
            bg="#2E7D32",
            fg="white",
            activebackground="#1B5E20",
            activeforeground="white",
            padx=20,
            pady=14,
            command=self.start_convert,
        )
        self.btn_run.grid(row=0, column=0, sticky="ew")
        self.btn_run.configure(state="disabled")

        prog_frame = ttk.Frame(root, padding=(16, 2, 16, 2))
        prog_frame.grid(row=4, column=0, sticky="ew")
        prog_frame.columnconfigure(0, weight=1)
        self.progress = ttk.Progressbar(prog_frame, mode="indeterminate")
        self.progress.grid(row=0, column=0, sticky="ew")
        self.status_var = tk.StringVar(value="파일을 추가해 주세요.")
        self.status_label = tk.Label(prog_frame, textvariable=self.status_var, font=("Malgun Gothic", 10), fg="#374151", anchor="w")
        self.status_label.grid(row=1, column=0, sticky="w", pady=(4, 0))

        # 5) 결과
        res_frame = ttk.LabelFrame(root, text=" 3. 결과 ", padding=10)
        res_frame.grid(row=5, column=0, sticky="nsew", padx=16, pady=(4, 12))
        res_frame.columnconfigure(0, weight=1)
        res_frame.rowconfigure(0, weight=1)
        self.result_text = tk.Text(res_frame, height=8, font=("Malgun Gothic", 10), wrap="word", state="disabled", bg="#F8FAFC")
        self.result_text.grid(row=0, column=0, sticky="nsew")
        rscroll = ttk.Scrollbar(res_frame, orient="vertical", command=self.result_text.yview)
        rscroll.grid(row=0, column=1, sticky="ns")
        self.result_text.configure(yscrollcommand=rscroll.set)

        open_row = ttk.Frame(res_frame)
        open_row.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        self.btn_open_xlsx = tk.Button(open_row, text="엑셀 파일 열기", font=bfont, padx=16, pady=9, command=self.open_result_file, state="disabled")
        self.btn_open_xlsx.pack(side="left")
        self.btn_open_folder = tk.Button(open_row, text="저장 폴더 열기", font=bfont, padx=16, pady=9, command=self.open_result_folder, state="disabled")
        self.btn_open_folder.pack(side="left", padx=(8, 0))

        self._busy_widgets = [self.btn_add, self.btn_remove, self.btn_clear, self.btn_sample, self.btn_browse, self.btn_run, self.out_entry]

        root.bind("<Control-o>", lambda e: self.add_dialog())
        root.bind("<Control-O>", lambda e: self.add_dialog())
        root.bind("<F5>", lambda e: self.start_convert())
        root.bind("<Control-Return>", lambda e: self.start_convert())

    # ---- 파일 목록 ----
    def _refresh_tree(self) -> None:
        self.tree.delete(*self.tree.get_children())
        for path in self.files:
            try:
                size = os.path.getsize(path)
            except OSError:
                size = 0
            ext = os.path.splitext(path)[1].lower().lstrip(".").upper() or "?"
            self.tree.insert("", "end", values=(os.path.basename(path), ext, human_size(size), os.path.dirname(path)))
        has = bool(self.files)
        self.btn_run.configure(state="normal" if has and not self._running else "disabled")
        if has:
            self.status_var.set(f"파일 {len(self.files)}개가 준비되었습니다. F5를 누르면 정리를 시작합니다.")
            if not self.out_var.get().strip():
                self.out_var.set(default_output_path(self.files[0]))
        elif not self._running:
            self.status_var.set("파일을 추가해 주세요.")

    def add_files(self, paths) -> None:
        added = 0
        existing = {os.path.normcase(os.path.abspath(p)) for p in self.files}
        for p in paths or []:
            if not p:
                continue
            key = os.path.normcase(os.path.abspath(p))
            if key in existing:
                continue
            existing.add(key)
            self.files.append(p)
            added += 1
        self._refresh_tree()
        if added and self._last_output == "":
            self.btn_open_xlsx.configure(state="disabled")
            self.btn_open_folder.configure(state="disabled")

    def add_dialog(self) -> None:
        paths = filedialog.askopenfilenames(title="거래명세서 파일 선택 (여러 개 선택 가능)", filetypes=describe_file_filter())
        if paths:
            self.add_files(list(paths))

    def remove_selected(self) -> None:
        sel = set(self.tree.selection())
        if not sel:
            return
        rows = list(self.tree.get_children())
        keep = [p for p, iid in zip(self.files, rows) if iid not in sel]
        self.files = keep
        if not self.files:
            self.out_var.set("")
        self._refresh_tree()

    def clear_files(self) -> None:
        if self._running:
            return
        self.files = []
        self.out_var.set("")
        self._refresh_tree()

    def add_samples(self) -> None:
        samples = list_sample_files()
        if not samples:
            messagebox.showinfo("샘플", "샘플 파일 폴더를 찾지 못했습니다.")
            return
        self.add_files(samples)

    def browse_output(self) -> None:
        initial = os.path.basename(self.out_var.get().strip()) or suggest_output_name()
        initial_dir = os.path.dirname(self.out_var.get().strip()) or (os.path.dirname(self.files[0]) if self.files else os.getcwd())
        path = filedialog.asksaveasfilename(
            title="엑셀 파일 저장 위치",
            initialdir=initial_dir,
            initialfile=initial,
            defaultextension=".xlsx",
            filetypes=[("엑셀 통합 문서", "*.xlsx")],
        )
        if path:
            self.out_var.set(ensure_xlsx_extension(path))

    # ---- 실행 ----
    def _set_busy(self, busy: bool) -> None:
        self._running = busy
        state = "disabled" if busy else "normal"
        for w in self._busy_widgets:
            try:
                w.configure(state=state)
            except Exception:
                pass
        self.btn_run.configure(state="disabled" if (busy or not self.files) else "normal")
        if busy:
            self.progress.start(12)
        else:
            self.progress.stop()

    def start_convert(self) -> None:
        if self._running:
            return
        if not self.files:
            messagebox.showinfo("파일 필요", "먼저 정리할 PDF·CSV·TXT 파일을 추가해 주세요.")
            return
        output = ensure_xlsx_extension(self.out_var.get().strip())
        if not output:
            output = default_output_path(self.files[0])
            self.out_var.set(output)
        self._set_busy(True)
        self.status_var.set("정리하는 중입니다… 잠시만 기다려 주세요.")
        self._set_result_text("")
        files = list(self.files)

        def worker():
            def progress(idx, total, path):
                self.queue.put(("progress", idx, total, path))

            try:
                result = convert_files(files, output, progress=progress)
                self.queue.put(("done", result))
            except ConversionError as exc:
                self.queue.put(("error", str(exc)))
            except Exception as exc:  # noqa: BLE001
                self.queue.put(("error", f"예상하지 못한 문제가 생겼습니다: {type(exc).__name__}: {exc}"))

        threading.Thread(target=worker, daemon=True).start()
        self.root.after(100, self._poll_queue)

    def _poll_queue(self) -> None:
        try:
            while True:
                msg = self.queue.get_nowait()
                kind = msg[0]
                if kind == "progress":
                    _, idx, total, path = msg
                    self.status_var.set(f"[{idx}/{total}] {os.path.basename(path)} 읽는 중…")
                elif kind == "done":
                    self._on_done(msg[1])
                    return
                elif kind == "error":
                    self._on_error(msg[1])
                    return
        except queue.Empty:
            pass
        if self._running:
            self.root.after(100, self._poll_queue)

    def _on_done(self, result: ConversionResult) -> None:
        self._set_busy(False)
        self._last_output = result.output_path
        self._set_result_text(build_result_text(result))
        self.status_var.set(
            f"완료: 품목 {len(result.items)}건 · 오류 {result.error_count}건 · 주의 {result.warning_count}건 → {result.output_path}"
        )
        self.btn_open_xlsx.configure(state="normal")
        self.btn_open_folder.configure(state="normal")
        try:
            self.root.title(f"{__app_name__} v{__version__} — 완료")
        except Exception:
            pass

    def _on_error(self, message: str) -> None:
        self._set_busy(False)
        self.status_var.set("정리를 마치지 못했습니다.")
        messagebox.showerror("오류", message)
        self._set_result_text("■ 정리를 마치지 못했습니다.\n" + message)

    def _set_result_text(self, text: str) -> None:
        self.result_text.configure(state="normal")
        self.result_text.delete("1.0", "end")
        self.result_text.insert("1.0", text)
        self.result_text.configure(state="disabled")

    def open_result_file(self) -> None:
        if self._last_output and os.path.isfile(self._last_output):
            if not open_path(self._last_output):
                messagebox.showinfo("열기", f"파일을 자동으로 열지 못했습니다.\n직접 열어 주세요:\n{self._last_output}")
        else:
            messagebox.showinfo("열기", "먼저 엑셀로 정리하기를 실행해 주세요.")

    def open_result_folder(self) -> None:
        if self._last_output:
            open_folder(self._last_output)

    def _on_close(self) -> None:
        if self._running:
            if not messagebox.askyesno("종료", "아직 정리 중입니다. 그래도 닫을까요?"):
                return
        self.root.destroy()


def run_gui(initial_files: list[str] | None = None) -> int:
    if not TK_AVAILABLE:
        print("tkinter를 불러오지 못해 화면을 열 수 없습니다.", file=sys.stderr)
        print("파이썬을 표준 설치하면 tkinter가 함께 들어 있습니다. 명령줄로는 이렇게 실행할 수 있습니다:", file=sys.stderr)
        print("  python main.py --cli 파일1.pdf 파일2.csv -o 결과.xlsx", file=sys.stderr)
        return 1
    _enable_windows_dpi()
    root = tk.Tk()
    InvoiceToExcelApp(root, initial_files=initial_files)
    root.mainloop()
    return 0
