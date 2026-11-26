"""Small Tkinter window for accountants: pick two files, press one button."""

from __future__ import annotations

import logging
import os
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk

from .generate import GenerateResult, generate_report

LOG = logging.getLogger(__name__)
TITLE = "자금일보 자동생성"


class App:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        root.title(TITLE)
        root.geometry("720x480")
        root.minsize(560, 380)
        self.voucher = tk.StringVar()
        self.previous = tk.StringVar()
        self.out_dir = tk.StringVar()
        self._build()

    def _row(self, frame: ttk.Frame, row: int, label: str, var: tk.StringVar, cmd) -> None:
        ttk.Label(frame, text=label, width=16).grid(row=row, column=0, sticky="w", pady=4)
        ttk.Entry(frame, textvariable=var).grid(row=row, column=1, sticky="ew", padx=6)
        ttk.Button(frame, text="찾아보기", command=cmd).grid(row=row, column=2)

    def _build(self) -> None:
        frame = ttk.Frame(self.root, padding=14)
        frame.pack(fill="both", expand=True)
        frame.columnconfigure(1, weight=1)
        self._row(frame, 0, "① 위하고 전표", self.voucher, self._pick_voucher)
        self._row(frame, 1, "② 전일 자금일보", self.previous, self._pick_previous)
        self._row(frame, 2, "③ 저장 폴더", self.out_dir, self._pick_out)
        self.run_button = ttk.Button(frame, text="자금일보 생성", command=self._run)
        self.run_button.grid(row=3, column=0, columnspan=3, sticky="ew", pady=10)
        self.log = scrolledtext.ScrolledText(frame, height=14, state="disabled")
        self.log.grid(row=4, column=0, columnspan=3, sticky="nsew")
        frame.rowconfigure(4, weight=1)
        self._write("보통예금 계정만 반영합니다. 차변 = 입금, 대변 = 출금.\n"
                    "전일 자금일보 파일의 맨 앞 시트를 전일로 보고, 새 날짜 시트 하나만 든 새 파일로 저장합니다.\n"
                    "기존 자금일보 파일은 건드리지 않습니다. 결과 시트는 시트 탭 우클릭 → 이동/복사로 붙여 넣으세요.")

    def _pick_voucher(self) -> None:
        path = filedialog.askopenfilename(
            title="위하고 전표 선택", filetypes=[("엑셀", "*.xls *.xlsx"), ("모든 파일", "*.*")]
        )
        if path:
            self.voucher.set(path)

    def _pick_previous(self) -> None:
        path = filedialog.askopenfilename(
            title="전일 자금일보 선택", filetypes=[("엑셀", "*.xlsx"), ("모든 파일", "*.*")]
        )
        if path:
            self.previous.set(path)
            if not self.out_dir.get():
                self.out_dir.set(str(Path(path).parent))

    def _pick_out(self) -> None:
        path = filedialog.askdirectory(title="저장 폴더 선택")
        if path:
            self.out_dir.set(path)

    def _write(self, text: str) -> None:
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.insert("end", text)
        self.log.configure(state="disabled")

    def _run(self) -> None:
        if not self.voucher.get() or not self.previous.get():
            messagebox.showwarning(TITLE, "전표 파일과 전일 자금일보를 모두 선택하세요.")
            return
        self.run_button.configure(state="disabled")
        self._write("처리 중입니다. 파일 크기에 따라 10초 정도 걸릴 수 있습니다...")
        threading.Thread(target=self._work, daemon=True).start()

    def _work(self) -> None:
        try:
            result = generate_report(
                self.voucher.get(), self.previous.get(), self.out_dir.get() or None
            )
        except Exception as exc:  # shown to the user, logged with traceback
            LOG.exception("generation failed")
            self.root.after(0, self._failed, exc)
            return
        self.root.after(0, self._done, result)

    def _done(self, result: GenerateResult) -> None:
        self.run_button.configure(state="normal")
        self._write("\n".join(result.summary))
        if messagebox.askyesno(TITLE, f"생성 완료:\n{result.output_path.name}\n\n폴더를 열까요?"):
            os.startfile(result.output_path.parent)  # noqa: S606 (Windows only)

    def _failed(self, exc: Exception) -> None:
        self.run_button.configure(state="normal")
        kind = "확인 필요" if isinstance(exc, ValueError) else "예상치 못한 오류"
        self._write(f"[{kind}]\n{exc}")
        messagebox.showerror(TITLE, f"자금일보를 만들지 못했습니다.\n\n{exc}")


def main() -> None:
    logging.basicConfig(level=logging.INFO)
    root = tk.Tk()
    App(root)
    root.mainloop()
