"""사방넷 주문내역 자동 정렬기 - 간단 창 프로그램

엑셀 파일을 창에 끌어다 놓거나 [파일 선택]을 누르면
같은 폴더에 '원본이름_정렬완료.xlsx'로 저장됩니다.
(끌어다 놓기는 tkinterdnd2 가 설치되어 있을 때 동작하며, 없으면 [파일 선택]만 사용)
"""
import os
import sys
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox

from sabangnet_sorter import process_file

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    Root = TkinterDnD.Tk
    HAS_DND = True
except Exception:  # noqa: BLE001
    Root = tk.Tk
    HAS_DND = False


class App(Root):
    def __init__(self):
        super().__init__()
        self.title("사방넷 주문내역 자동 정렬기")
        self.geometry("560x380")
        self.one_page = tk.BooleanVar(value=False)
        self.last_dir = None

        hint = "여기에 엑셀 파일을 끌어다 놓으세요" if HAS_DND else "아래 [파일 선택] 버튼을 누르세요"
        self.drop = tk.Label(self, text=hint, relief="groove", height=5,
                             font=("맑은 고딕", 12))
        self.drop.pack(fill="x", padx=14, pady=(14, 8))

        bar = tk.Frame(self)
        bar.pack(fill="x", padx=14)
        tk.Button(bar, text="파일 선택", width=12, command=self.pick).pack(side="left")
        tk.Button(bar, text="결과 폴더 열기", width=14, command=self.open_dir).pack(side="left", padx=6)
        tk.Checkbutton(bar, text="행까지 전부 1페이지에 맞춤",
                       variable=self.one_page).pack(side="left", padx=10)

        self.log = tk.Text(self, height=10, state="disabled", font=("맑은 고딕", 10))
        self.log.pack(fill="both", expand=True, padx=14, pady=10)

        if HAS_DND:
            self.drop.drop_target_register(DND_FILES)
            self.drop.dnd_bind("<<Drop>>", lambda e: self.run(self.tk.splitlist(e.data)))

    def say(self, msg):
        self.log.config(state="normal")
        self.log.insert("end", msg + "\n")
        self.log.see("end")
        self.log.config(state="disabled")

    def pick(self):
        files = filedialog.askopenfilenames(
            title="사방넷 주문내역 선택", filetypes=[("엑셀 파일", "*.xlsx")])
        if files:
            self.run(files)

    def run(self, files):
        for f in files:
            try:
                out = process_file(Path(f), one_page=self.one_page.get())
                self.last_dir = out.parent
                self.say(f"완료: {out.name}")
            except Exception as exc:  # noqa: BLE001
                self.say(f"실패: {Path(f).name} -> {exc}")
                messagebox.showerror("오류", f"{Path(f).name}\n{exc}")

    def open_dir(self):
        if self.last_dir and sys.platform.startswith("win"):
            os.startfile(self.last_dir)  # noqa: S606


if __name__ == "__main__":
    App().mainloop()
