"""A small drag-and-drop interface for converting Etsy exports in bulk."""

from __future__ import annotations

import os
import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from convert import convert, output_path_for

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except ImportError:  # The file picker remains usable without optional drag-and-drop support.
    DND_FILES = None
    TkinterDnD = None


SUPPORTED_SUFFIXES = {".csv", ".xlsx"}


class ConverterApp:
    def __init__(self) -> None:
        self.root = TkinterDnD.Tk() if TkinterDnD else tk.Tk()
        self.files: list[Path] = []
        self.events: queue.Queue[tuple[str, object]] = queue.Queue()
        self.is_converting = False
        self.open_folder_when_done = tk.BooleanVar(value=True)

        self.root.title("Etsy Dashboard Converter")
        self.root.geometry("760x560")
        self.root.minsize(620, 460)
        self._build_ui()
        self.root.after(100, self._process_events)

    def _build_ui(self) -> None:
        container = ttk.Frame(self.root, padding=20)
        container.pack(fill="both", expand=True)
        container.columnconfigure(0, weight=1)
        container.rowconfigure(2, weight=1)

        ttk.Label(container, text="Etsy Dashboard Converter", font=("Segoe UI", 18, "bold")).grid(
            row=0, column=0, sticky="w"
        )
        ttk.Label(
            container,
            text="Kéo thả nhiều file CSV/XLSX để tạo dashboard HTML cạnh từng file nguồn.",
        ).grid(row=1, column=0, sticky="w", pady=(4, 14))

        self.drop_zone = tk.Label(
            container,
            text="KÉO & THẢ FILE VÀO ĐÂY\nhoặc bấm Chọn file",
            font=("Segoe UI", 12, "bold"),
            relief="groove",
            borderwidth=2,
            padx=20,
            pady=18,
            cursor="hand2",
        )
        self.drop_zone.grid(row=2, column=0, sticky="ew")
        self.drop_zone.bind("<Button-1>", lambda _event: self.choose_files())
        if DND_FILES:
            self.drop_zone.drop_target_register(DND_FILES)
            self.drop_zone.dnd_bind("<<Drop>>", self.handle_drop)
        else:
            self.drop_zone.configure(text="BẤM ĐỂ CHỌN FILE\n(Cài tkinterdnd2 để dùng kéo & thả)")

        list_frame = ttk.Frame(container)
        list_frame.grid(row=3, column=0, sticky="nsew", pady=(14, 8))
        list_frame.columnconfigure(0, weight=1)
        list_frame.rowconfigure(0, weight=1)
        self.file_list = tk.Listbox(list_frame, height=7, activestyle="none", selectmode="extended")
        self.file_list.grid(row=0, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.file_list.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.file_list.configure(yscrollcommand=scrollbar.set)

        actions = ttk.Frame(container)
        actions.grid(row=4, column=0, sticky="ew", pady=(0, 10))
        self.choose_button = ttk.Button(actions, text="Chọn file", command=self.choose_files)
        self.choose_button.pack(side="left")
        self.remove_button = ttk.Button(actions, text="Xóa file đã chọn", command=self.remove_selected)
        self.remove_button.pack(side="left", padx=8)
        self.clear_button = ttk.Button(actions, text="Xóa tất cả", command=self.clear_files)
        self.clear_button.pack(side="left")
        self.convert_button = ttk.Button(actions, text="Convert tất cả", command=self.start_conversion)
        self.convert_button.pack(side="right")
        ttk.Checkbutton(
            actions,
            text="Mở thư mục kết quả khi xong",
            variable=self.open_folder_when_done,
        ).pack(side="right", padx=12)

        self.status = tk.StringVar(value="Chưa có file nào được chọn.")
        ttk.Label(container, textvariable=self.status).grid(row=5, column=0, sticky="w")
        self.log = tk.Text(container, height=7, state="disabled", wrap="word", font=("Consolas", 9))
        self.log.grid(row=6, column=0, sticky="nsew", pady=(5, 0))

    def add_files(self, paths: list[Path]) -> None:
        accepted = 0
        for path in paths:
            path = path.resolve()
            if path.is_file() and path.suffix.lower() in SUPPORTED_SUFFIXES and path not in self.files:
                self.files.append(path)
                self.file_list.insert("end", path.name)
                accepted += 1
        if accepted:
            self.status.set(f"Đã chọn {len(self.files)} file.")
        elif paths:
            self.status.set("Chỉ hỗ trợ file CSV hoặc XLSX; file trùng lặp đã được bỏ qua.")

    def choose_files(self) -> None:
        selected = filedialog.askopenfilenames(
            title="Chọn Etsy exports",
            filetypes=[("Data files", "*.csv *.xlsx"), ("All files", "*.*")],
        )
        self.add_files([Path(path) for path in selected])

    def handle_drop(self, event: object) -> None:
        # Tk returns a correctly parsed tuple for paths containing spaces or braces.
        paths = [Path(path) for path in self.root.tk.splitlist(event.data)]
        self.add_files(paths)

    def remove_selected(self) -> None:
        indices = list(self.file_list.curselection())
        for index in reversed(indices):
            del self.files[index]
            self.file_list.delete(index)
        self.status.set(f"Đã chọn {len(self.files)} file.")

    def clear_files(self) -> None:
        self.files.clear()
        self.file_list.delete(0, "end")
        self.status.set("Chưa có file nào được chọn.")

    def _set_busy(self, busy: bool) -> None:
        self.is_converting = busy
        state = "disabled" if busy else "normal"
        for widget in (self.choose_button, self.remove_button, self.clear_button, self.convert_button):
            widget.configure(state=state)

    def start_conversion(self) -> None:
        if not self.files:
            messagebox.showinfo("Chưa có file", "Hãy kéo thả hoặc chọn ít nhất một file CSV/XLSX.")
            return
        self._set_busy(True)
        self.status.set(f"Đang convert {len(self.files)} file...")
        self._append_log("Bắt đầu convert...")
        threading.Thread(target=self._convert_all, args=(self.files.copy(),), daemon=True).start()

    def _convert_all(self, files: list[Path]) -> None:
        successes: list[Path] = []
        failures: list[tuple[Path, str]] = []
        for path in files:
            try:
                output_path = output_path_for(path)
                count = convert(path, output_path)
                successes.append(output_path)
                self.events.put(("log", f"✓ {path.name} → {output_path.name} ({count:,} products)"))
            except Exception as error:
                failures.append((path, str(error)))
                self.events.put(("log", f"✗ {path.name}: {error}"))
        self.events.put(("complete", (successes, failures)))

    def _process_events(self) -> None:
        try:
            while True:
                event_type, payload = self.events.get_nowait()
                if event_type == "log":
                    self._append_log(str(payload))
                elif event_type == "complete":
                    successes, failures = payload
                    self._set_busy(False)
                    self.status.set(f"Hoàn tất: {len(successes)} thành công, {len(failures)} lỗi.")
                    if successes and self.open_folder_when_done.get():
                        self.open_output_folder(successes[0].parent)
                    if failures:
                        messagebox.showwarning("Convert hoàn tất", f"Có {len(failures)} file không thể convert. Xem log để biết chi tiết.")
        except queue.Empty:
            pass
        self.root.after(100, self._process_events)

    def _append_log(self, message: str) -> None:
        self.log.configure(state="normal")
        self.log.insert("end", f"{message}\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    @staticmethod
    def open_output_folder(folder: Path) -> None:
        if os.name == "nt":
            os.startfile(folder)  # type: ignore[attr-defined]

    def run(self) -> None:
        self.root.mainloop()


if __name__ == "__main__":
    ConverterApp().run()
