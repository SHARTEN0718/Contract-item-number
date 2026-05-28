from __future__ import annotations

import sys
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from update_contract_mapping import (
    ROOT,
    VENDORS,
    aggregate,
    next_output_path,
    parse_lingqun,
    parse_newcentury,
    parse_systex,
    write_workbook,
)


PARSERS = {
    "凌群": parse_lingqun,
    "精誠": parse_systex,
    "新世紀": parse_newcentury,
}

SOFTWARE_NAME = "樂陶陶合約品號大熔爐"
PALETTE = {
    "bg": "#f6f3ee",
    "panel": "#ffffff",
    "ink": "#1f2933",
    "muted": "#667085",
    "line": "#ded7cc",
    "accent": "#b45309",
    "accent_dark": "#8a3b08",
    "soft": "#fff7ed",
}


class ContractMappingApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(SOFTWARE_NAME)
        self.geometry("980x640")
        self.minsize(880, 560)
        self.configure(bg=PALETTE["bg"])
        self.files: dict[str, list[Path]] = {vendor: [] for vendor in VENDORS}
        self.status = tk.StringVar(value="請將 PDF 依廠商加入後，按下產出 Excel。")
        self.counts: dict[str, tk.StringVar] = {vendor: tk.StringVar(value="0 份 PDF") for vendor in VENDORS}
        self.listboxes: dict[str, tk.Listbox] = {}
        self._configure_style()
        self._build()

    def _configure_style(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("App.TFrame", background=PALETTE["bg"])
        style.configure("Panel.TFrame", background=PALETTE["panel"], relief="flat")
        style.configure("Header.TLabel", background=PALETTE["bg"], foreground=PALETTE["ink"], font=("Microsoft JhengHei UI", 22, "bold"))
        style.configure("Subheader.TLabel", background=PALETTE["bg"], foreground=PALETTE["muted"], font=("Microsoft JhengHei UI", 10))
        style.configure("Vendor.TLabel", background=PALETTE["panel"], foreground=PALETTE["ink"], font=("Microsoft JhengHei UI", 14, "bold"))
        style.configure("Count.TLabel", background=PALETTE["panel"], foreground=PALETTE["accent"], font=("Microsoft JhengHei UI", 10, "bold"))
        style.configure("Status.TLabel", background=PALETTE["soft"], foreground=PALETTE["ink"], font=("Microsoft JhengHei UI", 10))
        style.configure("Ghost.TButton", font=("Microsoft JhengHei UI", 10), padding=(12, 7))
        style.configure("Accent.TButton", font=("Microsoft JhengHei UI", 12, "bold"), padding=(18, 10), foreground="#ffffff", background=PALETTE["accent"])
        style.map("Accent.TButton", background=[("active", PALETTE["accent_dark"]), ("pressed", PALETTE["accent_dark"])])

    def _build(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(0, weight=1)

        main = ttk.Frame(self, padding=18, style="App.TFrame")
        main.grid(row=0, column=0, sticky="nsew")
        main.columnconfigure((0, 1, 2), weight=1, uniform="vendor")
        main.rowconfigure(1, weight=1)

        header = ttk.Frame(main, style="App.TFrame")
        header.grid(row=0, column=0, columnspan=3, sticky="ew", padx=6, pady=(0, 16))
        header.columnconfigure(0, weight=1)
        ttk.Label(header, text=SOFTWARE_NAME, style="Header.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(
            header,
            text="把三家報價 PDF 分門別類丟進來，合約品號與成本就自己熔成一張對照表。",
            style="Subheader.TLabel",
        ).grid(row=1, column=0, sticky="w", pady=(4, 0))

        for col, vendor in enumerate(VENDORS):
            frame = ttk.Frame(main, padding=14, style="Panel.TFrame")
            frame.grid(row=1, column=col, sticky="nsew", padx=6)
            frame.columnconfigure(0, weight=1)
            frame.rowconfigure(1, weight=1)

            title = ttk.Frame(frame, style="Panel.TFrame")
            title.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 10))
            title.columnconfigure(0, weight=1)
            ttk.Label(title, text=vendor, style="Vendor.TLabel").grid(row=0, column=0, sticky="w")
            ttk.Label(title, textvariable=self.counts[vendor], style="Count.TLabel").grid(row=0, column=1, sticky="e")

            listbox = tk.Listbox(
                frame,
                height=16,
                activestyle="none",
                bg="#fffcf8",
                fg=PALETTE["ink"],
                highlightthickness=1,
                highlightbackground=PALETTE["line"],
                highlightcolor=PALETTE["accent"],
                relief="flat",
                selectbackground=PALETTE["accent"],
                selectforeground="#ffffff",
                font=("Microsoft JhengHei UI", 10),
            )
            listbox.grid(row=1, column=0, sticky="nsew")
            scrollbar = ttk.Scrollbar(frame, orient="vertical", command=listbox.yview)
            scrollbar.grid(row=1, column=1, sticky="ns")
            listbox.configure(yscrollcommand=scrollbar.set)
            self.listboxes[vendor] = listbox

            buttons = ttk.Frame(frame, style="Panel.TFrame")
            buttons.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(12, 0))
            buttons.columnconfigure((0, 1), weight=1)
            ttk.Button(buttons, text="加入 PDF", style="Ghost.TButton", command=lambda v=vendor: self.add_files(v)).grid(
                row=0, column=0, sticky="ew", padx=(0, 4)
            )
            ttk.Button(buttons, text="清空", style="Ghost.TButton", command=lambda v=vendor: self.clear_files(v)).grid(
                row=0, column=1, sticky="ew", padx=(4, 0)
            )

        actions = ttk.Frame(main, padding=12, style="App.TFrame")
        actions.grid(row=2, column=0, columnspan=3, sticky="ew", pady=(16, 0), padx=6)
        actions.columnconfigure(0, weight=1)
        status_box = ttk.Frame(actions, padding=(12, 9), style="Panel.TFrame")
        status_box.grid(row=0, column=0, sticky="ew", padx=(0, 12))
        status_box.columnconfigure(0, weight=1)
        ttk.Label(status_box, textvariable=self.status, style="Status.TLabel", wraplength=650).grid(row=0, column=0, sticky="w")
        ttk.Button(actions, text="產出 Excel", style="Accent.TButton", command=self.generate).grid(row=0, column=1, sticky="e")

    def add_files(self, vendor: str) -> None:
        selected = filedialog.askopenfilenames(
            title=f"選擇 {vendor} PDF",
            initialdir=str(ROOT),
            filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")],
        )
        if not selected:
            return
        existing = {path.resolve() for path in self.files[vendor]}
        for raw in selected:
            path = Path(raw)
            if path.resolve() not in existing:
                self.files[vendor].append(path)
        self.refresh(vendor)
        self.status.set(f"{vendor} 已加入 {len(selected)} 個檔案。")

    def clear_files(self, vendor: str) -> None:
        self.files[vendor].clear()
        self.refresh(vendor)
        self.status.set(f"{vendor} 清單已清空。")

    def refresh(self, vendor: str) -> None:
        listbox = self.listboxes[vendor]
        listbox.delete(0, tk.END)
        for path in self.files[vendor]:
            listbox.insert(tk.END, path.name)
        self.counts[vendor].set(f"{len(self.files[vendor])} 份 PDF")

    def generate(self) -> None:
        try:
            items = []
            for vendor, paths in self.files.items():
                parser = PARSERS[vendor]
                for path in paths:
                    items.extend(parser(path))

            if not items:
                messagebox.showwarning("沒有資料", "請至少加入一份 PDF。")
                return

            product_keys, costs, summary = aggregate(items)
            output = next_output_path()
            write_workbook(product_keys, costs, output)
        except Exception as exc:  # pragma: no cover - GUI error surface
            messagebox.showerror("產出失敗", str(exc))
            self.status.set("產出失敗，請確認 PDF 格式與檔案是否可讀取。")
            return

        conflict_count = len(summary.get("conflicts", {}))
        message = f"已產出：{output.name}\nSKU 筆數：{len(product_keys)}"
        if conflict_count:
            message += f"\n同廠同 SKU 不同成本：{conflict_count} 筆，已取非零最高值。"
        messagebox.showinfo("完成", message)
        self.status.set(message.replace("\n", "  "))


def main() -> int:
    app = ContractMappingApp()
    app.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
