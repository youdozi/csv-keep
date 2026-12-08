import tkinter as tk
from pathlib import Path
from tkinter import filedialog, ttk

from openpyxl.utils import get_column_letter

from csv_keep import ENCODINGS, decoding_options, read_csv, save_xlsx


PREVIEW_ROWS = 20
AUTO = "자동"


def preview_text(value):
    value = value.replace("\r\n", " ↵ ").replace("\r", " ↵ ").replace("\n", " ↵ ")
    return value[:79] + "…" if len(value) > 80 else value


class CsvKeep:
    def __init__(self, root):
        self.root = root
        self.source = None
        self.data = None
        self.rows = []
        self.encoding = tk.StringVar(root, value=AUTO)
        self.filename = tk.StringVar(root, value="선택한 파일 없음")
        self.status = tk.StringVar(root, value="CSV를 선택하면 데이터 미리보기가 표시됩니다.")

        root.title("CSV Keep")
        root.geometry("920x540")
        root.minsize(660, 390)
        root.columnconfigure(0, weight=1)
        root.rowconfigure(0, weight=1)
        content = ttk.Frame(root, padding=18)
        content.grid(sticky="nsew")
        content.columnconfigure(0, weight=1)
        content.rowconfigure(1, weight=1)

        toolbar = ttk.Frame(content)
        toolbar.grid(row=0, column=0, sticky="ew", pady=(0, 14))
        toolbar.columnconfigure(1, weight=1)
        ttk.Button(toolbar, text="CSV 선택…", command=self.choose_file).grid(row=0, column=0)
        ttk.Label(toolbar, textvariable=self.filename, width=1).grid(
            row=0, column=1, sticky="ew", padx=(10, 16)
        )
        ttk.Label(toolbar, text="인코딩").grid(row=0, column=2, padx=(0, 6))
        self.encoding_menu = ttk.Combobox(
            toolbar, textvariable=self.encoding, values=(AUTO, *ENCODINGS), width=12, state="disabled"
        )
        self.encoding_menu.grid(row=0, column=3)
        self.encoding_menu.bind("<<ComboboxSelected>>", self.refresh)

        workspace = ttk.Panedwindow(content, orient="horizontal")
        workspace.grid(row=1, column=0, sticky="nsew")
        preview = ttk.Labelframe(workspace, text="데이터 미리보기", padding=8)
        sidebar = ttk.Labelframe(workspace, text="텍스트로 보존할 열", padding=8)
        workspace.add(preview, weight=3)
        workspace.add(sidebar, weight=1)
        preview.columnconfigure(0, weight=1)
        preview.rowconfigure(0, weight=1)
        sidebar.columnconfigure(0, weight=1)
        sidebar.rowconfigure(0, weight=1)

        self.table = ttk.Treeview(preview, show="headings", selectmode="none")
        self.table.grid(row=0, column=0, sticky="nsew")
        table_y = ttk.Scrollbar(preview, orient="vertical", command=self.table.yview)
        table_y.grid(row=0, column=1, sticky="ns")
        table_x = ttk.Scrollbar(preview, orient="horizontal", command=self.table.xview)
        table_x.grid(row=1, column=0, sticky="ew")
        self.table.configure(yscrollcommand=table_y.set, xscrollcommand=table_x.set)

        self.columns = tk.Listbox(
            sidebar, selectmode="multiple", exportselection=False, width=22, activestyle="dotbox"
        )
        self.columns.grid(row=0, column=0, sticky="nsew")
        column_y = ttk.Scrollbar(sidebar, orient="vertical", command=self.columns.yview)
        column_y.grid(row=0, column=1, sticky="ns")
        self.columns.configure(yscrollcommand=column_y.set)
        ttk.Label(sidebar, text="클릭 또는 스페이스로 선택").grid(
            row=1, column=0, sticky="w", pady=(6, 0)
        )

        footer = ttk.Frame(content)
        footer.grid(row=2, column=0, sticky="ew", pady=(14, 0))
        footer.columnconfigure(0, weight=1)
        status = ttk.Label(footer, textvariable=self.status, justify="left", wraplength=480)
        status.grid(row=0, column=0, sticky="w", padx=(0, 12))
        footer.bind("<Configure>", lambda event: status.configure(wraplength=event.width - 150))
        self.save_button = ttk.Button(
            footer, text="XLSX 다른 이름으로 저장…", command=self.save, state="disabled"
        )
        self.save_button.grid(row=0, column=1, sticky="e")

    def choose_file(self):
        filename = filedialog.askopenfilename(
            parent=self.root, title="CSV 선택", filetypes=[("CSV", ("*.csv", "*.CSV"))]
        )
        if not filename:
            return

        self.source = Path(filename)
        self.filename.set(self.source.name)
        self.data = None
        self.encoding.set(AUTO)
        self.encoding_menu.configure(state="disabled")
        try:
            self.data = self.source.read_bytes()
        except OSError as error:
            self.clear_preview()
            self.status.set(f"파일을 열 수 없습니다. {error.strerror or error}")
            return
        self.encoding_menu.configure(state="readonly")
        self.refresh()

    def clear_preview(self):
        self.rows = []
        self.columns.delete(0, tk.END)
        self.table.delete(*self.table.get_children())
        self.table.configure(columns=())
        self.save_button.configure(state="disabled")

    def refresh(self, _event=None):
        self.clear_preview()
        choice = self.encoding.get()
        try:
            candidates = decoding_options(self.data) if choice == AUTO else (choice,)
            self.rows = read_csv(self.data, candidates[0])
        except UnicodeDecodeError:
            self.status.set("선택한 인코딩으로 읽을 수 없는 바이트가 있습니다. 인코딩을 바꿔 보세요.")
            return
        except ValueError as error:
            self.status.set(str(error))
            return

        headers = self.rows[0]
        column_ids = tuple(get_column_letter(index) for index in range(1, len(headers) + 1))
        self.table.configure(columns=column_ids)
        for column, header in zip(column_ids, headers):
            label = f"{column}  {preview_text(header)}" if header else column
            self.table.heading(column, text=label, anchor="w")
            self.table.column(column, width=132, minwidth=100, stretch=False)
            self.columns.insert(tk.END, label)
        for row in self.rows[1 : PREVIEW_ROWS + 1]:
            self.table.insert("", tk.END, values=[preview_text(value) for value in row])
        self.table.xview_moveto(0)
        self.table.yview_moveto(0)

        applied = candidates[0]
        if choice == AUTO and len(candidates) > 1:
            applied += f"로 미리보기 ({candidates[1]}로도 읽을 수 있음)"
        elif choice == AUTO and applied != "UTF-8 BOM":
            applied += "로 미리보기 (자동 추천)"
        self.status.set(
            f"{applied} · 데이터 {len(self.rows) - 1:,}행 중 "
            f"{min(PREVIEW_ROWS, len(self.rows) - 1):,}행 표시 · {len(headers):,}열"
        )
        self.save_button.configure(state="normal")

    def save(self):
        destination = filedialog.asksaveasfilename(
            parent=self.root,
            title="XLSX 다른 이름으로 저장",
            initialdir=self.source.parent,
            initialfile=self.source.with_suffix(".xlsx").name,
            defaultextension=".xlsx",
            filetypes=[("Excel 통합 문서", "*.xlsx")],
        )
        if not destination:
            return
        try:
            columns = {index + 1 for index in self.columns.curselection()}
            save_xlsx(self.rows, columns, self.source, destination)
        except (ValueError, OSError) as error:
            self.status.set(f"저장할 수 없습니다. {error}")
            return
        self.status.set(f"저장했습니다. {destination}")


if __name__ == "__main__":
    root = tk.Tk()
    CsvKeep(root)
    root.mainloop()
