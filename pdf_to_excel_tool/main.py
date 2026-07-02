from __future__ import annotations

import queue
import re
import threading
import traceback
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path
from typing import Callable

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

try:
    import pandas as pd
except Exception as exc:  # pragma: no cover - dependency check at runtime
    pd = None
    PANDAS_IMPORT_ERROR = exc
else:
    PANDAS_IMPORT_ERROR = None

try:
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter
except Exception as exc:  # pragma: no cover - dependency check at runtime
    Font = None
    get_column_letter = None
    OPENPYXL_IMPORT_ERROR = exc
else:
    OPENPYXL_IMPORT_ERROR = None

try:
    import camelot  # type: ignore
except Exception as exc:  # pragma: no cover - dependency check at runtime
    camelot = None
    CAMELOT_IMPORT_ERROR = exc
else:
    CAMELOT_IMPORT_ERROR = None


APP_TITLE = "PDF to Excel / CSV 変換ツール"
DEFAULT_PAGE_RANGE = "all"
INVALID_SHEET_CHARS = re.compile(r"[:\\/*?\[\]]")
INVALID_FILENAME_CHARS = re.compile(r'[<>:"/\\|?*]+')


@dataclass
class ExtractedTable:
    pdf_path: Path
    page: int
    table_index_on_page: int
    dataframe: pd.DataFrame


def get_missing_dependency_messages(require_excel_support: bool) -> list[str]:
    messages: list[str] = []
    if pd is None:
        messages.append(f"pandas を読み込めません: {PANDAS_IMPORT_ERROR}")
    if camelot is None:
        messages.append(f"camelot を読み込めません: {CAMELOT_IMPORT_ERROR}")
    if require_excel_support and (Font is None or get_column_letter is None):
        messages.append(f"openpyxl を読み込めません: {OPENPYXL_IMPORT_ERROR}")
    return messages


def normalize_page_range(raw_value: str) -> str:
    value = raw_value.strip().lower().replace(" ", "")
    if not value:
        raise ValueError("ページ範囲が空です。`all` または `1-3` のように入力してください。")
    if value == "all":
        return value

    normalized_tokens: list[str] = []
    for token in value.split(","):
        if not token:
            raise ValueError("ページ範囲のカンマ区切りに空要素があります。")
        if "-" in token:
            parts = token.split("-", 1)
            if len(parts) != 2 or not parts[0].isdigit() or not parts[1].isdigit():
                raise ValueError(f"不正な範囲です: {token}")
            start = int(parts[0])
            end = int(parts[1])
            if start < 1 or end < 1 or end < start:
                raise ValueError(f"不正な範囲です: {token}")
            normalized_tokens.append(f"{start}-{end}")
            continue

        if not token.isdigit():
            raise ValueError(f"不正なページ番号です: {token}")
        page = int(token)
        if page < 1:
            raise ValueError(f"ページ番号は 1 以上で指定してください: {token}")
        normalized_tokens.append(str(page))

    return ",".join(normalized_tokens)


def sanitize_filename_part(value: str, fallback: str) -> str:
    cleaned = INVALID_FILENAME_CHARS.sub("_", value).strip(" ._")
    return cleaned or fallback


def make_unique_sheet_name(base_name: str, used_names: set[str]) -> str:
    cleaned = INVALID_SHEET_CHARS.sub("_", base_name).strip()
    if not cleaned:
        cleaned = "sheet"

    candidate = cleaned[:31]
    suffix = 1
    while candidate in used_names:
        suffix_text = f"_{suffix}"
        candidate = f"{cleaned[: 31 - len(suffix_text)]}{suffix_text}"
        suffix += 1

    used_names.add(candidate)
    return candidate


def dataframe_is_blank(dataframe: pd.DataFrame) -> bool:
    for row in dataframe.itertuples(index=False):
        for value in row:
            if str(value).strip():
                return False
    return True


def get_table_page(table: object) -> int:
    parsing_report = getattr(table, "parsing_report", {}) or {}
    page = parsing_report.get("page", 0)
    try:
        return int(page)
    except (TypeError, ValueError):
        return 0


def auto_fit_columns(worksheet) -> None:
    if get_column_letter is None:
        raise RuntimeError("openpyxl の読み込みに失敗したため、Excel列幅を調整できません。")

    for column_cells in worksheet.columns:
        max_length = 0
        column_index = column_cells[0].column
        for cell in column_cells:
            if cell.value is None:
                continue
            cell_length = len(str(cell.value))
            if cell_length > max_length:
                max_length = cell_length

        adjusted_width = min(max(max_length + 2, 10), 60)
        worksheet.column_dimensions[get_column_letter(column_index)].width = adjusted_width


def extract_tables_from_pdfs(
    pdf_paths: list[Path],
    pages: str,
    flavor: str,
    logger: Callable[[str], None],
) -> tuple[list[ExtractedTable], list[str]]:
    dependency_messages = get_missing_dependency_messages(require_excel_support=False)
    if dependency_messages:
        detail = " / ".join(dependency_messages)
        raise RuntimeError(
            "必要ライブラリを読み込めません。`pip install -r requirements.txt` を実行し、"
            f"必要なら Ghostscript も入れてください。詳細: {detail}"
        )

    results: list[ExtractedTable] = []
    errors: list[str] = []

    for pdf_path in pdf_paths:
        logger(f"[INFO] PDFを処理開始: {pdf_path}")
        try:
            tables = camelot.read_pdf(
                str(pdf_path),
                pages=pages,
                flavor=flavor,
                suppress_stdout=True,
            )
        except Exception as exc:
            message = f"{pdf_path.name} の抽出に失敗しました: {exc}"
            logger(f"[ERROR] {message}")
            if flavor == "lattice":
                logger("[HINT] lattice では Ghostscript が必要な場合があります。stream も試してください。")
            errors.append(message)
            continue

        logger(f"[INFO] {pdf_path.name}: {len(tables)} 件の候補表を検出")
        per_page_counts: dict[int, int] = defaultdict(int)

        for table in tables:
            dataframe = table.df.fillna("")
            if dataframe.empty or dataframe_is_blank(dataframe):
                logger(f"[WARN] {pdf_path.name}: 空の表をスキップ")
                continue

            page = get_table_page(table)
            per_page_counts[page] += 1

            results.append(
                ExtractedTable(
                    pdf_path=pdf_path,
                    page=page,
                    table_index_on_page=per_page_counts[page],
                    dataframe=dataframe,
                )
            )
            logger(
                f"[INFO] {pdf_path.name} / page {page} / table {per_page_counts[page]} を抽出"
            )

    if not results:
        raise RuntimeError(
            "表を抽出できませんでした。PDFの構造上うまく認識できない可能性があります。"
            " `lattice` と `stream` の切り替えを試してください。"
        )

    return results, errors


def export_tables_to_excel(
    tables: list[ExtractedTable],
    output_path: Path,
    logger: Callable[[str], None],
) -> None:
    if Font is None:
        detail = OPENPYXL_IMPORT_ERROR or "openpyxl を読み込めませんでした。"
        raise RuntimeError(
            "Excel保存に必要な openpyxl を読み込めません。`pip install -r requirements.txt` を実行してください。"
            f" 詳細: {detail}"
        )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    used_sheet_names: set[str] = set()
    grouped_tables: dict[tuple[Path, int], list[ExtractedTable]] = {}

    for table in tables:
        key = (table.pdf_path.resolve(), table.page)
        grouped_tables.setdefault(key, []).append(table)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for (pdf_path, page), page_tables in grouped_tables.items():
            sheet_name = make_unique_sheet_name(f"{pdf_path.stem}_p{page}", used_sheet_names)
            start_row = 0

            for table in page_tables:
                title_text = f"Table {table.table_index_on_page} ({table.pdf_path.name} / page {table.page})"
                title_frame = pd.DataFrame([[title_text]])
                title_frame.to_excel(
                    writer,
                    sheet_name=sheet_name,
                    startrow=start_row,
                    startcol=0,
                    index=False,
                    header=False,
                )
                start_row += 1

                table.dataframe.to_excel(
                    writer,
                    sheet_name=sheet_name,
                    startrow=start_row,
                    startcol=0,
                    index=False,
                    header=False,
                )
                start_row += len(table.dataframe.index) + 2

            worksheet = writer.book[sheet_name]
            for row in range(1, worksheet.max_row + 1):
                value = worksheet.cell(row=row, column=1).value
                if isinstance(value, str) and value.startswith("Table "):
                    worksheet.cell(row=row, column=1).font = Font(bold=True)
            auto_fit_columns(worksheet)
            logger(f"[INFO] Excelシート作成: {sheet_name}")

    logger(f"[INFO] Excel保存完了: {output_path}")


def export_tables_to_csv(
    tables: list[ExtractedTable],
    output_dir: Path,
    logger: Callable[[str], None],
) -> None:
    output_dir.mkdir(parents=True, exist_ok=True)
    used_names: set[str] = set()

    for table in tables:
        pdf_name = sanitize_filename_part(table.pdf_path.stem, "pdf")
        base_name = f"{pdf_name}_p{table.page:03d}_t{table.table_index_on_page:02d}"
        candidate = base_name
        suffix = 1
        while candidate in used_names:
            suffix += 1
            candidate = f"{base_name}_{suffix}"
        used_names.add(candidate)

        output_path = output_dir / f"{candidate}.csv"
        table.dataframe.to_csv(output_path, index=False, header=False, encoding="utf-8-sig")
        logger(f"[INFO] CSV保存: {output_path}")


class PDFToExcelApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("980x720")
        self.root.minsize(900, 620)

        self.selected_files: list[Path] = []
        self.events: queue.Queue[tuple[str, str | int]] = queue.Queue()
        self.worker_thread: threading.Thread | None = None

        self.page_range_var = tk.StringVar(value=DEFAULT_PAGE_RANGE)
        self.extraction_method_var = tk.StringVar(value="lattice")
        self.output_format_var = tk.StringVar(value="xlsx")
        self.output_path_var = tk.StringVar(value="")
        self.output_label_var = tk.StringVar(value="保存先ファイル")
        self.status_var = tk.StringVar(value="待機中")
        self.table_count_var = tk.StringVar(value="抽出表数: 0")

        self._build_ui()
        self._poll_events()

        dependency_messages = get_missing_dependency_messages(require_excel_support=True)
        if dependency_messages:
            self.log("[WARN] 必要ライブラリが不足しています。")
            for message in dependency_messages:
                self.log(f"[WARN] {message}")

    def _build_ui(self) -> None:
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)

        container = ttk.Frame(self.root, padding=12)
        container.grid(row=0, column=0, sticky="nsew")
        container.columnconfigure(0, weight=1)
        container.rowconfigure(3, weight=1)

        files_frame = ttk.LabelFrame(container, text="1. PDFファイル")
        files_frame.grid(row=0, column=0, sticky="nsew", pady=(0, 10))
        files_frame.columnconfigure(0, weight=1)
        files_frame.rowconfigure(1, weight=1)

        description = ttk.Label(
            files_frame,
            text="1つ以上のPDFを選択してください。元PDFは読み取りのみで、内容を変更しません。",
        )
        description.grid(row=0, column=0, sticky="w", padx=8, pady=(8, 4))

        self.file_list = tk.Listbox(files_frame, height=7, selectmode=tk.EXTENDED)
        self.file_list.grid(row=1, column=0, sticky="nsew", padx=8, pady=(0, 8))

        file_button_frame = ttk.Frame(files_frame)
        file_button_frame.grid(row=1, column=1, sticky="ns", padx=(0, 8), pady=(0, 8))

        self.add_button = ttk.Button(file_button_frame, text="PDF追加", command=self.add_files)
        self.add_button.grid(row=0, column=0, sticky="ew", pady=(0, 6))

        self.remove_button = ttk.Button(
            file_button_frame,
            text="選択削除",
            command=self.remove_selected_files,
        )
        self.remove_button.grid(row=1, column=0, sticky="ew", pady=(0, 6))

        self.clear_button = ttk.Button(file_button_frame, text="全削除", command=self.clear_files)
        self.clear_button.grid(row=2, column=0, sticky="ew")

        options_frame = ttk.LabelFrame(container, text="2. 変換設定")
        options_frame.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        options_frame.columnconfigure(1, weight=1)

        ttk.Label(options_frame, text="ページ範囲").grid(row=0, column=0, sticky="w", padx=8, pady=8)
        self.page_entry = ttk.Entry(options_frame, textvariable=self.page_range_var)
        self.page_entry.grid(row=0, column=1, sticky="ew", padx=(0, 8), pady=8)
        ttk.Label(options_frame, text="例: all / 1 / 1-3 / 1,3,5").grid(
            row=0, column=2, sticky="w", padx=(0, 8), pady=8
        )

        ttk.Label(options_frame, text="抽出方法").grid(row=1, column=0, sticky="w", padx=8, pady=8)
        method_frame = ttk.Frame(options_frame)
        method_frame.grid(row=1, column=1, sticky="w", padx=(0, 8), pady=8)
        self.lattice_radio = ttk.Radiobutton(
            method_frame,
            text="lattice（罫線あり向け）",
            value="lattice",
            variable=self.extraction_method_var,
        )
        self.lattice_radio.grid(row=0, column=0, sticky="w", padx=(0, 12))
        self.stream_radio = ttk.Radiobutton(
            method_frame,
            text="stream（罫線なし向け）",
            value="stream",
            variable=self.extraction_method_var,
        )
        self.stream_radio.grid(row=0, column=1, sticky="w")

        ttk.Label(options_frame, text="保存形式").grid(row=2, column=0, sticky="w", padx=8, pady=8)
        format_frame = ttk.Frame(options_frame)
        format_frame.grid(row=2, column=1, sticky="w", padx=(0, 8), pady=8)
        self.xlsx_radio = ttk.Radiobutton(
            format_frame,
            text="Excel (.xlsx)",
            value="xlsx",
            variable=self.output_format_var,
            command=self.on_output_format_changed,
        )
        self.xlsx_radio.grid(row=0, column=0, sticky="w", padx=(0, 12))
        self.csv_radio = ttk.Radiobutton(
            format_frame,
            text="CSV (.csv)",
            value="csv",
            variable=self.output_format_var,
            command=self.on_output_format_changed,
        )
        self.csv_radio.grid(row=0, column=1, sticky="w")

        self.output_label = ttk.Label(options_frame, textvariable=self.output_label_var)
        self.output_label.grid(row=3, column=0, sticky="w", padx=8, pady=8)
        self.output_entry = ttk.Entry(options_frame, textvariable=self.output_path_var)
        self.output_entry.grid(row=3, column=1, sticky="ew", padx=(0, 8), pady=8)
        self.browse_button = ttk.Button(options_frame, text="参照...", command=self.choose_output_path)
        self.browse_button.grid(row=3, column=2, sticky="ew", padx=(0, 8), pady=8)

        action_frame = ttk.Frame(container)
        action_frame.grid(row=2, column=0, sticky="ew", pady=(0, 10))
        action_frame.columnconfigure(0, weight=1)

        self.start_button = ttk.Button(action_frame, text="変換開始", command=self.start_conversion)
        self.start_button.grid(row=0, column=0, sticky="w")

        ttk.Label(action_frame, textvariable=self.table_count_var).grid(row=0, column=1, sticky="e", padx=(8, 12))
        ttk.Label(action_frame, textvariable=self.status_var).grid(row=0, column=2, sticky="e")

        log_frame = ttk.LabelFrame(container, text="3. 処理ログ")
        log_frame.grid(row=3, column=0, sticky="nsew")
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)

        self.log_text = ScrolledText(log_frame, wrap=tk.WORD, height=16, state=tk.DISABLED)
        self.log_text.grid(row=0, column=0, sticky="nsew", padx=8, pady=8)

    def add_files(self) -> None:
        file_paths = filedialog.askopenfilenames(
            title="PDFファイルを選択",
            filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")],
        )
        if not file_paths:
            return

        added = 0
        current_paths = {path.resolve() for path in self.selected_files}
        for file_path in file_paths:
            path = Path(file_path).resolve()
            if path not in current_paths:
                self.selected_files.append(path)
                current_paths.add(path)
                self.file_list.insert(tk.END, str(path))
                added += 1

        self.log(f"[INFO] {added} 件のPDFを追加")

    def remove_selected_files(self) -> None:
        selected_indexes = list(self.file_list.curselection())
        if not selected_indexes:
            messagebox.showwarning(APP_TITLE, "削除するPDFを選択してください。")
            return

        for index in reversed(selected_indexes):
            del self.selected_files[index]
            self.file_list.delete(index)

        self.log(f"[INFO] {len(selected_indexes)} 件のPDFを削除")

    def clear_files(self) -> None:
        self.selected_files.clear()
        self.file_list.delete(0, tk.END)
        self.log("[INFO] PDF一覧をクリア")

    def on_output_format_changed(self) -> None:
        if self.output_format_var.get() == "xlsx":
            self.output_label_var.set("保存先ファイル")
        else:
            self.output_label_var.set("保存先フォルダ")
        self.output_path_var.set("")

    def choose_output_path(self) -> None:
        if self.output_format_var.get() == "xlsx":
            selected_path = filedialog.asksaveasfilename(
                title="Excelの保存先を選択",
                defaultextension=".xlsx",
                initialfile="converted_tables.xlsx",
                filetypes=[("Excel Workbook", "*.xlsx")],
            )
        else:
            selected_path = filedialog.askdirectory(title="CSVの保存先フォルダを選択")

        if selected_path:
            self.output_path_var.set(selected_path)

    def start_conversion(self) -> None:
        try:
            config = self._validate_inputs()
        except ValueError as exc:
            self._show_user_error(str(exc))
            return

        self.table_count_var.set("抽出表数: 0")
        self.status_var.set("処理中")
        self.clear_log()
        self.log("[INFO] 変換を開始します。")
        self.log(f"[INFO] ファイル数: {len(config['pdf_paths'])}")
        self.log(f"[INFO] ページ範囲: {config['pages']}")
        self.log(f"[INFO] 抽出方法: {config['flavor']}")
        self.log(f"[INFO] 保存形式: {config['output_format']}")
        self.log(f"[INFO] 出力先: {config['output_path']}")
        self._set_controls_enabled(False)

        self.worker_thread = threading.Thread(
            target=self._run_conversion,
            kwargs=config,
            daemon=True,
        )
        self.worker_thread.start()

    def _validate_inputs(self) -> dict:
        if not self.selected_files:
            raise ValueError("PDFファイルを1つ以上選択してください。")

        missing_files = [str(path) for path in self.selected_files if not path.exists()]
        if missing_files:
            joined = "\n".join(missing_files[:5])
            raise ValueError(f"存在しないPDFがあります。再選択してください。\n{joined}")

        pages = normalize_page_range(self.page_range_var.get())
        flavor = self.extraction_method_var.get()
        output_format = self.output_format_var.get()
        output_text = self.output_path_var.get().strip()
        if not output_text:
            raise ValueError("保存先を指定してください。")

        if output_format == "xlsx":
            output_path = Path(output_text)
            if output_path.suffix.lower() != ".xlsx":
                output_path = output_path.with_suffix(".xlsx")
        else:
            output_path = Path(output_text)
            if output_path.suffix.lower() == ".csv":
                raise ValueError("CSV保存先にはファイル名ではなくフォルダを指定してください。")
            if output_path.exists() and output_path.is_file():
                raise ValueError("CSV保存先にはフォルダを指定してください。")

        return {
            "pdf_paths": list(self.selected_files),
            "pages": pages,
            "flavor": flavor,
            "output_format": output_format,
            "output_path": output_path,
        }

    def _run_conversion(
        self,
        pdf_paths: list[Path],
        pages: str,
        flavor: str,
        output_format: str,
        output_path: Path,
    ) -> None:
        try:
            tables, errors = extract_tables_from_pdfs(pdf_paths, pages, flavor, self._queue_log)
            if output_format == "xlsx":
                export_tables_to_excel(tables, output_path, self._queue_log)
            else:
                export_tables_to_csv(tables, output_path, self._queue_log)

            self.events.put(("count", len(tables)))
            summary = f"{len(tables)} 件の表を保存しました。"
            if errors:
                summary += f" 一部のPDFで {len(errors)} 件のエラーがあります。ログを確認してください。"
            self.events.put(("success", summary))
        except Exception as exc:
            friendly_message = (
                f"変換に失敗しました: {exc}\n"
                "PDFの構造や依存関係が原因の可能性があります。ログも確認してください。"
            )
            self.events.put(("log", f"[ERROR] {traceback.format_exc()}"))
            self.events.put(("failure", friendly_message))
        finally:
            self.events.put(("unlock", ""))

    def _poll_events(self) -> None:
        try:
            while True:
                event_name, payload = self.events.get_nowait()
                if event_name == "log":
                    self.log(str(payload))
                elif event_name == "count":
                    self.table_count_var.set(f"抽出表数: {payload}")
                elif event_name == "success":
                    self.status_var.set("完了")
                    self.log(f"[INFO] {payload}")
                    messagebox.showinfo(APP_TITLE, str(payload))
                elif event_name == "failure":
                    self.status_var.set("エラー")
                    self.log(f"[ERROR] {payload}")
                    messagebox.showerror(APP_TITLE, str(payload))
                elif event_name == "unlock":
                    self._set_controls_enabled(True)
        except queue.Empty:
            pass

        self.root.after(100, self._poll_events)

    def _set_controls_enabled(self, enabled: bool) -> None:
        state = "normal" if enabled else "disabled"
        self.add_button.configure(state=state)
        self.remove_button.configure(state=state)
        self.clear_button.configure(state=state)
        self.page_entry.configure(state=state)
        self.lattice_radio.configure(state=state)
        self.stream_radio.configure(state=state)
        self.xlsx_radio.configure(state=state)
        self.csv_radio.configure(state=state)
        self.output_entry.configure(state=state)
        self.browse_button.configure(state=state)
        self.start_button.configure(state=state)
        self.file_list.configure(state=state)

    def _queue_log(self, message: str) -> None:
        self.events.put(("log", message))

    def _show_user_error(self, message: str) -> None:
        self.status_var.set("入力エラー")
        self.log(f"[ERROR] {message}")
        messagebox.showerror(APP_TITLE, message)

    def log(self, message: str) -> None:
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.insert(tk.END, f"{message}\n")
        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def clear_log(self) -> None:
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.delete("1.0", tk.END)
        self.log_text.configure(state=tk.DISABLED)


def main() -> None:
    root = tk.Tk()
    app = PDFToExcelApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
