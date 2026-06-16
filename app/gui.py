import logging
import os
import queue
import threading
import traceback
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from .exceptions import MeterFillerError
from .readings_collector import ReadingsCollectorProcessor
from .template_filler import TemplateFillerProcessor
from .utils import (
    make_collected_output_filename,
    make_filled_template_output_filename,
    open_path,
    parse_dropped_files,
)

LOGGER = logging.getLogger(__name__)


class MeterFillerApp(ttk.Frame):
    def __init__(self, master, dnd_enabled: bool = False):
        super().__init__(master, padding=12)
        self.master = master
        self.dnd_enabled = dnd_enabled
        self.master.title("Учет показаний электросчетчиков")
        self.master.geometry("1280x860")
        self.master.minsize(1120, 760)
        self.master.columnconfigure(0, weight=1)
        self.master.rowconfigure(0, weight=1)
        self.grid(sticky="nsew")
        self.columnconfigure(0, weight=1)
        self.rowconfigure(0, weight=1)
        self._build_style()
        self._build_layout()

    def _build_style(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("Section.TLabelframe", padding=10)
        style.configure("Section.TLabelframe.Label", font=("Segoe UI", 10, "bold"))
        style.configure("Action.TButton", padding=(10, 8))
        style.configure("Status.TLabel", font=("Segoe UI", 9, "bold"))

    def _build_layout(self):
        notebook = ttk.Notebook(self)
        notebook.grid(row=0, column=0, sticky="nsew")
        self.collector_tab = CollectorTab(notebook, dnd_enabled=self.dnd_enabled, on_collected_file_saved=self._handle_collected_file_saved)
        self.template_tab = TemplateFillTab(notebook, dnd_enabled=self.dnd_enabled)
        notebook.add(self.collector_tab, text="Сбор общих показаний")
        notebook.add(self.template_tab, text="Заполнение шаблона")

    def _handle_collected_file_saved(self, output_path: str):
        self.template_tab.set_collected_file(output_path)


class CollectorTab(ttk.Frame):
    def __init__(self, master, dnd_enabled: bool, on_collected_file_saved):
        super().__init__(master, padding=10)
        self.dnd_enabled = dnd_enabled
        self.on_collected_file_saved = on_collected_file_saved
        self.processor = ReadingsCollectorProcessor()
        self.process_queue = queue.Queue()
        self.processing_result = None
        self.saved_output_path = ""
        self.saved_report_path = ""
        self.is_processing = False
        self.source_1_var = tk.StringVar()
        self.source_2_var = tk.StringVar()
        self.output_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Готово к работе")
        self.config_var = tk.StringVar(value=self.processor.config_path)
        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)
        self._build_instruction_panel()
        self._build_file_panel()
        self._build_report_panel()
        self._build_status_bar()
        self._refresh_default_output_path()
        self._start_queue_polling()

    def _build_instruction_panel(self):
        frame = ttk.LabelFrame(self, text="Что делает эта вкладка", style="Section.TLabelframe")
        frame.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        frame.columnconfigure(0, weight=1)
        lines = [
            "1. Выберите первый исходный файл: 'Электроэнергия АС ТХ ПКВа ...'.",
            "2. Выберите второй исходный файл: 'Электроэнергия АИ АБК ...'.",
            "3. При необходимости укажите путь сохранения итогового файла.",
            "4. Нажмите 'Проверить и обработать'. Итоговая книга генерируется автоматически.",
            "5. Нажмите 'Сохранить итоговый файл'. Будут сохранены Excel-файл и текстовый отчет.",
            "6. Программа соберет единый файл общих показаний и приведет номера счетчиков к виду шаблона.",
            "7. После сохранения этот файл можно сразу использовать на вкладке 'Заполнение шаблона'.",
            "",
            "Drag-and-drop: {0}".format("включен" if self.dnd_enabled else "недоступен, используйте кнопки выбора"),
            "Конфиг диапазонов: {0}".format(self.processor.config_path),
        ]
        text = tk.Text(frame, height=7, wrap="word", relief="flat", bg="#ffffff")
        text.grid(row=0, column=0, sticky="ew")
        text.insert("1.0", "\n".join(lines))
        text.configure(state="disabled")

    def _build_file_panel(self):
        frame = ttk.LabelFrame(self, text="Файлы", style="Section.TLabelframe")
        frame.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        frame.columnconfigure(1, weight=1)
        self.source_1_entry = self._build_file_row(frame, 0, "Файл 1", self.source_1_var, self._choose_source_1)
        self.source_2_entry = self._build_file_row(frame, 1, "Файл 2", self.source_2_var, self._choose_source_2)
        self.output_entry = self._build_file_row(frame, 2, "Куда сохранить", self.output_var, self._choose_output)
        ttk.Label(frame, text="Конфиг диапазонов").grid(row=3, column=0, sticky="w", padx=(0, 10), pady=4)
        config_entry = ttk.Entry(frame, textvariable=self.config_var, state="readonly")
        config_entry.grid(row=3, column=1, sticky="ew", pady=4)
        ttk.Button(frame, text="Открыть папку", command=self._open_config_folder).grid(row=3, column=2, sticky="ew", padx=(10, 0), pady=4)
        button_frame = ttk.Frame(frame)
        button_frame.grid(row=4, column=0, columnspan=3, sticky="ew", pady=(12, 0))
        for index in range(4):
            button_frame.columnconfigure(index, weight=1)
        self.process_button = ttk.Button(button_frame, text="Проверить и обработать", style="Action.TButton", command=self._start_processing)
        self.process_button.grid(row=0, column=0, sticky="ew", padx=(0, 5))
        self.save_button = ttk.Button(button_frame, text="Сохранить итоговый файл", style="Action.TButton", command=self._save_result, state="disabled")
        self.save_button.grid(row=0, column=1, sticky="ew", padx=5)
        self.open_file_button = ttk.Button(button_frame, text="Открыть итоговый файл", command=self._open_saved_file, state="disabled")
        self.open_file_button.grid(row=0, column=2, sticky="ew", padx=5)
        self.open_folder_button = ttk.Button(button_frame, text="Открыть папку результата", command=self._open_saved_folder, state="disabled")
        self.open_folder_button.grid(row=0, column=3, sticky="ew", padx=(5, 0))
        self._enable_drop_if_available(self.source_1_entry, self.source_1_var)
        self._enable_drop_if_available(self.source_2_entry, self.source_2_var)
        self._enable_drop_if_available(self.output_entry, self.output_var, is_save_target=True)

    def _build_file_row(self, parent, row_index, label_text, variable, callback):
        ttk.Label(parent, text=label_text).grid(row=row_index, column=0, sticky="w", padx=(0, 10), pady=4)
        entry = ttk.Entry(parent, textvariable=variable)
        entry.grid(row=row_index, column=1, sticky="ew", pady=4)
        ttk.Button(parent, text="Выбрать", command=callback).grid(row=row_index, column=2, sticky="ew", padx=(10, 0), pady=4)
        return entry

    def _build_report_panel(self):
        frame = ttk.LabelFrame(self, text="Журнал и проблемные строки", style="Section.TLabelframe")
        frame.grid(row=2, column=0, sticky="nsew", pady=(0, 10))
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(0, weight=1)
        notebook = ttk.Notebook(frame)
        notebook.grid(row=0, column=0, sticky="nsew")
        log_tab = ttk.Frame(notebook)
        issues_tab = ttk.Frame(notebook)
        log_tab.columnconfigure(0, weight=1)
        log_tab.rowconfigure(0, weight=1)
        issues_tab.columnconfigure(0, weight=1)
        issues_tab.rowconfigure(0, weight=1)
        notebook.add(log_tab, text="Журнал")
        notebook.add(issues_tab, text="Проблемные строки")
        self.report_text = tk.Text(log_tab, wrap="word")
        self.report_text.grid(row=0, column=0, sticky="nsew")
        log_scroll = ttk.Scrollbar(log_tab, orient="vertical", command=self.report_text.yview)
        log_scroll.grid(row=0, column=1, sticky="ns")
        self.report_text.configure(yscrollcommand=log_scroll.set)
        columns = ("source", "sheet", "block", "block_row", "excel_row", "issue_type", "issue_text", "meter", "t1", "t2", "t3")
        self.issues_tree = self._make_tree(issues_tab, columns, {
            "source": "Источник", "sheet": "Лист", "block": "Блок", "block_row": "№ строки в блоке", "excel_row": "№ строки Excel",
            "issue_type": "Тип", "issue_text": "Описание", "meter": "Номер счетчика", "t1": "T1", "t2": "T2", "t3": "T3"
        }, {
            "source": 220, "sheet": 120, "block": 120, "block_row": 110, "excel_row": 110, "issue_type": 120,
            "issue_text": 360, "meter": 170, "t1": 100, "t2": 100, "t3": 100
        })
        self._append_report_line("Вкладка готова. Выберите исходные файлы и начните обработку.")

    def _build_status_bar(self):
        frame = ttk.Frame(self)
        frame.grid(row=3, column=0, sticky="ew")
        frame.columnconfigure(0, weight=1)
        ttk.Label(frame, textvariable=self.status_var, style="Status.TLabel").grid(row=0, column=0, sticky="w")

    def _make_tree(self, parent, columns, headings, widths):
        tree = ttk.Treeview(parent, columns=columns, show="headings")
        for key in columns:
            tree.heading(key, text=headings[key])
            tree.column(key, width=widths[key], stretch=True, anchor="center")
        tree.grid(row=0, column=0, sticky="nsew")
        scroll_y = ttk.Scrollbar(parent, orient="vertical", command=tree.yview)
        scroll_x = ttk.Scrollbar(parent, orient="horizontal", command=tree.xview)
        scroll_y.grid(row=0, column=1, sticky="ns")
        scroll_x.grid(row=1, column=0, sticky="ew")
        tree.configure(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
        return tree

    def _choose_source_1(self):
        path = filedialog.askopenfilename(title="Выберите файл 1", filetypes=[("Excel files", "*.xlsx")])
        if path:
            self.source_1_var.set(path)
            self.output_var.set("")
            self._refresh_default_output_path()

    def _choose_source_2(self):
        path = filedialog.askopenfilename(title="Выберите файл 2", filetypes=[("Excel files", "*.xlsx")])
        if path:
            self.source_2_var.set(path)
            self.output_var.set("")
            self._refresh_default_output_path()

    def _choose_output(self):
        path = filedialog.asksaveasfilename(title="Куда сохранить итоговый файл", defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")], initialfile=make_collected_output_filename([self.source_1_var.get(), self.source_2_var.get()]))
        if path:
            self.output_var.set(path)

    def _open_config_folder(self):
        open_path(str(Path(self.config_var.get()).resolve().parent if self.config_var.get() else Path.cwd()))

    def _refresh_default_output_path(self):
        if self.output_var.get().strip():
            return
        filename = make_collected_output_filename([self.source_1_var.get(), self.source_2_var.get()])
        base_dir = ""
        if self.source_1_var.get().strip():
            base_dir = str(Path(self.source_1_var.get()).resolve().parent)
        elif self.source_2_var.get().strip():
            base_dir = str(Path(self.source_2_var.get()).resolve().parent)
        self.output_var.set(str(Path(base_dir) / filename) if base_dir else filename)

    def _start_processing(self):
        if self.is_processing:
            return
        self.processing_result = None
        self.save_button.configure(state="disabled")
        self.open_file_button.configure(state="disabled")
        self.open_folder_button.configure(state="disabled")
        self._clear_tree(self.issues_tree)
        self._set_busy_state(True)
        self._append_report_line("Запущена проверка входных файлов и сбор общих показаний...")
        threading.Thread(target=self._process_in_background, daemon=True).start()

    def _process_in_background(self):
        try:
            result = self.processor.process({"source_1": self.source_1_var.get().strip(), "source_2": self.source_2_var.get().strip()})
            self.process_queue.put(("success", result))
        except Exception as exc:
            LOGGER.exception("Ошибка обработки вкладки сбора показаний")
            self.process_queue.put(("error", exc, traceback.format_exc()))

    def _start_queue_polling(self):
        self.after(150, self._poll_queue)

    def _poll_queue(self):
        try:
            while True:
                item = self.process_queue.get_nowait()
                if item[0] == "success":
                    self._handle_processing_success(item[1])
                else:
                    self._handle_processing_error(item[1], item[2])
        except queue.Empty:
            pass
        finally:
            self.after(150, self._poll_queue)

    def _handle_processing_success(self, result):
        self.processing_result = result
        self._set_busy_state(False)
        self.save_button.configure(state="normal")
        self._append_report_line("Обработка завершена. Строк данных: {0}. Проблемных записей: {1}. Дубликатов: {2}.".format(result.stats["data_rows"], result.stats["issue_count"], result.stats["duplicate_count"]))
        self._populate_issue_tree(result.issues)
        messagebox.showinfo("Сбор общих показаний", "Обработка завершена. Теперь сохраните итоговый файл.")

    def _handle_processing_error(self, error, traceback_text):
        self._set_busy_state(False)
        self.save_button.configure(state="disabled")
        self._append_report_line("Ошибка: {0}".format(error))
        LOGGER.error(traceback_text)
        if isinstance(error, MeterFillerError):
            messagebox.showerror("Сбор общих показаний", str(error))
        else:
            messagebox.showerror("Сбор общих показаний", "Непредвиденная ошибка: {0}".format(error))

    def _save_result(self):
        if self.processing_result is None:
            messagebox.showwarning("Сбор общих показаний", "Сначала выполните обработку.")
            return
        output_path = self.output_var.get().strip()
        if not output_path:
            self._choose_output()
            output_path = self.output_var.get().strip()
        if not output_path:
            return
        try:
            saved_xlsx, saved_report = self.processor.save(self.processing_result, output_path)
        except Exception as exc:
            LOGGER.exception("Ошибка сохранения итогового файла")
            self._append_report_line("Ошибка сохранения: {0}".format(exc))
            messagebox.showerror("Сбор общих показаний", str(exc))
            return
        self.saved_output_path = saved_xlsx
        self.saved_report_path = saved_report
        self.open_file_button.configure(state="normal")
        self.open_folder_button.configure(state="normal")
        self._append_report_line("Файл сохранен: {0}".format(saved_xlsx))
        self._append_report_line("Текстовый отчет сохранен: {0}".format(saved_report))
        self.on_collected_file_saved(saved_xlsx)
        messagebox.showinfo("Сбор общих показаний", "Итоговый файл и отчет успешно сохранены.")

    def _open_saved_file(self):
        if self.saved_output_path:
            open_path(self.saved_output_path)

    def _open_saved_folder(self):
        if self.saved_output_path:
            open_path(str(Path(self.saved_output_path).resolve().parent))

    def _set_busy_state(self, is_busy: bool):
        self.is_processing = is_busy
        self.process_button.configure(state="disabled" if is_busy else "normal")
        self.status_var.set("Идет обработка..." if is_busy else "Готово к работе")

    def _append_report_line(self, text: str):
        self.report_text.insert("end", text + "\n")
        self.report_text.see("end")

    def _populate_issue_tree(self, issues):
        self._clear_tree(self.issues_tree)
        for issue in issues:
            self.issues_tree.insert("", "end", values=(issue.source_file, issue.sheet_name, issue.block_name, issue.block_row_index, issue.excel_row_number, issue.issue_type, issue.issue_text, issue.meter_number, issue.t1, issue.t2, issue.t3))

    def _clear_tree(self, tree):
        for item in tree.get_children():
            tree.delete(item)

    def _enable_drop_if_available(self, entry, variable, is_save_target: bool = False):
        if not self.dnd_enabled:
            return
        try:
            from tkinterdnd2 import DND_FILES  # type: ignore
        except Exception:
            return
        def handle_drop(event):
            paths = parse_dropped_files(entry, event.data)
            if not paths:
                return
            path = paths[0]
            if is_save_target:
                if os.path.isdir(path):
                    variable.set(str(Path(path) / make_collected_output_filename([self.source_1_var.get(), self.source_2_var.get()])))
                else:
                    variable.set(path)
                return
            variable.set(path)
            self.output_var.set("")
            self._refresh_default_output_path()
        entry.drop_target_register(DND_FILES)
        entry.dnd_bind("<<Drop>>", handle_drop)


class TemplateFillTab(ttk.Frame):
    def __init__(self, master, dnd_enabled: bool):
        super().__init__(master, padding=10)
        self.dnd_enabled = dnd_enabled
        self.processor = TemplateFillerProcessor()
        self.process_queue = queue.Queue()
        self.processing_result = None
        self.saved_output_path = ""
        self.saved_report_path = ""
        self.is_processing = False
        self.template_var = tk.StringVar()
        self.collected_var = tk.StringVar()
        self.output_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Готово к работе")
        self.config_var = tk.StringVar(value=self.processor.config_path)
        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)
        self._build_instruction_panel()
        self._build_file_panel()
        self._build_report_panel()
        self._build_status_bar()
        self._start_queue_polling()

    def set_collected_file(self, path: str):
        self.collected_var.set(path)
        self.output_var.set("")
        self._refresh_default_output_path()
        self._append_report_line("Получен новый файл общих показаний с первой вкладки: {0}".format(path))

    def _build_instruction_panel(self):
        frame = ttk.LabelFrame(self, text="Что делает эта вкладка", style="Section.TLabelframe")
        frame.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        frame.columnconfigure(0, weight=1)
        lines = [
            "1. Выберите шаблон для заполнения.",
            "2. Выберите файл общих показаний или используйте файл с первой вкладки.",
            "3. Нажмите 'Проверить и заполнить'.",
            "4. Программа сопоставит строки только по номеру счетчика.",
            "5. Номер счетчика автоматически нормализуется до вида шаблона.",
            "6. Шаблоны можно загружать и заполнять поэтапно, вручную, сколько угодно раз.",
            "",
            "Конфиг заполнения шаблона: {0}".format(self.processor.config_path),
        ]
        text = tk.Text(frame, height=8, wrap="word", relief="flat", bg="#ffffff")
        text.grid(row=0, column=0, sticky="ew")
        text.insert("1.0", "\n".join(lines))
        text.configure(state="disabled")

    def _build_file_panel(self):
        frame = ttk.LabelFrame(self, text="Файлы", style="Section.TLabelframe")
        frame.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        frame.columnconfigure(1, weight=1)
        self.template_entry = self._build_file_row(frame, 0, "Шаблон для заполнения", self.template_var, self._choose_template)
        self.collected_entry = self._build_file_row(frame, 1, "Файл общих показаний", self.collected_var, self._choose_collected)
        self.output_entry = self._build_file_row(frame, 2, "Куда сохранить", self.output_var, self._choose_output)
        ttk.Label(frame, text="Конфиг заполнения").grid(row=3, column=0, sticky="w", padx=(0, 10), pady=4)
        config_entry = ttk.Entry(frame, textvariable=self.config_var, state="readonly")
        config_entry.grid(row=3, column=1, sticky="ew", pady=4)
        ttk.Button(frame, text="Открыть папку", command=self._open_config_folder).grid(row=3, column=2, sticky="ew", padx=(10, 0), pady=4)
        button_frame = ttk.Frame(frame)
        button_frame.grid(row=4, column=0, columnspan=3, sticky="ew", pady=(12, 0))
        for index in range(4):
            button_frame.columnconfigure(index, weight=1)
        self.process_button = ttk.Button(button_frame, text="Проверить и заполнить", style="Action.TButton", command=self._start_processing)
        self.process_button.grid(row=0, column=0, sticky="ew", padx=(0, 5))
        self.save_button = ttk.Button(button_frame, text="Сохранить заполненный шаблон", style="Action.TButton", command=self._save_result, state="disabled")
        self.save_button.grid(row=0, column=1, sticky="ew", padx=5)
        self.open_file_button = ttk.Button(button_frame, text="Открыть итоговый файл", command=self._open_saved_file, state="disabled")
        self.open_file_button.grid(row=0, column=2, sticky="ew", padx=5)
        self.open_folder_button = ttk.Button(button_frame, text="Открыть папку результата", command=self._open_saved_folder, state="disabled")
        self.open_folder_button.grid(row=0, column=3, sticky="ew", padx=(5, 0))
        self._enable_drop_if_available(self.template_entry, self.template_var)
        self._enable_drop_if_available(self.collected_entry, self.collected_var)
        self._enable_drop_if_available(self.output_entry, self.output_var, is_save_target=True)

    def _build_file_row(self, parent, row_index, label_text, variable, callback):
        ttk.Label(parent, text=label_text).grid(row=row_index, column=0, sticky="w", padx=(0, 10), pady=4)
        entry = ttk.Entry(parent, textvariable=variable)
        entry.grid(row=row_index, column=1, sticky="ew", pady=4)
        ttk.Button(parent, text="Выбрать", command=callback).grid(row=row_index, column=2, sticky="ew", padx=(10, 0), pady=4)
        return entry

    def _build_report_panel(self):
        frame = ttk.LabelFrame(self, text="Журнал и замечания заполнения", style="Section.TLabelframe")
        frame.grid(row=2, column=0, sticky="nsew", pady=(0, 10))
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(0, weight=1)
        notebook = ttk.Notebook(frame)
        notebook.grid(row=0, column=0, sticky="nsew")
        log_tab = ttk.Frame(notebook)
        issues_tab = ttk.Frame(notebook)
        log_tab.columnconfigure(0, weight=1)
        log_tab.rowconfigure(0, weight=1)
        issues_tab.columnconfigure(0, weight=1)
        issues_tab.rowconfigure(0, weight=1)
        notebook.add(log_tab, text="Журнал")
        notebook.add(issues_tab, text="Замечания")
        self.report_text = tk.Text(log_tab, wrap="word")
        self.report_text.grid(row=0, column=0, sticky="nsew")
        log_scroll = ttk.Scrollbar(log_tab, orient="vertical", command=self.report_text.yview)
        log_scroll.grid(row=0, column=1, sticky="ns")
        self.report_text.configure(yscrollcommand=log_scroll.set)
        columns = ("sheet", "excel_row", "issue_type", "issue_text", "meter", "tariff", "source_meter", "t1", "t2", "t3")
        self.issues_tree = self._make_tree(issues_tab, columns, {
            "sheet": "Лист", "excel_row": "№ строки Excel", "issue_type": "Тип", "issue_text": "Описание", "meter": "Номер счетчика",
            "tariff": "Тарифность", "source_meter": "Совпавший счетчик", "t1": "Источник T1", "t2": "Источник T2", "t3": "Источник T3"
        }, {
            "sheet": 150, "excel_row": 120, "issue_type": 160, "issue_text": 380, "meter": 170, "tariff": 130,
            "source_meter": 170, "t1": 100, "t2": 100, "t3": 100
        })
        self._append_report_line("Вкладка готова. Можно загружать шаблон и файл общих показаний.")

    def _build_status_bar(self):
        frame = ttk.Frame(self)
        frame.grid(row=3, column=0, sticky="ew")
        frame.columnconfigure(0, weight=1)
        ttk.Label(frame, textvariable=self.status_var, style="Status.TLabel").grid(row=0, column=0, sticky="w")

    def _make_tree(self, parent, columns, headings, widths):
        tree = ttk.Treeview(parent, columns=columns, show="headings")
        for key in columns:
            tree.heading(key, text=headings[key])
            tree.column(key, width=widths[key], stretch=True, anchor="center")
        tree.grid(row=0, column=0, sticky="nsew")
        scroll_y = ttk.Scrollbar(parent, orient="vertical", command=tree.yview)
        scroll_x = ttk.Scrollbar(parent, orient="horizontal", command=tree.xview)
        scroll_y.grid(row=0, column=1, sticky="ns")
        scroll_x.grid(row=1, column=0, sticky="ew")
        tree.configure(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
        return tree

    def _choose_template(self):
        path = filedialog.askopenfilename(title="Выберите шаблон для заполнения", filetypes=[("Excel files", "*.xlsx")])
        if path:
            self.template_var.set(path)
            self.output_var.set("")
            self._refresh_default_output_path()

    def _choose_collected(self):
        path = filedialog.askopenfilename(title="Выберите файл общих показаний", filetypes=[("Excel files", "*.xlsx")])
        if path:
            self.collected_var.set(path)
            self.output_var.set("")
            self._refresh_default_output_path()

    def _choose_output(self):
        path = filedialog.asksaveasfilename(title="Куда сохранить заполненный шаблон", defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")], initialfile=make_filled_template_output_filename(self.template_var.get(), self.collected_var.get()))
        if path:
            self.output_var.set(path)

    def _open_config_folder(self):
        open_path(str(Path(self.config_var.get()).resolve().parent if self.config_var.get() else Path.cwd()))

    def _refresh_default_output_path(self):
        if self.output_var.get().strip():
            return
        filename = make_filled_template_output_filename(self.template_var.get(), self.collected_var.get())
        base_dir = ""
        if self.template_var.get().strip():
            base_dir = str(Path(self.template_var.get()).resolve().parent)
        elif self.collected_var.get().strip():
            base_dir = str(Path(self.collected_var.get()).resolve().parent)
        self.output_var.set(str(Path(base_dir) / filename) if base_dir else filename)

    def _start_processing(self):
        if self.is_processing:
            return
        self.processing_result = None
        self.save_button.configure(state="disabled")
        self.open_file_button.configure(state="disabled")
        self.open_folder_button.configure(state="disabled")
        self._clear_tree(self.issues_tree)
        self._set_busy_state(True)
        self._append_report_line("Запущена проверка шаблона и заполнение по номеру счетчика...")
        threading.Thread(target=self._process_in_background, daemon=True).start()

    def _process_in_background(self):
        try:
            result = self.processor.process(self.template_var.get().strip(), self.collected_var.get().strip())
            self.process_queue.put(("success", result))
        except Exception as exc:
            LOGGER.exception("Ошибка заполнения шаблона")
            self.process_queue.put(("error", exc, traceback.format_exc()))

    def _start_queue_polling(self):
        self.after(150, self._poll_queue)

    def _poll_queue(self):
        try:
            while True:
                item = self.process_queue.get_nowait()
                if item[0] == "success":
                    self._handle_processing_success(item[1])
                else:
                    self._handle_processing_error(item[1], item[2])
        except queue.Empty:
            pass
        finally:
            self.after(150, self._poll_queue)

    def _handle_processing_success(self, result):
        self.processing_result = result
        self._set_busy_state(False)
        self.save_button.configure(state="normal")
        self._append_report_line("Заполнение завершено. Обработано строк шаблона: {0}. Совпадений: {1}. Замечаний: {2}.".format(result.stats["template_rows"], result.stats["matched_rows"], result.stats["issue_count"]))
        self._populate_issue_tree(result.issues)
        messagebox.showinfo("Заполнение шаблона", "Проверка завершена. Теперь сохраните заполненный шаблон.")

    def _handle_processing_error(self, error, traceback_text):
        self._set_busy_state(False)
        self.save_button.configure(state="disabled")
        self._append_report_line("Ошибка: {0}".format(error))
        LOGGER.error(traceback_text)
        if isinstance(error, MeterFillerError):
            messagebox.showerror("Заполнение шаблона", str(error))
        else:
            messagebox.showerror("Заполнение шаблона", "Непредвиденная ошибка: {0}".format(error))

    def _save_result(self):
        if self.processing_result is None:
            messagebox.showwarning("Заполнение шаблона", "Сначала выполните проверку и заполнение.")
            return
        output_path = self.output_var.get().strip()
        if not output_path:
            self._choose_output()
            output_path = self.output_var.get().strip()
        if not output_path:
            return
        try:
            saved_xlsx, saved_report = self.processor.save(self.processing_result, output_path)
        except Exception as exc:
            LOGGER.exception("Ошибка сохранения заполненного шаблона")
            self._append_report_line("Ошибка сохранения: {0}".format(exc))
            messagebox.showerror("Заполнение шаблона", str(exc))
            return
        self.saved_output_path = saved_xlsx
        self.saved_report_path = saved_report
        self.open_file_button.configure(state="normal")
        self.open_folder_button.configure(state="normal")
        self._append_report_line("Файл сохранен: {0}".format(saved_xlsx))
        self._append_report_line("Текстовый отчет сохранен: {0}".format(saved_report))
        messagebox.showinfo("Заполнение шаблона", "Заполненный шаблон и отчет успешно сохранены.")

    def _open_saved_file(self):
        if self.saved_output_path:
            open_path(self.saved_output_path)

    def _open_saved_folder(self):
        if self.saved_output_path:
            open_path(str(Path(self.saved_output_path).resolve().parent))

    def _set_busy_state(self, is_busy: bool):
        self.is_processing = is_busy
        self.process_button.configure(state="disabled" if is_busy else "normal")
        self.status_var.set("Идет обработка..." if is_busy else "Готово к работе")

    def _append_report_line(self, text: str):
        self.report_text.insert("end", text + "\n")
        self.report_text.see("end")

    def _populate_issue_tree(self, issues):
        self._clear_tree(self.issues_tree)
        for issue in issues:
            self.issues_tree.insert("", "end", values=(issue.sheet_name, issue.excel_row_number, issue.issue_type, issue.issue_text, issue.meter_number, issue.tariff_type, issue.source_meter, issue.source_t1, issue.source_t2, issue.source_t3))

    def _clear_tree(self, tree):
        for item in tree.get_children():
            tree.delete(item)

    def _enable_drop_if_available(self, entry, variable, is_save_target: bool = False):
        if not self.dnd_enabled:
            return
        try:
            from tkinterdnd2 import DND_FILES  # type: ignore
        except Exception:
            return
        def handle_drop(event):
            paths = parse_dropped_files(entry, event.data)
            if not paths:
                return
            path = paths[0]
            if is_save_target:
                if os.path.isdir(path):
                    variable.set(str(Path(path) / make_filled_template_output_filename(self.template_var.get(), self.collected_var.get())))
                else:
                    variable.set(path)
                return
            variable.set(path)
            self.output_var.set("")
            self._refresh_default_output_path()
        entry.drop_target_register(DND_FILES)
        entry.dnd_bind("<<Drop>>", handle_drop)
