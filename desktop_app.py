"""
Десктопное приложение: клиент выбирает накладную (Excel), видит
превью распознанных товаров, при желании подтягивает фото с сайтов
брендов-поставщиков (KITE, AXENT и др.) и сохраняет готовый файл для
Торгсофт.

Вся бизнес-логика (разбор накладной, экспорт, поиск картинок) вынесена в
отдельные модули - это осознанно, чтобы при переходе на веб-версию эти
модули просто переиспользовались backend'ом, а не переписывались заново.
"""

import os
import queue
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from parser import parse_invoice
from torgsoft_export import export_to_torgsoft_excel
from image_finder import find_and_download, BRAND_SITES

try:
    from PIL import Image, ImageTk
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False  # превью фото просто не будет доступно

APP_TITLE = "Импорт накладных в Торгсофт"
DEFAULT_MARKUP = 30
IMAGES_DIR = "images"

# Современная плоская палитра
COLOR_BG = "#f5f7fb"
COLOR_SURFACE = "#ffffff"
COLOR_PRIMARY = "#5b5ce2"
COLOR_PRIMARY_DARK = "#4748c8"
COLOR_TEXT = "#172033"
COLOR_MUTED = "#6b7280"
COLOR_SUCCESS = "#0f9f6e"
COLOR_ERROR = "#dc4c64"
COLOR_ROW_ALT = "#f8f9fd"
COLOR_HEADER_BG = "#eef0ff"
COLOR_HEADER = "#171a3f"

COLUMNS = ("photo", "name", "article", "barcode", "qty", "purchase_price", "retail_price", "category")
COLUMN_TITLES = {
    "photo": "Фото",
    "name": "Наименование",
    "article": "Артикул",
    "barcode": "Штрихкод",
    "qty": "Кол-во",
    "purchase_price": "Цена закупки",
    "retail_price": "Цена розницы",
    "category": "Категория",
}
COLUMN_WIDTHS = {"photo": 90, "name": 280, "category": 140}


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1280x760")
        self.minsize(1020, 620)
        self.configure(bg=COLOR_BG)

        self.style = ttk.Style(self)
        if "clam" in self.style.theme_names():
            self.style.theme_use("clam")
        self._setup_style()

        self.current_rows = []       # список ParsedRow из последнего разбора
        self.image_paths = {}        # index строки -> путь к скачанной картинке
        self.current_file_name = None
        self.image_search_queue = queue.Queue()  # для передачи прогресса из фонового потока
        self.products_count_var = tk.StringVar(value="0")
        self.photos_count_var = tk.StringVar(value="0")
        self.format_hint_var = tk.StringVar(value="Excel .xlsx")

        self._build_ui()

    def _setup_style(self):
        s = self.style
        base_font = ("Segoe UI", 10)
        s.configure(".", background=COLOR_BG, foreground=COLOR_TEXT, font=base_font)
        s.configure("TFrame", background=COLOR_BG)
        s.configure("Header.TFrame", background=COLOR_HEADER)
        s.configure("Card.TFrame", background=COLOR_SURFACE)

        s.configure("TLabel", background=COLOR_BG, foreground=COLOR_TEXT)
        s.configure("Title.TLabel", background=COLOR_HEADER, foreground="white",
                    font=("Segoe UI", 19, "bold"))
        s.configure("Subtitle.TLabel", background=COLOR_HEADER, foreground="#c5c9ff",
                    font=("Segoe UI", 9))
        s.configure("HeroBadge.TLabel", background="#2a2d63", foreground="#d8dcff",
                    font=("Segoe UI", 9, "bold"), padding=(12, 6))
        s.configure("MetricValue.TLabel", background=COLOR_SURFACE, foreground=COLOR_TEXT,
                    font=("Segoe UI", 19, "bold"))
        s.configure("MetricName.TLabel", background=COLOR_SURFACE, foreground=COLOR_MUTED,
                    font=("Segoe UI", 9))
        s.configure("Section.TLabel", background=COLOR_BG, foreground=COLOR_TEXT,
                    font=("Segoe UI", 11, "bold"))
        s.configure("Muted.TLabel", background=COLOR_BG, foreground=COLOR_MUTED)

        s.configure("TButton", font=base_font, padding=(13, 8))
        s.configure("Accent.TButton", font=("Segoe UI", 10, "bold"))
        s.map("Accent.TButton",
              background=[("!disabled", COLOR_PRIMARY), ("pressed", COLOR_PRIMARY_DARK)],
              foreground=[("!disabled", "white")])

        s.configure("Treeview", font=base_font, rowheight=36, background=COLOR_SURFACE,
                    fieldbackground=COLOR_SURFACE, borderwidth=0)
        s.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"),
                    background=COLOR_HEADER_BG, foreground=COLOR_TEXT, relief="flat")
        s.map("Treeview.Heading", background=[("active", COLOR_HEADER_BG)])
        s.map("Treeview", background=[("selected", COLOR_PRIMARY)], foreground=[("selected", "white")])

        s.configure("Status.TLabel", background="#e9ecf4", foreground=COLOR_TEXT, padding=(16, 8))
        s.configure("Modern.Horizontal.TProgressbar", background=COLOR_PRIMARY, troughcolor=COLOR_BG)

    # ------------------------------------------------------------------
    # UI
    # ------------------------------------------------------------------
    def _build_ui(self):
        header = ttk.Frame(self, style="Header.TFrame", padding=(28, 20))
        header.pack(fill="x")
        title_block = ttk.Frame(header, style="Header.TFrame")
        title_block.pack(side="left", fill="x", expand=True)
        ttk.Label(title_block, text="Импорт накладных в Торгсофт", style="Title.TLabel").pack(anchor="w")
        ttk.Label(title_block, text="Накладная → фото товаров → файл для импорта",
                  style="Subtitle.TLabel").pack(anchor="w", pady=(3, 0))
        ttk.Label(header, text="●  Готово к работе", style="HeroBadge.TLabel").pack(side="right", pady=8)

        actions_card = ttk.Frame(self, style="Card.TFrame", padding=(20, 16))
        actions_card.pack(fill="x", padx=22, pady=(18, 10))
        top_frame = ttk.Frame(actions_card, style="Card.TFrame")
        top_frame.pack(fill="x")
        ttk.Button(top_frame, text="Выбрать накладную", command=self.on_pick_file,
                   style="Accent.TButton").pack(side="left")
        self.file_label = ttk.Label(top_frame, text="Файл не выбран", style="Muted.TLabel")
        self.file_label.pack(side="left", padx=14)

        self.export_btn = ttk.Button(top_frame, text="Сохранить для Торгсофт", command=self.on_export,
                                     state="disabled", style="Accent.TButton")
        self.export_btn.pack(side="right")
        self.images_btn = ttk.Button(top_frame, text="Найти картинки", command=self.on_find_images,
                                     state="disabled")
        self.images_btn.pack(side="right", padx=(0, 8))

        self.file_format_var = tk.StringVar(value="xlsx")
        format_frame = ttk.Frame(top_frame, style="Card.TFrame")
        format_frame.pack(side="right", padx=(0, 16))
        ttk.Radiobutton(format_frame, text=".xlsx", variable=self.file_format_var, value="xlsx",
                         command=self._update_format_hint).pack(side="left")
        ttk.Radiobutton(format_frame, text=".xls (старый)", variable=self.file_format_var, value="xls",
                         command=self._update_format_hint).pack(side="left", padx=(8, 0))

        metrics = ttk.Frame(actions_card, style="Card.TFrame")
        metrics.pack(fill="x", pady=(16, 0))
        self._create_metric(metrics, "Товаров в накладной", self.products_count_var).pack(side="left")
        self._create_metric(metrics, "Картинок найдено", self.photos_count_var).pack(side="left", padx=(40, 0))
        self._create_metric(metrics, "Формат экспорта", self.format_hint_var).pack(side="left", padx=(40, 0))

        ttk.Label(self, text="Товары из накладной", style="Section.TLabel").pack(anchor="w", padx=24, pady=(8, 7))
        table_card = ttk.Frame(self, style="Card.TFrame", padding=(10, 10))
        table_card.pack(fill="both", expand=True, padx=22, pady=(0, 14))
        table_frame = ttk.Frame(table_card, style="Card.TFrame")
        table_frame.pack(fill="both", expand=True)

        self.tree = ttk.Treeview(table_frame, columns=COLUMNS, show="headings", selectmode="browse")
        for col in COLUMNS:
            self.tree.heading(col, text=COLUMN_TITLES[col])
            self.tree.column(col, width=COLUMN_WIDTHS.get(col, 110), anchor="w")

        self.tree.tag_configure("oddrow", background=COLOR_ROW_ALT)
        self.tree.tag_configure("evenrow", background=COLOR_SURFACE)
        self.tree.tag_configure("photo_found", foreground=COLOR_SUCCESS)
        self.tree.tag_configure("photo_missing", foreground=COLOR_ERROR)

        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        self.tree.bind("<Double-1>", self.on_row_double_click)

        # --- Прогресс-бар (виден только во время поиска картинок) ---
        self.progress = ttk.Progressbar(self, orient="horizontal", mode="determinate",
                                         style="Modern.Horizontal.TProgressbar")

        # --- Статус-бар снизу ---
        self.status_var = tk.StringVar(value="Готово к работе.")
        self.status_bar = ttk.Label(self, textvariable=self.status_var, anchor="w", style="Status.TLabel")
        self.status_bar.pack(fill="x", side="bottom")

        if not PIL_AVAILABLE:
            self.status_var.set(
                "Готово к работе. (Для превью картинок по двойному клику установи Pillow: pip install Pillow)"
            )

    # ------------------------------------------------------------------
    # Загрузка и разбор накладной
    # ------------------------------------------------------------------
    def on_pick_file(self):
        path = filedialog.askopenfilename(
            title="Выбери файл накладной",
            filetypes=[("Excel files", "*.xls *.xlsx"), ("Все файлы", "*.*")],
        )
        if not path:
            return

        self.current_file_name = os.path.basename(path)
        self.file_label.config(text=self.current_file_name, foreground="black")
        self.status_var.set("Разбираю накладную...")
        self.update_idletasks()

        try:
            result = parse_invoice(path, supplier_name=self.current_file_name)
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось открыть файл:\n{e}")
            self.status_var.set("Ошибка при разборе файла.")
            return

        self.current_rows = result.rows
        self.image_paths = {}
        self.products_count_var.set(str(len(result.rows)))
        self.photos_count_var.set("0")
        self._fill_table(result.rows)

        if not result.rows:
            warn_text = " ".join(result.warnings) or "Не удалось распознать ни одной строки товара."
            messagebox.showwarning("Не удалось разобрать", warn_text)
            self.status_var.set("Товары не распознаны.")
            self.export_btn.config(state="disabled")
            self.images_btn.config(state="disabled")
            return

        self.export_btn.config(state="normal")
        self.images_btn.config(state="normal")
        status = f"Распознано товаров: {len(result.rows)}."
        if result.warnings:
            status += " " + " ".join(result.warnings)
        self.status_var.set(status)

    def _fill_table(self, rows):
        self.tree.delete(*self.tree.get_children())
        for i, row in enumerate(rows):
            stripe = "evenrow" if i % 2 == 0 else "oddrow"
            self.tree.insert("", "end", iid=str(i), tags=(stripe,), values=(
                "—",
                row.name,
                row.article or "",
                row.barcode or "",
                row.qty,
                row.purchase_price,
                row.retail_price if row.retail_price is not None else "",
                row.category,
            ))

    # ------------------------------------------------------------------
    # Поиск картинок (фон + прогресс-бар, чтобы UI не подвисал)
    # ------------------------------------------------------------------
    def on_find_images(self):
        if not self.current_rows:
            return

        self.images_btn.config(state="disabled")
        self.export_btn.config(state="disabled")
        self.progress.pack(fill="x", padx=24, pady=(0, 8), before=self._status_bar_widget())
        self.progress["maximum"] = len(self.current_rows)
        self.progress["value"] = 0

        thread = threading.Thread(target=self._find_images_worker, daemon=True)
        thread.start()
        self.after(100, self._poll_image_queue)

    def _status_bar_widget(self):
        return self.status_bar

    def _find_images_worker(self):
        images_dir = os.path.join(os.getcwd(), IMAGES_DIR)
        for i, row in enumerate(self.current_rows):
            filename_base = row.barcode or row.article or f"row{i}"
            save_path = os.path.join(images_dir, f"{filename_base}.jpg")

            result = find_and_download(
                row.article or "", save_path,
                supplier_code=row.supplier_code, category=row.category,
            )

            self.image_search_queue.put((i, result.found, save_path if result.found else None, result.error))

        self.image_search_queue.put(("DONE", None, None, None))

    def _poll_image_queue(self):
        try:
            while True:
                i, found, path, error = self.image_search_queue.get_nowait()
                if i == "DONE":
                    self._on_images_done()
                    return
                self.progress["value"] += 1
                current_tags = self.tree.item(str(i), "tags")
                stripe = next((t for t in current_tags if t in ("evenrow", "oddrow")), "")
                if found:
                    self.image_paths[i] = path
                    self.tree.set(str(i), "photo", "✓ найдено")
                    self.tree.item(str(i), tags=(stripe, "photo_found"))
                else:
                    self.tree.set(str(i), "photo", "✗ не найдено")
                    self.tree.item(str(i), tags=(stripe, "photo_missing"))
        except queue.Empty:
            pass
        self.after(100, self._poll_image_queue)

    def _on_images_done(self):
        self.progress.pack_forget()
        self.images_btn.config(state="normal")
        self.export_btn.config(state="normal")
        found_count = len(self.image_paths)
        self.photos_count_var.set(str(found_count))
        total = len(self.current_rows)
        self.status_var.set(f"Картинки: найдено {found_count} из {total}. Сохранены в папку '{IMAGES_DIR}/'.")

    def _create_metric(self, parent, label, value_var):
        frame = ttk.Frame(parent, style="Card.TFrame")
        ttk.Label(frame, textvariable=value_var, style="MetricValue.TLabel").pack(anchor="w")
        ttk.Label(frame, text=label, style="MetricName.TLabel").pack(anchor="w")
        return frame

    def _update_format_hint(self):
        self.format_hint_var.set("Excel .xlsx" if self.file_format_var.get() == "xlsx" else "Excel .xls")

    # ------------------------------------------------------------------
    # Превью картинки по двойному клику
    # ------------------------------------------------------------------
    def on_row_double_click(self, event):
        item_id = self.tree.focus()
        if not item_id:
            return
        idx = int(item_id)
        image_path = self.image_paths.get(idx)

        if not image_path or not os.path.exists(image_path):
            messagebox.showinfo("Нет фото", "Для этого товара картинка ещё не найдена.")
            return

        if not PIL_AVAILABLE:
            messagebox.showinfo("Файл найден", f"Картинка сохранена здесь:\n{image_path}")
            return

        self._show_image_preview(image_path, self.current_rows[idx].name)

    def _show_image_preview(self, image_path, title):
        win = tk.Toplevel(self)
        win.title(title)
        try:
            img = Image.open(image_path)
            img.thumbnail((500, 500))
            photo = ImageTk.PhotoImage(img)
            label = ttk.Label(win, image=photo)
            label.image = photo  # держим ссылку, иначе картинку соберёт сборщик мусора
            label.pack(padx=10, pady=10)
        except Exception as e:
            ttk.Label(win, text=f"Не удалось открыть картинку:\n{e}", padding=20).pack()

    # ------------------------------------------------------------------
    # Экспорт в Торгсофт
    # ------------------------------------------------------------------
    def on_export(self):
        if not self.current_rows:
            return

        file_format = self.file_format_var.get()  # "xlsx" или "xls"
        default_name = f"torgsoft_import.{file_format}"
        filetypes = (
            [("Excel файл", "*.xlsx")] if file_format == "xlsx"
            else [("Excel 97-2003", "*.xls")]
        )

        save_path = filedialog.asksaveasfilename(
            title="Сохранить файл для импорта в Торгсофт",
            defaultextension=f".{file_format}",
            initialfile=default_name,
            filetypes=filetypes,
        )
        if not save_path:
            return

        try:
            export_to_torgsoft_excel(
                self.current_rows, save_path,
                default_markup_percent=DEFAULT_MARKUP,
                image_paths=self.image_paths,
                file_format=file_format,
            )
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось сохранить файл:\n{e}")
            return

        msg = f"Файл сохранён:\n{save_path}\n\nОткрой Торгсофт -> Импорт товара из Excel -> укажи этот файл."
        if self.image_paths:
            if file_format == "xlsx":
                msg += (
                    f"\n\nКартинки ({len(self.image_paths)} шт.) вставлены прямо в файл, "
                    f"в колонку «Зображення» - при настройке импорта сопостав эту "
                    f"колонку с полем «Зображення»."
                )
            else:
                msg += (
                    f"\n\nКартинки ({len(self.image_paths)} шт.) сохранены в самом файле .xls."
                )

        self.status_var.set(f"Сохранено: {save_path}")
        messagebox.showinfo("Готово", msg)


if __name__ == "__main__":
    app = App()
    app.mainloop()
