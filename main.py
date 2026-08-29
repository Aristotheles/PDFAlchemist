"""PDFAlchemist - JPG, PNG, PDF, TXT, DOC, DOCX dosyalarini tek bir PDF'de
birlestiren, ayrica PDF'leri bolen masaustu uygulamasi."""

import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from converter import (
    ConversionError,
    SUPPORTED_EXTS,
    get_page_count,
    merge_files,
    split_pdf,
)

APP_TITLE = "PDFAlchemist"

MERGE_FILETYPES = [
    ("Desteklenen dosyalar", "*.pdf *.jpg *.jpeg *.png *.bmp *.gif *.tiff *.webp *.txt *.doc *.docx"),
    ("PDF dosyalari", "*.pdf"),
    ("Resim dosyalari", "*.jpg *.jpeg *.png *.bmp *.gif *.tiff *.webp"),
    ("Metin dosyalari", "*.txt"),
    ("Word dosyalari", "*.doc *.docx"),
    ("Tum dosyalar", "*.*"),
]

PDF_FILETYPES = [("PDF dosyasi", "*.pdf")]


class PDFAlchemistApp:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("760x560")
        self.root.minsize(600, 460)

        # ---- Birlestirme (merge) durumu ----
        self.file_paths = []
        self._drag_start_index = None
        self._merge_busy = False

        # ---- Bolme (split) durumu ----
        self.split_source_path = None
        self.split_total_pages = 0
        self._split_busy = False

        self._build_ui()

    # ------------------------------------------------------------------ UI

    def _build_ui(self):
        notebook = ttk.Notebook(self.root)
        notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        merge_tab = ttk.Frame(notebook, padding=10)
        split_tab = ttk.Frame(notebook, padding=10)
        notebook.add(merge_tab, text="Birlestir")
        notebook.add(split_tab, text="Bol")

        self._build_merge_tab(merge_tab)
        self._build_split_tab(split_tab)

    # ============================================================ MERGE TAB

    def _build_merge_tab(self, main):
        info = ttk.Label(
            main,
            text="Dosyalari ekleyin, listede surukleyerek veya Yukari/Asagi ile siralayin.",
        )
        info.pack(anchor="w", pady=(0, 6))

        body = ttk.Frame(main)
        body.pack(fill=tk.BOTH, expand=True)

        list_frame = ttk.Frame(body)
        list_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.listbox = tk.Listbox(
            list_frame,
            selectmode=tk.EXTENDED,
            activestyle="dotbox",
            exportselection=False,
        )
        self.listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        scrollbar = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.listbox.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.listbox.config(yscrollcommand=scrollbar.set)

        # Listede fare ile surukleyerek yeniden siralama
        self.listbox.bind("<Button-1>", self._on_drag_start)
        self.listbox.bind("<B1-Motion>", self._on_drag_motion)
        self.listbox.bind("<ButtonRelease-1>", self._on_drag_release)

        side_panel = ttk.Frame(body)
        side_panel.pack(side=tk.LEFT, fill=tk.Y, padx=(10, 0))

        ttk.Button(side_panel, text="Dosya Ekle...", command=self.add_files).pack(fill=tk.X, pady=2)
        ttk.Button(side_panel, text="Kaldir", command=self.remove_selected).pack(fill=tk.X, pady=2)
        ttk.Button(side_panel, text="Listeyi Temizle", command=self.clear_list).pack(fill=tk.X, pady=2)

        ttk.Separator(side_panel, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=8)

        ttk.Button(side_panel, text="Yukari ↑", command=self.move_up).pack(fill=tk.X, pady=2)
        ttk.Button(side_panel, text="Asagi ↓", command=self.move_down).pack(fill=tk.X, pady=2)

        bottom = ttk.Frame(main)
        bottom.pack(fill=tk.X, pady=(10, 0))

        self.merge_status_var = tk.StringVar(value="Hazir.")
        ttk.Label(bottom, textvariable=self.merge_status_var).pack(anchor="w")

        self.merge_progress = ttk.Progressbar(bottom, orient=tk.HORIZONTAL, mode="determinate")
        self.merge_progress.pack(fill=tk.X, pady=(4, 8))

        self.save_button = ttk.Button(
            bottom, text="Birlestir ve Farkli Kaydet...", command=self.save_as
        )
        self.save_button.pack(fill=tk.X)

    # ------------------------------------------------------- merge actions

    def add_files(self):
        paths = filedialog.askopenfilenames(title="Dosya sec", filetypes=MERGE_FILETYPES)
        if not paths:
            return
        skipped = []
        for p in paths:
            ext = os.path.splitext(p)[1].lower()
            if ext not in SUPPORTED_EXTS:
                skipped.append(os.path.basename(p))
                continue
            self.file_paths.append(p)
            self.listbox.insert(tk.END, os.path.basename(p))
        if skipped:
            messagebox.showwarning(
                APP_TITLE,
                "Desteklenmeyen dosya turu, eklenmedi:\n" + "\n".join(skipped),
            )
        self._update_merge_status()

    def remove_selected(self):
        selected = list(self.listbox.curselection())
        if not selected:
            return
        for idx in reversed(selected):
            del self.file_paths[idx]
        self._refresh_listbox()
        self._update_merge_status()

    def clear_list(self):
        if not self.file_paths:
            return
        if messagebox.askyesno(APP_TITLE, "Listedeki tum dosyalar kaldirilsin mi?"):
            self.file_paths.clear()
            self._refresh_listbox()
            self._update_merge_status()

    def move_up(self):
        selected = sorted(self.listbox.curselection())
        if not selected or selected[0] == 0:
            return
        for idx in selected:
            self.file_paths[idx - 1], self.file_paths[idx] = (
                self.file_paths[idx],
                self.file_paths[idx - 1],
            )
        self._refresh_listbox(select_indices=[idx - 1 for idx in selected])

    def move_down(self):
        selected = sorted(self.listbox.curselection())
        if not selected or selected[-1] == len(self.file_paths) - 1:
            return
        for idx in reversed(selected):
            self.file_paths[idx + 1], self.file_paths[idx] = (
                self.file_paths[idx],
                self.file_paths[idx + 1],
            )
        self._refresh_listbox(select_indices=[idx + 1 for idx in selected])

    def _refresh_listbox(self, select_indices=None):
        """Listbox'i self.file_paths'ten yeniden olusturur.

        self.file_paths tek dogruluk kaynagidir; goruntu her degisiklikten
        sonra tamamen ondan yeniden ciziliyor, boylece gorunen sira ile
        birlestirme sirasi asla birbirinden sapmaz.
        """
        self.listbox.delete(0, tk.END)
        for p in self.file_paths:
            self.listbox.insert(tk.END, os.path.basename(p))
        if select_indices:
            for idx in select_indices:
                self.listbox.selection_set(idx)
            self.listbox.activate(select_indices[-1])
            self.listbox.see(select_indices[-1])

    # -------------------------------------------------- drag & drop siralama
    #
    # NOT: Listbox'in varsayilan (class) Button-1 / B1-Motion davranisi da
    # fare suruklemesini "secim genisletme" olarak yorumlar ve bizim
    # sira degistirmemizle catisir. Bunu engellemek icin her handler
    # "break" donduruyor.

    def _on_drag_start(self, event):
        index = self.listbox.nearest(event.y)
        if 0 <= index < len(self.file_paths):
            self._drag_start_index = index
            self._refresh_listbox(select_indices=[index])
        else:
            self._drag_start_index = None
        return "break"

    def _on_drag_motion(self, event):
        if self._drag_start_index is None:
            return "break"
        new_index = self.listbox.nearest(event.y)
        new_index = max(0, min(new_index, len(self.file_paths) - 1))
        if new_index != self._drag_start_index:
            path = self.file_paths.pop(self._drag_start_index)
            self.file_paths.insert(new_index, path)
            self._drag_start_index = new_index
            self._refresh_listbox(select_indices=[new_index])
        return "break"

    def _on_drag_release(self, _event):
        self._drag_start_index = None
        return "break"

    # --------------------------------------------------------- merge / save

    def save_as(self):
        if self._merge_busy:
            return
        if not self.file_paths:
            messagebox.showinfo(APP_TITLE, "Once en az bir dosya ekleyin.")
            return

        output_path = filedialog.asksaveasfilename(
            title="PDF'i farkli kaydet",
            defaultextension=".pdf",
            filetypes=PDF_FILETYPES,
            initialfile="birlestirilmis.pdf",
        )
        if not output_path:
            return

        self._set_merge_busy(True)
        thread = threading.Thread(
            target=self._run_merge, args=(list(self.file_paths), output_path), daemon=True
        )
        thread.start()

    def _run_merge(self, paths, output_path):
        def progress_cb(i, total, filename):
            self.root.after(0, self._update_merge_progress, i, total, filename)

        try:
            merge_files(paths, output_path, progress_callback=progress_cb)
        except ConversionError as exc:
            self.root.after(0, self._on_merge_error, str(exc))
            return
        except Exception as exc:  # noqa: BLE001
            self.root.after(0, self._on_merge_error, f"Beklenmeyen hata: {exc}")
            return

        self.root.after(0, self._on_merge_success, output_path)

    def _update_merge_progress(self, i, total, filename):
        self.merge_progress["maximum"] = total
        self.merge_progress["value"] = i
        self.merge_status_var.set(f"Isleniyor ({i}/{total}): {filename}")

    def _on_merge_success(self, output_path):
        self._set_merge_busy(False)
        self.merge_progress["value"] = 0
        self.merge_status_var.set("Tamamlandi.")
        if messagebox.askyesno(
            APP_TITLE, f"PDF olusturuldu:\n{output_path}\n\nDosyayi acmak ister misiniz?"
        ):
            os.startfile(output_path)

    def _on_merge_error(self, message):
        self._set_merge_busy(False)
        self.merge_progress["value"] = 0
        self.merge_status_var.set("Hata olustu.")
        messagebox.showerror(APP_TITLE, message)

    def _set_merge_busy(self, busy):
        self._merge_busy = busy
        self.save_button.config(state=tk.DISABLED if busy else tk.NORMAL)

    def _update_merge_status(self):
        count = len(self.file_paths)
        self.merge_status_var.set(f"{count} dosya listede." if count else "Hazir.")

    # ============================================================ SPLIT TAB

    def _build_split_tab(self, main):
        info = ttk.Label(
            main,
            text="Bir PDF secin; sabit sayfa sayisina gore veya esit parcalara bolun.",
        )
        info.pack(anchor="w", pady=(0, 10))

        file_row = ttk.Frame(main)
        file_row.pack(fill=tk.X, pady=(0, 4))
        self.split_choose_button = ttk.Button(
            file_row, text="PDF Sec...", command=self.split_choose_file
        )
        self.split_choose_button.pack(side=tk.LEFT)

        self.split_file_var = tk.StringVar(value="Henuz dosya secilmedi.")
        ttk.Label(file_row, textvariable=self.split_file_var).pack(side=tk.LEFT, padx=(10, 0))

        ttk.Separator(main, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=10)

        self.split_mode = tk.StringVar(value="pages")

        pages_row = ttk.Frame(main)
        pages_row.pack(fill=tk.X, pady=4)
        ttk.Radiobutton(
            pages_row, text="Sabit sayfa sayisina gore bol:", value="pages", variable=self.split_mode
        ).pack(side=tk.LEFT)
        self.pages_per_file_var = tk.StringVar(value="1")
        ttk.Entry(pages_row, width=6, textvariable=self.pages_per_file_var).pack(side=tk.LEFT, padx=6)
        ttk.Label(pages_row, text="sayfada bir dosya").pack(side=tk.LEFT)

        parts_row = ttk.Frame(main)
        parts_row.pack(fill=tk.X, pady=4)
        ttk.Radiobutton(
            parts_row, text="Esit parcaya bol:", value="parts", variable=self.split_mode
        ).pack(side=tk.LEFT)
        self.num_parts_var = tk.StringVar(value="2")
        ttk.Entry(parts_row, width=6, textvariable=self.num_parts_var).pack(side=tk.LEFT, padx=6)
        ttk.Label(parts_row, text="parcaya").pack(side=tk.LEFT)

        quick_row = ttk.Frame(main)
        quick_row.pack(fill=tk.X, pady=(4, 10))
        ttk.Label(quick_row, text="Hizli:").pack(side=tk.LEFT)
        self.split_quick_buttons = []
        for n in (2, 3, 4):
            btn = ttk.Button(
                quick_row, text=f"{n}'e Böl", command=lambda n=n: self.split_quick(n)
            )
            btn.pack(side=tk.LEFT, padx=4)
            self.split_quick_buttons.append(btn)

        ttk.Separator(main, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=10)

        bottom = ttk.Frame(main)
        bottom.pack(fill=tk.X, pady=(10, 0))

        self.split_status_var = tk.StringVar(value="Hazir.")
        ttk.Label(bottom, textvariable=self.split_status_var).pack(anchor="w")

        self.split_progress = ttk.Progressbar(bottom, orient=tk.HORIZONTAL, mode="determinate")
        self.split_progress.pack(fill=tk.X, pady=(4, 8))

        self.split_button = ttk.Button(
            bottom, text="Bol ve Klasore Kaydet...", command=self.split_run
        )
        self.split_button.pack(fill=tk.X)

        self._set_split_controls_enabled(False)

    # ------------------------------------------------------- split actions

    def split_choose_file(self):
        path = filedialog.askopenfilename(title="Bolunecek PDF'i sec", filetypes=PDF_FILETYPES)
        if not path:
            return
        try:
            page_count = get_page_count(path)
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror(APP_TITLE, f"PDF acilamadi:\n{exc}")
            return

        self.split_source_path = path
        self.split_total_pages = page_count
        self.split_file_var.set(f"{os.path.basename(path)} — {page_count} sayfa")
        self._set_split_controls_enabled(True)
        self.split_status_var.set("Hazir.")

    def split_quick(self, num_parts):
        self.split_mode.set("parts")
        self.num_parts_var.set(str(num_parts))
        self.split_run()

    def split_run(self):
        if self._split_busy:
            return
        if not self.split_source_path:
            messagebox.showinfo(APP_TITLE, "Once bolunecek bir PDF secin.")
            return

        mode = self.split_mode.get()
        pages_per_file = None
        num_parts = None

        if mode == "pages":
            try:
                pages_per_file = int(self.pages_per_file_var.get())
                if pages_per_file < 1:
                    raise ValueError
            except ValueError:
                messagebox.showerror(APP_TITLE, "Sayfa sayisi 1 veya daha buyuk bir tam sayi olmalidir.")
                return
        else:
            try:
                num_parts = int(self.num_parts_var.get())
                if num_parts < 1:
                    raise ValueError
            except ValueError:
                messagebox.showerror(APP_TITLE, "Parca sayisi 1 veya daha buyuk bir tam sayi olmalidir.")
                return

        output_dir = filedialog.askdirectory(title="Cikti klasorunu sec")
        if not output_dir:
            return

        self._set_split_busy(True)
        thread = threading.Thread(
            target=self._run_split,
            args=(self.split_source_path, output_dir, pages_per_file, num_parts),
            daemon=True,
        )
        thread.start()

    def _run_split(self, source_path, output_dir, pages_per_file, num_parts):
        def progress_cb(i, total, filename):
            self.root.after(0, self._update_split_progress, i, total, filename)

        try:
            output_paths = split_pdf(
                source_path,
                output_dir,
                pages_per_file=pages_per_file,
                num_parts=num_parts,
                progress_callback=progress_cb,
            )
        except ConversionError as exc:
            self.root.after(0, self._on_split_error, str(exc))
            return
        except Exception as exc:  # noqa: BLE001
            self.root.after(0, self._on_split_error, f"Beklenmeyen hata: {exc}")
            return

        self.root.after(0, self._on_split_success, output_dir, len(output_paths))

    def _update_split_progress(self, i, total, filename):
        self.split_progress["maximum"] = total
        self.split_progress["value"] = i
        self.split_status_var.set(f"Yaziliyor ({i}/{total}): {filename}")

    def _on_split_success(self, output_dir, file_count):
        self._set_split_busy(False)
        self.split_progress["value"] = 0
        self.split_status_var.set("Tamamlandi.")
        if messagebox.askyesno(
            APP_TITLE,
            f"{file_count} adet PDF olusturuldu:\n{output_dir}\n\nKlasoru acmak ister misiniz?",
        ):
            os.startfile(output_dir)

    def _on_split_error(self, message):
        self._set_split_busy(False)
        self.split_progress["value"] = 0
        self.split_status_var.set("Hata olustu.")
        messagebox.showerror(APP_TITLE, message)

    def _set_split_busy(self, busy):
        self._split_busy = busy
        self._set_split_controls_enabled(not busy)

    def _set_split_controls_enabled(self, enabled):
        state = tk.NORMAL if enabled else tk.DISABLED
        self.split_button.config(state=state)
        for btn in getattr(self, "split_quick_buttons", []):
            btn.config(state=state)


def main():
    root = tk.Tk()
    try:
        style = ttk.Style()
        if "vista" in style.theme_names():
            style.theme_use("vista")
    except tk.TclError:
        pass
    app = PDFAlchemistApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
