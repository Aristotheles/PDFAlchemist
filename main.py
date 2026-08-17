"""PDF Birlestirici - JPG, PNG, PDF, TXT, DOC, DOCX dosyalarini
tek bir PDF'de birlestiren masaustu uygulamasi."""

import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from converter import ConversionError, SUPPORTED_EXTS, merge_files

APP_TITLE = "PDFAlchemist"

FILETYPES = [
    ("Desteklenen dosyalar", "*.pdf *.jpg *.jpeg *.png *.bmp *.gif *.tiff *.webp *.txt *.doc *.docx"),
    ("PDF dosyalari", "*.pdf"),
    ("Resim dosyalari", "*.jpg *.jpeg *.png *.bmp *.gif *.tiff *.webp"),
    ("Metin dosyalari", "*.txt"),
    ("Word dosyalari", "*.doc *.docx"),
    ("Tum dosyalar", "*.*"),
]


class PDFMergeApp:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("720x520")
        self.root.minsize(560, 420)

        self.file_paths = []
        self._drag_start_index = None
        self._busy = False

        self._build_ui()

    # ------------------------------------------------------------------ UI

    def _build_ui(self):
        main = ttk.Frame(self.root, padding=10)
        main.pack(fill=tk.BOTH, expand=True)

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

        self.status_var = tk.StringVar(value="Hazir.")
        self.status_label = ttk.Label(bottom, textvariable=self.status_var)
        self.status_label.pack(anchor="w")

        self.progress = ttk.Progressbar(bottom, orient=tk.HORIZONTAL, mode="determinate")
        self.progress.pack(fill=tk.X, pady=(4, 8))

        self.save_button = ttk.Button(
            bottom, text="Birlestir ve Farkli Kaydet...", command=self.save_as
        )
        self.save_button.pack(fill=tk.X)

    # ------------------------------------------------------------- actions

    def add_files(self):
        paths = filedialog.askopenfilenames(title="Dosya sec", filetypes=FILETYPES)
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
        self._update_status()

    def remove_selected(self):
        selected = list(self.listbox.curselection())
        if not selected:
            return
        for idx in reversed(selected):
            del self.file_paths[idx]
        self._refresh_listbox()
        self._update_status()

    def clear_list(self):
        if not self.file_paths:
            return
        if messagebox.askyesno(APP_TITLE, "Listedeki tum dosyalar kaldirilsin mi?"):
            self.file_paths.clear()
            self._refresh_listbox()
            self._update_status()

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

    # --------------------------------------------------------------- save

    def save_as(self):
        if self._busy:
            return
        if not self.file_paths:
            messagebox.showinfo(APP_TITLE, "Once en az bir dosya ekleyin.")
            return

        output_path = filedialog.asksaveasfilename(
            title="PDF'i farkli kaydet",
            defaultextension=".pdf",
            filetypes=[("PDF dosyasi", "*.pdf")],
            initialfile="birlestirilmis.pdf",
        )
        if not output_path:
            return

        self._set_busy(True)
        thread = threading.Thread(
            target=self._run_merge, args=(list(self.file_paths), output_path), daemon=True
        )
        thread.start()

    def _run_merge(self, paths, output_path):
        def progress_cb(i, total, filename):
            self.root.after(0, self._update_progress, i, total, filename)

        try:
            merge_files(paths, output_path, progress_callback=progress_cb)
        except ConversionError as exc:
            self.root.after(0, self._on_merge_error, str(exc))
            return
        except Exception as exc:  # noqa: BLE001
            self.root.after(0, self._on_merge_error, f"Beklenmeyen hata: {exc}")
            return

        self.root.after(0, self._on_merge_success, output_path)

    def _update_progress(self, i, total, filename):
        self.progress["maximum"] = total
        self.progress["value"] = i
        self.status_var.set(f"Isleniyor ({i}/{total}): {filename}")

    def _on_merge_success(self, output_path):
        self._set_busy(False)
        self.progress["value"] = 0
        self.status_var.set("Tamamlandi.")
        if messagebox.askyesno(
            APP_TITLE, f"PDF olusturuldu:\n{output_path}\n\nDosyayi acmak ister misiniz?"
        ):
            os.startfile(output_path)

    def _on_merge_error(self, message):
        self._set_busy(False)
        self.progress["value"] = 0
        self.status_var.set("Hata olustu.")
        messagebox.showerror(APP_TITLE, message)

    def _set_busy(self, busy):
        self._busy = busy
        state = tk.DISABLED if busy else tk.NORMAL
        self.save_button.config(state=state)

    def _update_status(self):
        count = len(self.file_paths)
        self.status_var.set(f"{count} dosya listede." if count else "Hazir.")


def main():
    root = tk.Tk()
    try:
        style = ttk.Style()
        if "vista" in style.theme_names():
            style.theme_use("vista")
    except tk.TclError:
        pass
    app = PDFMergeApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
