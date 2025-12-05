import os
import platform
import tkinter as tk
from tkinter import filedialog, messagebox

from docx2pdf import convert

# tkinterdnd2 for drag & drop (if not downloaded keep it going)
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    DND_AVAILABLE = True
except ImportError:  # if not have tkinterdnd2 js warning
    TkinterDnD = None
    DND_AVAILABLE = False


APP_NAME = "Safe Word to PDF"


def convert_docx_to_pdf(input_path: str, output_path: str):
    """
    all platforms using docx2pdf to convert word to pdf
    """

    try:
        convert(input_path, output_path)
    except Exception as e:

        msg = (
            "An error occurred during conversion. This often happens if "
            "Microsoft Word is not installed on the system or docx2pdf "
            "could not access it.\n\n"
            f"Original error: {e}"
        )
        raise RuntimeError(msg)




class WordToPdfApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title(APP_NAME)
        self.root.geometry("620x360")
        self.root.resizable(False, False)

        # list for added files
        self.files: list[str] = []

        self.create_widgets()

    # ----------------- UI -----------------
    def create_widgets(self):
        title_label = tk.Label(
            self.root,
            text=APP_NAME,
            font=("Segoe UI", 14, "bold")
        )
        title_label.pack(pady=(10, 4))

        info_text = (
            "converts Word (.docx) files to pdf on your computer without sending them to the internet.\n"
            "you can drag and drop a file into the area below or use the ‘Add File’ button."
        )
        info_label = tk.Label(
            self.root,
            text=info_text,
            wraplength=580,
            justify="center"
        )
        info_label.pack(pady=(0, 8))

        # top buttons
        top_frame = tk.Frame(self.root)
        top_frame.pack(pady=(0, 5))

        self.btn_add_files = tk.Button(
            top_frame,
            text="add file (.docx)",
            command=self.add_files,
            width=20
        )
        self.btn_add_files.pack(side=tk.LEFT, padx=5)

        self.btn_clear_files = tk.Button(
            top_frame,
            text="clear list",
            command=self.clear_files,
            width=17
        )
        self.btn_clear_files.pack(side=tk.LEFT, padx=5)

        self.btn_convert = tk.Button(
            top_frame,
            text="convert to PDF",
            command=self.convert_all,
            width=20,
            state=tk.DISABLED
        )
        self.btn_convert.pack(side=tk.LEFT, padx=5)

        # file list + drag & drop area
        list_frame = tk.LabelFrame(
            self.root,
            text="chosen files (drag & drop)",
            padx=5,
            pady=5
        )
        list_frame.pack(padx=10, pady=5, fill="both", expand=True)

        # listbox & scrollbar
        self.file_listbox = tk.Listbox(
            list_frame,
            selectmode=tk.EXTENDED,
            height=10,
            width=80
        )
        self.file_listbox.pack(side=tk.LEFT, fill="both", expand=True)

        scrollbar = tk.Scrollbar(list_frame, orient="vertical")
        scrollbar.config(command=self.file_listbox.yview)
        scrollbar.pack(side=tk.RIGHT, fill="y")
        self.file_listbox.config(yscrollcommand=scrollbar.set)

        # drag & drop activation
        if DND_AVAILABLE:
            self.file_listbox.drop_target_register(DND_FILES)
            self.file_listbox.dnd_bind("<<Drop>>", self.on_drop)
        else:
            # little warning to bottom
            dnd_warn = tk.Label(
                self.root,
                text="for drag & drop you can setup 'tkinterdnd2' packet: pip install tkinterdnd2",
                font=("Segoe UI", 8),
                fg="#666666"
            )
            dnd_warn.pack(pady=(0, 2))

        # status info
        bottom_frame = tk.Frame(self.root)
        bottom_frame.pack(fill="x", pady=(3, 5))

        self.status_label = tk.Label(
            bottom_frame,
            text="ready.",
            anchor="w"
        )
        self.status_label.pack(side=tk.LEFT, padx=10)

        system_label = tk.Label(
            bottom_frame,
            text=f"OS: {platform.system()}",
            font=("Segoe UI", 8)
        )
        system_label.pack(side=tk.RIGHT, padx=10)

    # ----------------- SITS / BUTTONS -----------------
    def add_files(self):
        file_paths = filedialog.askopenfilenames(
            title="select Word file",
            filetypes=[("Word file", "*.docx")]
        )
        if not file_paths:
            return

        added = 0
        for path in file_paths:
            if path not in self.files and path.lower().endswith(".docx"):
                self.files.append(path)
                self.file_listbox.insert(tk.END, path)
                added += 1

        if added > 0:
            self.status_label.config(text=f"{added} file added.")
            self.btn_convert.config(state=tk.NORMAL)
        else:
            self.status_label.config(text="no new file has been added.")

    def clear_files(self):
        self.files.clear()
        self.file_listbox.delete(0, tk.END)
        self.btn_convert.config(state=tk.DISABLED)
        self.status_label.config(text="list cleared.")

    def on_drop(self, event):
        """
        files came with drag & drop (tkinterdnd2).
        might be more than 1 file.
        """
        raw_data = event.data
        # to properly parse multiple files:
        dropped_files = self.root.splitlist(raw_data)

        added = 0
        for path in dropped_files:
            path = path.strip()
            if path and path.lower().endswith(".docx") and path not in self.files:
                self.files.append(path)
                self.file_listbox.insert(tk.END, path)
                added += 1

        if added > 0:
            self.status_label.config(text=f"file {added} with drag & drop.")
            self.btn_convert.config(state=tk.NORMAL)
        else:
            self.status_label.config(text="no valid .docx file was found.")

    def convert_all(self):
        if not self.files:
            messagebox.showwarning("warning", "please add at least one Word file.")
            return

        # ask output directory
        output_dir = filedialog.askdirectory(
            title="select the folder where PDF files will be saved"
        )
        if not output_dir:
            return

        total = len(self.files)
        success = 0
        errors: list[str] = []

        self.status_label.config(text="converting has started...")
        self.root.update_idletasks()

        for index, input_path in enumerate(self.files, start=1):
            base_name = os.path.splitext(os.path.basename(input_path))[0]
            output_path = os.path.join(output_dir, base_name + ".pdf")

            # if outpath none skio
            if not output_path:
                errors.append(f"{input_path} -> outpath invalid.")
                continue

            try:
                convert_docx_to_pdf(input_path, output_path)
                success += 1
                self.status_label.config(
                    text=f"Converting: {index}/{total} ✓ {base_name}.pdf"
                )
            except RuntimeError as e:

                errors.append(f"{input_path} -> {e}")
                self.status_label.config(
                    text=f"error: {base_name}.docx (processing...)"
                )
            except Exception as e:

                errors.append(f"{input_path} -> {e}")
                self.status_label.config(
                    text=f"error: {base_name}.docx (processing...)"
                )

            self.root.update_idletasks()

        # final message
        if errors:
            message = (
                f"{total} files {success} successfull.\n\n"
                f"files with errors:\n- " + "\n- ".join(errors[:5])
            )
            if len(errors) > 5:
                message += f"\n\ntotal error: {len(errors)}"
            messagebox.showwarning("finished (some errors happened)", message)
        else:
            messagebox.showinfo(
                "finished",
                f"all {total} files successfully converted to PDF.\n\nDirectory:\n{output_dir}"
            )

        self.status_label.config(text="Converting finished.")


def main():
    # if drag & drop TkinterDnD.Tk, if not normal tk.Tk
    if DND_AVAILABLE:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()

    app = WordToPdfApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
