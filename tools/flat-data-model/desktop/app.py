import base64
import json
import sys
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

TOOL_ROOT = Path(__file__).resolve().parents[1]
PYTHON_DIR = TOOL_ROOT / "python"
if PYTHON_DIR.is_dir():
    sys.path.insert(0, str(PYTHON_DIR))

from flat_data_model_processor import process_workbook


class FlatDataModelApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Flat Data Model Creator")
        self.root.minsize(620, 280)
        self.input_path = tk.StringVar()
        self.status = tk.StringVar(value="Select an Excel workbook to begin.")

        frame = ttk.Frame(root, padding=20)
        frame.grid(sticky="nsew")
        root.columnconfigure(0, weight=1)
        root.rowconfigure(0, weight=1)
        frame.columnconfigure(1, weight=1)

        ttk.Label(frame, text="Flat Data Model Creator", font=("Segoe UI", 16, "bold")).grid(
            row=0, column=0, columnspan=3, sticky="w", pady=(0, 8)
        )
        ttk.Label(
            frame,
            text="Process an Excel workbook locally into raw and exploded CSV files.",
            wraplength=560,
        ).grid(row=1, column=0, columnspan=3, sticky="w", pady=(0, 20))
        ttk.Label(frame, text="Excel workbook (.xlsx)").grid(
            row=2, column=0, columnspan=3, sticky="w"
        )
        ttk.Entry(frame, textvariable=self.input_path, state="readonly").grid(
            row=3, column=0, columnspan=2, sticky="ew", pady=(6, 14), padx=(0, 8)
        )
        ttk.Button(frame, text="Browse...", command=self.select_input).grid(
            row=3, column=2, sticky="ew", pady=(6, 14)
        )
        self.process_button = ttk.Button(
            frame, text="Create ZIP", command=self.process_workbook
        )
        self.process_button.grid(row=4, column=0, sticky="w")
        ttk.Label(frame, textvariable=self.status, wraplength=560).grid(
            row=5, column=0, columnspan=3, sticky="w", pady=(14, 0)
        )

    def select_input(self):
        selected = filedialog.askopenfilename(
            title="Select an Excel workbook",
            filetypes=[("Excel workbooks", "*.xlsx"), ("All files", "*.*")],
        )
        if selected:
            self.input_path.set(selected)
            self.status.set("Workbook selected. Choose Create ZIP to process it.")

    def process_workbook(self):
        source = Path(self.input_path.get())
        if not source.is_file():
            messagebox.showerror("No workbook selected", "Select an Excel workbook first.")
            return

        destination = filedialog.asksaveasfilename(
            title="Save the generated ZIP",
            initialdir=str(source.parent),
            initialfile=f"{source.stem}_flat_data_model.zip",
            defaultextension=".zip",
            filetypes=[("ZIP archive", "*.zip")],
        )
        if not destination:
            return

        output_path = Path(destination)
        if output_path.suffix.lower() != ".zip":
            output_path = output_path.with_suffix(".zip")

        self.process_button.state(["disabled"])
        self.root.configure(cursor="watch")
        self.status.set("Processing workbook...")
        self.root.update_idletasks()
        try:
            result = json.loads(process_workbook(source, output_path.stem))
            if not result["count"]:
                raise ValueError("No valid records were found in the workbook.")

            archive = base64.b64decode(result["zip_base64"], validate=True)
            output_path.write_bytes(archive)
            self.status.set(
                f"Created {output_path} — {result['count']:,} raw records and "
                f"{result['count_exploded']:,} exploded records."
            )
            messagebox.showinfo(
                "Processing complete",
                f"ZIP saved to:\n{output_path}\n\n"
                f"Raw records: {result['count']:,}\n"
                f"Exploded records: {result['count_exploded']:,}",
            )
        except Exception as error:
            self.status.set(f"Processing failed: {error}")
            messagebox.showerror("Processing failed", str(error))
        finally:
            self.root.configure(cursor="")
            self.process_button.state(["!disabled"])


def run_app():
    root = tk.Tk()
    FlatDataModelApp(root)
    root.mainloop()
