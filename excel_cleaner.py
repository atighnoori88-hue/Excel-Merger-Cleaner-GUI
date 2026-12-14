import os
from tkinter import filedialog, messagebox
import customtkinter as ctk
import pandas as pd

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")


class ExcelCleanerApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("Excel Merger & Cleaner")
        self.geometry("540x430")
        self.resizable(False, False)
        self.selected_files = []

        self.label_title = ctk.CTkLabel(
            self,
            text="Excel Merger & Data Cleaner",
            font=("Segoe UI", 22, "bold"),
        )
        self.label_title.pack(pady=(25, 5))

        self.label_subtitle = ctk.CTkLabel(
            self,
            text="Combine spreadsheets, drop duplicates, and clean text in one go",
            font=("Segoe UI", 12),
            text_color="#A0A0A0",
        )
        self.label_subtitle.pack(pady=(0, 20))

        self.btn_select = ctk.CTkButton(
            self,
            text="1. Select Excel Files (.xlsx / .xls)",
            font=("Segoe UI", 14, "bold"),
            height=42,
            width=300,
            command=self.select_files,
        )
        self.btn_select.pack(pady=10)

        self.label_status = ctk.CTkLabel(
            self,
            text="No files selected yet",
            font=("Segoe UI", 12),
            text_color="#FFA500",
        )
        self.label_status.pack(pady=(5, 15))

        self.trim_var = ctk.BooleanVar(value=True)
        self.chk_trim = ctk.CTkCheckBox(
            self,
            text="Strip extra whitespace from text cells",
            variable=self.trim_var,
            font=("Segoe UI", 12),
        )
        self.chk_trim.pack(pady=10)

        self.btn_process = ctk.CTkButton(
            self,
            text="2. Clean, Merge & Export",
            font=("Segoe UI", 14, "bold"),
            fg_color="#28a745",
            hover_color="#218838",
            height=45,
            width=300,
            state="disabled",
            command=self.process_files,
        )
        self.btn_process.pack(pady=20)

    def select_files(self):
        files = filedialog.askopenfilenames(
            title="Choose Excel Files",
            filetypes=[("Excel Files", "*.xlsx *.xls")],
        )
        if files:
            self.selected_files = list(files)
            self.label_status.configure(
                text=f"{len(self.selected_files)} file(s) loaded",
                text_color="#00FF7F",
            )
            self.btn_process.configure(state="normal")

    def process_files(self):
        try:
            frames = [pd.read_excel(path) for path in self.selected_files]
            if not frames:
                return

            df = pd.concat(frames, ignore_index=True)
            initial_count = len(df)

            df.dropna(how="all", inplace=True)

            if self.trim_var.get():
                for col in df.select_dtypes(include=["object"]).columns:
                    df[col] = df[col].apply(
                        lambda val: val.strip() if isinstance(val, str) else val
                    )

            df.drop_duplicates(inplace=True)
            final_count = len(df)
            removed_count = initial_count - final_count

            save_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel File", "*.xlsx")],
                initialfile="cleaned_output.xlsx",
                title="Save Output File",
            )

            if save_path:
                df.to_excel(save_path, index=False)
                messagebox.showinfo(
                    "Done",
                    f"Saved successfully!\n\n"
                    f"Files merged: {len(self.selected_files)}\n"
                    f"Initial rows: {initial_count}\n"
                    f"Rows removed: {removed_count}\n"
                    f"Clean rows saved: {final_count}",
                )

        except Exception as err:
            messagebox.showerror("Error", f"Something went wrong:\n{err}")


if __name__ == "__main__":
    app = ExcelCleanerApp()
    app.mainloop()