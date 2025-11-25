import os
import re
import openpyxl
from docx import Document
import ttkbootstrap as ttk
from ttkbootstrap.constants import *
from tkinter import filedialog, messagebox, IntVar


class WizardApp:
    def __init__(self, root):
        self.root = root
        self.root.title("🧙 Word Document Wizard")
        self.root.geometry("520x400")  # Increased height for new step
        self.style = ttk.Style("flatly")

        self.step = 0
        self.excel_path = ""
        self.template_path = ""
        self.output_dir = ""
        self.row_limit = None  # To store the row limit
        self.total_rows = 0  # To store total available rows

        self.container = ttk.Frame(self.root, padding=20)
        self.container.pack(fill=BOTH, expand=True)

        self.status_label = ttk.Label(self.root, text="", anchor=CENTER)
        self.status_label.pack(side=BOTTOM, pady=10)

        self.steps = [
            self.step_select_excel,
            self.step_select_template,
            self.step_select_output,
            self.step_select_rows,  # New step added here
            self.step_generate_docs,
            self.step_finish
        ]

        self.show_step()

    def clear_container(self):
        for widget in self.container.winfo_children():
            widget.destroy()

    def show_step(self):
        self.clear_container()
        self.steps[self.step]()

    def next_step(self):
        self.step += 1
        self.show_step()

    def step_select_excel(self):
        ttk.Label(self.container, text="Step 1: Select Excel File",
                  font=("Segoe UI", 14)).pack(pady=10)
        ttk.Label(
            self.container, text="Choose the Excel file that contains the data.").pack(pady=5)
        ttk.Button(self.container, text="Browse Excel File",
                   bootstyle=PRIMARY, command=self.select_excel).pack(pady=15)

    def select_excel(self):
        path = filedialog.askopenfilename(
            filetypes=[("Excel Files", "*.xlsx *.xls")])
        if path:
            self.excel_path = path
            self.status_label.config(text="✅ Excel file selected")
            self.next_step()

    def step_select_template(self):
        ttk.Label(self.container, text="Step 2: Select Word Template",
                  font=("Segoe UI", 14)).pack(pady=10)
        ttk.Label(
            self.container, text="Choose the Word template with placeholders like <<Name>>.").pack(pady=5)
        ttk.Button(self.container, text="Browse Word Template",
                   bootstyle=PRIMARY, command=self.select_template).pack(pady=15)

    def select_template(self):
        path = filedialog.askopenfilename(filetypes=[("Word Files", "*.docx")])
        if path:
            self.template_path = path
            self.status_label.config(text="✅ Word template selected")
            self.next_step()

    def step_select_output(self):
        ttk.Label(self.container, text="Step 3: Select Output Folder",
                  font=("Segoe UI", 14)).pack(pady=10)
        ttk.Label(
            self.container, text="Choose the folder to save the generated Word files.").pack(pady=5)
        ttk.Button(self.container, text="Choose Folder",
                   bootstyle=PRIMARY, command=self.select_output).pack(pady=15)

    def select_output(self):
        path = filedialog.askdirectory()
        if path:
            self.output_dir = path
            self.status_label.config(text="✅ Output folder selected")
            self.next_step()

    def step_select_rows(self):
        ttk.Label(self.container, text="Step 4: Select Number of Rows",
                  font=("Segoe UI", 14)).pack(pady=10)

        # Get total rows from Excel file to show to user
        try:
            wb = openpyxl.load_workbook(self.excel_path)
            sheet = wb.active
            self.total_rows = sheet.max_row - 1  # Subtract header row
            wb.close()
        except Exception as e:
            messagebox.showerror(
                "Error", f"Could not read Excel file: {str(e)}")
            self.step -= 1  # Go back to previous step
            self.show_step()
            return

        ttk.Label(
            self.container, text=f"Excel file contains {self.total_rows} rows of data.").pack(pady=5)
        ttk.Label(self.container,
                  text="How many rows do you want to process?").pack(pady=5)

        # Frame for radio buttons
        radio_frame = ttk.Frame(self.container)
        radio_frame.pack(pady=10)

        self.row_option = IntVar(value=1)  # 1=All rows, 2=Custom number

        ttk.Radiobutton(
            radio_frame,
            text=f"Process all {self.total_rows} rows",
            variable=self.row_option,
            value=1
        ).pack(anchor=W, pady=5)

        ttk.Radiobutton(
            radio_frame,
            text="Process specific number of rows:",
            variable=self.row_option,
            value=2
        ).pack(anchor=W, pady=5)

      # Add padding frame between radio button and entry
        padding_frame = ttk.Frame(radio_frame)
        padding_frame.pack(pady=(0, 10))  # 0 top padding, 10 bottom padding

        # Entry for custom number
        self.row_entry = ttk.Entry(radio_frame, width=10)
        self.row_entry.pack(side=LEFT, padx=5)
        self.row_entry.insert(0, "10")  # Default value

        ttk.Button(self.container, text="Continue", bootstyle=PRIMARY,
                   command=self.save_row_selection).pack(pady=15)

    def save_row_selection(self):
        if self.row_option.get() == 2:  # Custom number selected
            try:
                limit = int(self.row_entry.get())
                if limit <= 0:
                    raise ValueError("Number must be positive")
                if limit > self.total_rows:
                    messagebox.showwarning("Warning",
                                           f"Excel only has {self.total_rows} rows. Using {self.total_rows} instead.")
                    limit = self.total_rows
                self.row_limit = limit
            except ValueError as e:
                messagebox.showerror("Error", f"Invalid number: {str(e)}")
                return
        else:
            self.row_limit = None  # Process all rows

        self.status_label.config(
            text=f"✅ Will process {self.row_limit if self.row_limit else self.total_rows} rows")
        self.next_step()

    def extract_placeholders(self, doc):
        pattern = re.compile(r"<<(.*?)>>")
        placeholders = set()
        for para in doc.paragraphs:
            matches = pattern.findall(para.text)
            placeholders.update(matches)
        return placeholders

    # def replace_placeholders(self, doc, data):
    #     for para in doc.paragraphs:
    #         for key, value in data.items():
    #             placeholder = f"<<{key}>>"
    #             if placeholder in para.text:
    #                 inline = para.text.replace(placeholder, str(value))
    #                 para.clear()
    #                 para.add_run(inline)
    #     return doc

    def replace_placeholders(self, doc, data):
        # Compile all placeholders pattern once
        pattern = re.compile(r'<<(.*?)>>')

        for para in doc.paragraphs:
            # Skip paragraphs without placeholders
            if not pattern.search(para.text):
                continue

            # Store original runs information
            original_runs = [{
                'text': run.text,
                'bold': run.bold,
                'italic': run.italic,
                'underline': run.underline,
                'font': run.font
            } for run in para.runs]

            # Combine all run texts to handle placeholders spanning runs
            full_text = ''.join(run['text'] for run in original_runs)

            # Find all placeholders and their positions
            matches = list(pattern.finditer(full_text))
            if not matches:
                continue

            # Rebuild the paragraph with replacements
            para.clear()
            last_pos = 0

            for match in matches:
                start, end = match.span()
                key = match.group(1)

                # Add text before placeholder
                if start > last_pos:
                    self._add_text_with_formatting(
                        para, full_text[last_pos:start], original_runs, last_pos)

                # Add replacement text with original formatting
                if key in data:
                    # replacement = str(data[key])
                    replacement = '' if data[key] is None else str(data[key])
                    # Use formatting from the start of the placeholder
                    replacement = re.sub(r'\s+', ' ', replacement)
                    self._add_text_with_formatting(
                        para, replacement, original_runs, start)
                else:
                    # Keep placeholder if no data
                    self._add_text_with_formatting(
                        para, match.group(), original_runs, start)

                last_pos = end

            # Add remaining text after last placeholder
            if last_pos < len(full_text):
                self._add_text_with_formatting(
                    para, full_text[last_pos:], original_runs, last_pos)

        return doc

    def _add_text_with_formatting(self, para, text, original_runs, position):
        """Helper method to add text with original formatting"""
        if not text:
            return

        # Find which original run this position corresponds to
        run_index = 0
        run_pos = 0
        for i, run in enumerate(original_runs):
            if position < run_pos + len(run['text']):
                run_index = i
                break
            run_pos += len(run['text'])

        # Get the formatting from the original run
        formatting = original_runs[run_index]

        # Add the new run with original formatting
        new_run = para.add_run(text)
        new_run.bold = formatting['bold']
        new_run.italic = formatting['italic']
        new_run.underline = formatting['underline']
        if formatting['font']:
            new_run.font.name = formatting['font'].name
            new_run.font.size = formatting['font'].size

    def step_generate_docs(self):
        ttk.Label(self.container, text="Step 5: Generate Word Documents",
                  font=("Segoe UI", 14)).pack(pady=10)
        ttk.Label(
            self.container, text=f"Ready to generate documents from {self.row_limit if self.row_limit else self.total_rows} rows.").pack(pady=5)
        ttk.Button(self.container, text="Generate Now", bootstyle=SUCCESS,
                   command=self.generate_documents).pack(pady=15)

    def generate_documents(self):
        try:
            wb = openpyxl.load_workbook(self.excel_path)
            sheet = wb.active
            headers = [cell.value for cell in sheet[1]]

            template_doc = Document(self.template_path)
            placeholders = self.extract_placeholders(template_doc)

            # Determine how many rows to process
            max_rows = self.row_limit if self.row_limit else (
                sheet.max_row - 1)
            processed = 0

            for i, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=1):
                if processed >= max_rows:
                    break

                row_data = dict(zip(headers, row))
                matching_data = {k: row_data[k]
                                 for k in placeholders if k in row_data}

                doc = Document(self.template_path)
                doc = self.replace_placeholders(doc, matching_data)

                filename = f"{matching_data.get('Lastname', 'Document')}_{matching_data.get('Firstname', '')}.docx".replace(
                    " ", "_")
                doc.save(os.path.join(self.output_dir, filename))
                processed += 1

                # Update status periodically
                if processed % 10 == 0 or processed == max_rows:
                    self.status_label.config(
                        text=f"⏳ Processed {processed} of {max_rows} documents...")
                    self.root.update()  # Update the UI

            wb.close()
            self.status_label.config(text=f"✅ Created {processed} documents")
            self.next_step()

        except Exception as e:
            messagebox.showerror("Error", str(e))
            self.status_label.config(text="❌ Something went wrong")

    def step_finish(self):
        ttk.Label(self.container, text="🎉 Done!",
                  font=("Segoe UI", 16)).pack(pady=10)
        ttk.Label(self.container, text="Your documents were created successfully.",
                  bootstyle=SUCCESS).pack(pady=5)
        ttk.Button(self.container, text="Close", bootstyle=SECONDARY,
                   command=self.root.quit).pack(pady=15)


# Run the wizard
if __name__ == "__main__":
    root = ttk.Window(title="Word Wizard", themename="flatly")
    WizardApp(root)
    root.mainloop()
