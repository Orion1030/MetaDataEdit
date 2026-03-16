"""
Document Metadata Editor with GUI
Edit metadata for PDF, DOC, and DOCX files based on a filename pattern.
"""

import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from datetime import datetime
from pathlib import Path
import fnmatch
import threading

# Supported extensions (lowercase)
SUPPORTED_EXTENSIONS = (".pdf", ".doc", ".docx")

try:
    from pikepdf import Pdf, Name
except ImportError:
    print("pikepdf not installed. Run: pip install pikepdf")
    raise

try:
    from docx import Document as DocxDocument
except ImportError:
    DocxDocument = None

try:
    import olefile
except ImportError:
    olefile = None

try:
    import win32com.client
except ImportError:
    win32com = None


class PlaceholderEntry(ttk.Entry):
    """Entry widget with placeholder text support."""
    
    def __init__(self, master=None, placeholder="", textvariable=None, **kwargs):
        self.placeholder = placeholder
        self.placeholder_color = "gray"
        self.default_color = "black"
        self._textvariable = textvariable
        
        super().__init__(master, textvariable=textvariable, **kwargs)
        
        self.bind("<FocusIn>", self._on_focus_in)
        self.bind("<FocusOut>", self._on_focus_out)
        
        self._showing_placeholder = False
        self._show_placeholder()
    
    def _show_placeholder(self):
        if not self._textvariable.get():
            self._showing_placeholder = True
            self._textvariable.set(self.placeholder)
            self.configure(foreground=self.placeholder_color)
    
    def _on_focus_in(self, event):
        if self._showing_placeholder:
            self._textvariable.set("")
            self.configure(foreground=self.default_color)
            self._showing_placeholder = False
    
    def _on_focus_out(self, event):
        if not self._textvariable.get():
            self._show_placeholder()
    
    def get_value(self):
        """Get the actual value (empty string if showing placeholder)."""
        if self._showing_placeholder:
            return ""
        return self._textvariable.get()


class PDFMetadataEditor:
    def __init__(self, root):
        self.root = root
        self.root.title("Document Metadata Editor (PDF, DOC, DOCX)")
        self.root.geometry("900x700")
        self.root.minsize(800, 600)
        
        self.metadata_entries = {}
        self.setup_ui()
    
    def setup_ui(self):
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky="nsew")
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        
        # Directory selection
        dir_frame = ttk.LabelFrame(main_frame, text="File Selection", padding="5")
        dir_frame.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        dir_frame.columnconfigure(1, weight=1)
        
        ttk.Label(dir_frame, text="Base Directory:").grid(row=0, column=0, sticky="w", padx=(0, 5))
        self.dir_var = tk.StringVar()
        self.dir_entry = PlaceholderEntry(dir_frame, placeholder="C:\\path\\to\\documents\\folder", textvariable=self.dir_var)
        self.dir_entry.grid(row=0, column=1, sticky="ew", padx=(0, 5))
        ttk.Button(dir_frame, text="Browse...", command=self.browse_directory).grid(row=0, column=2)
        
        ttk.Label(dir_frame, text="File Pattern:").grid(row=1, column=0, sticky="w", padx=(0, 5), pady=(5, 0))
        self.pattern_var = tk.StringVar()
        self.pattern_entry = PlaceholderEntry(dir_frame, placeholder="*.pdf, *.doc, *.docx", textvariable=self.pattern_var)
        self.pattern_entry.grid(row=1, column=1, sticky="ew", padx=(0, 5), pady=(5, 0))
        ttk.Label(dir_frame, text="(e.g., *.pdf, *.docx, *.*)").grid(row=1, column=2, sticky="w", pady=(5, 0))
        
        self.recursive_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(dir_frame, text="Search subdirectories", variable=self.recursive_var).grid(row=2, column=1, sticky="w", pady=(5, 0))
        ttk.Label(dir_frame, text="Supported: PDF, DOC, DOCX (.doc requires Microsoft Word on Windows)", 
                  foreground="gray", font=("", 8)).grid(row=3, column=0, columnspan=3, sticky="w", pady=(2, 0))
        
        # Metadata fields
        meta_frame = ttk.LabelFrame(main_frame, text="Metadata (leave empty to keep original)", padding="5")
        meta_frame.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        meta_frame.columnconfigure(1, weight=1)
        meta_frame.columnconfigure(3, weight=1)
        
        self.metadata_vars = {}
        metadata_fields = [
            ("Title", "title", "Document Title"),
            ("Author", "author", "John Doe"),
            ("Subject", "subject", "Brief description"),
            ("Keywords", "keywords", "keyword1, keyword2, keyword3"),
            ("Creator", "creator", "Application Name"),
            ("Producer", "producer", "PDF Producer"),
            ("Creation Date", "creation_date", "2025-08-01 16:37:20"),
            ("Modification Date", "mod_date", "2025-08-01 16:37:20"),
        ]
        
        for i, (label, key, placeholder) in enumerate(metadata_fields):
            row = i // 2
            col_offset = (i % 2) * 2
            
            ttk.Label(meta_frame, text=f"{label}:").grid(row=row, column=col_offset, sticky="w", padx=(0 if col_offset == 0 else 15, 5), pady=2)
            self.metadata_vars[key] = tk.StringVar()
            entry = PlaceholderEntry(meta_frame, placeholder=placeholder, textvariable=self.metadata_vars[key])
            entry.grid(row=row, column=col_offset + 1, sticky="ew", pady=2)
            self.metadata_entries[key] = entry
        
        # Date format hint
        ttk.Label(meta_frame, text="Date format: YYYY-MM-DD HH:MM:SS or YYYY-MM-DD (uses local timezone)", 
                  foreground="gray").grid(row=4, column=0, columnspan=4, sticky="w", pady=(5, 0))
        
        # Buttons
        btn_frame = ttk.Frame(main_frame)
        btn_frame.grid(row=2, column=0, sticky="ew", pady=(0, 10))
        
        ttk.Button(btn_frame, text="Preview Files", command=self.preview_files).pack(side="left", padx=(0, 5))
        ttk.Button(btn_frame, text="Update Metadata", command=self.update_metadata).pack(side="left", padx=(0, 5))
        ttk.Button(btn_frame, text="Clear Results", command=self.clear_results).pack(side="left")
        
        self.progress_var = tk.StringVar(value="Ready")
        ttk.Label(btn_frame, textvariable=self.progress_var).pack(side="right")
        
        # Results table
        results_frame = ttk.LabelFrame(main_frame, text="Results", padding="5")
        results_frame.grid(row=3, column=0, sticky="nsew")
        main_frame.rowconfigure(3, weight=1)
        results_frame.columnconfigure(0, weight=1)
        results_frame.rowconfigure(0, weight=1)
        
        columns = ("filename", "path", "status", "note")
        self.tree = ttk.Treeview(results_frame, columns=columns, show="headings")
        
        self.tree.heading("filename", text="File Name")
        self.tree.heading("path", text="Path")
        self.tree.heading("status", text="Status")
        self.tree.heading("note", text="Note")
        
        # Column widths: total > typical window so horizontal scrollbar activates
        self.tree.column("filename", width=220, minwidth=80)
        self.tree.column("path", width=400, minwidth=120)
        self.tree.column("status", width=90, minwidth=60)
        self.tree.column("note", width=350, minwidth=100)
        
        scrollbar_y = ttk.Scrollbar(results_frame, orient="vertical", command=self.tree.yview)
        scrollbar_x = ttk.Scrollbar(results_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=scrollbar_y.set, xscrollcommand=scrollbar_x.set)
        
        # Grid: tree and vertical scrollbar on row 0; horizontal scrollbar on row 1
        self.tree.grid(row=0, column=0, sticky="nsew")
        scrollbar_y.grid(row=0, column=1, sticky="ns")
        scrollbar_x.grid(row=1, column=0, sticky="ew")
        results_frame.rowconfigure(1, weight=0)
        
        # Refresh horizontal scrollbar when tree or frame is resized
        def _update_hscroll(*_):
            scrollbar_x.set(*self.tree.xview())
        self.tree.bind("<Configure>", _update_hscroll)
        results_frame.bind("<Configure>", _update_hscroll)
    
    def browse_directory(self):
        directory = filedialog.askdirectory()
        if directory:
            self.dir_entry._showing_placeholder = False
            self.dir_entry.configure(foreground=self.dir_entry.default_color)
            self.dir_var.set(directory)
    
    def find_matching_files(self):
        base_dir = self.dir_entry.get_value()
        pattern = self.pattern_entry.get_value()
        recursive = self.recursive_var.get()
        
        if not base_dir or not os.path.isdir(base_dir):
            messagebox.showerror("Error", "Please select a valid directory")
            return []
        
        if not pattern:
            pattern = "*.pdf"
        
        # Split pattern by comma for multiple patterns (e.g. "*.pdf, *.docx")
        patterns = [p.strip() for p in pattern.split(",") if p.strip()]
        if not patterns:
            patterns = ["*.pdf"]
        
        matching_files = []
        
        def matches_any(fname):
            lower = fname.lower()
            if not any(lower.endswith(ext) for ext in SUPPORTED_EXTENSIONS):
                return False
            return any(fnmatch.fnmatch(lower, p.lower()) for p in patterns)
        
        if recursive:
            for root, dirs, files in os.walk(base_dir):
                for filename in files:
                    if matches_any(filename):
                        matching_files.append(os.path.join(root, filename))
        else:
            for filename in os.listdir(base_dir):
                filepath = os.path.join(base_dir, filename)
                if os.path.isfile(filepath) and matches_any(filename):
                    matching_files.append(filepath)
        
        return matching_files
    
    def preview_files(self):
        self.clear_results()
        files = self.find_matching_files()
        
        if not files:
            messagebox.showinfo("Preview", "No matching files found")
            return
        
        for filepath in files:
            filename = os.path.basename(filepath)
            directory = os.path.dirname(filepath)
            self.tree.insert("", "end", values=(filename, directory, "Pending", ""))
        
        self.progress_var.set(f"Found {len(files)} file(s)")
    
    def clear_results(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.progress_var.set("Ready")
    
    def format_pdf_date(self, date_str):
        """Convert date string to PDF date format: D:YYYYMMDDHHmmSS+HH'mm'"""
        if not date_str:
            return None
        
        try:
            # Try parsing different date formats
            for fmt in ["%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%Y/%m/%d %H:%M:%S", "%Y/%m/%d"]:
                try:
                    dt = datetime.strptime(date_str, fmt)
                    # Get local timezone offset
                    local_tz = dt.astimezone().tzinfo
                    offset = datetime.now(local_tz).strftime('%z')  # e.g., +0530 or -0800
                    # Format offset as +HH'mm' or -HH'mm'
                    tz_formatted = f"{offset[:3]}'{offset[3:]}'"
                    return f"D:{dt.strftime('%Y%m%d%H%M%S')}{tz_formatted}"
                except ValueError:
                    continue
            return None
        except Exception:
            return None
    
    def _parse_date(self, date_str):
        """Parse date string to datetime (for DOCX). Returns None if invalid."""
        if not date_str or not date_str.strip():
            return None
        for fmt in ["%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%Y/%m/%d %H:%M:%S", "%Y/%m/%d"]:
            try:
                return datetime.strptime(date_str.strip(), fmt)
            except ValueError:
                continue
        return None
    
    def _get_meta(self, key):
        """Get metadata field value (empty string if placeholder)."""
        return self.metadata_entries[key].get_value().strip()
    
    def update_single_docx(self, filepath):
        """Update metadata for a single DOCX file."""
        if not DocxDocument:
            return "Failed", "python-docx not installed. Run: pip install python-docx"
        try:
            doc = DocxDocument(filepath)
            cp = doc.core_properties
            updated = []
            
            val = self._get_meta("title")
            if val:
                cp.title = val
                updated.append("title")
            val = self._get_meta("author")
            if val:
                cp.author = val
                updated.append("author")
            val = self._get_meta("subject")
            if val:
                cp.subject = val
                updated.append("subject")
            val = self._get_meta("keywords")
            if val:
                cp.keywords = val
                updated.append("keywords")
            val = self._get_meta("creator")
            if val:
                cp.last_modified_by = val
                updated.append("creator")
            # Producer not in DOCX core props; skip
            dt = self._parse_date(self._get_meta("creation_date"))
            if dt:
                cp.created = dt
                updated.append("creation_date")
            dt = self._parse_date(self._get_meta("mod_date"))
            if dt:
                cp.modified = dt
                updated.append("mod_date")
            
            doc.save(filepath)
            if updated:
                return "Updated", f"Fields: {', '.join(updated)}"
            return "Skipped", "No metadata fields specified"
        except Exception as e:
            return "Failed", str(e)
    
    def update_single_doc(self, filepath):
        """Update metadata for a .doc file (requires Word on Windows)."""
        if not win32com:
            return "Failed", "DOC editing requires pywin32 and Microsoft Word on Windows. Run: pip install pywin32"
        try:
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False
            doc = None
            try:
                doc = word.Documents.Open(os.path.abspath(filepath), ReadOnly=False)
                updated = []
                
                # Built-in document properties
                props = doc.BuiltInDocumentProperties
                def set_prop(name, value):
                    if not value:
                        return
                    try:
                        prop = props(name)
                        prop.Value = value
                        updated.append(name)
                    except Exception:
                        pass
                
                set_prop("Title", self._get_meta("title"))
                set_prop("Author", self._get_meta("author"))
                set_prop("Subject", self._get_meta("subject"))
                set_prop("Keywords", self._get_meta("keywords"))
                # Creator -> "Last Author" or leave; Word has "Last Author"
                set_prop("Last Author", self._get_meta("creator"))
                # Producer not in Word; skip
                # Dates: Word expects datetime
                dt = self._parse_date(self._get_meta("creation_date"))
                if dt:
                    try:
                        props("Creation date").Value = dt
                        updated.append("creation_date")
                    except Exception:
                        pass
                dt = self._parse_date(self._get_meta("mod_date"))
                if dt:
                    try:
                        props("Last save time").Value = dt
                        updated.append("mod_date")
                    except Exception:
                        pass
                
                doc.Save()
                if updated:
                    return "Updated", f"Fields: {', '.join(updated)}"
                return "Skipped", "No metadata fields specified"
            finally:
                if doc:
                    doc.Close(False)
                word.Quit()
        except Exception as e:
            return "Failed", str(e)
    
    def update_single_file(self, filepath):
        """Dispatch to the right updater by file extension."""
        ext = os.path.splitext(filepath)[1].lower()
        if ext == ".pdf":
            return self.update_single_pdf(filepath)
        if ext == ".docx":
            return self.update_single_docx(filepath)
        if ext == ".doc":
            return self.update_single_doc(filepath)
        return "Failed", f"Unsupported extension: {ext}"
    
    def update_single_pdf(self, filepath):
        """Update metadata for a single PDF file."""
        try:
            with Pdf.open(filepath, allow_overwriting_input=True) as pdf:
                # Use set_pikepdf_as_editor=False to prevent pikepdf from overwriting Producer
                with pdf.open_metadata(set_pikepdf_as_editor=False) as meta:
                    # Map our keys to XMP metadata keys
                    xmp_mapping = {
                        'title': '{http://purl.org/dc/elements/1.1/}title',
                        'author': '{http://purl.org/dc/elements/1.1/}creator',
                        'subject': '{http://purl.org/dc/elements/1.1/}description',
                        'keywords': '{http://ns.adobe.com/pdf/1.3/}Keywords',
                        'creator': '{http://ns.adobe.com/xap/1.0/}CreatorTool',
                        'producer': '{http://ns.adobe.com/pdf/1.3/}Producer',
                        'creation_date': '{http://ns.adobe.com/xap/1.0/}CreateDate',
                        'mod_date': '{http://ns.adobe.com/xap/1.0/}ModifyDate',
                    }
                    
                    updated_fields = []
                    
                    for key, xmp_key in xmp_mapping.items():
                        value = self._get_meta(key)
                        if value:
                            if key in ('creation_date', 'mod_date'):
                                # Convert to ISO format for XMP
                                for fmt in ["%Y-%m-%d %H:%M:%S", "%Y-%m-%d"]:
                                    try:
                                        dt = datetime.strptime(value, fmt)
                                        value = dt.isoformat()
                                        break
                                    except ValueError:
                                        continue
                            meta[xmp_key] = value
                            updated_fields.append(key)
                
                # Also update the document info dictionary directly
                # This ensures fields are set in both XMP and docinfo
                docinfo_mapping = {
                    'title': Name.Title,
                    'author': Name.Author,
                    'subject': Name.Subject,
                    'keywords': Name.Keywords,
                    'creator': Name.Creator,
                    'producer': Name.Producer,
                }
                
                for key, docinfo_key in docinfo_mapping.items():
                    value = self._get_meta(key)
                    if value:
                        pdf.docinfo[docinfo_key] = value
                
                # Set dates in docinfo with proper PDF date format
                creation_date_value = self._get_meta("creation_date")
                if creation_date_value:
                    pdf_date = self.format_pdf_date(creation_date_value)
                    if pdf_date:
                        pdf.docinfo[Name.CreationDate] = pdf_date
                
                mod_date_value = self._get_meta("mod_date")
                if mod_date_value:
                    pdf_date = self.format_pdf_date(mod_date_value)
                    if pdf_date:
                        pdf.docinfo[Name.ModDate] = pdf_date
                
                pdf.save(filepath)
            
            if updated_fields:
                return "Updated", f"Fields: {', '.join(updated_fields)}"
            else:
                return "Skipped", "No metadata fields specified"
                
        except Exception as e:
            return "Failed", str(e)
    
    def update_metadata(self):
        files = self.find_matching_files()
        
        if not files:
            messagebox.showinfo("Update", "No matching files found")
            return
        
        # Check if any metadata is specified
        has_metadata = any(self.metadata_entries[k].get_value().strip() for k in self.metadata_entries)
        if not has_metadata:
            messagebox.showwarning("Warning", "No metadata fields specified. Please fill in at least one field.")
            return
        
        # Confirm action
        if not messagebox.askyesno("Confirm", f"Update metadata for {len(files)} file(s)?"):
            return
        
        self.clear_results()
        
        def process_files():
            total = len(files)
            for i, filepath in enumerate(files):
                filename = os.path.basename(filepath)
                directory = os.path.dirname(filepath)
                
                self.root.after(0, lambda: self.progress_var.set(f"Processing {i+1}/{total}..."))
                
                status, note = self.update_single_file(filepath)
                
                self.root.after(0, lambda fn=filename, d=directory, s=status, n=note: 
                    self.tree.insert("", "end", values=(fn, d, s, n)))
            
            self.root.after(0, lambda: self.progress_var.set(f"Completed: {total} file(s) processed"))
            self.root.after(0, lambda: messagebox.showinfo("Complete", f"Processed {total} file(s)"))
        
        threading.Thread(target=process_files, daemon=True).start()


def main():
    root = tk.Tk()
    app = PDFMetadataEditor(root)
    root.mainloop()


if __name__ == "__main__":
    main()
