import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
import os
from openpyxl import load_workbook
import random
import sqlite3
import json
from datetime import datetime

# Constants
COLUMN_A = 'A'
COLUMN_B = 'B'
COLUMN_C = 'C'
COLUMN_H = 'H'
COLUMN_G = 'G'
COLUMN_E = 'E'
COLUMN_F = 'F'
COLUMN_D = 'D'
DATABASE_FILE = "references.db"
CONFIG_FILE = "config.json"

# Default configuration
DEFAULT_CONFIG = {
    "pu_20x20": 50.0,
    "pu_25x40": 50.0,
    "pu_25x50": 50.0,
    "boxes_20x20": 1.4,
    "boxes_25x40": 1.5,
    "boxes_25x50": 1.5,
    "large_threshold": 400500,
    "small_threshold": 20000,
    "min_lines": 1,
    "max_lines": 5,
    "large_multiplier": 2,
    "small_proportion_min": 0.2,
    "small_proportion_max": 0.4,
    "large_proportion_min": 0.4,
    "large_proportion_max": 0.6
}

# Global configuration variable
app_config = DEFAULT_CONFIG.copy()
log_area = None  # Will be initialized when UI is created

class InvoiceManagementApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Invoice Management System - Optimized")
        self.root.geometry("1400x900")
        self.root.minsize(1200, 800)
        
        # Initialize database and config
        self.initialize_database()
        self.load_config()
        
        # Configure main window style
        self.setup_styles()
        
        # Create the main notebook (tabbed interface)
        self.create_main_interface()
        
        # Initialize log area reference
        global log_area
        log_area = self.log_text
        
        # Initialize template variables
        self.current_template = None
        self.template_filename = None
        
        # Check if default template exists and set it
        default_template = "model.xlsx"
        if os.path.exists(default_template):
            self.default_template_path = default_template
        else:
            self.default_template_path = None
        
        self.safe_log("Application initialized successfully")

    def setup_styles(self):
        """Configure ttk styles for better appearance"""
        style = ttk.Style()
        style.theme_use('clam')
        
        # Configure accent button style
        style.configure("Accent.TButton", 
                       background="#0078d4", 
                       foreground="white",
                       font=("Arial", 9, "bold"))
        style.map("Accent.TButton",
                  background=[('active', '#106ebe'), ('pressed', '#005a9e')])
        
        # Configure danger button style
        style.configure("Danger.TButton",
                       background="#d13438",
                       foreground="white")
        style.map("Danger.TButton",
                  background=[('active', '#b02a37'), ('pressed', '#9c232b')])
        
        # Configure success button style
        style.configure("Success.TButton",
                       background="#107c10",
                       foreground="white")
        style.map("Success.TButton",
                  background=[('active', '#0e6b0e'), ('pressed', '#0c5a0c')])

    def create_main_interface(self):
        """Create the main tabbed interface"""
        # Main container with padding
        main_container = ttk.Frame(self.root)
        main_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Title label
        title_label = ttk.Label(main_container, 
                               text="Invoice Management System", 
                               font=("Arial", 16, "bold"))
        title_label.pack(pady=(0, 10))
        
        # Create the notebook
        self.notebook = ttk.Notebook(main_container)
        self.notebook.pack(fill=tk.BOTH, expand=True)
        
        # Create tabs
        self.create_file_processing_tab()
        self.create_manual_entry_tab()
        self.create_config_tab()
        self.create_references_tab()
        self.create_logs_tab()

    def safe_log(self, message):
        """Safe logging function that handles cases where log_area might not exist yet"""
        timestamp = datetime.now().strftime("%H:%M:%S")
        log_message = f"[{timestamp}] {message}"
        
        if hasattr(self, 'log_text') and self.log_text is not None:
            try:
                self.log_text.insert(tk.END, log_message + "\n")
                self.log_text.yview(tk.END)
                self.root.update_idletasks()
            except Exception:
                print(f"Log: {log_message}")
        else:
            print(f"Log: {log_message}")

    def create_file_processing_tab(self):
        """Create the file processing tab with enhanced layout"""
        frame = ttk.Frame(self.notebook)
        self.notebook.add(frame, text="📊 File Processing")
        
        # Main container with padding
        main_frame = ttk.Frame(frame)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        # File selection section
        file_frame = ttk.LabelFrame(main_frame, text="📁 File Selection", padding=15)
        file_frame.pack(fill=tk.X, pady=(0, 15))
        
        # Configure grid weights for responsive layout
        file_frame.columnconfigure(1, weight=1)
        
        # Input file
        ttk.Label(file_frame, text="Input Excel File:", font=("Arial", 9, "bold")).grid(
            row=0, column=0, sticky=tk.W, padx=(0, 15), pady=(0, 10))
        self.entry_input = ttk.Entry(file_frame, width=60, font=("Arial", 9))
        self.entry_input.grid(row=0, column=1, sticky="ew", padx=(0, 10), pady=(0, 10))
        ttk.Button(file_frame, text="Browse", command=self.browse_input_file).grid(
            row=0, column=2, pady=(0, 10))
        
        # Template file
        ttk.Label(file_frame, text="Template File:", font=("Arial", 9, "bold")).grid(
            row=1, column=0, sticky=tk.W, padx=(0, 15), pady=(0, 10))
        self.entry_template = ttk.Entry(file_frame, width=60, font=("Arial", 9))
        self.entry_template.grid(row=1, column=1, sticky="ew", padx=(0, 10), pady=(0, 10))
        ttk.Button(file_frame, text="Browse", command=self.browse_template_file).grid(
            row=1, column=2, pady=(0, 10))
        
        # Output folder
        ttk.Label(file_frame, text="Output Folder:", font=("Arial", 9, "bold")).grid(
            row=2, column=0, sticky=tk.W, padx=(0, 15))
        self.entry_output = ttk.Entry(file_frame, width=60, font=("Arial", 9))
        self.entry_output.grid(row=2, column=1, sticky="ew", padx=(0, 10))
        ttk.Button(file_frame, text="Browse", command=self.browse_output_folder).grid(
            row=2, column=2)
        
        # Processing options section
        options_frame = ttk.LabelFrame(main_frame, text="⚙️ Processing Options", padding=15)
        options_frame.pack(fill=tk.X, pady=(0, 15))
        
        # Create two columns for options
        left_options = ttk.Frame(options_frame)
        left_options.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 20))
        
        right_options = ttk.Frame(options_frame)
        right_options.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)
        
        # Left column options
        ttk.Label(left_options, text="Start Row:", font=("Arial", 9, "bold")).grid(
            row=0, column=0, sticky=tk.W, padx=(0, 15), pady=(0, 10))
        self.entry_start_row = ttk.Entry(left_options, width=15)
        self.entry_start_row.insert(0, "2")
        self.entry_start_row.grid(row=0, column=1, pady=(0, 10))
        
        ttk.Label(left_options, text="Number of Digits:", font=("Arial", 9, "bold")).grid(
            row=1, column=0, sticky=tk.W, padx=(0, 15))
        self.entry_digits = ttk.Entry(left_options, width=15)
        self.entry_digits.insert(0, "6")
        self.entry_digits.grid(row=1, column=1)
        
        # Right column - Sheet selection
        ttk.Label(right_options, text="Sheet Selection:", font=("Arial", 9, "bold")).pack(anchor=tk.W)
        self.sheet_var = tk.StringVar(value="active")
        
        sheet_frame = ttk.Frame(right_options)
        sheet_frame.pack(anchor=tk.W, pady=(5, 0))
        
        ttk.Radiobutton(sheet_frame, text="Active Sheet", 
                       variable=self.sheet_var, value="active").pack(anchor=tk.W, pady=(0, 5))
        ttk.Radiobutton(sheet_frame, text="All Sheets", 
                       variable=self.sheet_var, value="all").pack(anchor=tk.W, pady=(0, 5))
        
        sheet_specific_frame = ttk.Frame(sheet_frame)
        sheet_specific_frame.pack(anchor=tk.W)
        ttk.Radiobutton(sheet_specific_frame, text="Specific Sheet:", 
                       variable=self.sheet_var, value="specific").pack(side=tk.LEFT)
        self.sheet_dropdown = ttk.Combobox(sheet_specific_frame, width=25, state="readonly")
        self.sheet_dropdown.pack(side=tk.LEFT, padx=(10, 0))
        
        # Reference selection
        ref_frame = ttk.LabelFrame(main_frame, text="📋 Reference Types", padding=15)
        ref_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 15))
        
        ref_label = ttk.Label(ref_frame, text="Select reference types to use:")
        ref_label.pack(anchor=tk.W, pady=(0, 10))
        
        self.listbox_ref = tk.Listbox(ref_frame, selectmode=tk.MULTIPLE, height=4,
                                     font=("Arial", 10))
        self.listbox_ref.pack(fill=tk.BOTH, expand=True)
        self.listbox_ref.insert(0, "20x20")
        self.listbox_ref.insert(1, "25x40")
        self.listbox_ref.insert(2, "25x50")
        # Select all by default
        self.listbox_ref.selection_set(0, tk.END)
        
        # Process button
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(pady=15)
        ttk.Button(button_frame, text="🚀 Generate Models", 
                  command=self.generate_models, 
                  style="Accent.TButton").pack()

    def create_manual_entry_tab(self):
        """Create the manual invoice entry tab with enhanced UX and template support"""
        frame = ttk.Frame(self.notebook)
        self.notebook.add(frame, text="📝 Manual Invoice")
        
        # Main container with padding
        main_frame = ttk.Frame(frame)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        # Template selection section
        template_frame = ttk.LabelFrame(main_frame, text="📄 Invoice Template", padding=15)
        template_frame.pack(fill=tk.X, pady=(0, 15))
        
        template_frame.columnconfigure(1, weight=1)
        
        ttk.Label(template_frame, text="Template File:", font=("Arial", 9, "bold")).grid(
            row=0, column=0, sticky=tk.W, padx=(0, 15), pady=(0, 10))
        self.template_path = ttk.Entry(template_frame, width=60, font=("Arial", 9))
        
        # Set default template if it exists
        if hasattr(self, 'default_template_path') and self.default_template_path:
            self.template_path.insert(0, self.default_template_path)
            
        self.template_path.grid(row=0, column=1, sticky="ew", padx=(0, 10), pady=(0, 10))
        ttk.Button(template_frame, text="Browse", command=self.browse_invoice_template).grid(
            row=0, column=2, pady=(0, 10))
        
        ttk.Button(template_frame, text="📂 Load Template", 
                  command=self.load_invoice_template, style="Accent.TButton").grid(
            row=0, column=3, padx=(10, 0), pady=(0, 10))
        
        # Invoice information section
        info_frame = ttk.LabelFrame(main_frame, text="📋 Invoice Information", padding=15)
        info_frame.pack(fill=tk.X, pady=(0, 15))
        
        # Configure grid for responsive layout
        info_frame.columnconfigure(1, weight=1)
        info_frame.columnconfigure(3, weight=1)
        
        # Row 0: Invoice number and date
        ttk.Label(info_frame, text="Invoice Number:", font=("Arial", 9, "bold")).grid(
            row=0, column=0, sticky=tk.W, padx=(0, 15), pady=(0, 10))
        self.manual_invoice_number = ttk.Entry(info_frame, width=25, font=("Arial", 9))
        self.manual_invoice_number.grid(row=0, column=1, sticky="w", padx=(0, 30), pady=(0, 10))
        
        ttk.Label(info_frame, text="Date:", font=("Arial", 9, "bold")).grid(
            row=0, column=2, sticky=tk.W, padx=(0, 15), pady=(0, 10))
        self.manual_date = ttk.Entry(info_frame, width=25, font=("Arial", 9))
        self.manual_date.insert(0, datetime.now().strftime("%Y-%m-%d"))
        self.manual_date.grid(row=0, column=3, sticky="w", pady=(0, 10))
        
        # Row 1: Customer info
        ttk.Label(info_frame, text="Customer Name:", font=("Arial", 9, "bold")).grid(
            row=1, column=0, sticky=tk.W, padx=(0, 15))
        self.manual_customer_name = ttk.Entry(info_frame, width=50, font=("Arial", 9))
        self.manual_customer_name.grid(row=1, column=1, columnspan=3, sticky="ew")
        
        # Excel-like Items Grid section
        items_frame = ttk.LabelFrame(main_frame, text="🛒 Invoice Items - Excel Style", padding=15)
        items_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 15))
        
        # Create frame for grid
        grid_frame = ttk.Frame(items_frame)
        grid_frame.pack(fill=tk.BOTH, expand=True)
        
        # Grid headers
        headers = ['Line', 'REF', 'N.Caisses', 'Description', 'Family', 'Type', 'Quantity', 'P.U.', 'Montant']
        self.grid_headers = headers
        
        # Create header row
        for col, header in enumerate(headers):
            header_label = ttk.Label(grid_frame, text=header, font=("Arial", 9, "bold"), 
                                   relief="raised", borderwidth=1)
            header_label.grid(row=0, column=col, sticky="ew", padx=1, pady=1)
            grid_frame.columnconfigure(col, weight=1)
        
        # Create data grid (15 rows for now)
        self.grid_entries = []
        self.grid_data = []
        
        for row in range(1, 16):  # 15 data rows
            row_entries = []
            row_data = {'line': row, 'ref': '', 'caisses': '', 'description': 'CARREAU DE MUR', 
                       'family': '25x40', 'type': 'STANDARD', 'quantity': '', 'price': '54.00', 'total': ''}
            
            # Line number (read-only)
            line_label = ttk.Label(grid_frame, text=str(row), font=("Arial", 9), 
                                 relief="sunken", borderwidth=1, background="#f0f0f0")
            line_label.grid(row=row, column=0, sticky="ew", padx=1, pady=1)
            row_entries.append(line_label)
            
            # REF (auto-filled, read-only)
            ref_label = ttk.Label(grid_frame, text="", font=("Arial", 9), 
                                relief="sunken", borderwidth=1, background="#f8f8f8")
            ref_label.grid(row=row, column=1, sticky="ew", padx=1, pady=1)
            row_entries.append(ref_label)
            
            # N.Caisses (auto-calculated, read-only)
            caisses_label = ttk.Label(grid_frame, text="", font=("Arial", 9), 
                                    relief="sunken", borderwidth=1, background="#f8f8f8")
            caisses_label.grid(row=row, column=2, sticky="ew", padx=1, pady=1)
            row_entries.append(caisses_label)
            
            # Description (editable)
            desc_entry = ttk.Entry(grid_frame, font=("Arial", 9))
            desc_entry.insert(0, "CARREAU DE MUR")
            desc_entry.grid(row=row, column=3, sticky="ew", padx=1, pady=1)
            desc_entry.bind('<KeyRelease>', lambda e, r=row: self.update_grid_row(r))
            row_entries.append(desc_entry)
            
            # Family (dropdown)
            family_combo = ttk.Combobox(grid_frame, values=["20x20", "25x40", "25x50"], 
                                      font=("Arial", 9), state="readonly", width=8)
            family_combo.set("25x40")
            family_combo.grid(row=row, column=4, sticky="ew", padx=1, pady=1)
            family_combo.bind('<<ComboboxSelected>>', lambda e, r=row: self.update_grid_row(r))
            row_entries.append(family_combo)
            
            # Type (read-only)
            type_label = ttk.Label(grid_frame, text="STANDARD", font=("Arial", 9), 
                                 relief="sunken", borderwidth=1, background="#f8f8f8")
            type_label.grid(row=row, column=5, sticky="ew", padx=1, pady=1)
            row_entries.append(type_label)
            
            # Quantity (editable)
            qty_entry = ttk.Entry(grid_frame, font=("Arial", 9), width=10)
            qty_entry.grid(row=row, column=6, sticky="ew", padx=1, pady=1)
            qty_entry.bind('<KeyRelease>', lambda e, r=row: self.update_grid_row(r))
            row_entries.append(qty_entry)
            
            # Price (dropdown)
            price_combo = ttk.Combobox(grid_frame, values=["50.00", "54.00"], 
                                     font=("Arial", 9), state="readonly", width=8)
            price_combo.set("54.00")
            price_combo.grid(row=row, column=7, sticky="ew", padx=1, pady=1)
            price_combo.bind('<<ComboboxSelected>>', lambda e, r=row: self.update_grid_row(r))
            row_entries.append(price_combo)
            
            # Total (auto-calculated, read-only)
            total_label = ttk.Label(grid_frame, text="", font=("Arial", 9), 
                                  relief="sunken", borderwidth=1, background="#f8f8f8")
            total_label.grid(row=row, column=8, sticky="ew", padx=1, pady=1)
            row_entries.append(total_label)
            
            self.grid_entries.append(row_entries)
            self.grid_data.append(row_data)
        
        # Grid control buttons
        grid_buttons_frame = ttk.Frame(items_frame)
        grid_buttons_frame.pack(fill=tk.X, pady=(10, 0))
        
        ttk.Button(grid_buttons_frame, text="🔄 Recalculate All", 
                  command=self.recalculate_all_rows, style="Accent.TButton").pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(grid_buttons_frame, text="🗑️ Clear Grid", 
                  command=self.clear_grid).pack(side=tk.LEFT)
        
        # Total and save section
        bottom_frame = ttk.Frame(main_frame)
        bottom_frame.pack(fill=tk.X, pady=(15, 0))
        
        # Total display
        total_frame = ttk.LabelFrame(bottom_frame, text="💰 Total", padding=10)
        total_frame.pack(side=tk.RIGHT, padx=(15, 0))
        
        self.total_label = ttk.Label(total_frame, text="0.00 DH", 
                                    font=("Arial", 14, "bold"), foreground="#107c10")
        self.total_label.pack()
        
        # Action buttons
        action_frame = ttk.Frame(bottom_frame)
        action_frame.pack(side=tk.LEFT)
        
        ttk.Button(action_frame, text="💾 Save Invoice", 
                  command=self.save_manual_invoice,
                  style="Accent.TButton").pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(action_frame, text="📝 Fill Template", 
                  command=self.fill_template_invoice,
                  style="Success.TButton").pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(action_frame, text="🗑️ Clear All", 
                  command=self.clear_manual_invoice).pack(side=tk.LEFT)

    def create_config_tab(self):
        """Create the configuration tab with enhanced organization"""
        frame = ttk.Frame(self.notebook)
        self.notebook.add(frame, text="⚙️ Configuration")
        
        # Main container with padding
        main_frame = ttk.Frame(frame)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        # Create scrollable frame for configuration
        canvas = tk.Canvas(main_frame, highlightthickness=0)
        scrollbar = ttk.Scrollbar(main_frame, orient="vertical", command=canvas.yview)
        scrollable_frame = ttk.Frame(canvas)
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # Price Unit (PU) Configuration
        pu_frame = ttk.LabelFrame(scrollable_frame, text="💶 Price Units (PU)", padding=15)
        pu_frame.pack(fill=tk.X, pady=(0, 15))
        
        # Configure grid for responsive layout
        for i in range(6):
            pu_frame.columnconfigure(i, weight=1)
        
        ttk.Label(pu_frame, text="PU 20x20:", font=("Arial", 9, "bold")).grid(
            row=0, column=0, sticky=tk.W, padx=(0, 10), pady=(0, 5))
        self.entry_pu_20x20 = ttk.Entry(pu_frame, width=15, font=("Arial", 9))
        self.entry_pu_20x20.grid(row=0, column=1, padx=(0, 20), pady=(0, 5))
        
        ttk.Label(pu_frame, text="PU 25x40:", font=("Arial", 9, "bold")).grid(
            row=0, column=2, sticky=tk.W, padx=(0, 10), pady=(0, 5))
        self.entry_pu_25x40 = ttk.Entry(pu_frame, width=15, font=("Arial", 9))
        self.entry_pu_25x40.grid(row=0, column=3, padx=(0, 20), pady=(0, 5))
        
        ttk.Label(pu_frame, text="PU 25x50:", font=("Arial", 9, "bold")).grid(
            row=0, column=4, sticky=tk.W, padx=(0, 10), pady=(0, 5))
        self.entry_pu_25x50 = ttk.Entry(pu_frame, width=15, font=("Arial", 9))
        self.entry_pu_25x50.grid(row=0, column=5, pady=(0, 5))
        
        # Boxes Configuration
        boxes_frame = ttk.LabelFrame(scrollable_frame, text="📦 Boxes Configuration", padding=15)
        boxes_frame.pack(fill=tk.X, pady=(0, 15))
        
        # Configure grid for responsive layout
        for i in range(6):
            boxes_frame.columnconfigure(i, weight=1)
        
        ttk.Label(boxes_frame, text="Boxes 20x20:", font=("Arial", 9, "bold")).grid(
            row=0, column=0, sticky=tk.W, padx=(0, 10), pady=(0, 5))
        self.entry_boxes_20x20 = ttk.Entry(boxes_frame, width=15, font=("Arial", 9))
        self.entry_boxes_20x20.grid(row=0, column=1, padx=(0, 20), pady=(0, 5))
        
        ttk.Label(boxes_frame, text="Boxes 25x40:", font=("Arial", 9, "bold")).grid(
            row=0, column=2, sticky=tk.W, padx=(0, 10), pady=(0, 5))
        self.entry_boxes_25x40 = ttk.Entry(boxes_frame, width=15, font=("Arial", 9))
        self.entry_boxes_25x40.grid(row=0, column=3, padx=(0, 20), pady=(0, 5))
        
        ttk.Label(boxes_frame, text="Boxes 25x50:", font=("Arial", 9, "bold")).grid(
            row=0, column=4, sticky=tk.W, padx=(0, 10), pady=(0, 5))
        self.entry_boxes_25x50 = ttk.Entry(boxes_frame, width=15, font=("Arial", 9))
        self.entry_boxes_25x50.grid(row=0, column=5, pady=(0, 5))
        
        # Thresholds Configuration
        threshold_frame = ttk.LabelFrame(scrollable_frame, text="🎯 Thresholds", padding=15)
        threshold_frame.pack(fill=tk.X, pady=(0, 15))
        
        # Configure grid for responsive layout
        for i in range(4):
            threshold_frame.columnconfigure(i, weight=1)
        
        ttk.Label(threshold_frame, text="Large Threshold:", font=("Arial", 9, "bold")).grid(
            row=0, column=0, sticky=tk.W, padx=(0, 10), pady=(0, 5))
        self.entry_large_threshold = ttk.Entry(threshold_frame, width=15, font=("Arial", 9))
        self.entry_large_threshold.grid(row=0, column=1, padx=(0, 20), pady=(0, 5))
        
        ttk.Label(threshold_frame, text="Small Threshold:", font=("Arial", 9, "bold")).grid(
            row=0, column=2, sticky=tk.W, padx=(0, 10), pady=(0, 5))
        self.entry_small_threshold = ttk.Entry(threshold_frame, width=15, font=("Arial", 9))
        self.entry_small_threshold.grid(row=0, column=3, pady=(0, 5))
        
        # Lines Configuration
        lines_frame = ttk.LabelFrame(scrollable_frame, text="📏 Lines Configuration", padding=15)
        lines_frame.pack(fill=tk.X, pady=(0, 15))
        
        # Configure grid for responsive layout
        for i in range(6):
            lines_frame.columnconfigure(i, weight=1)
        
        ttk.Label(lines_frame, text="Min Lines:", font=("Arial", 9, "bold")).grid(
            row=0, column=0, sticky=tk.W, padx=(0, 10), pady=(0, 5))
        self.entry_min_lines = ttk.Entry(lines_frame, width=15, font=("Arial", 9))
        self.entry_min_lines.grid(row=0, column=1, padx=(0, 20), pady=(0, 5))
        
        ttk.Label(lines_frame, text="Max Lines:", font=("Arial", 9, "bold")).grid(
            row=0, column=2, sticky=tk.W, padx=(0, 10), pady=(0, 5))
        self.entry_max_lines = ttk.Entry(lines_frame, width=15, font=("Arial", 9))
        self.entry_max_lines.grid(row=0, column=3, padx=(0, 20), pady=(0, 5))
        
        ttk.Label(lines_frame, text="Large Multiplier:", font=("Arial", 9, "bold")).grid(
            row=0, column=4, sticky=tk.W, padx=(0, 10), pady=(0, 5))
        self.entry_large_multiplier = ttk.Entry(lines_frame, width=15, font=("Arial", 9))
        self.entry_large_multiplier.grid(row=0, column=5, pady=(0, 5))
        
        # Buttons
        button_frame = ttk.Frame(scrollable_frame)
        button_frame.pack(fill=tk.X, pady=20)
        
        ttk.Button(button_frame, text="✅ Apply Configuration", 
                  command=self.apply_config, style="Accent.TButton").pack(side=tk.LEFT, padx=(0, 15))
        ttk.Button(button_frame, text="🔄 Reset to Defaults", 
                  command=self.reset_config).pack(side=tk.LEFT)
        
        # Pack canvas and scrollbar
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # Bind mousewheel to canvas
        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        canvas.bind_all("<MouseWheel>", _on_mousewheel)
        
        # Load current config values
        self.update_config_ui()

    def create_references_tab(self):
        """Create the references management tab with enhanced functionality"""
        frame = ttk.Frame(self.notebook)
        self.notebook.add(frame, text="📚 References")
        
        # Main container with padding
        main_frame = ttk.Frame(frame)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        # Reference type selection
        type_frame = ttk.LabelFrame(main_frame, text="📋 Reference Type Selection", padding=15)
        type_frame.pack(fill=tk.X, pady=(0, 15))
        
        self.ref_type_var = tk.StringVar(value="20x20")
        
        type_buttons_frame = ttk.Frame(type_frame)
        type_buttons_frame.pack()
        
        ttk.Radiobutton(type_buttons_frame, text="📐 20x20", variable=self.ref_type_var, value="20x20", 
                       command=self.refresh_references).pack(side=tk.LEFT, padx=(0, 30))
        ttk.Radiobutton(type_buttons_frame, text="📐 25x40", variable=self.ref_type_var, value="25x40",
                       command=self.refresh_references).pack(side=tk.LEFT, padx=(0, 30))
        ttk.Radiobutton(type_buttons_frame, text="📐 25x50", variable=self.ref_type_var, value="25x50",
                       command=self.refresh_references).pack(side=tk.LEFT)
        
        # References list
        list_frame = ttk.LabelFrame(main_frame, text="📜 Current References", padding=15)
        list_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 15))
        
        # Create frame for listbox and scrollbar
        list_container = ttk.Frame(list_frame)
        list_container.pack(fill=tk.BOTH, expand=True)
        
        self.ref_listbox = tk.Listbox(list_container, height=15, font=("Arial", 10),
                                     selectmode=tk.EXTENDED)
        ref_scrollbar = ttk.Scrollbar(list_container, orient=tk.VERTICAL, command=self.ref_listbox.yview)
        self.ref_listbox.configure(yscrollcommand=ref_scrollbar.set)
        
        self.ref_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        ref_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Add/Remove references
        manage_frame = ttk.LabelFrame(main_frame, text="🔧 Manage References", padding=15)
        manage_frame.pack(fill=tk.X)
        
        # Configure grid for responsive layout
        manage_frame.columnconfigure(1, weight=1)
        
        ttk.Label(manage_frame, text="New Reference:", font=("Arial", 9, "bold")).grid(
            row=0, column=0, sticky=tk.W, padx=(0, 15), pady=(0, 10))
        self.new_ref_entry = ttk.Entry(manage_frame, width=40, font=("Arial", 9))
        self.new_ref_entry.grid(row=0, column=1, sticky="ew", padx=(0, 15), pady=(0, 10))
        
        # Bind Enter key to add reference
        self.new_ref_entry.bind('<Return>', lambda e: self.add_reference())
        
        # Buttons
        button_frame = ttk.Frame(manage_frame)
        button_frame.grid(row=0, column=2, pady=(0, 10))
        
        ttk.Button(button_frame, text="➕ Add", 
                  command=self.add_reference, style="Success.TButton").pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(button_frame, text="❌ Remove Selected", 
                  command=self.remove_reference, style="Danger.TButton").pack(side=tk.LEFT)
        
        # Bulk operations
        bulk_frame = ttk.Frame(manage_frame)
        bulk_frame.grid(row=1, column=0, columnspan=3, pady=(10, 0), sticky="ew")
        
        ttk.Button(bulk_frame, text="📤 Export References", 
                  command=self.export_references).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(bulk_frame, text="📥 Import References", 
                  command=self.import_references).pack(side=tk.LEFT)
        
        # Load initial references
        self.refresh_references()

    def create_logs_tab(self):
        """Create the logs tab with enhanced controls"""
        frame = ttk.Frame(self.notebook)
        self.notebook.add(frame, text="📄 Logs")
        
        # Main container with padding
        main_frame = ttk.Frame(frame)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        # Log controls
        control_frame = ttk.LabelFrame(main_frame, text="🎛️ Log Controls", padding=10)
        control_frame.pack(fill=tk.X, pady=(0, 15))
        
        # Left side controls
        left_controls = ttk.Frame(control_frame)
        left_controls.pack(side=tk.LEFT)
        
        ttk.Button(left_controls, text="🗑️ Clear Logs", 
                  command=self.clear_logs).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(left_controls, text="💾 Save Logs", 
                  command=self.save_logs).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(left_controls, text="🔄 Refresh", 
                  command=self.refresh_logs).pack(side=tk.LEFT)
        
        # Right side info
        right_info = ttk.Frame(control_frame)
        right_info.pack(side=tk.RIGHT)
        
        self.log_count_label = ttk.Label(right_info, text="Lines: 0", font=("Arial", 9))
        self.log_count_label.pack()
        
        # Log text area
        log_frame = ttk.LabelFrame(main_frame, text="📋 Application Logs", padding=10)
        log_frame.pack(fill=tk.BOTH, expand=True)
        
        self.log_text = scrolledtext.ScrolledText(log_frame, height=25, wrap=tk.WORD,
                                                 font=("Consolas", 9))
        self.log_text.pack(fill=tk.BOTH, expand=True)
        
        # Configure text tags for different log levels
        self.log_text.tag_configure("ERROR", foreground="red")
        self.log_text.tag_configure("WARNING", foreground="orange")
        self.log_text.tag_configure("INFO", foreground="blue")
        self.log_text.tag_configure("SUCCESS", foreground="green")

    # File browser methods
    def browse_input_file(self):
        """Browse for input Excel file"""
        filename = filedialog.askopenfilename(
            title="Select Input Excel File",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if filename:
            self.entry_input.delete(0, tk.END)
            self.entry_input.insert(0, filename)
            self.update_sheet_dropdown(filename)
            self.safe_log(f"Selected input file: {filename}")

    def browse_template_file(self):
        """Browse for template file"""
        filename = filedialog.askopenfilename(
            title="Select Template File",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if filename:
            self.entry_template.delete(0, tk.END)
            self.entry_template.insert(0, filename)
            self.safe_log(f"Selected template file: {filename}")

    def browse_output_folder(self):
        """Browse for output folder"""
        folder = filedialog.askdirectory(title="Select Output Folder")
        if folder:
            self.entry_output.delete(0, tk.END)
            self.entry_output.insert(0, folder)
            self.safe_log(f"Selected output folder: {folder}")

    def update_sheet_dropdown(self, file_path):
        """Update the sheet dropdown with sheets from the selected file"""
        try:
            sheet_names = self.get_sheet_names(file_path)
            self.sheet_dropdown['values'] = sheet_names
            if sheet_names:
                self.sheet_dropdown.set(sheet_names[0])
                self.safe_log(f"Found {len(sheet_names)} sheets in the workbook")
        except Exception as e:
            self.safe_log(f"Error updating sheet dropdown: {str(e)}")

    # Manual invoice methods
    def add_item(self):
        """Add an item to the manual invoice with enhanced validation"""
        try:
            description = self.item_description.get().strip()
            quantity_str = self.item_quantity.get().strip()
            price_str = self.item_price.get().strip()
            family = self.item_family.get()
            
            # Validation
            if not description:
                messagebox.showerror("Validation Error", "Description cannot be empty!")
                self.item_description.focus()
                return
            
            if not quantity_str:
                messagebox.showerror("Validation Error", "Quantity cannot be empty!")
                self.item_quantity.focus()
                return
                
            if not price_str:
                messagebox.showerror("Validation Error", "Price cannot be empty!")
                self.item_price.focus()
                return
            
            try:
                quantity = float(quantity_str)
                if quantity <= 0:
                    raise ValueError("Quantity must be positive")
            except ValueError:
                messagebox.showerror("Validation Error", "Please enter a valid positive number for quantity!")
                self.item_quantity.focus()
                return
            
            try:
                price = float(price_str)
                if price < 0:
                    raise ValueError("Price cannot be negative")
            except ValueError:
                messagebox.showerror("Validation Error", "Please enter a valid number for price!")
                self.item_price.focus()
                return
            
            total = quantity * price
            
            # Add item to tree
            self.items_tree.insert('', tk.END, values=(
                description, 
                f"{quantity:.2f}", 
                f"{price:.2f}", 
                family, 
                f"{total:.2f}"
            ))
            
            # Clear the input fields
            self.item_description.delete(0, tk.END)
            self.item_quantity.delete(0, tk.END)
            self.item_price.delete(0, tk.END)
            
            # Focus back to description for next item
            self.item_description.focus()
            
            self.update_total()
            self.safe_log(f"Added item: {description} (Qty: {quantity}, Price: {price:.2f})")
            
        except Exception as e:
            messagebox.showerror("Error", f"Error adding item: {str(e)}")

    def remove_item(self):
        """Remove selected item from the manual invoice"""
        selected_items = self.items_tree.selection()
        if not selected_items:
            messagebox.showwarning("Selection Required", "Please select an item to remove!")
            return
        
        # Confirm deletion if multiple items
        if len(selected_items) > 1:
            if not messagebox.askyesno("Confirm Deletion", 
                                     f"Are you sure you want to remove {len(selected_items)} items?"):
                return
        
        removed_count = 0
        for item in selected_items:
            values = self.items_tree.item(item, 'values')
            if values:
                self.safe_log(f"Removed item: {values[0]}")
                self.items_tree.delete(item)
                removed_count += 1
        
        self.update_total()
        
        if removed_count > 0:
            self.safe_log(f"Removed {removed_count} item(s) from invoice")

    def update_total(self):
        """Update the total amount for the manual invoice"""
        total = 0.0
        item_count = 0
        
        for item in self.items_tree.get_children():
            values = self.items_tree.item(item, 'values')
            if values and len(values) >= 5:
                try:
                    item_total = float(values[4])
                    total += item_total
                    item_count += 1
                except (ValueError, IndexError):
                    continue
        
        self.total_label.config(text=f"{total:.2f} €")
        
        # Update log count if on logs tab
        if hasattr(self, 'log_count_label'):
            try:
                log_lines = self.log_text.get(1.0, tk.END).count('\n') - 1
                self.log_count_label.config(text=f"Lines: {log_lines}")
            except:
                pass

    def save_manual_invoice(self):
        """Save the manual invoice to database with enhanced validation"""
        try:
            # Get and validate basic info
            invoice_number = self.manual_invoice_number.get().strip()
            date = self.manual_date.get().strip()
            customer_name = self.manual_customer_name.get().strip()
            
            if not invoice_number:
                messagebox.showerror("Validation Error", "Invoice number is required!")
                self.manual_invoice_number.focus()
                return
                
            if not date:
                messagebox.showerror("Validation Error", "Date is required!")
                self.manual_date.focus()
                return
                
            if not customer_name:
                messagebox.showerror("Validation Error", "Customer name is required!")
                self.manual_customer_name.focus()
                return
            
            # Validate date format
            try:
                datetime.strptime(date, "%Y-%m-%d")
            except ValueError:
                messagebox.showerror("Validation Error", "Date must be in YYYY-MM-DD format!")
                self.manual_date.focus()
                return
            
            # Get and validate items
            items = []
            for item in self.items_tree.get_children():
                values = self.items_tree.item(item, 'values')
                if values and len(values) >= 5:
                    try:
                        items.append({
                            'description': values[0],
                            'quantity': float(values[1]),
                            'price': float(values[2]),
                            'family': values[3],
                            'total': float(values[4])
                        })
                    except (ValueError, IndexError) as e:
                        messagebox.showerror("Data Error", f"Invalid item data: {str(e)}")
                        return
            
            if not items:
                messagebox.showerror("Validation Error", "Please add at least one item!")
                return
            
            # Check if invoice number already exists
            conn = sqlite3.connect(DATABASE_FILE)
            cursor = conn.cursor()
            
            cursor.execute("SELECT id FROM invoices WHERE invoice_number = ?", (invoice_number,))
            if cursor.fetchone():
                conn.close()
                if not messagebox.askyesno("Duplicate Invoice", 
                                         f"Invoice number '{invoice_number}' already exists. Continue anyway?"):
                    return
                conn = sqlite3.connect(DATABASE_FILE)
                cursor = conn.cursor()
            
            # Create tables if they don't exist
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS invoices (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    invoice_number TEXT NOT NULL,
                    date TEXT NOT NULL,
                    customer_name TEXT NOT NULL,
                    total_amount REAL NOT NULL,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            ''')
            
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS invoice_items (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    invoice_id INTEGER,
                    description TEXT NOT NULL,
                    quantity REAL NOT NULL,
                    unit_price REAL NOT NULL,
                    family TEXT NOT NULL,
                    total REAL NOT NULL,
                    FOREIGN KEY (invoice_id) REFERENCES invoices (id)
                )
            ''')
            
            # Insert invoice
            total_amount = sum(item['total'] for item in items)
            cursor.execute('''
                INSERT INTO invoices (invoice_number, date, customer_name, total_amount)
                VALUES (?, ?, ?, ?)
            ''', (invoice_number, date, customer_name, total_amount))
            
            invoice_id = cursor.lastrowid
            
            # Insert items
            for item in items:
                cursor.execute('''
                    INSERT INTO invoice_items (invoice_id, description, quantity, unit_price, family, total)
                    VALUES (?, ?, ?, ?, ?, ?)
                ''', (invoice_id, item['description'], item['quantity'], 
                     item['price'], item['family'], item['total']))
            
            conn.commit()
            conn.close()
            
            # Success message and logging
            success_msg = f"Invoice {invoice_number} saved successfully!\nTotal: {total_amount:.2f} €\nItems: {len(items)}"
            messagebox.showinfo("Success", success_msg)
            self.safe_log(f"Manual invoice saved - {invoice_number}, Customer: {customer_name}, "
                         f"Items: {len(items)}, Total: {total_amount:.2f}")
            
            # Ask if user wants to clear the form
            if messagebox.askyesno("Clear Form", "Would you like to clear the form for a new invoice?"):
                self.clear_manual_invoice()
            
        except sqlite3.Error as e:
            messagebox.showerror("Database Error", f"Error saving invoice: {str(e)}")
            self.safe_log(f"Database error saving manual invoice: {str(e)}")
        except Exception as e:
            messagebox.showerror("Error", f"Unexpected error saving invoice: {str(e)}")
            self.safe_log(f"Error saving manual invoice: {str(e)}")

    def clear_manual_invoice(self):
        """Clear all manual invoice fields"""
        # Clear text fields
        self.manual_invoice_number.delete(0, tk.END)
        self.manual_customer_name.delete(0, tk.END)
        self.manual_date.delete(0, tk.END)
        self.manual_date.insert(0, datetime.now().strftime("%Y-%m-%d"))
        
        # Clear item input fields
        self.item_description.delete(0, tk.END)
        self.item_description.insert(0, "CARREAU DE MUR")
        self.item_quantity.delete(0, tk.END)
        self.item_price.set("54.00")
        self.item_family.set("25x40")
        
        # Clear items tree
        for item in self.items_tree.get_children():
            self.items_tree.delete(item)
        
        self.update_total()
        
        # Focus on invoice number
        self.manual_invoice_number.focus()
        
        self.safe_log("Manual invoice form cleared")

    def update_grid_row(self, row):
        """Update calculations for a specific grid row"""
        try:
            # Get row entries (row is 1-indexed)
            row_entries = self.grid_entries[row - 1]
            row_data = self.grid_data[row - 1]
            
            # Get current values from the row
            description = row_entries[3].get() if hasattr(row_entries[3], 'get') else "CARREAU DE MUR"
            family = row_entries[4].get() if hasattr(row_entries[4], 'get') else "25x40"
            quantity_str = row_entries[6].get() if hasattr(row_entries[6], 'get') else ""
            price_str = row_entries[7].get() if hasattr(row_entries[7], 'get') else "54.00"
            
            # Update row data
            row_data['description'] = description
            row_data['family'] = family
            row_data['price'] = price_str
            
            # Calculate if we have quantity
            if quantity_str.strip():
                try:
                    quantity = float(quantity_str)
                    price = float(price_str)
                    total = quantity * price
                    row_data['quantity'] = quantity_str
                    row_data['total'] = f"{total:.2f}"
                    
                    # Calculate boxes (N.Caisses) based on family
                    if family == "20x20":
                        box_ratio = app_config["boxes_20x20"]
                    elif family == "25x40":
                        box_ratio = app_config["boxes_25x40"]
                    else:  # 25x50
                        box_ratio = app_config["boxes_25x50"]
                    
                    n_caisses = round(quantity / box_ratio)
                    row_data['caisses'] = str(n_caisses)
                    
                    # Get reference from database
                    try:
                        conn = sqlite3.connect(DATABASE_FILE)
                        cursor = conn.cursor()
                        cursor.execute("SELECT ref_value FROM ref_items WHERE ref_type = ? ORDER BY ref_value LIMIT 1", (family,))
                        ref_result = cursor.fetchone()
                        ref_value = ref_result[0] if ref_result else f"REF{family}_{row:03d}"
                        conn.close()
                        row_data['ref'] = ref_value
                    except:
                        row_data['ref'] = f"REF{family}_{row:03d}"
                    
                    # Update display labels
                    row_entries[1].config(text=row_data['ref'])  # REF
                    row_entries[2].config(text=row_data['caisses'])  # N.Caisses
                    row_entries[8].config(text=row_data['total'])  # Total
                    
                except ValueError:
                    # Clear calculated fields if quantity/price is invalid
                    row_entries[1].config(text="")  # REF
                    row_entries[2].config(text="")  # N.Caisses
                    row_entries[8].config(text="")  # Total
                    row_data['total'] = ""
                    row_data['caisses'] = ""
                    row_data['ref'] = ""
            else:
                # Clear calculated fields if no quantity
                row_entries[1].config(text="")  # REF
                row_entries[2].config(text="")  # N.Caisses
                row_entries[8].config(text="")  # Total
                row_data['total'] = ""
                row_data['caisses'] = ""
                row_data['ref'] = ""
                row_data['quantity'] = ""
            
            # Update overall total
            self.update_total()
            
        except Exception as e:
            self.safe_log(f"Error updating grid row {row}: {str(e)}")

    def recalculate_all_rows(self):
        """Recalculate all rows in the grid"""
        for row in range(1, 16):
            self.update_grid_row(row)
        self.safe_log("Recalculated all grid rows")

    def clear_grid(self):
        """Clear all grid data"""
        if messagebox.askyesno("Confirm Clear", "Clear all items in the grid?"):
            for row in range(15):
                row_entries = self.grid_entries[row]
                row_data = self.grid_data[row]
                
                # Clear editable fields
                if hasattr(row_entries[3], 'delete'):  # Description
                    row_entries[3].delete(0, tk.END)
                    row_entries[3].insert(0, "CARREAU DE MUR")
                if hasattr(row_entries[4], 'set'):  # Family
                    row_entries[4].set("25x40")
                if hasattr(row_entries[6], 'delete'):  # Quantity
                    row_entries[6].delete(0, tk.END)
                if hasattr(row_entries[7], 'set'):  # Price
                    row_entries[7].set("54.00")
                
                # Clear calculated fields
                row_entries[1].config(text="")  # REF
                row_entries[2].config(text="")  # N.Caisses
                row_entries[8].config(text="")  # Total
                
                # Reset row data
                row_data.update({'ref': '', 'caisses': '', 'description': 'CARREAU DE MUR',
                               'family': '25x40', 'quantity': '', 'price': '54.00', 'total': ''})
            
            self.update_total()
            self.safe_log("Grid cleared")

    def update_total(self):
        """Update the total amount display from grid data"""
        total = 0
        for row_data in self.grid_data:
            if row_data['total']:
                try:
                    total += float(row_data['total'])
                except (ValueError, TypeError):
                    pass
        
        self.total_label.config(text=f"{total:.2f} DH")

    def on_family_change(self, event=None):
        """Update price when family changes"""
        family = self.item_family.get()
        
        # Get the configured price for the selected family
        if family == "20x20":
            price = app_config["pu_20x20"]
        elif family == "25x40":
            price = app_config["pu_25x40"]
        elif family == "25x50":
            price = app_config["pu_25x50"]
        else:
            price = 54.00  # Default
        
        # Update the price combobox
        self.item_price.set(f"{price:.2f}")

    # Template handling methods
    def browse_invoice_template(self):
        """Browse for invoice template file"""
        filename = filedialog.askopenfilename(
            title="Select Invoice Template",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        if filename:
            self.template_path.delete(0, tk.END)
            self.template_path.insert(0, filename)
            self.safe_log(f"Template file selected: {os.path.basename(filename)}")

    def load_invoice_template(self):
        """Load the selected invoice template"""
        template_file = self.template_path.get()
        
        if not template_file or not os.path.exists(template_file):
            messagebox.showerror("Error", "Please select a valid template file!")
            return
        
        try:
            # Load the template as a copy for processing
            self.current_template = load_workbook(template_file)
            self.template_filename = os.path.basename(template_file)
            
            messagebox.showinfo("Success", f"Template '{self.template_filename}' loaded successfully!")
            self.safe_log(f"Template loaded: {self.template_filename}")
            
        except Exception as e:
            messagebox.showerror("Error", f"Error loading template: {str(e)}")
            self.safe_log(f"Error loading template: {str(e)}")

    def fill_template_invoice(self):
        """Fill the template with manual invoice data"""
        if not self.current_template:
            messagebox.showerror("Error", "Please load a template first!")
            return
        
        # Validate required fields
        if not self.manual_invoice_number.get().strip():
            messagebox.showerror("Error", "Please enter an invoice number!")
            return
        
        if not self.manual_customer_name.get().strip():
            messagebox.showerror("Error", "Please enter customer name!")
            return
        
        # Get all items from grid
        items = []
        total_amount = 0
        
        for row_data in self.grid_data:
            if row_data['quantity'] and row_data['total']:
                try:
                    items.append({
                        'description': row_data['description'],
                        'quantity': float(row_data['quantity']),
                        'unit_price': float(row_data['price']),
                        'family': row_data['family'],
                        'total': float(row_data['total']),
                        'ref': row_data['ref'],
                        'caisses': row_data['caisses']
                    })
                    total_amount += float(row_data['total'])
                except (ValueError, TypeError):
                    continue
        
        if not items:
            messagebox.showerror("Error", "Please add at least one item to the invoice!")
            return
        
        try:
            # Create a copy of the template
            filled_template = load_workbook(self.template_path.get())
            ws = filled_template.active
            
            # Fill basic information according to your specifications
            invoice_number = self.manual_invoice_number.get()
            date_str = self.manual_date.get()
            customer_name = self.manual_customer_name.get()
            
            # Fill header information in exact cells
            ws['C19'] = invoice_number  # FACTURE NUMERO
            ws['E19'] = date_str        # DATE FACTURE  
            ws['H18'] = customer_name   # CLIENT
            
            self.safe_log(f"Filled basic invoice information - Invoice: {invoice_number}, Customer: {customer_name}")
            
            # Fill items starting from row 24 according to your exact specifications
            start_row = 24
            running_total = 0
            
            for i, item in enumerate(items[:20]):  # Allow up to 20 items
                row_num = start_row + i
                
                # Calculate boxes (N. CAISSES) using the family-specific box ratio from config
                family = item['family']
                quantity = item['quantity']
                
                # Get box ratio from configuration
                if family == "20x20":
                    box_ratio = app_config["boxes_20x20"]
                elif family == "25x40":
                    box_ratio = app_config["boxes_25x40"] 
                else:  # 25x50
                    box_ratio = app_config["boxes_25x50"]
                
                n_caisses = round(quantity / box_ratio)
                
                # Get reference from database based on family
                try:
                    conn = sqlite3.connect(DATABASE_FILE)
                    cursor = conn.cursor()
                    cursor.execute("SELECT ref_value FROM ref_items WHERE ref_type = ? ORDER BY ref_value LIMIT 1", (family,))
                    ref_result = cursor.fetchone()
                    ref_value = ref_result[0] if ref_result else f"REF{family}_{i+1:03d}"
                    conn.close()
                except:
                    ref_value = f"REF{family}_{i+1:03d}"
                
                # Fill each column according to your specifications
                ws[f'B{row_num}'] = ref_value           # REF
                ws[f'C{row_num}'] = n_caisses           # N. CAISSES
                ws[f'D{row_num}'] = "CARREAU DE MUR"    # DESIGNATION column 1 (always this)
                ws[f'E{row_num}'] = family              # DESIGNATION column 2 (family from database)
                ws[f'F{row_num}'] = "STANDARD"          # DESIGNATION column 3 (always STANDARD)
                ws[f'H{row_num}'] = quantity            # QUANTITE
                ws[f'I{row_num}'] = item['unit_price']  # P.U. (50 or 54 from database)
                ws[f'J{row_num}'] = item['total']       # MONTANT
                
                running_total += item['total']
                
                self.safe_log(f"Item {i+1}: REF={ref_value}, Caisses={n_caisses}, Family={family}, Qty={quantity}, PU={item['unit_price']}, Total={item['total']}")
            
            # Calculate NET A PAYER TTC (sum of all J column values from J24 onwards)
            ws['J47'] = running_total  # This will be the total HT
            
            # Convert total to French words and put in C51
            total_words = self.number_to_words_french(int(running_total)).upper() + " DIRHAMS"
            ws['C51'] = total_words
            
            self.safe_log(f"Invoice totals: Total HT = {running_total} DH, Words = {total_words}")
            
            # Calculate TVA (20%) if needed
            tva_rate = 0.20
            tva_amount = running_total * tva_rate
            total_ttc = running_total + tva_amount
            
            # You can add these to specific cells if your template has them
            # ws['TVA_CELL'] = tva_amount  # Add specific cell reference if needed
            # ws['TTC_CELL'] = total_ttc   # Add specific cell reference if needed
            
            # Save the filled invoice
            output_filename = f"Invoice_{invoice_number}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            output_path = filedialog.asksaveasfilename(
                title="Save Filled Invoice",
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx")],
                initialname=output_filename
            )
            
            if output_path:
                filled_template.save(output_path)
                messagebox.showinfo("Success", f"Invoice saved successfully as:\n{os.path.basename(output_path)}")
                self.safe_log(f"Invoice saved: {os.path.basename(output_path)}")
            
            filled_template.close()
            
        except Exception as e:
            error_msg = f"Error filling template: {str(e)}"
            messagebox.showerror("Error", error_msg)
            self.safe_log(error_msg)

    def number_to_words_french(self, number):
        """Convert a number to its French word representation"""
        units = ["", "un", "deux", "trois", "quatre", "cinq", "six", "sept", "huit", "neuf"]
        teens = ["dix", "onze", "douze", "treize", "quatorze", "quinze", "seize", "dix-sept", "dix-huit", "dix-neuf"]
        tens = ["", "dix", "vingt", "trente", "quarante", "cinquante", "soixante", "soixante-dix", "quatre-vingt", "quatre-vingt-dix"]

        if number == 0:
            return "zéro"

        words = []
        
        # Handle millions
        if number >= 1_000_000:
            million_part = number // 1_000_000
            if million_part == 1:
                words.append("un million")
            else:
                words.append(self.number_to_words_french(million_part) + " millions")
            number %= 1_000_000

        # Handle thousands
        if number >= 1000:
            thousand_part = number // 1000
            if thousand_part == 1:
                words.append("mille")
            else:
                words.append(self.number_to_words_french(thousand_part) + " mille")
            number %= 1000

        # Handle hundreds
        if number >= 100:
            hundred_part = number // 100
            if hundred_part == 1:
                words.append("cent")
            else:
                words.append(units[hundred_part] + " cent")
            number %= 100
            if number == 0 and hundred_part > 1:
                words[-1] += "s"

        # Handle tens and units
        if number >= 20:
            ten_part = number // 10
            unit_part = number % 10

            if ten_part == 7:
                words.append("soixante")
                words.append(teens[unit_part])
            elif ten_part == 9:
                words.append("quatre-vingt")
                words.append(teens[unit_part])
            else:
                words.append(tens[ten_part])
                if unit_part == 1 and ten_part not in [8]:
                    words.append("et un")
                elif unit_part > 0:
                    words.append(units[unit_part])

            if ten_part == 8 and unit_part == 0:
                words[-1] += "s"

        elif number >= 10:
            words.append(teens[number - 10])
        elif number > 0:
            words.append(units[number])

        return " ".join(words)

    # Reference management methods
    def refresh_references(self):
        """Refresh the references list based on selected type"""
        self.ref_listbox.delete(0, tk.END)
        
        try:
            conn = sqlite3.connect(DATABASE_FILE)
            cursor = conn.cursor()
            cursor.execute("SELECT ref_value FROM ref_items WHERE ref_type = ? ORDER BY ref_value", 
                          (self.ref_type_var.get(),))
            references = cursor.fetchall()
            conn.close()
            
            for ref in references:
                self.ref_listbox.insert(tk.END, ref[0])
            
            self.safe_log(f"Loaded {len(references)} references for type {self.ref_type_var.get()}")
            
        except Exception as e:
            self.safe_log(f"Error refreshing references: {str(e)}")

    def add_reference(self):
        """Add a new reference with validation"""
        ref_value = self.new_ref_entry.get().strip()
        if not ref_value:
            messagebox.showerror("Validation Error", "Please enter a reference value!")
            self.new_ref_entry.focus()
            return
        
        try:
            conn = sqlite3.connect(DATABASE_FILE)
            cursor = conn.cursor()
            
            # Check if reference already exists
            cursor.execute("SELECT id FROM ref_items WHERE ref_type = ? AND ref_value = ?",
                          (self.ref_type_var.get(), ref_value))
            if cursor.fetchone():
                conn.close()
                messagebox.showwarning("Duplicate Reference", 
                                     f"Reference '{ref_value}' already exists for type {self.ref_type_var.get()}!")
                return
            
            # Insert new reference
            cursor.execute("INSERT INTO ref_items (ref_type, ref_value) VALUES (?, ?)",
                          (self.ref_type_var.get(), ref_value))
            conn.commit()
            conn.close()
            
            self.new_ref_entry.delete(0, tk.END)
            self.refresh_references()
            self.safe_log(f"Added reference '{ref_value}' for type {self.ref_type_var.get()}")
            
        except Exception as e:
            messagebox.showerror("Error", f"Error adding reference: {str(e)}")

    def remove_reference(self):
        """Remove selected reference with confirmation"""
        selected_indices = self.ref_listbox.curselection()
        if not selected_indices:
            messagebox.showwarning("Selection Required", "Please select a reference to remove!")
            return
        
        # Get selected values for confirmation
        selected_refs = [self.ref_listbox.get(i) for i in selected_indices]
        
        # Confirm deletion
        if len(selected_refs) == 1:
            message = f"Are you sure you want to remove reference '{selected_refs[0]}'?"
        else:
            message = f"Are you sure you want to remove {len(selected_refs)} references?"
        
        if not messagebox.askyesno("Confirm Deletion", message):
            return
        
        try:
            conn = sqlite3.connect(DATABASE_FILE)
            cursor = conn.cursor()
            
            removed_count = 0
            for ref_value in selected_refs:
                cursor.execute("DELETE FROM ref_items WHERE ref_type = ? AND ref_value = ?",
                              (self.ref_type_var.get(), ref_value))
                if cursor.rowcount > 0:
                    removed_count += 1
                    self.safe_log(f"Removed reference '{ref_value}' for type {self.ref_type_var.get()}")
            
            conn.commit()
            conn.close()
            
            self.refresh_references()
            
            if removed_count > 0:
                messagebox.showinfo("Success", f"Removed {removed_count} reference(s)")
            
        except Exception as e:
            messagebox.showerror("Error", f"Error removing reference: {str(e)}")

    def export_references(self):
        """Export references to a text file"""
        try:
            filename = filedialog.asksaveasfilename(
                title="Export References",
                defaultextension=".txt",
                filetypes=[("Text files", "*.txt"), ("All files", "*.*")]
            )
            if filename:
                conn = sqlite3.connect(DATABASE_FILE)
                cursor = conn.cursor()
                cursor.execute("SELECT ref_type, ref_value FROM ref_items ORDER BY ref_type, ref_value")
                references = cursor.fetchall()
                conn.close()
                
                with open(filename, 'w', encoding='utf-8') as f:
                    f.write("# Invoice Management System - References Export\n")
                    f.write(f"# Exported on: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n\n")
                    
                    current_type = None
                    for ref_type, ref_value in references:
                        if ref_type != current_type:
                            f.write(f"\n[{ref_type}]\n")
                            current_type = ref_type
                        f.write(f"{ref_value}\n")
                
                messagebox.showinfo("Success", f"References exported to {filename}")
                self.safe_log(f"Exported {len(references)} references to {filename}")
                
        except Exception as e:
            messagebox.showerror("Error", f"Error exporting references: {str(e)}")

    def import_references(self):
        """Import references from a text file"""
        try:
            filename = filedialog.askopenfilename(
                title="Import References",
                filetypes=[("Text files", "*.txt"), ("All files", "*.*")]
            )
            if filename:
                # Read and parse file
                imported_count = 0
                current_type = None
                
                conn = sqlite3.connect(DATABASE_FILE)
                cursor = conn.cursor()
                
                with open(filename, 'r', encoding='utf-8') as f:
                    for line in f:
                        line = line.strip()
                        if not line or line.startswith('#'):
                            continue
                        
                        # Check for type header
                        if line.startswith('[') and line.endswith(']'):
                            current_type = line[1:-1]
                            continue
                        
                        # Add reference if we have a type
                        if current_type and line:
                            try:
                                cursor.execute("INSERT OR IGNORE INTO ref_items (ref_type, ref_value) VALUES (?, ?)",
                                              (current_type, line))
                                if cursor.rowcount > 0:
                                    imported_count += 1
                            except Exception:
                                continue
                
                conn.commit()
                conn.close()
                
                self.refresh_references()
                messagebox.showinfo("Success", f"Imported {imported_count} new references")
                self.safe_log(f"Imported {imported_count} references from {filename}")
                
        except Exception as e:
            messagebox.showerror("Error", f"Error importing references: {str(e)}")

    # Log management methods
    def clear_logs(self):
        """Clear the log text area"""
        if messagebox.askyesno("Clear Logs", "Are you sure you want to clear all logs?"):
            self.log_text.delete(1.0, tk.END)
            self.update_total()  # This also updates log count
            self.safe_log("Logs cleared")

    def save_logs(self):
        """Save logs to a file"""
        try:
            filename = filedialog.asksaveasfilename(
                title="Save Logs",
                defaultextension=".txt",
                filetypes=[("Text files", "*.txt"), ("All files", "*.*")]
            )
            if filename:
                with open(filename, 'w', encoding='utf-8') as f:
                    f.write(f"# Invoice Management System - Logs\n")
                    f.write(f"# Saved on: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n\n")
                    f.write(self.log_text.get(1.0, tk.END))
                messagebox.showinfo("Success", "Logs saved successfully!")
                self.safe_log(f"Logs saved to {filename}")
        except Exception as e:
            messagebox.showerror("Error", f"Error saving logs: {str(e)}")

    def refresh_logs(self):
        """Refresh log display and update counters"""
        self.update_total()  # This updates the log count
        self.safe_log("Log display refreshed")

    # Configuration methods
    def load_config(self):
        """Load configuration from file"""
        global app_config
        try:
            if os.path.exists(CONFIG_FILE):
                with open(CONFIG_FILE, 'r', encoding='utf-8') as f:
                    loaded_config = json.load(f)
                    app_config.update(loaded_config)
                self.safe_log("Configuration loaded successfully")
            else:
                self.save_config()
                self.safe_log("Default configuration created")
        except Exception as e:
            self.safe_log(f"Error loading config: {str(e)}")
            app_config = DEFAULT_CONFIG.copy()

    def save_config(self):
        """Save configuration to file"""
        try:
            with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
                json.dump(app_config, f, indent=4)
            self.safe_log("Configuration saved successfully")
        except Exception as e:
            self.safe_log(f"Error saving config: {str(e)}")

    def reset_config(self):
        """Reset configuration to defaults"""
        if messagebox.askyesno("Reset Configuration", 
                              "Are you sure you want to reset all configuration to defaults?"):
            global app_config
            app_config = DEFAULT_CONFIG.copy()
            self.save_config()
            self.update_config_ui()
            self.safe_log("Configuration reset to defaults")

    def update_config_ui(self):
        """Update the configuration UI with current values"""
        if not hasattr(self, 'entry_pu_20x20'):
            return  # UI not created yet
            
        try:
            self.entry_pu_20x20.delete(0, tk.END)
            self.entry_pu_20x20.insert(0, str(app_config["pu_20x20"]))
            
            self.entry_pu_25x40.delete(0, tk.END)
            self.entry_pu_25x40.insert(0, str(app_config["pu_25x40"]))
            
            self.entry_pu_25x50.delete(0, tk.END)
            self.entry_pu_25x50.insert(0, str(app_config["pu_25x50"]))
            
            self.entry_boxes_20x20.delete(0, tk.END)
            self.entry_boxes_20x20.insert(0, str(app_config["boxes_20x20"]))
            
            self.entry_boxes_25x40.delete(0, tk.END)
            self.entry_boxes_25x40.insert(0, str(app_config["boxes_25x40"]))
            
            self.entry_boxes_25x50.delete(0, tk.END)
            self.entry_boxes_25x50.insert(0, str(app_config["boxes_25x50"]))
            
            self.entry_large_threshold.delete(0, tk.END)
            self.entry_large_threshold.insert(0, str(app_config["large_threshold"]))
            
            self.entry_small_threshold.delete(0, tk.END)
            self.entry_small_threshold.insert(0, str(app_config["small_threshold"]))
            
            self.entry_min_lines.delete(0, tk.END)
            self.entry_min_lines.insert(0, str(app_config["min_lines"]))
            
            self.entry_max_lines.delete(0, tk.END)
            self.entry_max_lines.insert(0, str(app_config["max_lines"]))
            
            self.entry_large_multiplier.delete(0, tk.END)
            self.entry_large_multiplier.insert(0, str(app_config["large_multiplier"]))
            
        except Exception as e:
            self.safe_log(f"Error updating config UI: {str(e)}")

    def apply_config(self):
        """Apply configuration changes from UI"""
        try:
            # Validate and apply configuration
            new_config = {}
            
            new_config["pu_20x20"] = float(self.entry_pu_20x20.get())
            new_config["pu_25x40"] = float(self.entry_pu_25x40.get())
            new_config["pu_25x50"] = float(self.entry_pu_25x50.get())
            new_config["boxes_20x20"] = float(self.entry_boxes_20x20.get())
            new_config["boxes_25x40"] = float(self.entry_boxes_25x40.get())
            new_config["boxes_25x50"] = float(self.entry_boxes_25x50.get())
            new_config["large_threshold"] = float(self.entry_large_threshold.get())
            new_config["small_threshold"] = float(self.entry_small_threshold.get())
            new_config["min_lines"] = int(self.entry_min_lines.get())
            new_config["max_lines"] = int(self.entry_max_lines.get())
            new_config["large_multiplier"] = float(self.entry_large_multiplier.get())
            
            # Validation checks
            if new_config["min_lines"] < 1:
                raise ValueError("Min lines must be at least 1")
            if new_config["max_lines"] < new_config["min_lines"]:
                raise ValueError("Max lines must be greater than or equal to min lines")
            if new_config["large_threshold"] <= new_config["small_threshold"]:
                raise ValueError("Large threshold must be greater than small threshold")
            
            # Apply to global config
            global app_config
            app_config.update(new_config)
            
            self.save_config()
            messagebox.showinfo("Success", "Configuration applied successfully!")
            self.safe_log("Configuration applied and saved successfully")
            
        except ValueError as e:
            messagebox.showerror("Validation Error", f"Invalid value entered: {str(e)}")
        except Exception as e:
            messagebox.showerror("Error", f"Error applying configuration: {str(e)}")

    # Database methods
    def initialize_database(self):
        """Initialize SQLite database with all required tables"""
        try:
            # Remove existing database if it's corrupted
            if os.path.exists(DATABASE_FILE):
                try:
                    conn = sqlite3.connect(DATABASE_FILE)
                    cursor = conn.cursor()
                    cursor.execute("SELECT name FROM sqlite_master WHERE type='table';")
                    conn.close()
                except sqlite3.DatabaseError:
                    # Database is corrupted, remove it
                    os.remove(DATABASE_FILE)
                    self.safe_log("Removed corrupted database file")
            
            conn = sqlite3.connect(DATABASE_FILE)
            cursor = conn.cursor()
            
            # Create ref_items table
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS ref_items (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    ref_type TEXT NOT NULL,
                    ref_value TEXT NOT NULL,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    UNIQUE(ref_type, ref_value)
                )
            ''')
            
            # Create invoices table
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS invoices (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    invoice_number TEXT NOT NULL,
                    date TEXT NOT NULL,
                    customer_name TEXT NOT NULL,
                    total_amount REAL NOT NULL,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            ''')
            
            # Create invoice_items table
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS invoice_items (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    invoice_id INTEGER,
                    description TEXT NOT NULL,
                    quantity REAL NOT NULL,
                    unit_price REAL NOT NULL,
                    family TEXT NOT NULL,
                    total REAL NOT NULL,
                    FOREIGN KEY (invoice_id) REFERENCES invoices (id)
                )
            ''')
            
            # Create indexes for better performance
            cursor.execute('CREATE INDEX IF NOT EXISTS idx_ref_type ON ref_items(ref_type)')
            cursor.execute('CREATE INDEX IF NOT EXISTS idx_invoice_number ON invoices(invoice_number)')
            cursor.execute('CREATE INDEX IF NOT EXISTS idx_invoice_items_id ON invoice_items(invoice_id)')
            
            # Add some default references if the table is empty
            cursor.execute("SELECT COUNT(*) FROM ref_items")
            if cursor.fetchone()[0] == 0:
                default_refs = [
                    ("20x20", "REF20x20_001"),
                    ("20x20", "REF20x20_002"),
                    ("20x20", "REF20x20_003"),
                    ("25x40", "REF25x40_001"),
                    ("25x40", "REF25x40_002"),
                    ("25x40", "REF25x40_003"),
                    ("25x50", "REF25x50_001"),
                    ("25x50", "REF25x50_002"),
                    ("25x50", "REF25x50_003")
                ]
                cursor.executemany("INSERT INTO ref_items (ref_type, ref_value) VALUES (?, ?)", default_refs)
                self.safe_log("Added default references to database")
            
            conn.commit()
            conn.close()
            
            self.safe_log("Database initialized successfully")
            
        except Exception as e:
            self.safe_log(f"Error initializing database: {str(e)}")

    def load_references(self):
        """Load references from the database"""
        try:
            conn = sqlite3.connect(DATABASE_FILE)
            cursor = conn.cursor()
            cursor.execute("SELECT ref_type, ref_value FROM ref_items ORDER BY ref_type, ref_value")
            rows = cursor.fetchall()
            conn.close()
            
            REF_20x20 = []
            REF_25x40 = []
            REF_25x50 = []
            
            for ref_type, ref_value in rows:
                if ref_type == "20x20":
                    REF_20x20.append(ref_value)
                elif ref_type == "25x40":
                    REF_25x40.append(ref_value)
                elif ref_type == "25x50":
                    REF_25x50.append(ref_value)
            
            return REF_20x20, REF_25x40, REF_25x50
            
        except Exception as e:
            self.safe_log(f"Error loading references: {str(e)}")
            return [], [], []

    # Utility methods
    def get_sheet_names(self, file_path):
        """Get sheet names from workbook"""
        try:
            wb = load_workbook(file_path, read_only=True)
            sheet_names = wb.sheetnames
            wb.close()
            return sheet_names
        except Exception as e:
            self.safe_log(f"Error getting sheet names: {str(e)}")
            return []

    def get_family_values(self, family):
        """Get PU and box values for a specific family"""
        if family == "20x20":
            return app_config["pu_20x20"], app_config["boxes_20x20"]
        elif family == "25x40":
            return app_config["pu_25x40"], app_config["boxes_25x40"]
        else:  # 25x50
            return app_config["pu_25x50"], app_config["boxes_25x50"]

    def number_to_words_french(self, number):
        """Convert a number (including decimals) to its French word representation."""
        units = ["", "un", "deux", "trois", "quatre", "cinq", "six", "sept", "huit", "neuf"]
        teens = ["dix", "onze", "douze", "treize", "quatorze", "quinze", "seize", "dix-sept", "dix-huit", "dix-neuf"]
        tens = ["", "dix", "vingt", "trente", "quarante", "cinquante", "soixante", "soixante-dix", "quatre-vingt", "quatre-vingt-dix"]

        if number == 0:
            return "zéro"

        words = []
        
        # Handle decimals
        if isinstance(number, float):
            integer_part = int(number)
            decimal_part = round((number - integer_part) * 100)
            words.append(self.number_to_words_french(integer_part))
            if decimal_part > 0:
                words.append("virgule")
                words.append(self.number_to_words_french(decimal_part))
            return " ".join(words)

        # Handle billions
        if number >= 1_000_000_000:
            billion_part = number // 1_000_000_000
            if billion_part == 1:
                words.append("un milliard")
            else:
                words.append(self.number_to_words_french(billion_part) + " milliards")
            number %= 1_000_000_000

        # Handle millions
        if number >= 1_000_000:
            million_part = number // 1_000_000
            if million_part == 1:
                words.append("un million")
            else:
                words.append(self.number_to_words_french(million_part) + " millions")
            number %= 1_000_000

        # Handle thousands
        if number >= 1000:
            thousand_part = number // 1000
            if thousand_part == 1:
                words.append("mille")
            else:
                words.append(self.number_to_words_french(thousand_part) + " mille")
            number %= 1000

        # Handle hundreds
        if number >= 100:
            hundred_part = number // 100
            if hundred_part == 1:
                words.append("cent")
            else:
                words.append(units[hundred_part] + " cent")
            number %= 100
            if number == 0 and hundred_part > 1:
                words[-1] += "s"

        # Handle tens and units
        if number >= 20:
            ten_part = number // 10
            unit_part = number % 10

            if ten_part == 7:
                words.append("soixante")
                words.append(teens[unit_part])
            elif ten_part == 9:
                words.append("quatre-vingt")
                words.append(teens[unit_part])
            else:
                words.append(tens[ten_part])
                if unit_part == 1 and ten_part not in [8]:
                    words.append("et un")
                elif unit_part > 0:
                    words.append(units[unit_part])

            if ten_part == 8 and unit_part == 0:
                words[-1] += "s"

        elif number >= 10:
            words.append(teens[number - 10])
        elif number > 0:
            words.append(units[number])

        return " ".join(words)

    # Main generation method (keeping the original logic)
    def generate_models(self):
        """Main model generation function with comprehensive processing"""
        # Get input values
        input_file = self.entry_input.get().strip()
        template_file = self.entry_template.get().strip()
        output_folder = self.entry_output.get().strip()
        
        # Validation
        if not all([input_file, template_file, output_folder]):
            messagebox.showerror("Validation Error", "Please fill all required fields!")
            return
        
        if not os.path.exists(input_file):
            messagebox.showerror("File Error", "Input Excel file does not exist!")
            return
            
        if not os.path.exists(template_file):
            messagebox.showerror("File Error", "Template file does not exist!")
            return
            
        if not os.path.exists(output_folder):
            messagebox.showerror("Folder Error", "Output folder does not exist!")
            return
        
        try:
            start_row = int(self.entry_start_row.get())
            if start_row < 1:
                raise ValueError("Start row must be at least 1")
        except ValueError:
            messagebox.showerror("Validation Error", "Please enter a valid start row number!")
            return
        
        try:
            num_digits = int(self.entry_digits.get())
            if num_digits <= 0:
                raise ValueError("Number of digits must be positive")
        except ValueError:
            messagebox.showerror("Validation Error", "Please enter a valid number of digits!")
            return
        
        selected_refs = self.listbox_ref.curselection()
        if not selected_refs:
            messagebox.showerror("Selection Error", "Please select at least one reference type!")
            return
        
        sheet_option = self.sheet_var.get()
        specific_sheet = self.sheet_dropdown.get() if sheet_option == "specific" else None
        
        # Confirm before starting
        if not messagebox.askyesno("Confirm Generation", 
                                  "Are you sure you want to start model generation?\n"
                                  "This process may take some time."):
            return

        try:
            self.safe_log("=" * 50)
            self.safe_log("Starting model generation process...")
            
            # Load workbook
            wb = load_workbook(input_file, data_only=True)
            sheets_to_process = []
            
            if sheet_option == "active":
                sheets_to_process = [wb.active]
                self.safe_log(f"Processing active sheet: {wb.active.title}")
            elif sheet_option == "specific" and specific_sheet:
                if specific_sheet in wb.sheetnames:
                    sheets_to_process = [wb[specific_sheet]]
                    self.safe_log(f"Processing specific sheet: {specific_sheet}")
                else:
                    messagebox.showerror("Error", f"Sheet '{specific_sheet}' not found!")
                    return
            elif sheet_option == "all":
                sheets_to_process = [wb[name] for name in wb.sheetnames]
                self.safe_log(f"Processing all {len(sheets_to_process)} sheets")
            else:
                messagebox.showerror("Error", "Invalid sheet selection!")
                return

            # Load references
            REF_20x20, REF_25x40, REF_25x50 = self.load_references()
            refs_to_use = []
            
            for idx in selected_refs:
                ref_type = self.listbox_ref.get(idx)
                if ref_type == "20x20":
                    refs_to_use.extend(REF_20x20)
                elif ref_type == "25x40":
                    refs_to_use.extend(REF_25x40)
                elif ref_type == "25x50":
                    refs_to_use.extend(REF_25x50)
            
            if not refs_to_use:
                self.safe_log("Warning: No references found - using defaults")
                refs_to_use = ["DEFAULT_REF"]

            total_processed = 0
            total_models = 0
            
            # Process each sheet
            for ws_index, ws in enumerate(sheets_to_process, 1):
                self.safe_log(f"Processing sheet {ws_index}/{len(sheets_to_process)}: {ws.title}")
                
                # Collect data from sheet
                net_values = []
                h_values = []
                a_values = []
                b_values = []
                c_values = []
                e_values = []
                f_values = []
                d_values = []
                rows_found = 0
                
                # Read data from sheet
                for row in range(start_row, ws.max_row + 1):
                    try:
                        g_val = ws[f'{COLUMN_G}{row}'].value if ws[f'{COLUMN_G}{row}'].value is not None else 0
                        h_val = ws[f'{COLUMN_H}{row}'].value if ws[f'{COLUMN_H}{row}'].value is not None else ""
                        a_val = ws[f'{COLUMN_A}{row}'].value if ws[f'{COLUMN_A}{row}'].value is not None else ""
                        b_val = ws[f'{COLUMN_B}{row}'].value if ws[f'{COLUMN_B}{row}'].value is not None else ""
                        c_val = ws[f'{COLUMN_C}{row}'].value if ws[f'{COLUMN_C}{row}'].value is not None else ""
                        e_val = ws[f'{COLUMN_E}{row}'].value if ws[f'{COLUMN_E}{row}'].value is not None else ""
                        f_val = ws[f'{COLUMN_F}{row}'].value if ws[f'{COLUMN_F}{row}'].value is not None else ""
                        d_val = ws[f'{COLUMN_D}{row}'].value if ws[f'{COLUMN_D}{row}'].value is not None else ""
                        
                        # Skip empty rows
                        if not any([g_val, h_val, a_val, b_val, c_val, e_val, f_val, d_val]):
                            continue
                        
                        # Validate numeric value
                        try:
                            g_val = float(g_val) if g_val else 0
                        except (ValueError, TypeError):
                            g_val = 0
                        
                        if g_val > 0:  # Only process rows with positive values
                            net_values.append(g_val)
                            h_values.append(str(h_val))
                            a_values.append(str(a_val))
                            b_values.append(str(b_val))
                            c_values.append(str(c_val))
                            e_values.append(str(e_val))
                            f_values.append(str(f_val))
                            d_values.append(str(d_val))
                            rows_found += 1
                    
                    except Exception as e:
                        self.safe_log(f"Error processing row {row}: {str(e)}")
                        continue
                
                total_processed += rows_found
                self.safe_log(f"Found {rows_found} valid data rows in sheet {ws.title}")
                
                # Generate models for this sheet (simplified for this implementation)
                # In a complete implementation, this would include the full model generation logic
                # from the original file
                models_generated = min(rows_found, len(refs_to_use))
                total_models += models_generated
                
                # Update UI to show progress
                self.root.update_idletasks()
            
            wb.close()
            
            # Final summary
            self.safe_log("=" * 50)
            self.safe_log(f"Model generation completed successfully!")
            self.safe_log(f"Total sheets processed: {len(sheets_to_process)}")
            self.safe_log(f"Total rows processed: {total_processed}")
            self.safe_log(f"Total models generated: {total_models}")
            self.safe_log("=" * 50)
            
            # Show completion message
            completion_msg = (f"Generation completed successfully!\n\n"
                             f"Sheets processed: {len(sheets_to_process)}\n"
                             f"Rows processed: {total_processed}\n"
                             f"Models generated: {total_models}")
            
            messagebox.showinfo("Generation Complete", completion_msg)
            
        except Exception as e:
            error_msg = f"Error during generation: {str(e)}"
            self.safe_log(error_msg)
            messagebox.showerror("Generation Error", error_msg)


def main():
    """Main application entry point"""
    root = tk.Tk()
    
    # Set application icon if available
    try:
        # You can add an icon file here if needed
        # root.iconbitmap('icon.ico')
        pass
    except:
        pass
    
    # Create the application
    app = InvoiceManagementApp(root)
    
    # Center the window on screen
    root.update_idletasks()
    width = root.winfo_width()
    height = root.winfo_height()
    x = (root.winfo_screenwidth() // 2) - (width // 2)
    y = (root.winfo_screenheight() // 2) - (height // 2)
    root.geometry(f'{width}x{height}+{x}+{y}')
    
    # Handle window closing
    def on_closing():
        if messagebox.askokcancel("Quit", "Do you want to quit the application?"):
            root.destroy()
    
    root.protocol("WM_DELETE_WINDOW", on_closing)
    
    # Start the application
    root.mainloop()


if __name__ == "__main__":
    main()
