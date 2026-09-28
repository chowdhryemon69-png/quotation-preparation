"""
Procurement Entry System - Main Desktop Interface.

Provides a dynamic, reactive data-entry form for procurement documentation:
1. Basic Info: Date picker/entry, user-editable Title/Subject.
2. Dynamic Categorization: Procurement Type & dependent Sub-Type dropdowns.
3. Item Count Control: Dynamic table row addition/removal preserving existing inputs.
4. Editable Table: SL, Name, Technical Specification, Unit (dropdown/custom), Quantity, Unit Rate, Line Total.
5. Real-Time Calculation: Calls the core calculation engine on every keystroke to update
   Base Value, 10% Profit, 2% Overhead, 5% AIT, 10% VAT, Grand Total, and Amount in Words.
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from pathlib import Path
from datetime import datetime
from decimal import Decimal, InvalidOperation
from typing import List, Dict, Any, Optional, Tuple

import os
import src.core.draft_storage as draft_storage
from src.core.models import (
    ProcurementItem,
    ProcurementRecord,
    EstimateSummary,
    EstimatePersonnel,
    BazarCommitteePersonnel,
)
from src.core.personnel_manager import (
    get_personnel_names,
    get_bazar_personnel_names_bn,
    get_personnel_by_name,
    get_default_estimate_personnel,
)
from src.core.categories import (
    PROCUREMENT_CATEGORIES,
    DEFAULT_UNITS,
    get_procurement_types,
    get_procurement_subtypes,
)
from src.core.calculator import calculate_estimate, round_monetary
from src.core.english_words import amount_to_english_words
from src.core.bangla_words import amount_to_bangla_words
from src.core.validation import validate_procurement_record
from src.generators.general_supply_generator import (
    GeneralSupplyEstimateGenerator,
    MadinaQuotationGenerator,
    RumiQuotationGenerator,
    generate_general_supply_documents,
    DEFAULT_OUTPUT_DIR,
)
from src.generators.stores_estimate_generator import StoresEstimateGenerator
from src.generators.stores_general_quotation_generator import StoresGeneralQuotationGenerator
from src.generators.bazar_committee_order_generator import BazarCommitteeOrderGenerator
from src.core.csv_generator import generate_csv_files

from src.core.output_manager import (
    get_procurement_output_dir,
    get_estimate_output_path,
    get_quotation_output_path,
    get_bazar_committee_order_output_path,
    DEFAULT_OUTPUT_BASE,
)
from src.core.template_resolver import (
    get_estimate_template,
    get_quotation_template,
    get_bazar_committee_order_template,
    is_template_available,
    find_template_file,
)


class ProcurementEntryWindow:
    """
    Main procurement data-entry window interface.
    Implements reactive calculation, dynamic row management, and data binding.
    """

    def __init__(self, root: Optional[tk.Tk] = None):
        self.own_root = root is None
        self.root = root or tk.Tk()
        self.root.title("Quotation Preparation System - Procurement Entry")
        self.root.geometry("1100x820")
        self.root.minsize(950, 700)

        # Style configuration
        self.style = ttk.Style(self.root)
        try:
            self.style.theme_use("clam")
        except Exception:
            pass

        # Data state
        self.row_widgets: List[Dict[str, Any]] = []
        self._suppress_events = False

        self._build_ui()
        self._init_defaults()

        # Center window and bring to foreground when running as standalone app
        if self.own_root:
            self.root.update_idletasks()
            screen_w = self.root.winfo_screenwidth()
            screen_h = self.root.winfo_screenheight()
            win_w = min(1100, max(950, screen_w - 50))
            win_h = min(820, max(700, screen_h - 100))
            pos_x = max(0, (screen_w - win_w) // 2)
            pos_y = max(0, (screen_h - win_h) // 2)
            self.root.geometry(f"{win_w}x{win_h}+{pos_x}+{pos_y}")

            self.root.deiconify()
            self.root.lift()
            self.root.attributes("-topmost", True)
            self.root.after_idle(self.root.attributes, "-topmost", False)
            self.root.focus_force()

    def _build_ui(self):
        """Construct the complete UI layout."""
        # Top Container for Basic Information
        top_frame = ttk.LabelFrame(self.root, text=" 1. Procurement Information ", padding=10)
        top_frame.pack(fill=tk.X, padx=12, pady=6)

        # Row 1: Date & Title
        lbl_date = ttk.Label(top_frame, text="Date (YYYY-MM-DD):", font=("Segoe UI", 9, "bold"))
        lbl_date.grid(row=0, column=0, sticky=tk.W, padx=5, pady=4)
        self.var_date = tk.StringVar(value=datetime.today().strftime("%Y-%m-%d"))
        self.ent_date = ttk.Entry(top_frame, textvariable=self.var_date, width=15)
        self.ent_date.grid(row=0, column=1, sticky=tk.W, padx=5, pady=4)

        lbl_title = ttk.Label(top_frame, text="Title / Subject:", font=("Segoe UI", 9, "bold"))
        lbl_title.grid(row=0, column=2, sticky=tk.W, padx=12, pady=4)
        self.var_title = tk.StringVar(
            value='Official Cost Estimate for "Procurement of Paints, Thinner, Red Oxide Primer, etc. for MMD1."'
        )
        self.ent_title = ttk.Entry(top_frame, textvariable=self.var_title, width=65)
        self.ent_title.grid(row=0, column=3, columnspan=3, sticky=tk.EW, padx=5, pady=4)

        # Row 2: Procurement Type, Sub-Type, Number of Items
        lbl_type = ttk.Label(top_frame, text="Procurement Type:", font=("Segoe UI", 9, "bold"))
        lbl_type.grid(row=1, column=0, sticky=tk.W, padx=5, pady=6)
        self.var_type = tk.StringVar(value="Stores")
        self.cmb_type = ttk.Combobox(
            top_frame,
            textvariable=self.var_type,
            values=get_procurement_types(),
            state="readonly",
            width=14,
        )
        self.cmb_type.grid(row=1, column=1, sticky=tk.W, padx=5, pady=6)
        self.cmb_type.bind("<<ComboboxSelected>>", self._on_type_changed)

        lbl_subtype = ttk.Label(top_frame, text="Sub-Type:", font=("Segoe UI", 9, "bold"))
        lbl_subtype.grid(row=1, column=2, sticky=tk.W, padx=12, pady=6)
        self.var_subtype = tk.StringVar(value="General")
        self.cmb_subtype = ttk.Combobox(
            top_frame,
            textvariable=self.var_subtype,
            values=get_procurement_subtypes("Stores"),
            state="readonly",
            width=16,
        )
        self.cmb_subtype.grid(row=1, column=3, sticky=tk.W, padx=5, pady=6)

        lbl_items_count = ttk.Label(top_frame, text="Number of Items:", font=("Segoe UI", 9, "bold"))
        lbl_items_count.grid(row=1, column=4, sticky=tk.W, padx=12, pady=6)
        self.var_item_count = tk.StringVar(value="5")
        self.spn_item_count = ttk.Spinbox(
            top_frame,
            from_=1,
            to=200,
            textvariable=self.var_item_count,
            width=6,
            command=self._on_item_count_spin,
        )
        self.spn_item_count.grid(row=1, column=5, sticky=tk.W, padx=5, pady=6)
        self.spn_item_count.bind("<Return>", lambda e: self._on_item_count_changed())
        self.spn_item_count.bind("<FocusOut>", lambda e: self._on_item_count_changed())

        top_frame.columnconfigure(3, weight=1)

        # Middle Container: Scrollable Procurement Table
        mid_frame = ttk.LabelFrame(self.root, text=" 2. Editable Procurement Item Schedule ", padding=6)
        mid_frame.pack(fill=tk.BOTH, expand=True, padx=12, pady=4)

        # Table Header
        hdr_frame = ttk.Frame(mid_frame)
        hdr_frame.pack(fill=tk.X, padx=2, pady=(2, 4))

        col_configs = [
            ("SL", 45, tk.CENTER),
            ("Name / Description", 240, tk.W),
            ("Technical Specification", 320, tk.W),
            ("Unit", 95, tk.CENTER),
            ("Quantity", 95, tk.E),
            ("Unit Rate (Tk)", 110, tk.E),
            ("Line Total (Tk)", 125, tk.E),
        ]

        for title, width, anchor in col_configs:
            lbl = ttk.Label(
                hdr_frame,
                text=title,
                font=("Segoe UI", 9, "bold"),
                anchor=anchor,
                relief=tk.GROOVE,
                padding=(4, 4),
            )
            lbl.pack(side=tk.LEFT, fill=tk.X, expand=(title in ("Name / Description", "Technical Specification")), padx=1)

        # Canvas with Scrollbar for Rows
        canvas_container = ttk.Frame(mid_frame)
        canvas_container.pack(fill=tk.BOTH, expand=True)

        self.table_canvas = tk.Canvas(canvas_container, borderwidth=0, highlightthickness=0)
        self.table_scrollbar = ttk.Scrollbar(canvas_container, orient=tk.VERTICAL, command=self.table_canvas.yview)
        self.scrollable_table_frame = ttk.Frame(self.table_canvas)

        self.scrollable_table_frame.bind(
            "<Configure>",
            lambda e: self.table_canvas.configure(scrollregion=self.table_canvas.bbox("all")),
        )
        self.table_canvas_window = self.table_canvas.create_window(
            (0, 0), window=self.scrollable_table_frame, anchor="nw"
        )
        self.table_canvas.configure(yscrollcommand=self.table_scrollbar.set)

        self.table_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.table_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.table_canvas.bind(
            "<Configure>",
            lambda e: self.table_canvas.itemconfig(self.table_canvas_window, width=e.width),
        )

        # Mousewheel scroll binding
        self.table_canvas.bind_all("<MouseWheel>", self._on_mousewheel)

        # Action Buttons under Table
        btn_frame = ttk.Frame(mid_frame)
        btn_frame.pack(fill=tk.X, pady=(4, 2))
        btn_add = ttk.Button(btn_frame, text="+ Add Row", command=self.add_row)
        btn_add.pack(side=tk.LEFT, padx=4)
        btn_del = ttk.Button(btn_frame, text="- Remove Last Row", command=self.remove_last_row)
        btn_del.pack(side=tk.LEFT, padx=4)
        btn_clear = ttk.Button(btn_frame, text="Clear All Items", command=self.clear_items)
        btn_clear.pack(side=tk.LEFT, padx=4)

        ttk.Separator(btn_frame, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=8, pady=2)

        btn_save = ttk.Button(btn_frame, text="Save Draft", command=self.save_draft)
        btn_save.pack(side=tk.LEFT, padx=4)
        btn_load = ttk.Button(btn_frame, text="Load Draft", command=self.load_draft)
        btn_load.pack(side=tk.LEFT, padx=4)
        btn_new = ttk.Button(btn_frame, text="New / Clear", command=self.new_clear)
        btn_new.pack(side=tk.LEFT, padx=4)

        # Bottom Container: Calculation Breakdown & Words
        bottom_frame = ttk.LabelFrame(self.root, text=" 3. Official Cost Estimate Calculation (Live Breakdown) ", padding=8)
        bottom_frame.pack(fill=tk.X, padx=12, pady=6)

        calc_grid = ttk.Frame(bottom_frame)
        calc_grid.pack(fill=tk.X, padx=4)

        # Calculation summary labels
        lbl_style = ("Segoe UI", 9)
        val_style = ("Segoe UI", 9, "bold")

        ttk.Label(calc_grid, text="Base Value (Tk):", font=lbl_style).grid(row=0, column=0, sticky=tk.W, padx=6, pady=2)
        self.lbl_base_val = ttk.Label(calc_grid, text="0", font=val_style, foreground="#003366")
        self.lbl_base_val.grid(row=0, column=1, sticky=tk.E, padx=12, pady=2)

        ttk.Label(calc_grid, text="Contractor's Profit (10%):", font=lbl_style).grid(row=0, column=2, sticky=tk.W, padx=6, pady=2)
        self.lbl_profit_val = ttk.Label(calc_grid, text="0", font=val_style)
        self.lbl_profit_val.grid(row=0, column=3, sticky=tk.E, padx=12, pady=2)

        ttk.Label(calc_grid, text="Overhead / Establishment (2%):", font=lbl_style).grid(row=0, column=4, sticky=tk.W, padx=6, pady=2)
        self.lbl_overhead_val = ttk.Label(calc_grid, text="0", font=val_style)
        self.lbl_overhead_val.grid(row=0, column=5, sticky=tk.E, padx=12, pady=2)

        ttk.Label(calc_grid, text="AIT / Income Tax (5%):", font=lbl_style).grid(row=1, column=0, sticky=tk.W, padx=6, pady=2)
        self.lbl_ait_val = ttk.Label(calc_grid, text="0", font=val_style)
        self.lbl_ait_val.grid(row=1, column=1, sticky=tk.E, padx=12, pady=2)

        ttk.Label(calc_grid, text="VAT (10% on Grand Total):", font=lbl_style).grid(row=1, column=2, sticky=tk.W, padx=6, pady=2)
        self.lbl_vat_val = ttk.Label(calc_grid, text="0", font=val_style)
        self.lbl_vat_val.grid(row=1, column=3, sticky=tk.E, padx=12, pady=2)

        ttk.Label(calc_grid, text="Grand Total (Tk):", font=("Segoe UI", 10, "bold")).grid(row=1, column=4, sticky=tk.W, padx=6, pady=2)
        self.lbl_grand_total_val = ttk.Label(calc_grid, text="0", font=("Segoe UI", 11, "bold"), foreground="#006600")
        self.lbl_grand_total_val.grid(row=1, column=5, sticky=tk.E, padx=12, pady=2)

        # In Words Row
        words_frame = ttk.Frame(bottom_frame)
        words_frame.pack(fill=tk.X, padx=4, pady=(6, 2))
        ttk.Label(words_frame, text="In Words:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(6, 4))
        self.lbl_in_words = ttk.Label(
            words_frame,
            text="Zero Taka Only.",
            font=("Segoe UI", 9, "italic"),
            foreground="#333333",
            wraplength=850,
        )
        self.lbl_in_words.pack(side=tk.LEFT, fill=tk.X, expand=True)

        # 4. Estimate & Bazar Committee Personnel Selection
        pers_frame = ttk.LabelFrame(self.root, text=" 4. Personnel & Committee Selection (Estimate & Bazar Order) ", padding=6)
        pers_frame.pack(fill=tk.X, padx=12, pady=(2, 4))

        pers_names = get_personnel_names()
        bazar_names = get_bazar_personnel_names_bn()

        self.var_pers_sec = tk.StringVar(value="Md. Arkiarem Chowdhury Emon")
        self.var_pers_m1 = tk.StringVar(value="Tareque Ahmed")
        self.var_pers_m2 = tk.StringVar(value="Abhijit Chandra Paul")
        self.var_pers_chair = tk.StringVar(value="Md. Koysul Bari")
        self.var_pers_proposed = tk.StringVar(value="Md. Arkiarem Chowdhury Emon")
        self.var_pers_certified = tk.StringVar(value="Md. Koysul Bari")
        self.var_pers_approved = tk.StringVar(value="Mahmud Hasan")

        # Bazar Committee members (Bangla selection list)
        self.var_bazar_convener = tk.StringVar(value="জনাব মোঃ কায়সুল বারী")
        self.var_bazar_m1 = tk.StringVar(value="জনাব মোঃ রেজাউল করিম")
        self.var_bazar_m2 = tk.StringVar(value="জনাব মোঃ কামরুল হাসান")
        self.var_bazar_sec = tk.StringVar(value="জনাব মোঃ আরকিয়ারেম চৌধুরী ইমন")

        # Row 0: Estimate Committee (4 positions)
        ttk.Label(pers_frame, text="Member Sec.:", font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky=tk.W, padx=(4, 2), pady=2)
        self.cmb_pers_sec = ttk.Combobox(pers_frame, textvariable=self.var_pers_sec, values=pers_names, state="readonly", width=22)
        self.cmb_pers_sec.grid(row=0, column=1, sticky=tk.W, padx=(2, 8), pady=2)

        ttk.Label(pers_frame, text="Member (1):", font=("Segoe UI", 9, "bold")).grid(row=0, column=2, sticky=tk.W, padx=(4, 2), pady=2)
        self.cmb_pers_m1 = ttk.Combobox(pers_frame, textvariable=self.var_pers_m1, values=pers_names, state="readonly", width=20)
        self.cmb_pers_m1.grid(row=0, column=3, sticky=tk.W, padx=(2, 8), pady=2)

        ttk.Label(pers_frame, text="Member (2):", font=("Segoe UI", 9, "bold")).grid(row=0, column=4, sticky=tk.W, padx=(4, 2), pady=2)
        self.cmb_pers_m2 = ttk.Combobox(pers_frame, textvariable=self.var_pers_m2, values=pers_names, state="readonly", width=20)
        self.cmb_pers_m2.grid(row=0, column=5, sticky=tk.W, padx=(2, 8), pady=2)

        ttk.Label(pers_frame, text="Chairperson:", font=("Segoe UI", 9, "bold")).grid(row=0, column=6, sticky=tk.W, padx=(4, 2), pady=2)
        self.cmb_pers_chair = ttk.Combobox(pers_frame, textvariable=self.var_pers_chair, values=pers_names, state="readonly", width=20)
        self.cmb_pers_chair.grid(row=0, column=7, sticky=tk.W, padx=(2, 4), pady=2)

        # Row 1: Approval block (3 positions)
        ttk.Label(pers_frame, text="Proposed by:", font=("Segoe UI", 9)).grid(row=1, column=0, sticky=tk.W, padx=(4, 2), pady=2)
        self.cmb_pers_prop = ttk.Combobox(pers_frame, textvariable=self.var_pers_proposed, values=pers_names, state="readonly", width=22)
        self.cmb_pers_prop.grid(row=1, column=1, sticky=tk.W, padx=(2, 8), pady=2)

        ttk.Label(pers_frame, text="Certified by:", font=("Segoe UI", 9)).grid(row=1, column=2, sticky=tk.W, padx=(4, 2), pady=2)
        self.cmb_pers_cert = ttk.Combobox(pers_frame, textvariable=self.var_pers_certified, values=pers_names, state="readonly", width=20)
        self.cmb_pers_cert.grid(row=1, column=3, sticky=tk.W, padx=(2, 8), pady=2)

        ttk.Label(pers_frame, text="Approved by:", font=("Segoe UI", 9)).grid(row=1, column=4, sticky=tk.W, padx=(4, 2), pady=2)
        self.cmb_pers_appr = ttk.Combobox(pers_frame, textvariable=self.var_pers_approved, values=pers_names, state="readonly", width=20)
        self.cmb_pers_appr.grid(row=1, column=5, sticky=tk.W, padx=(2, 8), pady=2)

        # Row 2: Separator for Bazar Committee
        ttk.Separator(pers_frame, orient=tk.HORIZONTAL).grid(row=2, column=0, columnspan=8, sticky="ew", pady=(4, 3))

        # Row 3: Bazar Committee (4 positions with Bangla names)
        ttk.Label(pers_frame, text="Bazar Convener:", font=("Segoe UI", 9, "bold")).grid(row=3, column=0, sticky=tk.W, padx=(4, 2), pady=2)
        self.cmb_bazar_convener = ttk.Combobox(pers_frame, textvariable=self.var_bazar_convener, values=bazar_names, state="readonly", width=22)
        self.cmb_bazar_convener.grid(row=3, column=1, sticky=tk.W, padx=(2, 8), pady=2)

        ttk.Label(pers_frame, text="Bazar Member 1:", font=("Segoe UI", 9, "bold")).grid(row=3, column=2, sticky=tk.W, padx=(4, 2), pady=2)
        self.cmb_bazar_m1 = ttk.Combobox(pers_frame, textvariable=self.var_bazar_m1, values=bazar_names, state="readonly", width=20)
        self.cmb_bazar_m1.grid(row=3, column=3, sticky=tk.W, padx=(2, 8), pady=2)

        ttk.Label(pers_frame, text="Bazar Member 2:", font=("Segoe UI", 9, "bold")).grid(row=3, column=4, sticky=tk.W, padx=(4, 2), pady=2)
        self.cmb_bazar_m2 = ttk.Combobox(pers_frame, textvariable=self.var_bazar_m2, values=bazar_names, state="readonly", width=20)
        self.cmb_bazar_m2.grid(row=3, column=5, sticky=tk.W, padx=(2, 8), pady=2)

        ttk.Label(pers_frame, text="Bazar Member Sec:", font=("Segoe UI", 9, "bold")).grid(row=3, column=6, sticky=tk.W, padx=(4, 2), pady=2)
        self.cmb_bazar_sec = ttk.Combobox(pers_frame, textvariable=self.var_bazar_sec, values=bazar_names, state="readonly", width=20)
        self.cmb_bazar_sec.grid(row=3, column=7, sticky=tk.W, padx=(2, 4), pady=2)

        # 5. Document Generation (DOCX)
        gen_frame = ttk.LabelFrame(self.root, text=" 5. Document Generation (DOCX) ", padding=8)
        gen_frame.pack(fill=tk.X, padx=12, pady=(2, 6))

        btn_gen_est = ttk.Button(gen_frame, text="Generate Estimate", command=self.generate_estimate)
        btn_gen_est.pack(side=tk.LEFT, padx=5)

        btn_gen_quot = ttk.Button(gen_frame, text="Generate Quotation", command=self.generate_quotations)
        btn_gen_quot.pack(side=tk.LEFT, padx=5)

        btn_gen_bazar = ttk.Button(gen_frame, text="Generate Bazar Committee Order", command=self.generate_bazar_committee_order)
        btn_gen_bazar.pack(side=tk.LEFT, padx=5)

        btn_gen_est_quot = ttk.Button(gen_frame, text="Generate Estimate & Quotation", command=self.generate_estimate_and_quotations)
        btn_gen_est_quot.pack(side=tk.LEFT, padx=5)

        btn_gen_csv = ttk.Button(gen_frame, text="Generate CSV", command=self.generate_csv)
        btn_gen_csv.pack(side=tk.LEFT, padx=5)

        btn_gen_all = ttk.Button(gen_frame, text="Generate All", command=self.generate_all_documents)
        btn_gen_all.pack(side=tk.LEFT, padx=5)

        ttk.Separator(gen_frame, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=6, pady=2)

        btn_open_folder = ttk.Button(gen_frame, text="Open Output Folder", command=self.open_output_folder)
        btn_open_folder.pack(side=tk.LEFT, padx=5)

        # Status / Validation Message Bar
        self.var_status = tk.StringVar(value="Ready. Enter procurement item quantities and rates.")
        lbl_status = ttk.Label(self.root, textvariable=self.var_status, relief=tk.SUNKEN, anchor=tk.W, padding=(8, 3))
        lbl_status.pack(fill=tk.X, side=tk.BOTTOM)

    def _init_defaults(self):
        """Populate initial 5 rows."""
        self.set_item_count(5)

    def _on_mousewheel(self, event):
        """Scroll canvas on mouse wheel."""
        if event.delta:
            self.table_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    def _on_type_changed(self, event=None):
        """When procurement type changes, update subtype options dynamically."""
        ptype = self.var_type.get()
        subtypes = get_procurement_subtypes(ptype)
        self.cmb_subtype.configure(values=subtypes)
        if subtypes:
            self.var_subtype.set(subtypes[0])
        else:
            self.var_subtype.set("")

    def _on_item_count_spin(self):
        """Handle spinbox click."""
        self._on_item_count_changed()

    def _on_item_count_changed(self):
        """Synchronize table rows with Number of Items input."""
        try:
            val = int(self.var_item_count.get().strip())
            if val < 1:
                val = 1
                self.var_item_count.set("1")
            self.set_item_count(val)
        except ValueError:
            self.var_item_count.set(str(len(self.row_widgets)))

    def set_procurement_type(self, ptype: str, subtype: Optional[str] = None):
        """Programmatic helper to set procurement type and update subtypes."""
        if ptype in PROCUREMENT_CATEGORIES:
            self.var_type.set(ptype)
            self._on_type_changed()
            if subtype and subtype in PROCUREMENT_CATEGORIES[ptype]:
                self.var_subtype.set(subtype)

    def set_item_count(self, target_count: int):
        """
        Dynamically adjust table to target_count rows.
        Preserves existing entered rows; appends new blank rows or removes surplus.
        """
        if target_count < 1:
            target_count = 1

        current_count = len(self.row_widgets)
        if target_count == current_count:
            return

        if target_count > current_count:
            # Append rows
            for i in range(current_count + 1, target_count + 1):
                self._create_row_widget(i)
        else:
            # Truncate surplus rows while preserving existing rows
            for _ in range(current_count - target_count):
                row_data = self.row_widgets.pop()
                row_data["frame"].destroy()

        self.var_item_count.set(str(target_count))
        self._renumber_rows()
        self.recalculate()

    def add_row(self):
        """Add a single row at the bottom."""
        new_count = len(self.row_widgets) + 1
        self.set_item_count(new_count)

    def remove_last_row(self):
        """Remove the last row if more than 1 row exists."""
        if len(self.row_widgets) > 1:
            self.set_item_count(len(self.row_widgets) - 1)

    def clear_items(self):
        """Clear all inputs in the table, resetting to 1 blank row."""
        for r in self.row_widgets:
            r["frame"].destroy()
        self.row_widgets.clear()
        self.set_item_count(1)

    def save_draft(self, file_path: Optional[str] = None) -> Optional[Path]:
        """
        Save current procurement inputs to a JSON draft file without modifying form data.
        Returns the saved Path on success, or None on cancel/failure.
        """
        draft_storage.ensure_drafts_dir()

        if not file_path:
            safe_title = "".join(c for c in self.var_title.get() if c.isalnum() or c in (" ", "_", "-")).strip().replace(" ", "_")
            if len(safe_title) > 30:
                safe_title = safe_title[:30]
            date_str = self.var_date.get().strip() or datetime.today().strftime("%Y-%m-%d")
            default_name = f"draft_{date_str}_{safe_title or 'procurement'}.json"

            file_path = filedialog.asksaveasfilename(
                initialdir=str(draft_storage.DRAFTS_DIR),
                initialfile=default_name,
                title="Save Procurement Draft",
                defaultextension=".json",
                filetypes=[("JSON Files", "*.json"), ("All Files", "*.*")],
            )
            if not file_path:
                return None

        # Collect items from current form inputs
        items: List[ProcurementItem] = []
        for idx, row in enumerate(self.row_widgets, start=1):
            desc = row["var_desc"].get().strip()
            spec = row["var_spec"].get().strip()
            unit = row["var_unit"].get().strip() or "Nos"
            qty_raw = row["var_qty"].get().strip().replace(",", "")
            rate_raw = row["var_rate"].get().strip().replace(",", "")

            # If row is completely blank and other items already exist, skip it
            if not desc and not spec and (not rate_raw or rate_raw == "0") and len(self.row_widgets) > 1 and len(items) > 0:
                continue

            try:
                qty_dec = Decimal(qty_raw) if qty_raw and Decimal(qty_raw) > 0 else Decimal("1")
            except (InvalidOperation, ValueError):
                qty_dec = Decimal("1")

            try:
                rate_dec = Decimal(rate_raw) if rate_raw and Decimal(rate_raw) >= 0 else Decimal("0")
            except (InvalidOperation, ValueError):
                rate_dec = Decimal("0")

            items.append(
                ProcurementItem(
                    serial_no=len(items) + 1,
                    description=desc if desc else f"Item {len(items) + 1}",
                    specification=spec,
                    quantity=qty_dec,
                    unit=unit,
                    base_rate=rate_dec,
                )
            )

        if not items:
            items.append(
                ProcurementItem(
                    serial_no=1,
                    description="Procurement Item",
                    specification="",
                    quantity=Decimal("1"),
                    unit="Nos",
                    base_rate=Decimal("0"),
                )
            )

        record = ProcurementRecord(
            date=self.var_date.get().strip() or datetime.today().strftime("%Y-%m-%d"),
            title=self.var_title.get().strip() or "Procurement Cost Estimate",
            procurement_type=self.var_type.get().strip() or "Stores",
            procurement_subtype=self.var_subtype.get().strip() or "General",
            items=items,
            estimate_personnel=self.build_estimate_personnel(),
            bazar_committee_personnel=self.build_bazar_committee_personnel(),
        )

        try:
            saved_path = draft_storage.save_draft(record, file_path)
            self.var_status.set(f"Draft successfully saved: {saved_path.name}")
            messagebox.showinfo(
                "Draft Saved",
                f"Draft successfully saved ({len(items)} items):\n{saved_path.name}",
            )
            return saved_path
        except Exception as ex:
            messagebox.showerror("Save Draft Error", f"Failed to save draft:\n{ex}")
            return None

    def load_draft(self, file_path: Optional[str] = None) -> bool:
        """
        Load and populate procurement inputs from a JSON draft file.
        If cancelled or invalid, existing form data is left 100% untouched.
        """
        draft_storage.ensure_drafts_dir()

        if not file_path:
            file_path = filedialog.askopenfilename(
                initialdir=str(draft_storage.DRAFTS_DIR),
                title="Load Procurement Draft",
                filetypes=[("JSON Files", "*.json"), ("All Files", "*.*")],
            )
            if not file_path:
                return False

        try:
            record = draft_storage.load_draft(file_path)
        except Exception as ex:
            messagebox.showerror(
                "Load Draft Error",
                f"Failed to load draft file:\n{ex}\n\nExisting form data has been left intact.",
            )
            return False

        # Populate form cleanly
        self.var_date.set(record.date)
        self.var_title.set(record.title)
        self.set_procurement_type(record.procurement_type, record.procurement_subtype)

        # Set rows to match draft item count
        target_count = len(record.items) if record.items else 1
        self.set_item_count(target_count)

        for idx, item in enumerate(record.items):
            self.set_row_data(
                row_index=idx,
                description=item.description,
                quantity=item.quantity,
                unit_rate=item.base_rate,
                unit=item.unit,
                specification=item.specification or "",
            )

        if record.estimate_personnel:
            ep = record.estimate_personnel
            if ep.member_secretary and ep.member_secretary.name_en:
                self.var_pers_sec.set(ep.member_secretary.name_en)
            if ep.member_1 and ep.member_1.name_en:
                self.var_pers_m1.set(ep.member_1.name_en)
            if ep.member_2 and ep.member_2.name_en:
                self.var_pers_m2.set(ep.member_2.name_en)
            if ep.chairperson and ep.chairperson.name_en:
                self.var_pers_chair.set(ep.chairperson.name_en)
            if ep.proposed_by and ep.proposed_by.name_en:
                self.var_pers_proposed.set(ep.proposed_by.name_en)
            elif ep.prepared_by and ep.prepared_by.name_en:
                self.var_pers_proposed.set(ep.prepared_by.name_en)
            if ep.certified_by and ep.certified_by.name_en:
                self.var_pers_certified.set(ep.certified_by.name_en)
            elif ep.checked_by and ep.checked_by.name_en:
                self.var_pers_certified.set(ep.checked_by.name_en)
            if ep.approved_by and ep.approved_by.name_en:
                self.var_pers_approved.set(ep.approved_by.name_en)

        if record.bazar_committee_personnel:
            bp = record.bazar_committee_personnel
            if bp.president:
                self.var_bazar_convener.set(bp.president.name_bn or bp.president.name_en)
            if bp.member_1:
                self.var_bazar_m1.set(bp.member_1.name_bn or bp.member_1.name_en)
            if bp.member_2:
                self.var_bazar_m2.set(bp.member_2.name_bn or bp.member_2.name_en)
            if bp.member_secretary:
                self.var_bazar_sec.set(bp.member_secretary.name_bn or bp.member_secretary.name_en)

        self.recalculate()
        filename = Path(file_path).name
        self.var_status.set(f"Draft loaded successfully: {filename} ({len(record.items)} items).")
        messagebox.showinfo(
            "Draft Loaded",
            f"Successfully loaded {len(record.items)} item(s) from:\n{filename}",
        )
        return True

    def new_clear(self) -> bool:
        """
        Prompt user to confirm clearing the form. If confirmed, reset to initial state.
        """
        has_data = any(
            r["var_desc"].get().strip()
            or r["var_spec"].get().strip()
            or (r["var_rate"].get().strip() and r["var_rate"].get().strip() != "0")
            for r in self.row_widgets
        ) or len(self.row_widgets) > 5

        if has_data:
            confirm = messagebox.askyesno(
                "Confirm New / Clear",
                "Are you sure you want to clear all inputs and start a new procurement entry?\n\n"
                "Any unsaved changes will be lost.",
                icon="warning",
            )
            if not confirm:
                return False

        # Reset form fields
        self.var_date.set(datetime.today().strftime("%Y-%m-%d"))
        self.var_title.set(
            'Official Cost Estimate for "Procurement of Paints, Thinner, Red Oxide Primer, etc. for MMD1."'
        )
        self.set_procurement_type("Stores", "General")

        # Reset personnel to defaults
        self.var_pers_sec.set("Md. Arkiarem Chowdhury Emon")
        self.var_pers_m1.set("Tareque Ahmed")
        self.var_pers_m2.set("Abhijit Chandra Paul")
        self.var_pers_chair.set("Md. Koysul Bari")
        self.var_pers_proposed.set("Md. Arkiarem Chowdhury Emon")
        self.var_pers_certified.set("Md. Koysul Bari")
        self.var_pers_approved.set("Mahmud Hasan")

        # Reset Bazar Committee members (Bangla names)
        self.var_bazar_convener.set("জনাব মোঃ কায়সুল বারী")
        self.var_bazar_m1.set("জনাব মোঃ রেজাউল করিম")
        self.var_bazar_m2.set("জনাব মোঃ কামরুল হাসান")
        self.var_bazar_sec.set("জনাব মোঃ আরকিয়ারেম চৌধুরী ইমন")

        for r in self.row_widgets:
            r["frame"].destroy()
        self.row_widgets.clear()
        self.set_item_count(5)
        self.recalculate()
        self.var_status.set("New procurement entry initialized.")
        return True

    def _create_row_widget(self, serial_no: int):
        """Create a single editable row inside the scrollable table frame."""
        row_frame = ttk.Frame(self.scrollable_table_frame)
        row_frame.pack(fill=tk.X, expand=True, pady=1)

        # 1. SL Label (Fixed width 45)
        lbl_sl = ttk.Label(row_frame, text=str(serial_no), width=5, anchor=tk.CENTER)
        lbl_sl.pack(side=tk.LEFT, padx=1)

        # 2. Name / Description
        var_desc = tk.StringVar()
        ent_desc = ttk.Entry(row_frame, textvariable=var_desc, width=32)
        ent_desc.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=1)

        # 3. Technical Specification
        var_spec = tk.StringVar()
        ent_spec = ttk.Entry(row_frame, textvariable=var_spec, width=42)
        ent_spec.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=1)

        # 4. Unit (Combobox with common units, allows custom input)
        var_unit = tk.StringVar(value="Nos")
        cmb_unit = ttk.Combobox(row_frame, textvariable=var_unit, values=DEFAULT_UNITS, width=10)
        cmb_unit.pack(side=tk.LEFT, padx=1)

        # 5. Quantity (Numeric entry)
        var_qty = tk.StringVar(value="1")
        ent_qty = ttk.Entry(row_frame, textvariable=var_qty, width=12, justify=tk.RIGHT)
        ent_qty.pack(side=tk.LEFT, padx=1)

        # 6. Unit Rate (Numeric entry)
        var_rate = tk.StringVar(value="0")
        ent_rate = ttk.Entry(row_frame, textvariable=var_rate, width=14, justify=tk.RIGHT)
        ent_rate.pack(side=tk.LEFT, padx=1)

        # 7. Line Total (Read-only display)
        var_total = tk.StringVar(value="0")
        lbl_total = ttk.Label(row_frame, textvariable=var_total, width=16, anchor=tk.E, font=("Segoe UI", 9, "bold"))
        lbl_total.pack(side=tk.LEFT, padx=2)

        # Store widget references
        row_dict = {
            "serial_no": serial_no,
            "frame": row_frame,
            "lbl_sl": lbl_sl,
            "var_desc": var_desc,
            "var_spec": var_spec,
            "var_unit": var_unit,
            "var_qty": var_qty,
            "var_rate": var_rate,
            "var_total": var_total,
            "ent_desc": ent_desc,
            "ent_spec": ent_spec,
            "cmb_unit": cmb_unit,
            "ent_qty": ent_qty,
            "ent_rate": ent_rate,
        }

        # Event bindings for real-time recalculation
        ent_qty.bind("<KeyRelease>", lambda e: self.recalculate())
        ent_rate.bind("<KeyRelease>", lambda e: self.recalculate())
        cmb_unit.bind("<<ComboboxSelected>>", lambda e: self.recalculate())

        self.row_widgets.append(row_dict)

    def _renumber_rows(self):
        """Ensure all SL labels read 1, 2, 3, ... consecutively."""
        for idx, row in enumerate(self.row_widgets, start=1):
            row["serial_no"] = idx
            row["lbl_sl"].configure(text=str(idx))

    def set_row_data(
        self,
        row_index: int,
        description: str,
        quantity: Any,
        unit_rate: Any,
        unit: str = "Nos",
        specification: str = "",
    ):
        """Programmatic helper to populate a specific row (0-based index)."""
        if 0 <= row_index < len(self.row_widgets):
            r = self.row_widgets[row_index]
            r["var_desc"].set(str(description))
            r["var_spec"].set(str(specification))
            r["var_unit"].set(str(unit))
            r["var_qty"].set(str(quantity))
            r["var_rate"].set(str(unit_rate))
            self.recalculate()

    def get_row_data(self, row_index: int) -> Optional[Dict[str, Any]]:
        """Retrieve values of a single row."""
        if 0 <= row_index < len(self.row_widgets):
            r = self.row_widgets[row_index]
            return {
                "serial_no": r["serial_no"],
                "description": r["var_desc"].get().strip(),
                "specification": r["var_spec"].get().strip(),
                "unit": r["var_unit"].get().strip(),
                "quantity": r["var_qty"].get().strip(),
                "unit_rate": r["var_rate"].get().strip(),
                "line_total": r["var_total"].get().strip(),
            }
        return None

    def recalculate(self):
        """
        Reactive Calculation Engine Coordinator.
        Iterates all rows, computes line totals using the core calculator rounding policy,
        computes the base subtotal, and passes valid items to `calculate_estimate()`.
        """
        if self._suppress_events:
            return

        valid_items: List[ProcurementItem] = []
        has_error = False

        for row in self.row_widgets:
            sl = row["serial_no"]
            desc = row["var_desc"].get().strip() or f"Item #{sl}"
            spec = row["var_spec"].get().strip()
            unit = row["var_unit"].get().strip() or "Nos"
            qty_raw = row["var_qty"].get().strip().replace(",", "")
            rate_raw = row["var_rate"].get().strip().replace(",", "")

            try:
                qty_dec = Decimal(qty_raw) if qty_raw else Decimal("0")
                rate_dec = Decimal(rate_raw) if rate_raw else Decimal("0")
            except (InvalidOperation, ValueError):
                qty_dec = Decimal("0")
                rate_dec = Decimal("0")
                has_error = True

            # Calculate line total
            line_tot = round_monetary(qty_dec * rate_dec)
            if line_tot == line_tot.to_integral():
                row["var_total"].set(f"{line_tot:,.0f}")
            else:
                row["var_total"].set(f"{line_tot:,.2f}")

            # Construct valid item for estimate engine
            if qty_dec > Decimal("0") and rate_dec >= Decimal("0"):
                valid_items.append(
                    ProcurementItem(
                        serial_no=sl,
                        description=desc,
                        specification=spec,
                        quantity=qty_dec,
                        unit=unit,
                        base_rate=rate_dec,
                    )
                )

        # Call Core Calculation Engine
        if valid_items:
            summary: EstimateSummary = calculate_estimate(valid_items)
            base_val = summary.subtotal
            profit_val = summary.profit_amount
            overhead_val = summary.establishment_amount
            ait_val = summary.income_tax_amount
            vat_val = summary.vat_amount
            grand_total = summary.grand_total

            # Amount in words: use English for Stores / General Supply / Furniture / R&M
            ptype = self.var_type.get()
            if ptype.lower() == "stationery":
                words = amount_to_bangla_words(grand_total)
            else:
                words = amount_to_english_words(grand_total)

            self.lbl_base_val.configure(text=f"{base_val:,.0f}")
            self.lbl_profit_val.configure(text=f"{profit_val:,.0f}")
            self.lbl_overhead_val.configure(text=f"{overhead_val:,.0f}")
            self.lbl_ait_val.configure(text=f"{ait_val:,.0f}")
            self.lbl_vat_val.configure(text=f"{vat_val:,.0f}")
            self.lbl_grand_total_val.configure(text=f"{grand_total:,.0f}")
            self.lbl_in_words.configure(text=words)

            if has_error:
                self.var_status.set("Warning: Some rows contain invalid numeric inputs (Quantity or Rate).")
            else:
                self.var_status.set(f"Calculated: {len(valid_items)} item(s). Grand Total = Tk {grand_total:,.0f}")
        else:
            self.lbl_base_val.configure(text="0")
            self.lbl_profit_val.configure(text="0")
            self.lbl_overhead_val.configure(text="0")
            self.lbl_ait_val.configure(text="0")
            self.lbl_vat_val.configure(text="0")
            self.lbl_grand_total_val.configure(text="0")
            self.lbl_in_words.configure(text="Zero Taka Only.")
            self.var_status.set("Ready. Enter item quantities and unit rates.")

    def get_summary(self) -> Dict[str, Any]:
        """Programmatic helper to inspect current calculation summary values."""
        return {
            "base_value": self.lbl_base_val.cget("text"),
            "profit": self.lbl_profit_val.cget("text"),
            "overhead": self.lbl_overhead_val.cget("text"),
            "ait": self.lbl_ait_val.cget("text"),
            "vat": self.lbl_vat_val.cget("text"),
            "grand_total": self.lbl_grand_total_val.cget("text"),
            "in_words": self.lbl_in_words.cget("text"),
            "status": self.var_status.get(),
            "item_count": len(self.row_widgets),
        }

    def build_estimate_personnel(self) -> EstimatePersonnel:
        """Construct EstimatePersonnel from UI dropdown selections."""
        sec = get_personnel_by_name(self.var_pers_sec.get())
        m1 = get_personnel_by_name(self.var_pers_m1.get())
        m2 = get_personnel_by_name(self.var_pers_m2.get())
        chair = get_personnel_by_name(self.var_pers_chair.get())
        prop = get_personnel_by_name(self.var_pers_proposed.get())
        cert = get_personnel_by_name(self.var_pers_certified.get())
        appr = get_personnel_by_name(self.var_pers_approved.get())

        return EstimatePersonnel(
            member_secretary=sec,
            member_1=m1,
            member_2=m2,
            chairperson=chair,
            proposed_by=prop or sec,
            certified_by=cert or chair,
            approved_by=appr,
            prepared_by=prop or sec,
            checked_by=cert or chair,
            members=[p for p in (sec, m1, m2, chair, appr) if p is not None],
        )

    def build_bazar_committee_personnel(self) -> BazarCommitteePersonnel:
        """Construct BazarCommitteePersonnel from UI dropdown selections (Bangla or English)."""
        convener = get_personnel_by_name(self.var_bazar_convener.get())
        m1 = get_personnel_by_name(self.var_bazar_m1.get())
        m2 = get_personnel_by_name(self.var_bazar_m2.get())
        sec = get_personnel_by_name(self.var_bazar_sec.get())
        return BazarCommitteePersonnel(
            president=convener,
            member_1=m1,
            member_2=m2,
            member_secretary=sec,
            ordering_authority=convener,
            members=[p for p in (convener, m1, m2, sec) if p is not None],
        )

    def build_procurement_record(self) -> Tuple[Optional[ProcurementRecord], List[str]]:
        """
        Validate and construct a strongly-typed ProcurementRecord from form inputs.
        """
        items: List[ProcurementItem] = []
        for row in self.row_widgets:
            sl = row["serial_no"]
            desc = row["var_desc"].get().strip()
            spec = row["var_spec"].get().strip()
            unit = row["var_unit"].get().strip()
            qty_raw = row["var_qty"].get().strip().replace(",", "")
            rate_raw = row["var_rate"].get().strip().replace(",", "")

            try:
                qty_dec = Decimal(qty_raw) if qty_raw else Decimal("0")
                rate_dec = Decimal(rate_raw) if rate_raw else Decimal("0")
            except (InvalidOperation, ValueError):
                return None, [f"Item #{sl}: Invalid numeric format for Quantity ('{qty_raw}') or Rate ('{rate_raw}')."]

            if not desc:
                return None, [f"Item #{sl}: Description cannot be empty."]

            try:
                items.append(
                    ProcurementItem(
                        serial_no=sl,
                        description=desc,
                        specification=spec,
                        quantity=qty_dec,
                        unit=unit,
                        base_rate=rate_dec,
                    )
                )
            except Exception as ex:
                return None, [f"Item #{sl}: Invalid input: {ex}"]

        record = ProcurementRecord(
            date=self.var_date.get().strip(),
            title=self.var_title.get().strip(),
            procurement_type=self.var_type.get().strip(),
            procurement_subtype=self.var_subtype.get().strip(),
            items=items,
            estimate_personnel=self.build_estimate_personnel(),
            bazar_committee_personnel=self.build_bazar_committee_personnel(),
        )

        is_valid, errors = validate_procurement_record(record)
        if not is_valid:
            return None, errors
        return record, []

    def validate_for_generation(self) -> Tuple[Optional[ProcurementRecord], List[str]]:
        """Validate category and record completeness prior to document generation."""
        ptype = self.var_type.get().strip()
        subtype = self.var_subtype.get().strip()
        if not (ptype == "Stores" and subtype == "General"):
            return None, [
                f"Currently, document generation is enabled for 'Stores → General' (current: '{ptype} → {subtype}'). "
                "Support for additional categories will be enabled in subsequent milestones."
            ]

        record, errors = self.build_procurement_record()
        if not record:
            return None, errors
        return record, []

    def generate_estimate(
        self, output_dir: Optional[Path] = None, overwrite: Optional[bool] = None
    ) -> Optional[Path]:
        """Validate and generate the Estimate DOCX in the title-based output folder."""
        record, errors = self.validate_for_generation()
        if not record:
            messagebox.showerror(
                "Validation Error",
                "Please resolve the following issue(s) before generating the Estimate:\n\n• "
                + "\n• ".join(errors),
            )
            return None

        out_dir = Path(output_dir) if output_dir else get_procurement_output_dir(record.title)
        out_dir.mkdir(parents=True, exist_ok=True)
        est_path = out_dir / "Estimate.docx"

        if est_path.exists() and overwrite is None:
            confirm = messagebox.askyesno(
                "File Exists",
                f"Estimate file already exists in:\n{out_dir}\n\nDo you want to overwrite it?",
                icon="warning",
            )
            if not confirm:
                return None

        summary = calculate_estimate(record.items)
        try:
            if record.procurement_type == "Stores":
                StoresEstimateGenerator.generate(record, summary, est_path)
            else:
                GeneralSupplyEstimateGenerator.generate(record, summary, est_path)

            self.var_status.set(f"Estimate generated: {est_path.name}")
            messagebox.showinfo(
                "Estimate Generated",
                f"Estimate document generated successfully:\n\n{est_path}",
            )
            return est_path
        except Exception as ex:
            messagebox.showerror("Generation Error", f"Failed to generate Estimate:\n{ex}")
            return None

    def generate_quotations(
        self, output_dir: Optional[Path] = None, overwrite: Optional[bool] = None
    ) -> Optional[Dict[str, Path]]:
        """Validate and generate Quotation DOCXs in the title-based output folder."""
        record, errors = self.validate_for_generation()
        if not record:
            messagebox.showerror(
                "Validation Error",
                "Please resolve the following issue(s) before generating Quotations:\n\n• "
                + "\n• ".join(errors),
            )
            return None

        out_dir = Path(output_dir) if output_dir else get_procurement_output_dir(record.title)
        out_dir.mkdir(parents=True, exist_ok=True)
        q1_path = out_dir / "Quotation_1.docx"
        q2_path = out_dir / "Quotation_2.docx"
        q3_path = out_dir / "Quotation_3.docx"

        existing = [p for p in (q1_path, q2_path, q3_path) if p.exists()]
        if existing and overwrite is None:
            existing_str = "\n".join(str(p.name) for p in existing)
            confirm = messagebox.askyesno(
                "Files Exist",
                f"One or more quotation files already exist:\n\n{existing_str}\n\nDo you want to overwrite them?",
                icon="warning",
            )
            if not confirm:
                return None

        try:
            if record.procurement_type == "Stores" and record.procurement_subtype == "General":
                StoresGeneralQuotationGenerator.generate(record, 1, q1_path)
                StoresGeneralQuotationGenerator.generate(record, 2, q2_path)
                StoresGeneralQuotationGenerator.generate(record, 3, q3_path)
            else:
                summary = calculate_estimate(record.items)
                MadinaQuotationGenerator.generate(record, summary, q1_path)
                RumiQuotationGenerator.generate(record, summary, q2_path)
                RumiQuotationGenerator.generate(record, summary, q3_path)

            self.var_status.set("Quotations generated successfully.")
            messagebox.showinfo(
                "Quotations Generated",
                f"Quotations generated successfully in:\n{out_dir}\n\n"
                f"1. Quotation 1:\n{q1_path.name}\n\n"
                f"2. Quotation 2:\n{q2_path.name}\n\n"
                f"3. Quotation 3:\n{q3_path.name}",
            )
            return {
                "quotation_1": q1_path,
                "quotation_2": q2_path,
                "quotation_3": q3_path,
                # Aliases for backward compatibility in existing test suites
                "madina": q1_path,
                "rumi": q2_path,
                "madina_quotation": q1_path,
                "rumi_quotation": q2_path,
            }
        except Exception as ex:
            messagebox.showerror("Generation Error", f"Failed to generate Quotations:\n{ex}")
            return None

    generate_quotation = generate_quotations

    def generate_bazar_committee_order(
        self, output_dir: Optional[Path] = None, overwrite: Optional[bool] = None
    ) -> Optional[Path]:
        """Validate and generate official Bazar Committee Order DOCX."""
        record, errors = self.build_procurement_record()
        if not record:
            messagebox.showerror(
                "Validation Error",
                "Please resolve the following issue(s) before generating the Bazar Committee Order:\n\n• "
                + "\n• ".join(errors),
            )
            return None

        tpl_dir = get_bazar_committee_order_template(record.procurement_type)
        tpl_file = find_template_file(tpl_dir)
        if not tpl_file:
            messagebox.showinfo(
                "Template Required",
                f"Bazar Committee Order reference template not found in:\n\n{tpl_dir}\n\n"
                f"Please place the reference sample DOCX file in this directory to enable Bazar Committee Order generation for '{record.procurement_type}'."
            )
            self.var_status.set(f"Bazar Committee Order template pending in: {tpl_dir.name}")
            return None

        out_dir = Path(output_dir) if output_dir else get_procurement_output_dir(record.title)
        out_dir.mkdir(parents=True, exist_ok=True)
        order_path = out_dir / "Bazar_Committee_Order.docx"

        try:
            BazarCommitteeOrderGenerator.generate(record, order_path, template_path=tpl_file)
            self.var_status.set(f"Bazar Committee Order generated: {order_path.name}")
            return order_path
        except Exception as ex:
            messagebox.showerror("Generation Error", f"Failed to generate Bazar Committee Order:\n{ex}")
            return None

    def generate_csv(
        self, output_dir: Optional[Path] = None, overwrite: Optional[bool] = None
    ) -> Optional[Dict[str, Path]]:
        """Validate and generate e-GP CSV files according to procurement type."""
        record, errors = self.validate_for_generation()
        if not record:
            messagebox.showerror(
                "Validation Error",
                "Please resolve the following issue(s) before generating CSV files:\n\n• "
                + "\n• ".join(errors),
            )
            return None

        out_dir = Path(output_dir) if output_dir else get_procurement_output_dir(record.title)
        out_dir.mkdir(parents=True, exist_ok=True)

        try:
            csv_files = generate_csv_files(record, out_dir)
            file_names = ", ".join(f.name for f in csv_files.values())
            self.var_status.set(f"CSV file(s) generated successfully: {file_names}")
            return csv_files
        except Exception as ex:
            messagebox.showerror("Generation Error", f"Failed to generate CSV files:\n{ex}")
            return None

    def generate_estimate_and_quotations(
        self, output_dir: Optional[Path] = None, overwrite: Optional[bool] = None
    ) -> Optional[Dict[str, Path]]:
        """Validate and generate both Estimate and Quotation DOCXs."""
        record, errors = self.validate_for_generation()
        if not record:
            messagebox.showerror(
                "Validation Error",
                "Please resolve the following issue(s) before generating documents:\n\n• "
                + "\n• ".join(errors),
            )
            return None

        out_dir = Path(output_dir) if output_dir else get_procurement_output_dir(record.title)
        out_dir.mkdir(parents=True, exist_ok=True)

        est_res = self.generate_estimate(output_dir=out_dir, overwrite=overwrite)
        if not est_res:
            return None

        quot_res = self.generate_quotations(output_dir=out_dir, overwrite=overwrite)
        if not quot_res:
            return None

        result = {"estimate": est_res, **quot_res}
        self.var_status.set("Estimate and Quotations generated successfully.")
        return result

    generate_estimate_and_quotation = generate_estimate_and_quotations

    def generate_all_documents(
        self, output_dir: Optional[Path] = None, overwrite: Optional[bool] = None
    ) -> Optional[Dict[str, Path]]:
        """Validate and generate complete procurement package: Estimate, Quotations, Bazar Committee Order, and CSVs."""
        results = self.generate_estimate_and_quotations(output_dir=output_dir, overwrite=overwrite)
        if not results:
            return None

        # Attempt Bazar Committee Order
        bazar_res = self.generate_bazar_committee_order(output_dir=output_dir, overwrite=overwrite)
        if bazar_res:
            results["bazar_committee_order"] = bazar_res

        # Attempt e-GP CSVs
        csv_res = self.generate_csv(output_dir=output_dir, overwrite=overwrite)
        if csv_res:
            results.update(csv_res)

        self.var_status.set("All documents generated successfully.")
        return results

    generate_all = generate_all_documents

    def open_output_folder(self):
        """Open the output directory in Windows File Explorer."""
        title = self.var_title.get().strip()
        if title:
            out_dir = get_procurement_output_dir(title, create_if_missing=True)
        else:
            out_dir = DEFAULT_OUTPUT_BASE
            out_dir.mkdir(parents=True, exist_ok=True)
        try:
            os.startfile(str(out_dir))
        except Exception as ex:
            messagebox.showerror("Open Folder Error", f"Could not open output folder:\n{ex}")

    def run(self):
        """Start the Tkinter event loop."""
        if self.own_root:
            self.root.deiconify()
            self.root.lift()
            self.root.focus_force()
        self.root.mainloop()


# Backward compatibility aliases
MainWindow = ProcurementEntryWindow


if __name__ == "__main__":
    app = ProcurementEntryWindow()
    app.run()
