"""Tkinter desktop front end; all widget access stays on the main thread."""
from dataclasses import replace
from collections import Counter
from datetime import date
from pathlib import Path
from queue import Empty, Queue
from threading import Thread, Event, Lock
from concurrent.futures import CancelledError
import os
import subprocess
import sys
import traceback
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk
from tkinter.scrolledtext import ScrolledText

from .companies import company_ids
from .modes import HANDLERS
from .modes.general import MISSING_TEMPLATE
from .modes import md_general, import_mode, pharma
from .runner import run_files, upload_workflow, workflow_name
from .routing import HELP as ROUTING_HELP, family as product_family
from .attachments import EXCEL_FILETYPES, validate_attachments
from .mygs1_review import create_review, parse_pasted_errors, HEADERS, missing_row_gtins, is_upload_action
from openpyxl import load_workbook
from .gtk_review import create_gtk_issue_files

DROP_HINT = 'Drag Excel or CSV files here or click Browse / Attach Files.'
RUNNING_DROP_MESSAGE = 'Conversion is running. Add files after the current run finishes.'


def create_desktop_root():
    """Create exactly one compatible root, retaining it if native TkDnD fails."""
    try:
        from tkinterdnd2 import TkinterDnD
    except Exception:
        return tk.Tk(), traceback.format_exc()

    class DesktopTk(TkinterDnD.Tk):
        def __init__(self):
            self.drop_initialization_error = None
            try:
                super().__init__()
            except Exception:
                # TkinterDnD creates Tk before loading its native extension. If
                # only the extension failed, keep that same usable Tk root.
                error = traceback.format_exc()
                if getattr(self, 'tk', None) is None or not self.tk.call('winfo', 'exists', '.'):
                    raise
                self.drop_initialization_error = error

    root = DesktopTk()
    return root, root.drop_initialization_error


class ConverterApp:
    def __init__(self, root, input_dir, options, runner=run_files, *, drop_initialization_error=None):
        self.root, self.input_dir, self.options, self.runner = root, input_dir, options, runner
        self.files = []
        self.file_states = {}
        self.checked_files = set()
        self.active_files = ()
        self.combine_files = tk.BooleanVar(root, value=False)
        self.events = Queue()
        self.running = False
        self.worker = None
        self.poll_id = None
        input_dir.mkdir(parents=True, exist_ok=True)
        options.output_dir.mkdir(parents=True, exist_ok=True)
        root.title("MyGS1 Validator and GI Converter")
        root.protocol("WM_DELETE_WINDOW", self.close)
        from .ui_theme import build_dashboard, size_window
        size_window(root, 1440, 940)
        body, modes, run_card, company_card, references, notebook, log_page = build_dashboard(self)
        self.mode = tk.StringVar(value=options.mode)
        self.controls = [self.restart_button]
        self.reflow_groups = []
        self.reflow_labels = []
        mode_buttons = ttk.Frame(modes)
        mode_buttons.grid(row=0, column=0, columnspan=8, sticky='w')
        for col, (key, handler) in enumerate(HANDLERS.items()):
            button = ttk.Radiobutton(mode_buttons, text=handler.LABEL, variable=self.mode, value=key, command=self.update_mode)
            button.grid(row=0, column=col, sticky="w", padx=(0, 12))
            self.controls.append(button)
        self.reflow_groups.append((mode_buttons, 5))
        self.description = tk.StringVar()
        self.md_general = tk.BooleanVar(value=options.general if options.mode == "md" else False)
        self.md_general_check = ttk.Checkbutton(modes, text="General", variable=self.md_general, command=self.update_mode)
        self.md_general_check.grid(row=5, column=0, sticky="w", pady=(6, 0))
        self.controls.append(self.md_general_check)
        self.exception = tk.BooleanVar(value=options.exception)
        self._md_exception_active = False
        self._exception_before_md = options.exception
        self.exception_check = ttk.Checkbutton(modes, text="Exception", variable=self.exception)
        self.exception_check.grid(row=2, column=0, columnspan=2, sticky="w", pady=4)
        self.controls.append(self.exception_check)
        description_label = ttk.Label(modes, textvariable=self.description, wraplength=480)
        description_label.grid(row=1, column=0, columnspan=5, sticky="w", pady=(8, 0))
        self.reflow_labels.append((description_label, 480))
        self.exception_help = tk.StringVar()
        exception_label = ttk.Label(modes, textvariable=self.exception_help, wraplength=480, style="Muted.TLabel")
        exception_label.grid(row=3, column=0, columnspan=7, sticky="w", pady=(5, 0))
        self.reflow_labels.append((exception_label, 480))
        ttk.Label(run_card, text="Ticket ID (required) *").pack(anchor="w", pady=(0, 8))
        self.ticket_id = tk.StringVar(value=options.ticket_id)
        self.ticket_entry = ttk.Entry(run_card, textvariable=self.ticket_id, width=28)
        self.ticket_entry.pack(fill="x", ipady=4)
        self.controls.append(self.ticket_entry)
        self.ticket_hint = tk.StringVar()
        ttk.Label(run_card, textvariable=self.ticket_hint, foreground="#A03520", wraplength=260).pack(anchor="w", pady=6)
        self.general_controls = ttk.Frame(modes)
        self.general_controls.grid(row=4, column=0, columnspan=7, sticky="ew", pady=(8, 0))
        self.general_template = tk.StringVar(value=str(options.template) if options.mode == "general" and options.template else "")
        self.md_template = tk.StringVar(value=str(options.template) if options.mode == "md" and options.general and options.template else "")
        self.template_message = tk.StringVar(value=MISSING_TEMPLATE)
        template_label = ttk.Label(self.general_controls, textvariable=self.template_message, wraplength=380)
        template_label.grid(row=0, column=0, sticky='w')
        self.reflow_labels.append((template_label, 380))
        template_button = ttk.Button(self.general_controls, text="Browse", command=self.browse_general_template)
        template_button.grid(row=0, column=1, sticky="w")
        self.reflow_groups.append((self.general_controls, 2))
        self.controls.append(template_button)
        self.gsync_controls = ttk.Frame(company_card)
        self.gsync_controls.grid(row=0, column=0, sticky="ew")
        company_card.columnconfigure(0, weight=1)
        self.company_id = tk.StringVar(value=options.company_id or '')
        self.mapping_profile = tk.StringVar(value=str(options.mapping_profile or ''))
        self.company_ids=dict(options.company_ids or {})
        ttk.Label(self.gsync_controls, text='GI Company IDs, comma-separated (overrides numeric filenames)', wraplength=230, style='Muted.TLabel').pack(anchor='w', pady=(0, 10))
        company_entry = ttk.Entry(self.gsync_controls, textvariable=self.company_id, width=18)
        company_entry.pack(fill='x', ipady=4)
        profile_entry = ttk.Entry(run_card, textvariable=self.mapping_profile, width=24)
        profile_entry.pack(fill='x', pady=6)
        def browse_profile():
            selected = filedialog.askopenfilename(parent=self.root, title='Load confirmed mapping profile', filetypes=[('Mapping profile','*.json')])
            if selected:
                self.mapping_profile.set(selected)
        profile_button = ttk.Button(run_card, text='Mapping Profile', command=browse_profile)
        self.profile_button = profile_button
        profile_button.pack(fill='x')
        self.controls.extend([company_entry, profile_entry, profile_button])
        per_file_id=ttk.Button(run_card,text='Set Selected File Company ID',command=self.set_file_company_id)
        per_file_id.pack(fill='x',pady=(6,0));self.controls.append(per_file_id)
        self.import_controls=ttk.Frame(modes)
        self.import_controls.grid(row=7,column=0,columnspan=8,sticky='ew',pady=6)
        self.import_type=tk.StringVar(value={'general':'General','md':'MD'}.get(options.import_type,''))
        ttk.Label(self.import_controls,text='Import template (required)').grid(row=0, column=0, sticky='w')
        self.import_selector=ttk.Combobox(self.import_controls,textvariable=self.import_type,values=['General','MD'],state='readonly',width=16)
        self.import_selector.grid(row=0, column=1, sticky='w')
        self.import_selector.bind('<<ComboboxSelected>>',lambda event:self.update_mode())
        self.import_hint=tk.StringVar()
        import_hint = ttk.Label(self.import_controls, textvariable=self.import_hint)
        import_hint.grid(row=0, column=2, sticky='w')
        self.reflow_labels.append((import_hint, 250))
        self.reflow_groups.append((self.import_controls, 3))
        self.controls.append(self.import_selector)
        self.pharma_controls=ttk.Frame(modes)
        self.pharma_controls.grid(row=8,column=0,columnspan=8,sticky='ew',pady=6)
        self.pharma_template=tk.StringVar(value=str(options.template or pharma.configured_reference(options.root) or '') if options.mode=='pharma' else str(pharma.configured_reference(options.root) or ''))
        self.pharma_output=tk.StringVar(value=pharma.FORMATS.get(options.pharma_output,''))
        self.pharma_profiles={}
        self.pharma_reviewed=None
        ttk.Label(self.pharma_controls,text='Registered Pharma reference:').grid(row=0,column=0,sticky='w')
        pharma_label = ttk.Label(self.pharma_controls,textvariable=self.pharma_template,wraplength=250)
        pharma_label.grid(row=0,column=1,sticky='w')
        self.reflow_labels.append((pharma_label, 250))
        browse_reference=ttk.Button(self.pharma_controls,text='Browse Reference Template',command=self.browse_pharma_reference)
        browse_reference.grid(row=0,column=2,sticky='w')
        self.pharma_selector=ttk.Combobox(self.pharma_controls,textvariable=self.pharma_output,values=['Automatic by GTIN'],state='readonly',width=24)
        self.pharma_output.set('Automatic by GTIN')
        ttk.Label(self.pharma_controls,text='Pharma routing:').grid(row=1,column=0,sticky='w',pady=4)
        self.pharma_selector.grid(row=1,column=1,sticky='w',padx=5)
        review=ttk.Button(self.pharma_controls,text='Review Pharma mapping',command=self.review_pharma_mapping)
        review.grid(row=1,column=2,sticky='w')
        self.reflow_groups.append((self.pharma_controls, 3))
        self.controls.extend([browse_reference,self.pharma_selector,review])
        self.pharma_selector.bind('<<ComboboxSelected>>',lambda event:self.update_mode())
        self.destination_templates={}
        initial_family='pharma' if options.mode=='pharma' else 'md' if options.mode=='md' or options.mode=='import' and options.import_type=='md' else 'general'
        for dest,value in (('MyGS1',options.upload_template),('GI',options.gi_template),('Import',options.import_template)):
            if value:self.destination_templates[(initial_family,dest)]=Path(value)
        routing_controls=ttk.Frame(references);routing_controls.pack(fill="x", pady=4)
        for column, dest in enumerate(('MyGS1','GI','Import')):
            button=ttk.Button(routing_controls,text=f'{dest} destination reference',command=lambda d=dest:self.browse_destination_template(d))
            button.grid(row=0, column=column, sticky='w');self.controls.append(button)
        self.reflow_groups.append((routing_controls, 3))
        self.routing_hint=tk.StringVar()
        routing_label = ttk.Label(references,textvariable=self.routing_hint,wraplength=480,style='Muted.TLabel')
        routing_label.pack(fill='x',pady=6)
        self.reflow_labels.append((routing_label, 480))

        attachments = ttk.LabelFrame(body, text="Excel / CSV Attachments", padding=10)
        attachments.grid(row=3, column=1, columnspan=2, sticky="nsew", padx=(10,0), pady=(0,10))
        self.attachments = attachments
        attachments.columnconfigure(0, weight=1)
        attachments.rowconfigure(1, weight=1)
        self.drop_hint = tk.StringVar(value=DROP_HINT)
        self.drop_label = ttk.Label(attachments, textvariable=self.drop_hint, wraplength=900)
        self.drop_label.grid(row=0, column=0, columnspan=2, sticky='w', pady=(0, 6))
        self.file_list = ttk.Treeview(attachments, columns=('Run','File','Status','Ready','Issues','Folder'),
                                      show='headings', selectmode='extended', height=4)
        for col,width in zip(self.file_list['columns'],(45,240,125,55,55,240)):
            self.file_list.heading(col,text=col)
            self.file_list.column(col,width=width,minwidth=40,stretch=col=='File')
        self.file_list.tag_configure('Failed', foreground='#b42318')
        self.file_list.tag_configure('Completed', foreground='#117147')
        self.file_list.tag_configure('Review required', foreground='#985900')
        self.file_list.bind('<Button-1>', self.toggle_attachment)
        self.file_list.bind('<space>', self.toggle_attachment)
        # Keep the table's preferred column widths out of the dashboard grid.
        table_slot = ttk.Frame(attachments, width=1, height=self.file_list.winfo_reqheight())
        table_slot.grid(row=1, column=0, sticky='nsew')
        self.file_list.place(in_=table_slot, relwidth=1, relheight=1)
        self.file_list.lift()
        self._drop_background = self.file_list.cget('style')
        ttk.Style().configure('Drop.Treeview',fieldbackground='#E9F4FF')
        scroll = ttk.Scrollbar(attachments, orient="vertical", command=self.file_list.yview)
        scroll.grid(row=1, column=1, sticky="ns")
        horizontal = ttk.Scrollbar(attachments, orient="horizontal", command=self.file_list.xview)
        horizontal.grid(row=2, column=0, sticky="ew")
        self.file_list.configure(yscrollcommand=scroll.set, xscrollcommand=horizontal.set)
        buttons = ttk.Frame(attachments)
        buttons.grid(row=3, column=0, sticky="w", pady=(8, 0))
        self._drop_widgets = [attachments, self.file_list, self.drop_label, buttons, scroll, horizontal]
        modes_bar = ttk.Frame(attachments)
        modes_bar.grid(row=4,column=0,sticky='w',pady=(4,0))
        for i, label in enumerate(('Independent', 'Combined')):
            radio = ttk.Radiobutton(modes_bar,text=label,variable=self.combine_files,value=bool(i))
            radio.grid(row=0,column=i,padx=4)
            self.controls.append(radio)
        for i,(label,command) in enumerate((('Select pending',self.select_pending),
                                           ('Retry failed',lambda:self.start_run('retry')),
                                           ('Reprocess selected',lambda:self.start_run('reprocess'))),2):
            button = ttk.Button(modes_bar,text=label,command=command)
            button.grid(row=0,column=i)
            self.controls.append(button)
        self.reflow_groups.append((modes_bar, 5))
        for column, (label, command) in enumerate((("Browse / Attach Files", self.browse), ("Remove Selected", self.remove_selected), ("Clear completed", self.clear_completed), ("Clear all", self.clear))):
            button = ttk.Button(buttons, text=label, command=command)
            button.grid(row=0, column=column, sticky="w")
            self.controls.append(button)
            self._drop_widgets.append(button)
        self.reflow_groups.append((buttons, 4))
        self.reflow_labels.append((self.drop_label, 550))

        actions = self.action_bar
        self.run_button = ttk.Button(actions, text="Run Conversion", style="Run.TButton", command=self.start_run)
        self.run_button.grid(row=0, column=0, sticky="w")
        review_button = ttk.Menubutton(actions, text='Issue GTK')
        review_menu = tk.Menu(review_button, tearoff=False)
        review_menu.add_command(label='1. MyGS1 Issue Review', command=self.review_mygs1_issues)
        review_menu.add_command(label='2. Collect GTK Errors', command=self.review_gtk_issues)
        review_button.configure(menu=review_menu)
        review_button.grid(row=0, column=1, sticky='w')
        self.controls.append(review_button)
        open_output = ttk.Button(actions, text="Open Output Folder", command=self.open_output)
        open_output.grid(row=0, column=2, sticky="w")
        self.progress = ttk.Progressbar(actions, mode="indeterminate")
        self.progress.grid(row=1, column=0, columnspan=4, sticky='ew', pady=(5, 0))
        action_buttons = (self.run_button, review_button, open_output)
        self.reflow_groups.append((action_buttons, 3))
        self.status = tk.StringVar(value="Attach one or more Excel or CSV files to begin.")
        self.status_label = ttk.Label(actions, textvariable=self.status, style="Muted.TLabel", wraplength=700)
        self.status_label.grid(row=8, column=0, columnspan=3, sticky="ew", pady=(0, 8))

        results_frame = ttk.Frame(notebook, padding=8)
        notebook.insert(0, results_frame, text="  Results  ")
        notebook.select(results_frame)
        toolbar = ttk.Frame(results_frame)
        toolbar.grid(row=0, column=0, sticky="ew", pady=(0,8))
        result_hint = ttk.Label(toolbar, text="Select a result and press Ctrl+C to copy", style="Muted.TLabel")
        result_hint.pack(anchor="w")
        self.reflow_labels.append((result_hint, 380))
        ttk.Button(toolbar, text="Export to Excel", command=self.export_results).pack(anchor="e")
        results_frame.columnconfigure(0, weight=1)
        results_frame.rowconfigure(1, weight=1)
        columns = ("file", "ticket", "status", "input", "mygs1", "gi", "import", "issues", "review", "output")
        self.results = ttk.Treeview(results_frame, columns=columns, show="headings", height=4)
        for name, label, width in zip(columns, ("Input file", "Ticket ID", "Status", "Total read", "MyGS1 ready/candidates", "GI ready/candidates", "Import ready/candidates", "Rejected/blocked", "GPC review", "Generated paths / error"),
                                      (110, 70, 90, 60, 120, 120, 120, 100, 75, 300)):
            self.results.heading(name, text=label)
            self.results.column(name, width=width, minwidth=50, stretch=name == "output")
        self.results.grid(row=1, column=0, sticky="nsew")
        ybar = ttk.Scrollbar(results_frame, orient="vertical", command=self.results.yview)
        ybar.grid(row=1, column=1, sticky="ns")
        xbar = ttk.Scrollbar(results_frame, orient="horizontal", command=self.results.xview)
        xbar.grid(row=2, column=0, sticky="ew")
        self.results.configure(yscrollcommand=ybar.set, xscrollcommand=xbar.set)
        self.results.bind("<Control-c>", self.copy_results)
        self.results_empty = ttk.Label(self.results, text="No results to display yet.\nAttach Excel or CSV files and run a conversion to see results here.", anchor="center", justify="center", style="Muted.TLabel")
        self.results_empty.place(relx=0.5, rely=0.6, anchor="center")
        self.log = ScrolledText(log_page, height=8, wrap="word", state="disabled", font=("Consolas", 10), bg="#f7faff", fg="#102547", relief="flat", padx=12, pady=12)
        self.log.pack(fill="both", expand=True)
        self.log.bind("<Control-a>", self.select_log)
        self.ticket_id.trace_add("write", lambda *args: self.update_mode())
        self.company_id.trace_add('write',lambda *args:self.update_mode())
        self.mapping_profile.trace_add('write',lambda *args:self.update_mode())
        self.initialize_drop_support(drop_initialization_error)
        self.update_mode()
        self.poll_id = root.after(100, self.poll)

    def export_results(self):
        if not self.results.get_children():
            self.status.set("Run a conversion before exporting results.")
            return
        target = filedialog.asksaveasfilename(parent=self.root, title="Export conversion results", defaultextension=".xlsx", filetypes=[("Excel workbook", "*.xlsx")])
        if not target:
            return
        from openpyxl import Workbook
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Conversion results"
        sheet.append([self.results.heading(column, "text") for column in self.results["columns"]])
        for item in self.results.get_children():
            values = self.results.item(item, "values")
            sheet.append(list(values))
            # Paths and source names are literal text, including leading '='.
            for cell in sheet[sheet.max_row]:
                cell.data_type = "s"
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        try:
            workbook.save(target)
        except Exception as exc:
            messagebox.showerror("Export results", str(exc), parent=self.root)
        else:
            self.status.set(f"Results exported to {target}")

    def update_mode(self):
        if self.mode.get() in HANDLERS:
            self.gsync_controls.grid()
        else:
            self.gsync_controls.grid_remove()
        self.description.set(HANDLERS[self.mode.get()].DESCRIPTION)
        md_upload = self.mode.get() == "md" and self.md_general.get()
        importing=self.mode.get()=='import'
        lock_exception=md_upload or importing and self.import_type.get()=='MD'
        if importing:
            self.import_controls.grid()
            selected=self.import_type.get().lower()
            self.description.set(import_mode.label(selected) if selected in import_mode.FILENAMES else 'Import — select General or MD')
            self.import_hint.set(import_mode.FILENAMES.get(selected,'Select General or MD before Run.'))
        else:
            self.import_controls.grid_remove()
        self.import_selector.configure(state='disabled' if self.running else 'readonly')
        if lock_exception:
            if not self._md_exception_active:
                self._exception_before_md = self.exception.get()
            self.exception.set(False)
        elif self._md_exception_active:
            self.exception.set(self._exception_before_md)
        self._md_exception_active = lock_exception
        self.exception_check.configure(state="disabled" if lock_exception or self.running else "normal")
        if self.mode.get() == "md":
            self.md_general_check.grid()
            self.description.set(md_general.DESCRIPTION if self.md_general.get() else "MD Gsync — Convert to the existing GI output format.")
        else:
            self.md_general_check.grid_remove()
        upload = importing or self.mode.get() == "general" or self.mode.get() == "md" and self.md_general.get()
        self.template_message.set(md_general.configuration_message(self.options.root) if self.mode.get() == "md" else MISSING_TEMPLATE)
        missing_template = upload and self.general_template_path() is None
        if missing_template and not importing:
            self.general_controls.grid()
        else:
            self.general_controls.grid_remove()
        self.exception_help.set("Allow duplicate GTINs and product names. Missing required fields still count as errors."
                                if upload else "Allow duplicate GTINs and product names. Other errors still apply.")
        if md_upload:
            self.exception_help.set(md_general.EXCEPTION_HELP)
        if importing:
            self.exception_help.set('Import MD allows blank Arabic fields. Duplicate product descriptions are not allowed.' if lock_exception else 'Allow duplicate product descriptions. Missing required fields and unresolved mappings still apply.')
            if missing_template and self.import_type.get():
                self.import_hint.set(f"Missing reference: {import_mode.FILENAMES[self.import_type.get().lower()]}")
        self.results.heading('gi',text='GI ready/candidates')
        self.results.heading('input',text='Total products read')
        self.results.heading('issues',text='Rejected/blocked')
        valid_ticket = bool(self.ticket_id.get().strip())
        self.ticket_hint.set("" if valid_ticket else "Enter a nonblank Ticket ID before Run.")
        selected_family='pharma' if self.mode.get()=='pharma' else 'md' if self.mode.get()=='md' or importing and self.import_type.get()=='MD' else 'general'
        overrides=[f'{d}: {p.name}' for (f,d),p in self.destination_templates.items() if f==selected_family]
        self.routing_hint.set('; '.join(overrides) or 'Destination references use the selected product family. Missing configuration holds only affected rows.')
        valid_selection=not importing or self.import_type.get() in ('General','MD')
        self.run_button.configure(state="normal" if valid_ticket and valid_selection and self.files and not self.running and HANDLERS[self.mode.get()].ENABLED else "disabled")
        if self.mode.get()=='pharma':
            self.pharma_controls.grid()
            reason=self.pharma_reason()
            self.description.set(reason or 'Ready to route Pharma products by GTIN. Unconfigured destinations will be held for review.')
            # Let an idle user click Run to see the exact validation failure.
            # Missing inputs must not leave Pharma behind a silent disabled action.
            self.run_button.configure(state='disabled' if self.running else 'normal')
            if not self.running: self.pharma_selector.configure(state='readonly')
        else:
            self.pharma_controls.grid_remove()
            if valid_selection:
                label='MD General' if md_upload else import_mode.label(self.import_type.get().lower()) if importing else HANDLERS[self.mode.get()].LABEL
                self.description.set(f'{label} product rules. Each row routes automatically by its GTIN.')
        self.resize_dashboard()

    def pharma_signature(self):
        reference=Path(self.pharma_template.get())
        profile=Path(self.mapping_profile.get())
        return (self.pharma_template.get(),reference.stat().st_mtime_ns if reference.is_file() else None,self.pharma_output.get(),tuple((str(p),p.stat().st_mtime_ns if p.is_file() else None) for p in self.files),self.mapping_profile.get(),profile.stat().st_mtime_ns if profile.is_file() else None)

    def pharma_reason(self, files=None):
        if self.running: return 'Pharma conversion is running.'
        if not self.files: return 'Attach at least one input workbook.'
        if not self.ticket_id.get().strip(): return 'Enter a Ticket ID.'
        for path in self.run_targets('pending') if files is None else files:
            if not path.is_file(): return f'Input workbook no longer exists: {path}. Replace or remove this attachment.'
        return ''

    def current_product_family(self):
        return 'pharma' if self.mode.get()=='pharma' else 'md' if self.mode.get()=='md' or self.mode.get()=='import' and self.import_type.get()=='MD' else 'general'

    def browse_destination_template(self,destination):
        family=self.current_product_family()
        selected=filedialog.askopenfilename(parent=self.root,title=f'Select {family} {destination} reference',initialdir=self.options.root/'src'/'Reference',filetypes=[('Excel workbooks','*.xlsx')])
        if selected:
            self.destination_templates[(family,destination)]=Path(selected)
            self.update_mode()

    def set_file_company_id(self):
        selected=[Path(i) for i in self.file_list.selection()]
        if not selected:
            self.status.set('Select attachment rows before setting their Company ID.');return
        value=simpledialog.askstring('GI Company ID','Company IDs separated by commas, e.g. 32276,19082912 (blank clears overrides):',parent=self.root)
        if value is None:return
        value=value.strip()
        try:
            value = company_ids(value)
        except ValueError as error:
            messagebox.showerror('Company ID',str(error),parent=self.root);return
        for path in selected:
            if value:self.company_ids[str(path.resolve())]=value
            else:self.company_ids.pop(str(path.resolve()),None)
        self.status.set(f'Updated Company ID for {len(selected)} selected file(s).')

    def browse_pharma_reference(self):
        selected=filedialog.askopenfilename(parent=self.root,title='Select authoritative Pharma reference template',initialdir=self.options.root/'src'/'Reference',filetypes=[('Excel workbooks','*.xlsx')])
        if selected:
            self.pharma_template.set(selected)
            self.pharma_reviewed=None
            self.update_mode()

    def review_pharma_mapping(self):
        from .flexible import FlexibleSource, profile
        from .text import text
        try:
            from .routing import pharma_gi_row
            _,template_mandatory=pharma.inspect_template(self.pharma_template.get())
            if pharma.template_width(self.pharma_template.get()) == 20:
                template_mandatory = [c if c <= 16 else c+2 for c in template_mandatory]
            if not self.files: raise ValueError('Attach input workbooks before reviewing mappings.')
            for path in self.files:
                source=FlexibleSource(path,self.options.data_start_row,self.options.header_minimum,self.options.header_lead,
                                      mapping_profile=Path(self.mapping_profile.get()) if self.mapping_profile.get().strip() else None,
                                      sheet_selector=self.choose_sheet,mapping_selector=self.choose_mapping,allow_empty=True,routing=True)
                try:
                    gi_only = bool(source.products) and all(pharma_gi_row(source, p) for p in source.products)
                    mandatory = [c for c in template_mandatory if not gi_only or c <= 18]
                    context=dict(headers=[text(source.sheet.cell(source.header_row,c).value) for c in range(1,source.width+1)])
                    from .mapping import normalized
                    context['headers']=[normalized(v) for v in context['headers']]
                    selected=profile(context,{i:c for i,c in enumerate(source.columns) if c},source.quantity_rule)
                    if any(c<=16 and c!=2 and not source.columns[c-1] for c in mandatory):
                        context.update(sheet=source.sheet.title,header_row=source.header_row,count=len(source.products),labels=[text(source.sheet.cell(source.header_row,c).value) for c in range(1,source.width+1)],columns={i:c for i,c in enumerate(source.columns) if c},details=source.mapping_details,samples={c:[text(source.value(p.row,c)) for p in source.products[:3]] for c in range(1,source.width+1)})
                        selected=self.choose_mapping(path,context)
                        if selected is None: raise ValueError('Pharma mapping confirmation cancelled.')
                    extra={field:[c.column for c in source.sheet[source.header_row] if text(c.value).casefold()==field.casefold()] for field in pharma.EXTRA}
                    if all(not extra[f] for f in pharma.EXTRA[:2]) and all(len(extra[f])==1 for f in pharma.EXTRA[2:]):
                        mandatory = [c for c in mandatory if c not in (17,18)]
                    if any(len(cols)!=1 for field,cols in extra.items() if pharma.HEADERS.index(field)+1 in mandatory):
                        extra=self.choose_pharma_extras(path,source,extra)
                        if extra is None: raise ValueError('Pharma mapping confirmation cancelled.')
                    else: extra={field:cols[0] if len(cols)==1 else None for field,cols in extra.items()}
                    selected['pharma_columns']=extra
                    missing=[pharma.HEADERS[c-1] for c in mandatory if c<=16 and c!=2 and not selected['columns'].get(str(c-1)) or c>16 and not extra.get(pharma.HEADERS[c-1])]
                    if missing: raise ValueError(f'{path.name}: confirm required source mappings: '+', '.join(missing))
                    assigned=[c for c in selected['columns'].values() if c]+[c for c in extra.values() if c]
                    if len(assigned)!=len(set(assigned)): raise ValueError('Each source column can supply only one Pharma output field.')
                    self.pharma_profiles[str(path.resolve())]=selected
                finally:source.close()
            self.pharma_reviewed=self.pharma_signature()
            self.status.set('Pharma source mappings confirmed.')
        except Exception as error:
            self.pharma_reviewed=None
            self.status.set(str(error))
            messagebox.showerror('Pharma mapping review',str(error),parent=self.root)
        self.update_mode()

    def choose_pharma_extras(self,path,source,detected):
        dialog=tk.Toplevel(self.root);dialog.title('Confirm Pharma drug field mappings');dialog.transient(self.root)
        frame=ttk.Frame(dialog,padding=12);frame.pack(fill='both',expand=True)
        ttk.Label(frame,text=f'{path.name}: select columns for Pharma drug fields. Unmapped values stay blank.').grid(row=0,column=0,columnspan=2)
        choices=['(unmapped)']+[f'{c}: {source.sheet.cell(source.header_row,c).value or "(blank header)"}' for c in range(1,source.width+1)]
        variables={}
        for r,field in enumerate(pharma.EXTRA,1):
            columns=detected[field];variable=tk.StringVar(value=choices[columns[0]] if len(columns)==1 else choices[0]);variables[field]=variable
            ttk.Label(frame,text=field).grid(row=r,column=0,sticky='w')
            ttk.Combobox(frame,textvariable=variable,values=choices,state='readonly',width=50).grid(row=r,column=1)
        selected=[]
        def accept():
            selected.append({field:choices.index(var.get()) or None for field,var in variables.items()});dialog.destroy()
        ttk.Button(frame,text='Confirm mappings',command=accept).grid(row=7,column=0)
        ttk.Button(frame,text='Cancel',command=dialog.destroy).grid(row=7,column=1)
        dialog.grab_set();self.root.wait_window(dialog)
        return selected[0] if selected else None

    def general_template_path(self):
        if self.mode.get()=='import':
            name=import_mode.FILENAMES.get(self.import_type.get().lower())
            if not name:return None
            path=self.options.root/'src'/'Reference'/name
            return path if path.is_file() else None
        if self.mode.get() == "md" and self.md_general.get():
            selected = self.md_template.get()
            if selected and Path(selected).is_file():
                return Path(selected)
            candidates = md_general.reference_candidates(self.options.root)
            return candidates[0] if len(candidates) == 1 else None
        configured = self.options.root / "src" / "Reference" / "Upload Mygs1.xlsx"
        if configured.is_file():
            return configured
        recovery = self.general_template.get()
        return Path(recovery) if recovery and Path(recovery).is_file() else None

    def append_log(self, message):
        self.log.configure(state="normal")
        self.log.insert("end", message + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def select_log(self, event=None):
        self.log.tag_add("sel", "1.0", "end-1c")
        return "break"

    def copy_results(self, event=None):
        rows = ["\t".join(map(str, self.results.item(i, "values"))) for i in self.results.selection()]
        if rows:
            self.root.clipboard_clear()
            self.root.clipboard_append("\n".join(rows))
        return "break"

    def browse(self):
        if not self.running:
            self.add_files(filedialog.askopenfilenames(parent=self.root, title="Attach Excel or CSV files",
                initialdir=self.input_dir, filetypes=EXCEL_FILETYPES))

    def initialize_drop_support(self, initialization_error=None):
        self.release_drop_support()
        self.drop_available = False
        registered = []
        try:
            if initialization_error:
                raise RuntimeError(initialization_error)
            from tkinterdnd2 import DND_FILES, TkinterDnD
            # Also supports embedded/test callers that supply their own Tk root.
            if not self.root.tk.call('info', 'commands', 'tkdnd::drop_target'):
                TkinterDnD.require(self.root)
            for widget in self._drop_widgets:
                widget.drop_target_register(DND_FILES)
                registered.append(widget)
                widget.dnd_bind('<<Drop>>', self.drop_files)
                widget.dnd_bind('<<DropEnter>>', self.drop_enter)
                widget.dnd_bind('<<DropLeave>>', self.drop_leave)
            self.drop_available = True
            self._registered_drop_widgets = registered
        except Exception:
            error = traceback.format_exc()
            for widget in registered:
                try:
                    widget.drop_target_unregister()
                except Exception:
                    pass
            message = 'Drag and drop is unavailable. Use Browse / Attach Files.'
            self.drop_hint.set(message)
            self.status.set(message)
            self.append_log(message + '\nNative drag-and-drop initialization error:\n' + error)

    def release_drop_support(self):
        for widget in getattr(self, '_registered_drop_widgets', ()):
            try:
                widget.drop_target_unregister()
            except (tk.TclError, RuntimeError):
                pass  # The native window may already have been destroyed.
        self._registered_drop_widgets = []
        self.drop_available = False

    def refuse_running_drop(self):
        self.drop_leave()
        self.status.set(RUNNING_DROP_MESSAGE)
        self.append_log(RUNNING_DROP_MESSAGE)
        return 'refuse_drop'

    def drop_enter(self, event=None):
        if self.running:
            return self.refuse_running_drop()
        if not self.drop_available:
            return 'refuse_drop'
        self.file_list.configure(style='Drop.Treeview')
        return 'copy'

    def drop_leave(self, event=None):
        self.file_list.configure(style=self._drop_background)
        return 'copy'

    def drop_files(self, event):
        try:
            if self.running:
                return self.refuse_running_drop()
            if not self.drop_available:
                return 'refuse_drop'
            # event.data is a Tcl list, NOT a space-separated string. Tcl handles
            # braces, Unicode, spaces, parentheses, and Windows/UNC paths.
            paths = self.root.tk.splitlist(event.data)
            selection = self.add_files(paths)
            return 'copy' if selection and selection.added else 'refuse_drop'
        except Exception as error:
            self.status.set('Could not read dropped files. Use Browse / Attach Files.')
            self.append_log(f'Invalid file drop: {type(error).__name__}: {error}')
            return 'refuse_drop'
        finally:
            self.drop_leave()

    def browse_general_template(self):
        md_upload = self.mode.get() == "md" and self.md_general.get()
        path = filedialog.askopenfilename(parent=self.root, title="Select MD upload template" if md_upload else "Select Upload Mygs1.xlsx",
                                         initialdir=self.options.root / "src" / "Reference",
                                         filetypes=[("Excel workbooks", "*.xlsx")])
        if path:
            (self.md_template if md_upload else self.general_template).set(path)
            self.update_mode()

    def request_sheet(self, path, candidates, counts):
        # Called on the worker: all Tk interaction is dispatched to poll().
        response = Queue(maxsize=1)
        self.events.put({"kind": "select_sheet", "path": path, "candidates": candidates, "counts": counts, "response": response})
        return response.get()

    def request_pharma(self, *args):
        response = Queue(maxsize=1)
        self.events.put(dict(kind='pharma_review', args=args, response=response))
        answer = response.get()
        if answer is None:
            self.cancel_requested.set()
        self.checkpoint()
        return answer

    def request_mapping(self, path, context):
        response = Queue(maxsize=1)
        self.events.put(dict(kind='select_mapping', path=path, context=context, response=response))
        return response.get()

    def choose_mapping(self, path, context):
        from .config import SOURCE_HEADERS
        from .flexible import profile
        import json
        dialog = tk.Toplevel(self.root)
        dialog.title('Confirm source mapping')
        dialog.transient(self.root)
        frame = ttk.Frame(dialog, padding=12)
        frame.pack(fill='both', expand=True)
        ttk.Label(frame, text=f"{path.name} / {context['sheet']} / header {context['header_row']} / {context['count']} products").grid(row=0,column=0,columnspan=4,sticky='w')
        ttk.Label(frame, text='Unmapped fields stay blank. Review every assignment; no description splitting is inferred.').grid(row=1,column=0,columnspan=4,sticky='w')
        choices = ['(unmapped)'] + [f'{c}: {v or "(blank header)"}' for c,v in enumerate(context['labels'],1)]
        variables = []
        for i,label in enumerate(SOURCE_HEADERS):
            ttk.Label(frame,text=label).grid(row=i+2,column=0,sticky='w')
            variable = tk.StringVar(value=choices[context['columns'].get(i,0)])
            variables.append(variable)
            combo = ttk.Combobox(frame,textvariable=variable,values=choices,state='readonly',width=32)
            combo.grid(row=i+2,column=1,sticky='ew')
            detail = context['details'].get(label,{})
            method = tk.StringVar()
            ttk.Label(frame,textvariable=method).grid(row=i+2,column=2,sticky='w')
            sample = tk.StringVar()
            def refresh(*args, var=variable, out=sample, status=method, original=context['columns'].get(i,0), info=detail):
                col = choices.index(var.get())
                out.set(' | '.join(context['samples'].get(col,[]))[:90] if col else '(no source column)')
                status.set(f"{info.get('method','unmapped')} {info.get('score','')}" if col == original else 'user selected' if col else 'unmapped')
            variable.trace_add('write',refresh)
            refresh()
            ttk.Label(frame,textvariable=sample,width=65).grid(row=i+2,column=3,sticky='w')
        rule = tk.StringVar(value='No quantity parsing')
        ttk.Combobox(frame,textvariable=rule,values=['No quantity parsing','number_then_unit'],state='readonly').grid(row=18,column=1)
        ttk.Label(frame,text='Explicit Net Content parsing rule').grid(row=18,column=0,sticky='w')
        selected = []
        def accept(save=False):
            columns = {i: choices.index(v.get()) or None for i,v in enumerate(variables)}
            used = [c for c in columns.values() if c]
            if len(set(used)) != len(used):
                messagebox.showerror('Conflicting mapping','Each source column can supply only one canonical field.',parent=dialog)
                return
            result = profile(context,columns,rule.get() if rule.get() == 'number_then_unit' else None)
            if save:
                target = filedialog.asksaveasfilename(parent=dialog,title='Save confirmed mapping',defaultextension='.json',filetypes=[('Mapping profile','*.json')])
                if not target:
                    return
                try:
                    Path(target).write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf-8')
                except OSError as error:
                    messagebox.showerror('Cannot save profile',str(error),parent=dialog)
                    return
            selected.append(result)
            dialog.destroy()
        ttk.Button(frame,text='Confirm mapping',command=accept).grid(row=19,column=0,pady=10)
        ttk.Button(frame,text='Confirm and save profile',command=lambda: accept(True)).grid(row=19,column=1)
        ttk.Button(frame,text='Skip file',command=dialog.destroy).grid(row=19,column=2)
        dialog.grab_set()
        self.root.wait_window(dialog)
        return selected[0] if selected else None

    def choose_sheet(self, path, candidates, counts):
        dialog = tk.Toplevel(self.root)
        dialog.title("Select product worksheet")
        dialog.transient(self.root)
        frame = ttk.Frame(dialog, padding=20)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text=f"{path.name}: multiple compatible product sheets were found.").pack(pady=(0, 10))
        choice = tk.StringVar()
        labels = {f"{name} ({counts[name]} product rows)": name for name in candidates}
        dropdown = ttk.Combobox(frame, textvariable=choice, values=list(labels), state="readonly", width=65)
        dropdown.pack(fill="x")
        selected = []
        def accept():
            if choice.get() in labels:
                selected.append(labels[choice.get()])
                dialog.destroy()
        button = ttk.Button(frame, text="Use selected sheet", command=accept, state="disabled")
        button.pack(pady=10)
        dropdown.bind("<<ComboboxSelected>>", lambda event: button.configure(state="normal"))
        ttk.Button(frame, text="Skip this file", command=dialog.destroy).pack()
        dialog.grab_set()
        dropdown.focus_set()
        self.root.wait_window(dialog)
        return selected[0] if selected else None

    def add_files(self, paths):
        if self.running:
            self.refuse_running_drop()
            return
        selection = validate_attachments(paths, self.files)
        for path in selection.added:
            self.files.append(path)
            self.checked_files.add(path)
            self.file_list.insert('', 'end', iid=str(path))
            self.set_file_state(path, 'Pending')
            self.file_list.see(str(path))
            self.append_log(f'Attached: {path}')
        for path, category, reason in selection.skipped:
            self.append_log(f'Skipped: {path} — {reason}')
        summary = f'{len(self.files)} workbook(s) attached. Added {len(selection.added)}.'
        if selection.skipped:
            counts = Counter(category for _, category, _ in selection.skipped)
            summary += f' Skipped {len(selection.skipped)} (' + ', '.join(f'{k}: {v}' for k,v in counts.items()) + ').'
        self.status.set(summary)
        self.append_log(summary)
        self.update_mode()
        return selection

    def set_file_state(self, path, state, ready='', issues=''):
        self.file_states[path] = state
        if state not in ('Pending','Cancelled'):
            self.checked_files.discard(path)
        mark = '☑' if path in self.checked_files else '☐' if state in ('Pending','Cancelled') else '—'
        self.file_list.item(str(path), values=(mark,path.name,state,ready,issues,str(path.parent)), tags=(state,))

    def toggle_attachment(self, event):
        if self.running:
            return 'break'
        if event.keysym == 'space':
            item = self.file_list.focus()
        elif self.file_list.identify_column(event.x)=='#1':
            item = self.file_list.identify_row(event.y)
        else:
            return
        if item:
            path = Path(item)
            if self.file_states[path] in ('Pending','Cancelled'):
                self.checked_files.symmetric_difference_update({path})
                self.set_file_state(path,self.file_states[path])
            else:
                self.status.set('Use Retry failed or highlight a row and choose Reprocess selected.')
        return 'break'

    def select_pending(self):
        if self.running:
            return
        for path in self.files:
            if self.file_states[path] in ('Pending','Cancelled'):
                self.checked_files.add(path)
                self.set_file_state(path,self.file_states[path])

    def remove_selected(self):
        self.remove_files([Path(i) for i in self.file_list.selection()])

    def clear_completed(self):
        self.remove_files([p for p in self.files if self.file_states[p] in ('Completed','Review required')])

    def remove_files(self, paths):
        if self.running:
            return
        for path in paths:
            self.files.remove(path)
            self.file_list.delete(str(path))
            self.file_states.pop(path)
            self.checked_files.discard(path)
            self.company_ids.pop(str(path),None)
            self.pharma_profiles.pop(str(path),None)
        self.status.set(f"{len(self.files)} workbook(s) attached.")
        self.update_mode()

    def clear(self):
        self.remove_files(list(self.files))

    def run_targets(self, action):
        if action == 'retry':
            return tuple(p for p in self.files if self.file_states[p]=='Failed')
        if action == 'reprocess':
            return tuple(Path(i) for i in self.file_list.selection())
        return tuple(p for p in self.files if p in self.checked_files
                     and self.file_states[p] in ('Pending','Cancelled'))

    def start_run(self, action='pending'):
        if self.running:
            return
        files = self.run_targets(action)
        if self.files and not files:
            self.status.set({'retry':'No failed files to retry.', 'reprocess':'Highlight the files to reprocess.'}.get(
                action,'No pending files checked. Attach a workbook, retry failed files or reprocess selected rows.'))
            return
        if self.mode.get()=='pharma':
            reason = self.pharma_reason(files)
            if reason:
                self.status.set(reason)
                self.append_log(f'Cannot start Pharma: {reason}')
                if not self.running:
                    messagebox.showwarning('Cannot start Pharma', reason, parent=self.root)
                return
        if self.running or not self.files or not HANDLERS[self.mode.get()].ENABLED:
            return
        if not self.ticket_id.get().strip():
            self.status.set("Ticket ID is required before Run.")
            self.append_log("Ticket ID is required before Run.")
            return
        # Snapshot all Tk state before starting the worker.
        if self.mode.get()=='import' and self.import_type.get() not in ('General','MD'):
            self.status.set('Select an Import template: General or MD.')
            return
        options = replace(self.options, mode=self.mode.get(), processing_date=self.options.processing_date or date.today(), ticket_id=self.ticket_id.get(), exception=self.exception.get(),
                          general=self.mode.get() == "md" and self.md_general.get(),import_type=self.import_type.get().lower() if self.mode.get()=='import' else None)
        if options.mode=='pharma':
            options=replace(options,template=Path(self.pharma_template.get()) if self.pharma_template.get() else None,pharma_output=None,
                            company_id=self.company_id.get().strip(),pharma_profiles=dict(self.pharma_profiles),
                            pharma_reviewer=self.request_pharma, pharma_mapper=self.request_pharma, sheet_selector=self.request_sheet,mapping_selector=self.request_mapping)
        if options.mode == "md" and options.general or options.mode=='import' and options.import_type=='md':
            options = replace(options, exception=False)
        if upload_workflow(options):
            template = self.general_template_path()
            options = replace(options, template=template, sheet_name=None, sheet_selector=self.request_sheet)
            if options.mode=='import':
                options=replace(options,mapping_selector=self.request_mapping)
        elif options.mode!='pharma' and (upload_workflow(self.options) or options.mode != self.options.mode):
            options = replace(options, template=None)
        family=self.current_product_family()
        options=replace(options,company_id=self.company_id.get().strip(),company_ids=dict(self.company_ids),
                        mapping_profile=Path(self.mapping_profile.get()) if self.mapping_profile.get().strip() else None,
                        sheet_selector=self.request_sheet,mapping_selector=self.request_mapping,
                        upload_template=self.destination_templates.get((family,'MyGS1')),
                        gi_template=self.destination_templates.get((family,'GI')),
                        import_template=self.destination_templates.get((family,'Import')))
        self.active_files = files
        self.run_errors = []
        options = replace(options, combine_files=self.combine_files.get())
        self.cancel_requested = Event()
        self.cancel_lock = Lock()
        self.finalizing = False
        options = replace(options, checkpoint=self.checkpoint)
        self.running = True
        self.drop_leave()
        for control in self.controls:
            control.configure(state="disabled")
        self.file_list.state(['disabled'])
        self.update_mode()
        self.results_empty.place_forget()
        self.progress.start(15)
        self.run_button.configure(text="Cancel", command=self.cancel_run, state="normal")
        self.status.set("Loading references…")
        self.append_log(f"Ticket ID: {options.ticket_id}. Starting {workflow_name(options)}: {len(files)} selected workbook(s).")
        self.append_log(f"Exception: {'Enabled' if options.exception else 'Disabled'}")
        self.worker = Thread(target=self.work, args=(files, options), daemon=False)
        self.worker.start()

    def cancel_run(self):
        with self.cancel_lock:
            if not self.running or self.finalizing:
                return
            self.cancel_requested.set()
        self.run_button.configure(state="disabled", text="Cancelling…")
        self.status.set("Cancelling at the next safe point…")

    def checkpoint(self, final=False):
        with self.cancel_lock:
            if self.cancel_requested.is_set():
                raise CancelledError()
            if final:
                self.finalizing = True
                self.events.put({"kind": "saving"})

    def work(self, files, options):
        # Queue only: no Tk calls (including after/StringVar) from this thread.
        failures = 0
        fatal = False
        cancelled = False
        try:
            failures = self.runner(files, options, self.events.put)
        except CancelledError:
            cancelled = True
        except Exception as error:
            fatal = True
            self.events.put({"kind": "fatal", "message": str(error)})
        finally:
            self.events.put({"kind": "finished", "cancelled": cancelled, "failures": failures, "fatal": fatal, "ticket_id": options.ticket_id, "exception": options.exception, "workflow": workflow_name(options)})

    def record_attachment_results(self, result):
        trace = result.source_trace
        for source in trace['sources'] if trace.get('combined') else [trace]:
            path = Path(source['input_path'])
            if path not in self.active_files:
                continue
            issues = source['unique_rejected_count']
            ready = sum(source['ready_counts'].values())
            if source.get('configuration_errors') or any('Configuration Review' in labels
                                                          for labels in source['row_issues'].values()):
                state = 'Failed'
                details = ' '.join(source.get('configuration_errors',{}).values())
                self.run_errors.append(f'{path.name}: {details or "Configuration review required. See the issue report."}')
            else:
                state = 'Review required' if issues else 'Completed'
            self.set_file_state(path,state,ready,issues)

    def poll(self):
        try:
            while True:
                event = self.events.get_nowait()
                kind = event["kind"]
                if kind == "saving":
                    self.run_button.configure(state="disabled", text="Saving…")
                    self.status.set("Saving final output…")
                elif kind in ("select_sheet", "select_mapping", "pharma_review", "start_file", "progress") and self.cancel_requested.is_set():
                    if "response" in event:
                        event["response"].put(None)
                elif kind == "log":
                    self.append_log(event["message"])
                elif kind == "select_sheet":
                    selected = None
                    try:
                        selected = self.choose_sheet(event["path"], event["candidates"], event["counts"])
                    finally:
                        event["response"].put(selected)
                elif kind == 'pharma_review':
                    selected = None
                    try:
                        from .pharma_dialog import review
                        path, context, items = event['args']
                        if isinstance(context, str):
                            selected = review(self.root, path, context, items, self.ticket_id.get())
                        else:
                            selected = self.choose_pharma_extras(path, context, items)
                    except Exception as error:
                        messagebox.showerror('Pharma review', str(error), parent=self.root)
                    finally:
                        event['response'].put(selected)
                elif kind == 'select_mapping':
                    selected = None
                    try:
                        selected = self.choose_mapping(event['path'],event['context'])
                    finally:
                        event['response'].put(selected)
                elif kind == "start_file":
                    self.set_file_state(Path(event['path']), 'Processing')
                    self.status.set(f"Processing {event['index']}/{event['total']}: {event['path'].name}")
                elif kind == "progress":
                    self.status.set(f"Completed {event['completed']} of {event['total']} workbook(s).")
                elif kind == "result":
                    self.results_empty.place_forget()
                    r = event["result"]
                    self.record_attachment_results(r)
                    status = "Complete" if r.output else "No GI-ready products" if r.input_count else "No products"
                    if event.get("mode") in {"general", "md_general"} and not r.output:
                        status = "Ready to upload: 0"
                    if event.get('mode')=='import' and not r.output:
                        status='Ready to import: 0'
                    paths = ([str(p) for p in r.outputs.values()] if r.outputs else [str(r.output)] if r.output else []) + [str(p) for p in r.issue_files.values()]
                    if getattr(r, 'matching_audit', None):
                        paths.append(str(r.matching_audit))
                    if r.identical_duplicate_file:
                        paths.append(str(r.identical_duplicate_file))
                    counts=lambda d:f'{r.ready_counts.get(d,0)}/{r.candidate_counts.get(d,0)}'
                    if event.get('mode')=='routed':status='Complete' if not r.rejected_count else 'Review rows'
                    self.results.insert("", "end", values=(event["path"].name, r.ticket_id, status,
                        r.input_count,counts('MyGS1'),counts('GI'),counts('Import'),r.rejected_count, r.review_count, " | ".join(paths) or "No product records found"))
                elif kind == "file_error":
                    self.set_file_state(Path(event['path']), 'Failed')
                    self.run_errors.append(f"{event['path'].name}: {event['message']}")
                    self.results_empty.place_forget()
                    self.results.insert("", "end", values=(event["path"].name, self.ticket_id.get(), "Failed", "", "", "", "", "", "", event["message"]))
                    self.append_log(f"ERROR {event['path']}: {event['message']}")
                elif kind == "fatal":
                    self.run_errors.append(event['message'])
                    self.append_log(f"RUN ERROR: {event['message']}")
                elif kind == "finished":
                    self.running = False
                    for path in self.active_files:
                        if self.file_states[path] == 'Processing':
                            self.set_file_state(path, 'Cancelled' if event['cancelled'] else 'Failed')
                    self.active_files = ()
                    self.run_button.configure(text="Run Conversion", command=self.start_run)
                    self.progress.stop()
                    for control in self.controls:
                        control.configure(state="normal")
                    self.file_list.state(['!disabled'])
                    self.update_mode()
                    summary = f"{event['workflow']}. Ticket ID: {event['ticket_id']}. Exception: {'Enabled' if event['exception'] else 'Disabled'}. " + ("Run failed. See activity log." if event["fatal"] else
                                    f"Run complete. {event['failures']} file(s) failed. See results below.")
                    if event.get("cancelled"):
                        summary = "Conversion cancelled. You can start another run."
                    self.status.set(summary)
                    self.append_log(summary)
                    if self.run_errors:
                        messagebox.showwarning('Attachment processing failed',
                            '\n\n'.join(self.run_errors) + '\n\nCorrect the file or settings and choose Retry failed.',
                            parent=self.root)
        except Empty:
            pass
        self.poll_id = self.root.after(100, self.poll)

    def review_gtk_issues(self):
        if self.running:
            return
        filetypes = [('Excel workbook', '*.xlsx')]
        gtk = filedialog.askopenfilename(parent=self.root, title='Select the GTK output workbook', filetypes=filetypes)
        if not gtk:
            return
        original = filedialog.askopenfilename(
            parent=self.root, title='Select ORIGINAL input (for example 35820.xlsx, not GI_Ready)',
            initialdir=str(self.input_dir), filetypes=EXCEL_FILETYPES)
        if not original:
            return
        output = filedialog.askdirectory(
            parent=self.root, title='Select folder for separate MyGS1 issue files',
            initialdir=str(self.options.output_dir))
        if not output:
            return
        ticket = self.ticket_id.get().strip()
        if not ticket:
            import re
            match = re.search(r'_([^_]+)_gtk_output$', Path(gtk).stem, re.I)
            ticket = match.group(1) if match else simpledialog.askstring(
                'Ticket ID', 'Enter the Ticket ID for the GTK issue filenames:', parent=self.root)
        if not ticket:
            return
        try:
            template = self.options.root / 'src' / 'Reference' / 'Upload Mygs1.xlsx'
            result = create_gtk_issue_files(original, gtk, output, template, ticket_id=ticket,
                                           sheet_selector=self.choose_sheet, mapping_selector=self.choose_mapping)
            counts = ', '.join(f'{label}: {count}' for label, count in result.counts.items())
            paths = '\n'.join(str(path) for path in result.files.values())
            summary = f'GTK errors: {result.products} affected products, {len(result.files)} separate files. {counts}\n{paths}'
            self.append_log(summary)
            self.status.set(summary)
            messagebox.showinfo('Collect GTK Errors', summary, parent=self.root)
        except Exception as error:
            self.append_log(f'GTK error export failed: {error}')
            messagebox.showerror('Collect GTK Errors', str(error), parent=self.root)

    def paste_mygs1_errors(self):
        self.mygs1_brand_names = None
        dialog = tk.Toplevel(self.root)
        dialog.title('Paste MyGS1 errors')
        dialog.transient(self.root)
        from .ui_theme import size_window
        size_window(dialog, 1000, 650)
        frame = ttk.Frame(dialog, padding=16)
        frame.pack(fill='both', expand=True)
        instructions = ttk.Label(frame, text='Paste the complete MyGS1 error table, including its headers. Match by Excel row; missing-row errors use exact SKU or GTIN matches.')
        instructions.pack(anchor='w')
        attachment = ttk.Frame(frame)
        attachment.pack(fill='x', pady=(10,0))
        brand_status = tk.StringVar(value='Optional for database trade-name conflicts')
        def select_brands():
            from .brand_review import read_brands
            path = filedialog.askopenfilename(parent=dialog,title='Select Brand Names database export',
                                              filetypes=[('Excel workbook','*.xlsx')])
            if path:
                try:
                    brands = read_brands(path)
                except Exception as error:
                    messagebox.showerror('Brand Names',str(error),parent=dialog)
                    return
                self.mygs1_brand_names = Path(path)
                brand_status.set(f'{Path(path).name} • {len(brands)} registered pairs')
        def clear_brands():
            self.mygs1_brand_names = None
            brand_status.set('Optional for database trade-name conflicts')
        ttk.Button(attachment,text='Attach Brand Names…',command=select_brands).pack(side='left')
        ttk.Button(attachment,text='Clear',command=clear_brands).pack(side='right')
        ttk.Label(attachment,textvariable=brand_status).pack(side='left',padx=8)
        editor = ScrolledText(frame, height=12, wrap='none', font=('Consolas', 10))
        editor.pack(fill='both', expand=True, pady=10)
        status = tk.StringVar(value='Validate the pasted table to preview the errors.')
        status_label = ttk.Label(frame, textvariable=status)
        status_label.pack(anchor='w')
        def wrap_labels(event):
            for label in (instructions, status_label):
                label.configure(wraplength=max(240, event.width - 32))

        frame.bind('<Configure>', wrap_labels)
        preview = ttk.Treeview(frame, columns=HEADERS, show='headings', height=7)
        for name in HEADERS:
            preview.heading(name, text=name)
            preview.column(name, width=180 if name == HEADERS[0] else 90 if name == HEADERS[1] else 300)
        preview_frame = ttk.Frame(frame)
        preview_frame.pack(fill='both', expand=True, pady=10)
        preview_frame.rowconfigure(0, weight=1)
        preview_frame.columnconfigure(0, weight=1)
        preview.grid(in_=preview_frame, row=0, column=0, sticky='nsew')
        preview_y = ttk.Scrollbar(preview_frame, orient='vertical', command=preview.yview)
        preview_y.grid(row=0, column=1, sticky='ns')
        preview_x = ttk.Scrollbar(preview_frame, orient='horizontal', command=preview.xview)
        preview_x.grid(row=1, column=0, sticky='ew')
        preview.configure(xscrollcommand=preview_x.set, yscrollcommand=preview_y.set)
        selected = []
        validated = {}
        buttons = ttk.Frame(frame)
        buttons.pack(fill='x', before=editor)
        buttons.columnconfigure((0, 1), weight=1)
        def validate():
            try:
                value = editor.get('1.0', 'end-1c')
                entries = parse_pasted_errors(value)
                for item in preview.get_children():
                    preview.delete(item)
                for entry in entries[:100]:
                    preview.insert('', 'end', values=(entry[0] or ('Upload by GTIN' if is_upload_action(entry[2], entry[3]) else 'Lookup by GTIN' if missing_row_gtins(entry[2], entry[3]) else 'Lookup by SKU'), *entry[1:]))
                validated.update(value=value, entries=entries)
                status.set(f'{len(entries)} feedback entries, {len({e[0] for e in entries if e[0]})} Excel rows; {sum(not e[0] for e in entries)} identifier lookups. A missing row is never taken from Error Count.')
                proceed.configure(state='normal')
            except ValueError as error:
                validated.clear()
                proceed.configure(state='disabled')
                messagebox.showerror('Check pasted errors', str(error), parent=dialog)
        def accept():
            if validated.get('value') != editor.get('1.0', 'end-1c'):
                validate()
                return
            selected.extend(validated['entries'])
            dialog.destroy()
        def paste():
            try:
                editor.insert('insert', dialog.clipboard_get())
            except tk.TclError:
                messagebox.showerror('Paste errors', 'The clipboard does not contain text.', parent=dialog)
        ttk.Button(buttons, text='Paste', command=paste).grid(row=0, column=0, sticky='ew')
        ttk.Button(buttons, text='Validate', command=validate).grid(row=0, column=1, sticky='ew', padx=(6, 0))
        proceed = ttk.Button(buttons, text='Select Ready workbook', command=accept, state='disabled')
        proceed.grid(row=1, column=1, sticky='ew', padx=(6, 0), pady=(4, 0))
        ttk.Button(buttons, text='Cancel', command=dialog.destroy).grid(row=1, column=0, sticky='ew', pady=(4, 0))
        dialog.grab_set()
        editor.focus_set()
        self.root.wait_window(dialog)
        return selected or None

    def review_mygs1_issues(self):
        if self.running:
            return
        entries = self.paste_mygs1_errors()
        if not entries:
            return
        filetypes = [('Excel workbook', '*.xlsx')]
        ready = filedialog.askopenfilename(parent=self.root, title='Select the Ready workbook submitted to MyGS1', filetypes=filetypes)
        if not ready:
            return
        try:
            book = load_workbook(ready, read_only=True)
            try:
                candidates = [name for name in ('Barcodes', 'GI_template') if name in book]
                if not candidates:
                    candidates = [sheet.title for sheet in book if sheet.sheet_state == 'visible']
                counts = {name: max(0, book[name].max_row - (5 if name == 'Barcodes' else 1)) for name in candidates}
            finally:
                book.close()
            if not candidates:
                raise ValueError('The selected workbook has no visible product worksheets.')
            sheet_name = candidates[0] if len(candidates) == 1 else self.choose_sheet(Path(ready), candidates, counts)
            if not sheet_name:
                return
            folder = filedialog.askdirectory(parent=self.root, title='Select folder for Errors and Clean files',
                                             initialdir=str(self.options.output_dir))
            if not folder:
                return
            output = Path(folder) / 'MyGS1 Errors.xlsx'
            clean = Path(folder) / 'MyGS1 Clean.xlsx'
            from .brand_review import review_dialog
            result = create_review(ready, None, output, sheet_name=sheet_name, entries=entries,
                                   brand_names_path=getattr(self,'mygs1_brand_names',None),
                                   brand_reviewer=lambda rows,brands:review_dialog(self.root,rows,brands),
                                   clean_output_path=clean, strict_rows=True, name_by_error=True)
            summary = f'MyGS1 review: {result.matched} products with errors, {result.errors} error entries.'
            summary += ''.join(f'\nErrors: {path}' for path in result.error_paths) or '\nNo error file created.'
            if result.approved:
                summary += f'\nApproved trade names: {result.approved}. Still blocked by other errors: {result.approved-result.corrected}.'
            summary += (f'\nReady: {result.ready} products including {result.corrected} brand corrections ({result.upload} Upload actions), {result.clean_path}' if result.clean_path
                        else '\nNo clean products remain; no Clean file was created.')
            self.append_log(summary)
            self.status.set(summary)
            messagebox.showinfo('MyGS1 Issue Review', summary, parent=self.root)
        except InterruptedError:
            self.status.set('Trade-name review cancelled. No files created.')
        except Exception as error:
            self.append_log(f'MyGS1 review failed: {error}')
            messagebox.showerror('MyGS1 Issue Review', str(error), parent=self.root)

    def open_output(self):
        try:
            folder = self.options.output_dir.resolve()
            folder.mkdir(parents=True, exist_ok=True)
            if sys.platform == "win32":
                os.startfile(folder)
            else:
                subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", str(folder)])
        except OSError as error:
            messagebox.showerror("Cannot open Output", str(error), parent=self.root)

    def restart(self):
        """Relaunch with the same interpreter and arguments to load saved updates."""
        if self.running:
            return
        folder = Path(__file__).resolve().parents[1]
        command = [sys.executable]
        if not getattr(sys, 'frozen', False):
            command.append(str(folder / 'main.py'))
        command.extend(sys.argv[1:])
        try:
            subprocess.Popen(command, cwd=str(folder),
                             creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0) if sys.platform == 'win32' else 0)
        except OSError as error:
            messagebox.showerror('Cannot restart', f'The new app could not start. This window is still open.\n{error}', parent=self.root)
            return
        self.close()

    def close(self):
        if self.running:
            messagebox.showinfo("Conversion in progress", "Please wait for the current run to finish before closing.", parent=self.root)
            return
        if self.poll_id:
            self.root.after_cancel(self.poll_id)
        self.release_drop_support()
        self.root.destroy()


def launch(input_dir, options):
    if sys.platform == 'win32':
        from ctypes import windll
        windll.shell32.SetCurrentProcessExplicitAppUserModelID('MyGS1.Converter.Desktop')
    root, error = create_desktop_root()
    if sys.platform == 'win32':
        try:
            icon = str(Path(__file__).with_name('gs1-egypt-scan.ico'))
            root.iconbitmap(default=icon)
            root.iconbitmap(icon)
        except tk.TclError as exc:
            print(f'Could not load MyGS1 icon: {exc}', file=sys.stderr)
    ConverterApp(root, input_dir, options, drop_initialization_error=error)
    root.mainloop()
    return 0
