"""Shared dashboard styling and layout for the Tk desktop application."""
import tkinter as tk
from tkinter import messagebox, ttk


def build_dashboard(app):
    root = app.root
    style = ttk.Style(root)
    style.theme_use('clam')
    style.configure('.', font=('Segoe UI', 10), background='#f3f7fd', foreground='#102547')
    style.configure('TFrame', background='#f3f7fd')
    style.configure('TLabel', background='#f3f7fd')
    style.configure('Muted.TLabel', foreground='#526783')
    style.configure('Title.TLabel', font=('Segoe UI', 24, 'bold'), foreground='#081e46')
    style.configure('TLabelframe', background='#f3f7fd', bordercolor='#c4d5ed', relief='solid')
    style.configure('TLabelframe.Label', font=('Segoe UI', 12, 'bold'), foreground='#102d59')
    style.configure('TButton', padding=(8, 4), background='#e8f0fc', bordercolor='#c4d5ed')
    style.map('TButton', background=[('active', '#d5e7ff')], foreground=[('disabled', '#8b99ad')])
    style.configure('Run.TButton', background='#16852b', foreground='white', font=('Segoe UI', 11, 'bold'))
    style.map('Run.TButton', background=[('disabled', '#c1d7c7'), ('active', '#116c23')], foreground=[('disabled', '#5b7161')])
    style.configure('TEntry', fieldbackground='white', padding=5)
    style.configure('Treeview', background='white', fieldbackground='white', rowheight=30, bordercolor='#c4d5ed')
    style.configure('Treeview.Heading', background='#e6effc', font=('Segoe UI', 9, 'bold'), padding=7)
    style.map('Treeview', background=[('selected', '#1769c2')], foreground=[('selected', 'white')])
    style.configure('TNotebook', background='#f3f7fd', borderwidth=0)
    style.configure('TNotebook.Tab', padding=(22, 9))
    style.map('TNotebook.Tab', background=[('selected', 'white')], foreground=[('selected', '#005ac0')])
    style.configure('Horizontal.TProgressbar', background='#16852b', troughcolor='#dce4f0')
    root.configure(background='#0c2142')
    shell = tk.Frame(root, background='#0c2142')
    shell.pack(fill='both', expand=True)
    sidebar = tk.Frame(shell, background='#0c2142', width=155)
    sidebar.pack(side='left', fill='y')
    sidebar.pack_propagate(False)
    tk.Label(sidebar, text='▥  MyGS1', font=('Segoe UI', 18, 'bold'), background='#0c2142', foreground='white').pack(anchor='w', padx=16, pady=(26, 40))
    viewport = ttk.Frame(shell)
    viewport.pack(side='left', fill='both', expand=True)
    viewport.rowconfigure(0, weight=1)
    viewport.columnconfigure(0, weight=1)
    canvas = tk.Canvas(viewport, background='#f3f7fd', highlightthickness=0)
    canvas.grid(row=0, column=0, sticky='nsew')
    vertical = ttk.Scrollbar(viewport, orient='vertical', command=canvas.yview)
    vertical.grid(row=0, column=1, sticky='ns')
    horizontal = ttk.Scrollbar(viewport, orient='horizontal', command=canvas.xview)
    horizontal.grid(row=1, column=0, sticky='ew')
    canvas.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
    body = ttk.Frame(canvas, padding=(16, 16, 16, 10))
    window = canvas.create_window(0, 0, window=body, anchor='nw')
    def resize(_event=None):
        canvas.itemconfigure(window, width=max(canvas.winfo_width(), body.winfo_reqwidth()),
                             height=max(canvas.winfo_height(), body.winfo_reqheight()))
        canvas.configure(scrollregion=canvas.bbox('all'))
    canvas.bind('<Configure>', resize)
    body.bind('<Configure>', resize)
    body.columnconfigure(0, weight=5)
    body.columnconfigure(1, weight=3)
    body.columnconfigure(2, weight=2)
    body.rowconfigure(6, weight=1)
    header = ttk.Frame(body)
    header.grid(row=0, column=0, columnspan=3, sticky='ew', pady=(0,16))
    ttk.Label(header, text='MyGS1 Validator & GI Converter', style='Title.TLabel').pack(anchor='w')
    ttk.Label(header, text='Validate, map, and convert product data for MyGS1 and GI (GS1 Egypt)', style='Muted.TLabel').pack(anchor='w', pady=(3,0))
    features = ttk.Frame(body)
    features.grid(row=1, column=0, columnspan=3, sticky='ew', pady=(0,16))
    for column, (title, detail) in enumerate((('Supported GTINs', '622 → MyGS1 | Others → GI | Blank → Import'), ('Auto Validation', 'GTIN, Names, UOM, GPC & Data Rules'), ('Fuzzy Mapping', 'UOM, GPC & Country'), ('Smart Conversion', 'General, MD, Gsync, Import & Pharma'))):
        features.columnconfigure(column, weight=1)
        box = ttk.Frame(features, padding=8)
        box.grid(row=0, column=column, sticky='nsew')
        ttk.Label(box, text=title, font=('Segoe UI', 11, 'bold')).pack(anchor='w')
        ttk.Label(box, text=detail, style='Muted.TLabel', wraplength=250).pack(anchor='w', pady=(4,0))
    modes = ttk.LabelFrame(body, text='Conversion Settings', padding=12)
    modes.grid(row=2, column=0, sticky='nsew', pady=(0,12))
    run_card = ttk.LabelFrame(body, text='Run Information', padding=12)
    run_card.grid(row=2, column=1, sticky='nsew', padx=10, pady=(0,12))
    company_card = ttk.LabelFrame(body, text='Default Company ID (GI only)', padding=12)
    company_card.grid(row=2, column=2, sticky='nsew', pady=(0,12))
    references = ttk.LabelFrame(body, text='Destination References', padding=12)
    references.grid(row=3, column=0, sticky='nsew', pady=(0,10))
    notebook = ttk.Notebook(body)
    notebook.grid(row=6, column=0, columnspan=3, sticky='nsew')
    log_page = ttk.Frame(notebook, padding=8)
    notebook.add(log_page, text='  Activity Log  ')
    def focus(widget):
        canvas.yview_moveto(0)
        widget.focus_set()
    for label, command in (
        ('⌂  Home', lambda: notebook.select(0)),
        ('⇄  Conversion', lambda: focus(app.ticket_entry)),
        ('▤  Mapping Profile', lambda: app.profile_button.invoke()),
        ('⚙  Settings', lambda: focus(modes)),
        ('▧  Logs', lambda: notebook.select(log_page)),
        ('ⓘ  About', lambda: messagebox.showinfo('About', 'MyGS1 Validator & GI Converter\nValidate, map, and convert product workbooks.', parent=root)),
    ):
        tk.Button(sidebar, text=label, command=command, anchor='w', relief='flat', borderwidth=0, background='#0c2142', foreground='white', activebackground='#1769c2', activeforeground='white', font=('Segoe UI', 10), padx=10, pady=12).pack(fill='x', padx=5, pady=3)
    tk.Label(sidebar, text='GS1 Egypt', font=('Segoe UI', 16, 'bold'), background='#0c2142', foreground='white').pack(side='bottom', pady=28)
    return body, modes, run_card, company_card, references, notebook, log_page
