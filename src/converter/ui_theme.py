"""Shared dashboard styling and layout for the Tk desktop application."""
import tkinter as tk
from tkinter import messagebox, ttk


def size_window(window, preferred_width, preferred_height):
    screen_width = window.winfo_screenwidth()
    screen_height = window.winfo_screenheight()
    width = min(preferred_width, int(screen_width * 0.94))
    height = min(preferred_height, int(screen_height * 0.88))
    window.geometry(f'{width}x{height}')
    window.minsize(min(width, 360), min(height, 300))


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
    canvas.configure(yscrollcommand=vertical.set)
    app.action_bar = ttk.Frame(viewport, padding=(16, 6, 16, 4))
    app.action_bar.grid(row=1, column=0, columnspan=2, sticky='ew')
    body = ttk.Frame(canvas, padding=(16, 16, 16, 10))
    window = canvas.create_window(0, 0, window=body, anchor='nw')
    for index, weight in enumerate((4, 3, 3)):
        body.columnconfigure(index, weight=weight, uniform='dashboard')
    body.rowconfigure(9, weight=1)
    header = ttk.Frame(body)
    header.grid(row=0, column=0, columnspan=3, sticky='ew', pady=(0,16))
    app.restart_button = ttk.Button(header, text='\u21bb Restart', command=app.restart, width=9)
    header.columnconfigure(0, weight=1)
    app.restart_button.grid(row=0, column=2, sticky='ne', padx=(8, 0))
    heading = ttk.Frame(header)
    heading.grid(row=0, column=0, sticky='ew')
    title_label = ttk.Label(heading, text='MyGS1 Validator & GI Converter', style='Title.TLabel')
    title_label.pack(anchor='w')
    subtitle = ttk.Label(heading, text='Validate, map, and convert product data for MyGS1 and GI (GS1 Egypt)', style='Muted.TLabel')
    subtitle.pack(anchor='w', pady=(3, 0))
    features = ttk.Frame(body)
    features.grid(row=1, column=0, columnspan=3, sticky='ew', pady=(0,16))
    for column, (title, detail) in enumerate((('Supported GTINs', '622 → MyGS1 | Others → GI | Blank → Import'), ('Auto Validation', 'GTIN, Names, UOM, GPC & Data Rules'), ('Fuzzy Mapping', 'UOM, GPC & Country'), ('Smart Conversion', 'General, MD, Gsync, Import & Pharma'))):
        features.columnconfigure(column, weight=1, uniform='features')
        box = ttk.Frame(features, padding=8)
        box.grid(row=0, column=column, sticky='nsew')
        ttk.Label(box, text=title, font=('Segoe UI', 11, 'bold')).pack(anchor='w')
        feature_label = ttk.Label(box, text=detail, style='Muted.TLabel', wraplength=250)
        feature_label.pack(anchor='w', pady=(4, 0))
    modes = ttk.LabelFrame(body, text='Conversion Settings', padding=12)
    modes.grid(row=2, column=0, sticky='nsew', pady=(0,12))
    run_card = ttk.LabelFrame(body, text='Run Information', padding=12)
    run_card.grid(row=2, column=1, sticky='nsew', padx=10, pady=(0,12))
    company_card = ttk.LabelFrame(body, text='Default Company ID (GI only)', padding=12)
    company_card.grid(row=2, column=2, sticky='nsew', pady=(0,12))
    references = ttk.LabelFrame(body, text='Destination References', padding=12)
    references.grid(row=3, column=0, sticky='nsew', pady=(0,10))
    notebook = ttk.Notebook(body, width=1)
    notebook.grid(row=9, column=0, columnspan=3, sticky='nsew')
    log_page = ttk.Frame(notebook, padding=8)
    notebook.add(log_page, text='  Activity Log  ')
    def focus(widget):
        canvas.yview_moveto(0)
        widget.focus_set()
    navigation = ttk.Menubutton(header, text='Menu', width=5)
    menu = tk.Menu(navigation, tearoff=False)
    navigation.configure(menu=menu)
    for label, command in (
        ('⌂  Home', lambda: notebook.select(0)),
        ('⇄  Conversion', lambda: focus(app.ticket_entry)),
        ('▤  Mapping Profile', lambda: app.profile_button.invoke()),
        ('⚙  Settings', lambda: focus(modes)),
        ('▧  Logs', lambda: notebook.select(log_page)),
        ('ⓘ  About', lambda: messagebox.showinfo('About', 'MyGS1 Validator & GI Converter\nValidate, map, and convert product workbooks.', parent=root)),
    ):
        menu.add_command(label=label.split('  ', 1)[-1], command=command)
        tk.Button(sidebar, text=label, command=command, anchor='w', relief='flat', borderwidth=0, background='#0c2142', foreground='white', activebackground='#1769c2', activeforeground='white', font=('Segoe UI', 10), padx=10, pady=12).pack(fill='x', padx=5, pady=3)
    tk.Label(sidebar, text='GS1 Egypt', font=('Segoe UI', 16, 'bold'), background='#0c2142', foreground='white').pack(side='bottom', pady=28)
    compact = None
    last_layout = None

    pending_fit = None

    def fit_canvas():
        nonlocal pending_fit
        pending_fit = None
        canvas.itemconfigure(window, width=canvas.winfo_width())
        canvas.configure(scrollregion=canvas.bbox('all'))

    def resize(_event=None):
        nonlocal compact, last_layout, pending_fit
        # Reserve space for the widest fixed control at the current font scale.
        minimum = max(300, app.profile_button.winfo_reqwidth(), company_card.winfo_reqwidth())
        narrow = shell.winfo_width() < max(1250, 235 + int(minimum / .3))
        if narrow != compact:
            compact = narrow
            if compact:
                sidebar.pack_forget()
                features.grid_remove()
                navigation.grid(row=0, column=1, sticky='ne')
            else:
                navigation.grid_remove()
                features.grid()
                sidebar.pack(side='left', fill='y', before=viewport)
            modes.grid_configure(columnspan=3 if compact else 1)
            run_card.grid_configure(row=3 if compact else 2, column=0 if compact else 1,
                                    columnspan=3 if compact else 1, padx=0 if compact else 10)
            company_card.grid_configure(row=4 if compact else 2, column=0 if compact else 2,
                                        columnspan=3 if compact else 1)
            references.grid_configure(row=5, columnspan=3 if compact else 1)
            app.attachments.grid_configure(row=6 if compact else 5, column=0 if compact else 1,
                                           columnspan=3 if compact else 2, padx=0 if compact else (10, 0))
        width = canvas.winfo_width()
        # Size each group to its own card. Table columns scroll inside the table.
        content = max(1, width - 32)
        left = (content if compact else int(content * .4)) - 56
        files = (content if compact else int(content * .6) - 10) - 50
        tight = content < 680
        layout = (width, compact, shell.winfo_height() < 1100)
        if layout != last_layout:
            last_layout = layout
            if compact or layout[2]:
                features.grid_remove()
            else:
                features.grid()
            heading.grid_configure(row=1 if tight else 0, columnspan=3 if tight else 1)
            for label, preferred in app.reflow_labels:
                space = files if label is app.drop_label else left
                label.configure(wraplength=max(100, min(preferred, space - 24)))
            for group, normal_columns in app.reflow_groups:
                actions = isinstance(group, tuple)
                widgets = group if actions else group.winfo_children()
                space = content if actions else files if group.master is app.attachments else left
                widths = [widget.winfo_reqwidth() + 6 for widget in widgets]
                if group in (app.general_controls, app.import_controls, app.pharma_controls):
                    normal_columns = 1
                for columns in range(normal_columns, 0, -1):
                    if sum(max(widths[i::columns]) for i in range(columns)) <= space:
                        break
                for index, widget in enumerate(widgets):
                    row, column = divmod(index, columns)
                    widget.grid_configure(row=row, column=column, padx=(0, 6), pady=(0, 3))
                if actions:
                    app.progress.grid_configure(row=row + 1, columnspan=columns)
        header_buttons = app.restart_button.winfo_reqwidth()
        if compact:
            header_buttons += navigation.winfo_reqwidth()
        available_heading = max(180, content - (8 if tight else header_buttons + 16))
        title_label.configure(wraplength=available_heading)
        subtitle.configure(wraplength=available_heading)
        app.results_empty.configure(wraplength=max(140, min(380, width - 90)))
        app.status_label.configure(wraplength=max(260, width - 40))
        if pending_fit is None:
            pending_fit = root.after_idle(fit_canvas)

    def scroll_dashboard(event):
        widget = event.widget
        while widget is not None and widget is not canvas:
            if isinstance(widget, (tk.Listbox, tk.Text, ttk.Treeview, ttk.Combobox)):
                return
            widget = widget.master
        if widget is canvas and event.delta:
            canvas.yview_scroll(-1 if event.delta > 0 else 1, 'units')
            return 'break'

    app.resize_dashboard = resize
    canvas.bind('<Configure>', resize)
    body.bind('<Configure>', resize)
    root.bind('<MouseWheel>', scroll_dashboard, add='+')
    root.after_idle(resize)
    return body, modes, run_card, company_card, references, notebook, log_page
