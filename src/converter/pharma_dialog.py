"""Modal review on the Tk thread. Only Confirm returns edits to the worker."""
import tkinter as tk
from tkinter import ttk, messagebox
from collections import defaultdict, Counter
from rapidfuzz.fuzz import ratio
from .pharma_review import comparison
from .dropdowns import safe_fuzzy
from .bulk_review import BulkReview


def review(root, path, registration, items, ticket):
    win = tk.Toplevel(root)
    win.title('Pharma matching review')
    win.geometry(f'{min(1180,win.winfo_screenwidth()-50)}x{min(760,win.winfo_screenheight()-100)}')
    win.transient(root)
    win.columnconfigure(0, weight=1)
    win.rowconfigure(2, weight=3)
    win.rowconfigure(4, weight=2)
    decisions = {}
    confirmed = []
    groups = defaultdict(list)
    for item in items:
        groups[item.group].append(item)
    groups = list(groups.values())
    visible = {}
    selected = None
    suggestions = []
    summary = tk.StringVar()
    detail = tk.StringVar()
    search = tk.StringVar()
    field = tk.StringVar(value='All fields')
    confidence = tk.StringVar(value='All scores')
    query = tk.StringVar()
    ttk.Label(win, text=f'{path.name}    •    {registration}    •    Ticket {ticket}',
              font=('Segoe UI',12,'bold')).grid(row=0,sticky='w',padx=14,pady=10)
    filters = ttk.Frame(win)
    filters.grid(row=1,sticky='ew',padx=14)
    for variable, choices in [(field,['All fields']+sorted({i.label for i in items})),
                               (confidence,['All scores','High','Medium','Low','Manual'])]:
        ttk.Combobox(filters, textvariable=variable, values=choices, state='readonly', width=19).pack(side='left',padx=3)
    ttk.Label(filters,text='Find value or GTIN').pack(side='left',padx=6)
    ttk.Entry(filters,textvariable=query).pack(side='left',fill='x',expand=True)
    ttk.Label(filters,textvariable=summary).pack(side='right',padx=8)

    def table(parent, headings, widths, multiple=False):
        frame = ttk.Frame(parent)
        tree = ttk.Treeview(frame,columns=headings,show='headings',height=5,
                            selectmode='extended' if multiple else 'browse')
        for name,width in zip(headings,widths):
            tree.heading(name,text=name)
            tree.column(name,width=width,minwidth=40)
        scroll = ttk.Scrollbar(frame,command=tree.yview)
        tree.configure(yscrollcommand=scroll.set)
        scroll.pack(side='right',fill='y')
        tree.pack(fill='both',expand=True)
        return frame,tree

    frame,top = table(win,('Check','Qty','Field','Original value','Best reference match','Score','Decision'),
                       (54,45,130,245,245,80,200))
    frame.grid(row=2,sticky='nsew',padx=14,pady=8)
    for label,color in [('High','#126347'),('Medium','#895100'),('Low','#a44208'),('Manual','#aa2432')]:
        top.tag_configure(label,foreground=color)
    ttk.Label(win,textvariable=detail,wraplength=960,justify='left').grid(row=3,sticky='w',padx=14)
    bottom = ttk.Frame(win)
    bottom.grid(row=4,sticky='nsew',padx=14,pady=8)
    bottom.columnconfigure((0,1),weight=1,uniform='pair')
    bottom.rowconfigure(1,weight=1)
    ttk.Label(bottom,text='Affected products • select rows or apply to the whole group').grid(row=0,column=0,sticky='w')
    bar = ttk.Frame(bottom)
    bar.grid(row=0,column=1,sticky='ew')
    ttk.Label(bar,text='Search reference').pack(side='left')
    ttk.Entry(bar,textvariable=search).pack(side='left',fill='x',expand=True,padx=6)
    frame,rows = table(bottom,('Row','GTIN','Decision'),(50,140,230),True)
    frame.grid(row=1,column=0,sticky='nsew',padx=(0,6))
    frame,options = table(bottom,('Reference value','Similarity'),(355,85))
    frame.grid(row=1,column=1,sticky='nsew')
    def matches(*_):
        nonlocal suggestions
        options.delete(*options.get_children())
        if selected is None:
            return
        first = groups[selected][0]
        term = comparison(search.get())
        suggestions = ([(v,ratio(comparison(first.original),comparison(v))) for v in first.choices
                        if term in comparison(v)] if term else list(first.ranked))
        for i,(value,score) in enumerate(suggestions):
            options.insert('', 'end', iid=str(i), values=(value,f'{score:.1f}%'))

    def show(*_):
        nonlocal selected
        current = top.selection()
        index = int(current[0]) if current else None
        if index==selected:
            return
        selected = index
        rows.delete(*rows.get_children())
        search.set('')
        detail.set('')
        if selected is None:
            return
        group = visible[selected]
        first = group[0]
        detail.set(f'{first.destination}   •   {first.category}   •   {first.reason}\nOriginal: {first.original}')
        for i,item in enumerate(group):
            rows.insert('', 'end', iid=str(i), values=(item.row,item.gtin,decisions.get(item.key,'Pending') or 'Unresolved'))

    def refresh(*_, focus=None):
        nonlocal selected
        selected = None
        rows.delete(*rows.get_children())
        detail.set('')
        search.set('')
        top.delete(*top.get_children())
        previous = visible.copy()
        visible.clear()
        candidates = {}
        for i, group in enumerate(groups):
            item = group[0]
            best,score = item.ranked[0] if item.ranked else ('Search manually',0)
            level = 'High' if score>=95 else 'Medium' if score>=85 else 'Low' if score>=70 else 'Manual'
            if field.get() not in ('All fields',item.label) or confidence.get() not in ('All scores',level):
                continue
            term = query.get().strip().casefold()
            if term not in ' '.join([item.original,best,item.category]).casefold():
                group = [x for x in group if term in x.gtin.casefold()]
            if not group:
                continue
            visible[i] = group
            if previous.get(i) != group:
                bulk.checked.discard(str(i))
            if score >= 70 and (len(item.ranked)==1 or item.ranked[1][1] < score):
                candidates[i] = [(x.key,x.row,best,score) for x in group if x.key not in decisions]
            states = Counter(decisions.get(x.key,'Pending') or 'Unresolved' for x in group)
            status = next(iter(states)) if len(states)==1 else f"Mixed • {states['Pending']} pending"
            top.insert('', 'end', iid=str(i), tags=(level,),
                       values=('',len(group),item.label,item.original,best,f'{score:.1f}%' if item.ranked else '—',status))
        bulk.reset(candidates)
        summary.set(f'{sum(bool(x) for x in decisions.values())} approved   •   {len(items)-len(decisions)} pending   •   {sum(x is None for x in decisions.values())} held')
        available = top.get_children()
        if available:
            key = str(focus) if str(focus) in available else available[0]
            top.selection_set(key)
            top.see(key)
            show()

    def apply(all_rows, hold=False):
        if selected is None:
            return
        group = visible[selected]
        targets = group if all_rows else [group[int(i)] for i in rows.selection()]
        if not targets or (not hold and not options.selection()):
            messagebox.showinfo('Review','Select the affected rows and a reference value first.',parent=win)
            return
        value = None if hold else suggestions[int(options.selection()[0])][0]
        first = targets[0]
        if value and first.field in (10,11,12):
            kind = {10:'unit',11:'country',12:'gpc'}[first.field]
            if not safe_fuzzy(comparison(first.original),comparison(value),kind):
                if not messagebox.askokcancel('Check reference change',
                        f'{first.original} → {value}\nThis can change scale, market or category. Confirm for {len(targets)} products?', parent=win):
                    return
        if value and targets[0].field==19:
            if not messagebox.askokcancel('Confirm dosage form',
                f'{targets[0].original}\n→ {value}\n\nCheck route, strength, release and formulation for all {len(targets)} selected products. Similarity measures spelling only.',parent=win):
                return
        bulk.checked.discard(str(selected))
        for item in targets:
            decisions[item.key] = value
        next_group = next((i for i in range(selected+1,len(groups))
                           if any(x.key not in decisions for x in groups[i])),selected)
        refresh(focus=next_group if all_rows else selected)

    def confirm():
        if not bulk.apply():
            return
        pending = len(items)-len(decisions)
        if pending and not bulk.confirmed and not messagebox.askyesno('Unreviewed values',f'Leave {pending} pending values unresolved and continue?',parent=win):
            return
        confirmed.append(decisions)
        win.destroy()

    bulk = BulkReview(top.master,top,decisions,len(items),refresh,pharma=True)
    bulk.pack(side='top',fill='x',before=top,pady=(0,5))
    actions = ttk.Frame(win)
    actions.grid(row=5,sticky='ew',padx=14,pady=(0,12))
    for label,cmd in [('Approve selected',lambda:apply(False)),('Approve group',lambda:apply(True)),
                      ('Hold selected',lambda:apply(False,True)),('Hold group',lambda:apply(True,True))]:
        ttk.Button(actions,text=label,command=cmd).pack(side='left',padx=2)
    caption = 'Confirm types & continue' if items[0].field==18 else 'Confirm & generate'
    ttk.Button(actions,text=caption,command=confirm).pack(side='right')
    ttk.Button(actions,text='Cancel run',command=win.destroy).pack(side='right',padx=6)
    top.bind('<<TreeviewSelect>>',show)
    for variable in (field,confidence,query):
        variable.trace_add('write',refresh)
    search.trace_add('write',matches)
    refresh()
    win.grab_set()
    root.wait_window(win)
    return confirmed[0] if confirmed else None
