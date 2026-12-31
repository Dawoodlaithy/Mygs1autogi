"""Trade-name conflicts reported after a MyGS1 submission."""
from dataclasses import dataclass
import re
import unicodedata
from openpyxl import load_workbook
from .mygs1_review import header_key, issue_columns
from .text import identifier


def key(value):
    return ' '.join(unicodedata.normalize('NFC', str(value or '')).casefold().split())


def conflict(message):
    match = re.fullmatch(
        r'(?:product )?(english|arabic) (?:trade|brand) name is duplicated in (?:the )?database '
        r'with (?:an)?other (english|arabic) (?:trade|brand)(?: name)?[.!]?', key(message))
    return match[1] if match and match[1] != match[2] else None


@dataclass(frozen=True)
class Brand:
    code: str
    english: str
    arabic: str
    sector: str


@dataclass(frozen=True)
class Problem:
    row: int
    gtin: str
    english: str
    arabic: str
    directions: tuple

    @property
    def group(self):
        return key(self.english), key(self.arabic), self.directions

    def matches(self, brand):
        return (('english' in self.directions and self.english and key(self.english)==key(brand.english))
                or ('arabic' in self.directions and self.arabic and key(self.arabic)==key(brand.arabic)))


def read_brands(path):
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        sheets = [s for s in book if header_key(s.title)=='tradename']
        if len(sheets)!=1:
            raise ValueError('Select the Brand Names export containing the Trade Name worksheet.')
        rows = sheets[0].values
        headers = [header_key(v) for v in next(rows, ())]
        required = ('tradenameenglish','tradenamearabic')
        if any(headers.count(h)!=1 for h in required):
            raise ValueError('Expected one Trade Name English and one Trade Name Arabic column.')
        brands = []
        for row in rows:
            def get(h):
                return str(row[headers.index(h)] or '').strip() if h in headers else ''
            en, ar = map(get,required)
            if en and ar:
                brands.append(Brand(get('tradenameid'),en,ar,get('sectorname')))
        if not brands:
            raise ValueError('No complete English and Arabic trade-name pairs found.')
        return tuple(dict.fromkeys(brands))
    finally:
        book.close()


def correct_brands(sheet, grouped, brands, reviewer):
    flagged = {r:tuple(sorted({conflict(m) for m in messages if conflict(m)}))
               for r,(_,messages) in grouped.items() if any(conflict(m) for m in messages)}
    if not flagged:
        return set()
    en = issue_columns(sheet,'Trade Name English')
    ar = issue_columns(sheet,'Trade Name Arabic')
    if not en or not ar:
        raise ValueError('Cannot uniquely identify both English and Arabic brand columns. Review without the attachment or select the submitted template.')
    codes = issue_columns(sheet,'Barcode') or issue_columns(sheet,'SKU')
    problems = {}
    for r,directions in flagged.items():
        cell = sheet.cell(r,codes[0]) if codes else None
        problems[r] = Problem(r,identifier(cell.value,cell.number_format) if cell else '',
                              str(sheet.cell(r,en[0]).value or ''),str(sheet.cell(r,ar[0]).value or ''),directions)
    decisions = reviewer(tuple(problems.values()), brands)
    if decisions is None:
        raise InterruptedError('Trade-name review cancelled.')
    for r,brand in decisions.items():
        if r not in problems or brand not in brands:
            raise ValueError('Approval must match a flagged product and an attached trade-name pair.')
        item = problems[r]
        if (item.english,item.arabic)==(brand.english,brand.arabic):
            raise ValueError('The approved trade names are unchanged. Leave this row unresolved.')
        for col,value in ((en[0],brand.english),(ar[0],brand.arabic)):
            cell = sheet.cell(r,col)
            cell.value = value
            cell.data_type = 's'
        names,messages = grouped[r]
        messages[:] = [m for m in messages if not conflict(m)]
    return set(decisions)


def review_dialog(root, problems, brands):
    from .bulk_review import BulkReview
    import tkinter as tk
    from tkinter import ttk,messagebox
    from .ui_theme import size_window
    win = tk.Toplevel(root)
    win.title('MyGS1 Errors • Review trade names')
    win.transient(root)
    size_window(win,1150,720)
    frame = ttk.Frame(win,padding=14)
    frame.pack(fill='both',expand=True)
    decisions = {}
    result = []
    search = tk.StringVar()
    status = tk.StringVar()
    comparison = tk.StringVar()
    ttk.Label(frame,text='Select a flagged product, then choose its registered English and Arabic names.',
              font=('Segoe UI',11,'bold')).pack(anchor='w')
    ttk.Label(frame,text='Approved rows with no remaining errors join the clean products in one workbook.').pack(anchor='w')
    actions = ttk.Frame(frame)
    actions.pack(side='bottom',fill='x',pady=6)
    def table(labels,widths):
        box = ttk.Frame(frame)
        box.pack(fill='both',expand=True,pady=6)
        tree = ttk.Treeview(box,columns=labels,show='headings',selectmode='browse',height=7)
        for name,width in zip(labels,widths):
            tree.heading(name,text=name)
            tree.column(name,width=width,minwidth=45)
        scroll = ttk.Scrollbar(box,command=tree.yview)
        tree.configure(yscrollcommand=scroll.set)
        scroll.pack(side='right',fill='y')
        tree.pack(fill='both',expand=True)
        return tree
    tools = ttk.Frame(frame)
    tools.pack(fill='x',pady=4)
    search_rows = tk.StringVar()
    products = table(('Check','Row','GTIN / SKU','Submitted English','Submitted Arabic','Registered English','Registered Arabic','Decision'),
                     (54,50,140,160,160,160,160,100))
    by_row = {p.row:p for p in problems}
    candidates = {p.row:[b for b in brands if p.matches(b)] for p in problems}
    def refresh(*_):
        options = {}
        term = key(search_rows.get())
        for p in problems:
            hits = candidates[p.row]
            choice = decisions.get(p.row)
            shown = choice or (hits[0] if len(hits)==1 else None)
            state = 'Approved' if choice else 'Suggested' if shown else 'Multiple' if hits else 'Search'
            values = ('',p.row,p.gtin,p.english,p.arabic,shown.english if shown else '',shown.arabic if shown else '',state)
            if term and term not in key(' '.join(map(str,values))):
                if products.exists(str(p.row)):
                    products.delete(str(p.row))
                continue
            if not choice and shown and (p.english,p.arabic)!=(shown.english,shown.arabic):
                options[p.row] = [(p.row,p.row,shown,100)]
            if products.exists(str(p.row)):
                products.item(str(p.row),values=values)
            else:
                products.insert('','end',iid=str(p.row),values=values)
        status.set(f'{len(decisions)} approved  •  {len(problems)-len(decisions)} unresolved')
        bulk.reset(options)
        if not products.selection() and products.get_children():
            products.selection_set(products.get_children()[0])
        if not products.get_children():
            comparison.set('')
            refs.delete(*refs.get_children())
    ttk.Label(tools,text='Filter flagged products').pack(side='left')
    ttk.Entry(tools,textvariable=search_rows,width=20).pack(side='left',padx=6)
    bulk = BulkReview(tools,products,decisions,len(problems),refresh)
    bulk.pack(side='left',fill='x',expand=True)
    search_rows.trace_add('write',refresh)
    def current():
        return by_row[int(products.selection()[0])]
    bar = ttk.Frame(frame)
    bar.pack(fill='x')
    ttk.Label(bar,text='Search by name, ID or sector').pack(side='left')
    ttk.Entry(bar,textvariable=search).pack(side='left',fill='x',expand=True,padx=8)
    ttk.Label(bar,textvariable=status).pack(side='right')
    refs = table(('Trade Name ID','English','Arabic','Sector','Match'),(115,250,250,190,120))
    ttk.Label(frame,textvariable=comparison,wraplength=990).pack(anchor='w')
    def filter_names(*_):
        refs.delete(*refs.get_children())
        if not products.selection():
            return
        p = current()
        comparison.set(f'Row {p.row}   •   {p.english}   /   {p.arabic}   •   {len(candidates[p.row])} matching records')
        term = key(search.get())
        for i,b in sorted(enumerate(brands), key=lambda pair:not p.matches(pair[1])):
            if term and term not in key(' '.join((b.english,b.arabic,b.code,b.sector))):
                continue
            refs.insert('','end',iid=str(i),values=(b.code,b.english,b.arabic,b.sector,'Exact anchor' if p.matches(b) else 'Manual'))
    def approve(group=False):
        if not refs.selection() or not products.selection():
            messagebox.showinfo('Trade names','Select a registered pair from the lower table.',parent=win)
            return
        p = current()
        b = brands[int(refs.selection()[0])]
        targets = [x for x in problems if x.group==p.group] if group else [p]
        targets = [x for x in targets if (x.english,x.arabic)!=(b.english,b.arabic)]
        if not targets:
            messagebox.showinfo('Trade names','The names already match. Leave the error for review.',parent=win)
            return
        if (group or not p.matches(b)) and not messagebox.askokcancel('Confirm registered pair',
                f'Apply {b.english} / {b.arabic} to {len(targets)} flagged products?\n{b.sector}   ID {b.code}',parent=win):
            return
        decisions.update({x.row:b for x in targets})
        refresh()
    def undo():
        if products.selection():
            decisions.pop(current().row,None)
            refresh()
    def confirm():
        if not bulk.apply():
            return
        result.append(decisions)
        win.destroy()
    for title,cmd in [('Approve row',approve),('Approve same pair',lambda:approve(True)),('Undo row',undo)]:
        ttk.Button(actions,text=title,command=cmd).pack(side='left',padx=3)
    ttk.Button(actions,text='Confirm and export',command=confirm).pack(side='right')
    ttk.Button(actions,text='Cancel',command=win.destroy).pack(side='right',padx=6)
    products.bind('<<TreeviewSelect>>',lambda event:search.set(''))
    search.trace_add('write',filter_names)
    refresh()
    win.grab_set()
    root.wait_window(win)
    return result[0] if result else None
