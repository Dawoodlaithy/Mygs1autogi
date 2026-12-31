"""Checkbox selection is independent of the row used to inspect alternatives."""
import tkinter as tk
from tkinter import ttk, messagebox


class BulkReview(ttk.Frame):
    def __init__(self, parent, tree, decisions, total, refresh, *, pharma=False):
        super().__init__(parent)
        self.tree = tree
        self.decisions = decisions
        self.total = total
        self.refresh = refresh
        self.checked = set()
        self.confirmed = False
        self.choices = {}
        self.all_visible = tk.BooleanVar(self)
        self.select = ttk.Checkbutton(self, text='Select all', variable=self.all_visible,
                                      command=self.toggle_all)
        self.select.pack(side='left')
        if pharma:
            ttk.Button(self, text='Select ≥95%', command=self.high).pack(side='left', padx=5)
        ttk.Button(self, text='Uncheck all', command=self.clear).pack(side='left')
        self.counter = ttk.Label(self)
        self.counter.pack(side='left', padx=10)
        self.approve = ttk.Button(self, text='Approve checked', command=self.apply)
        self.approve.pack(side='right')
        tree.column('Check', width=54, stretch=False, anchor='center')
        tree.bind('<Button-1>', self.click, add='+')
        tree.bind('<space>', self.space, add='+')

    def reset(self, choices):
        # Entries are (decision key, product row, proposed value, similarity).
        self.choices = {str(i): entries for i, entries in choices.items() if entries}
        self.checked.intersection_update(self.choices)
        self.render()

    def render(self):
        for i in self.tree.get_children():
            self.tree.set(i, 'Check', ('☑' if i in self.checked else '☐') if i in self.choices else '—')
        count = len(self.checked)
        self.all_visible.set(bool(count) and count == len(self.choices))
        self.select.state(['alternate'] if 0 < count < len(self.choices) else ['!alternate'])
        self.approve.configure(state='normal' if count else 'disabled')
        self.counter.configure(text=f'{count} checked   •   {len(self.products())} products')

    def entries(self):
        return [e for i in self.checked for e in self.choices[i]]

    def products(self):
        return {row for _, row, _, _ in self.entries()}

    def toggle_all(self):
        self.checked = set(self.choices) if self.all_visible.get() else set()
        self.render()

    def high(self):
        self.checked = {i for i, entries in self.choices.items() if entries[0][3] >= 95}
        self.render()

    def clear(self):
        self.checked.clear()
        self.render()

    def toggle(self, i):
        if i in self.choices:
            self.checked.symmetric_difference_update([i])
            self.render()

    def click(self, event):
        if self.tree.identify_column(event.x) == '#1' and self.tree.identify_region(event.x,event.y)=='cell':
            i = self.tree.identify_row(event.y)
            self.tree.focus_set()
            self.tree.focus(i)
            self.tree.selection_set(i)
            self.toggle(i)
            return 'break'

    def space(self, event):
        self.toggle(self.tree.focus() or next(iter(self.tree.selection()), ''))
        return 'break'

    def apply(self):
        entries = self.entries()
        if not entries:
            return True
        changes = {k:v for k,_,v,_ in entries if k not in self.decisions}
        left = self.total - sum(v is not None for v in self.decisions.values()) - len(changes)
        prompt = (f'Checked suggestions    {len(self.checked)}\nAffected products    {len(self.products())}'
                  f'\nRemaining unresolved    {left}\n\nApply the checked suggestions?')
        fields = {k[1] for k in changes if isinstance(k,tuple)}
        if fields & {18,19}:
            prompt += '\n\nVerify product type, route, strength, release and formulation. Similarity measures spelling only.'
        if fields & {10,11,12}:
            prompt += '\n\nCheck unit scale, market and category before applying these changes.'
        if any(score < 95 for _,_,_,score in entries):
            prompt += '\n\nThis selection includes matches below 95%.'
        if not messagebox.askokcancel('Confirm bulk approval', prompt, parent=self.winfo_toplevel()):
            return False
        self.decisions.update(changes)
        self.confirmed = True
        self.checked.clear()
        self.refresh()
        return True
