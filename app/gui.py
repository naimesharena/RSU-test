from __future__ import annotations
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
import sys

from openpyxl import load_workbook
from .core import make_output

class TaxWorkingApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Foreign Assets & Income Tax Working Tool")
        self.geometry("1080x800")
        self.minsize(920,700)
        self.configure(bg="#f3f6fa")
        self.market_path=tk.StringVar();self.rate_path=tk.StringVar();self.fy=tk.IntVar(value=2025)
        self.rate_sheet=tk.StringVar();self.date_col=tk.StringVar(value="1");self.rate_col=tk.StringVar(value="2")
        self.gl_paths=[];self.holding_paths=[];self.pdf_paths=[];self.sheet_vars={}
        self._style();self._build()

    def _style(self):
        s=ttk.Style(self);s.theme_use("clam")
        s.configure("TFrame",background="#f3f6fa")
        s.configure("Card.TFrame",background="#ffffff",relief="flat")
        s.configure("TLabel",background="#f3f6fa",foreground="#243247",font=("Segoe UI",10))
        s.configure("Title.TLabel",font=("Segoe UI",21,"bold"),foreground="#17365d")
        s.configure("Sub.TLabel",font=("Segoe UI",10),foreground="#607086")
        s.configure("Section.TLabel",font=("Segoe UI",12,"bold"),foreground="#17365d",background="#ffffff")
        s.configure("TButton",font=("Segoe UI",10),padding=(10,7))
        s.configure("Accent.TButton",font=("Segoe UI",10,"bold"),background="#1769aa",foreground="white")
        s.map("Accent.TButton",background=[("active","#12588f")])
        s.configure("Treeview",font=("Segoe UI",9),rowheight=25)
        s.configure("Treeview.Heading",font=("Segoe UI",9,"bold"))

    def _build(self):
        # Keep the primary action pinned to the actual window edge. On smaller
        # displays the mapping/file panels can consume all available height;
        # nesting this bar inside `main` allowed Generate to fall below the fold.
        actionbar=ttk.Frame(self,padding=(18,8))
        actionbar.pack(side="bottom",fill="x")
        ttk.Separator(actionbar,orient="horizontal").pack(side="top",fill="x",pady=(0,7))
        self.status=ttk.Label(actionbar,text="Ready — choose input files, map sheets, then generate.",style="Sub.TLabel")
        self.status.pack(side="left",fill="x",expand=True)
        ttk.Button(actionbar,text="Generate new Excel working file",style="Accent.TButton",command=self._generate).pack(side="right")
        main=ttk.Frame(self,padding=(24,18));main.pack(fill="both",expand=True)
        ttk.Label(main,text="Foreign Assets & Income Tax Working",style="Title.TLabel").pack(anchor="w")
        ttk.Label(main,text="Independent calculation from selected stock, transaction and exchange-rate sheets — reusable by financial year.",style="Sub.TLabel").pack(anchor="w",pady=(3,14))
        top=ttk.Frame(main);top.pack(fill="x",pady=(0,12))
        card=ttk.Frame(top,style="Card.TFrame",padding=14);card.pack(side="left",fill="both",expand=True,padx=(0,8))
        ttk.Label(card,text="1  Reporting period",style="Section.TLabel").pack(anchor="w")
        row=ttk.Frame(card,style="Card.TFrame");row.pack(fill="x",pady=(10,3))
        ttk.Label(row,text="FY start year:").pack(side="left")
        ttk.Spinbox(row,from_=2000,to=2100,width=8,textvariable=self.fy,command=self._period_update).pack(side="left",padx=8)
        self.period_label=ttk.Label(card,text="FY 2025–26  |  FA: 01-Jan-2025 to 31-Dec-2025  |  AL: 31-Mar-2026",background="#ffffff",foreground="#53657b",wraplength=490)
        self.period_label.pack(anchor="w",pady=(8,0));self.fy.trace_add("write",lambda *_:self._period_update())
        card=ttk.Frame(top,style="Card.TFrame",padding=14);card.pack(side="left",fill="both",expand=True,padx=(8,0))
        ttk.Label(card,text="2  Source workbooks",style="Section.TLabel").pack(anchor="w")
        self.file_row(card,"Stock / market-data workbook",self.market_path,self._choose_market)
        self.file_row(card,"INR conversion workbook",self.rate_path,self._choose_rates)
        opts=ttk.Frame(card,style="Card.TFrame");opts.pack(fill="x",pady=(5,0))
        ttk.Label(opts,text="Rate sheet").pack(side="left")
        self.rate_combo=ttk.Combobox(opts,textvariable=self.rate_sheet,state="readonly",width=22);self.rate_combo.pack(side="left",padx=7)
        ttk.Label(opts,text="Date col").pack(side="left",padx=(10,2));ttk.Entry(opts,textvariable=self.date_col,width=4).pack(side="left")
        ttk.Label(opts,text="Rate col").pack(side="left",padx=(8,2));ttk.Entry(opts,textvariable=self.rate_col,width=4).pack(side="left")
        middle=ttk.Frame(main);middle.pack(fill="both",expand=True)
        left=ttk.Frame(middle,style="Card.TFrame",padding=14);left.pack(side="left",fill="both",expand=True,padx=(0,8))
        ttk.Label(left,text="3  Choose source worksheets",style="Section.TLabel").pack(anchor="w")
        ttk.Label(left,text="Select the price history worksheet for each symbol. The app reads Date and Close/Last (High is optional); the peak uses highest closing price, not intraday High. No FA/G&L result sheet is copied.",background="#ffffff",foreground="#607086",wraplength=485).pack(anchor="w",pady=(5,8))
        self.map_frame=ttk.Frame(left,style="Card.TFrame");self.map_frame.pack(fill="both",expand=True)
        self.map_canvas=tk.Canvas(self.map_frame,bg="white",highlightthickness=0)
        self.map_scroll=ttk.Scrollbar(self.map_frame,orient="vertical",command=self.map_canvas.yview)
        self.map_inner=ttk.Frame(self.map_canvas,style="Card.TFrame")
        self.map_inner.bind("<Configure>",lambda e:self.map_canvas.configure(scrollregion=self.map_canvas.bbox("all")))
        self.map_canvas.create_window((0,0),window=self.map_inner,anchor="nw");self.map_canvas.configure(yscrollcommand=self.map_scroll.set)
        self.map_canvas.pack(side="left",fill="both",expand=True);self.map_scroll.pack(side="right",fill="y")
        ttk.Label(self.map_inner,text="Select a stock workbook to load available worksheet names.",background="#ffffff",foreground="#8795a6").pack(anchor="w",pady=6)
        right=ttk.Frame(middle,style="Card.TFrame",padding=14);right.pack(side="left",fill="both",expand=True,padx=(8,0))
        ttk.Label(right,text="4  Transaction & statement files",style="Section.TLabel").pack(anchor="w")
        ttk.Label(right,text="Use separate G&L sale exports and ByStatus Sellable holdings. PDFs provide dated share-balance checks plus cash-flow dividend, withholding and interest rows; scanned pages are flagged.",background="#ffffff",foreground="#607086",wraplength=450).pack(anchor="w",pady=(5,6))
        buttons=ttk.Frame(right,style="Card.TFrame");buttons.pack(fill="x")
        ttk.Button(buttons,text="Add G&L sale workbook(s)",command=self._add_gl).pack(side="left")
        ttk.Button(buttons,text="Remove selected",command=self._remove_gl).pack(side="left",padx=6)
        self.gl_tree=ttk.Treeview(right,columns=("file",),show="headings",height=3);self.gl_tree.heading("file",text="G&L Expanded — sale transactions");self.gl_tree.column("file",width=400);self.gl_tree.pack(fill="x",pady=(5,7))
        buttons=ttk.Frame(right,style="Card.TFrame");buttons.pack(fill="x")
        ttk.Button(buttons,text="Add ByStatus holdings workbook(s)",command=self._add_holdings).pack(side="left")
        ttk.Button(buttons,text="Remove selected",command=self._remove_holdings).pack(side="left",padx=6)
        self.holding_tree=ttk.Treeview(right,columns=("file",),show="headings",height=3);self.holding_tree.heading("file",text="ByStatus Expanded — Sellable lots");self.holding_tree.column("file",width=400);self.holding_tree.pack(fill="x",pady=(5,7))
        buttons=ttk.Frame(right,style="Card.TFrame");buttons.pack(fill="x")
        ttk.Button(buttons,text="Add PDF statement(s)",command=self._add_pdf).pack(side="left")
        ttk.Button(buttons,text="Remove selected",command=self._remove_pdf).pack(side="left",padx=6)
        self.pdf_tree=ttk.Treeview(right,columns=("file",),show="headings",height=3);self.pdf_tree.heading("file",text="PDF statements — dated stock balance control totals");self.pdf_tree.column("file",width=400);self.pdf_tree.pack(fill="x",pady=(5,0))
        note=ttk.Label(main,text="Important: draft working tool only. Validate source completeness, applicable Schedule FA instructions, conversion rules, capital-gains classification, FTC and notified AY forms with a qualified tax professional.",style="Sub.TLabel",wraplength=1020)
        note.pack(anchor="w",pady=(12,0))

    def file_row(self,parent,label,var,command):
        r=ttk.Frame(parent,style="Card.TFrame");r.pack(fill="x",pady=(8,0))
        ttk.Label(r,text=label,background="#ffffff",width=26).pack(side="left")
        ttk.Entry(r,textvariable=var,state="readonly").pack(side="left",fill="x",expand=True,padx=7)
        ttk.Button(r,text="Browse",command=command).pack(side="left")

    def _period_update(self):
        try:y=int(self.fy.get()); self.period_label.configure(text=f"FY {y}–{str(y+1)[-2:]}  |  FA: 01-Jan-{y} to 31-Dec-{y}  |  AL: 31-Mar-{y+1}")
        except Exception:pass

    def _choose_market(self):
        p=filedialog.askopenfilename(title="Select stock / market-data workbook",filetypes=[("Excel workbooks","*.xlsx *.xlsm")])
        if not p:return
        self.market_path.set(p)
        try:
            w=load_workbook(p,read_only=True,data_only=True);names=w.sheetnames;w.close()
            self._render_maps(names)
        except Exception as e:messagebox.showerror("Workbook error",str(e))

    def _choose_rates(self):
        p=filedialog.askopenfilename(title="Select INR conversion workbook",filetypes=[("Excel workbooks","*.xlsx *.xlsm")])
        if not p:return
        self.rate_path.set(p)
        try:
            w=load_workbook(p,read_only=True,data_only=True);names=w.sheetnames;w.close()
            self.rate_combo.configure(values=names)
            if names:self.rate_sheet.set("exchangerate" if "exchangerate" in names else names[0])
        except Exception as e:messagebox.showerror("Workbook error",str(e))

    def _render_maps(self,names):
        for child in self.map_inner.winfo_children():child.destroy()
        self.sheet_vars={}
        if not names:
            ttk.Label(self.map_inner,text="No worksheets found",background="white").pack(anchor="w");return
        symbols=set()
        for p in (self.gl_paths + self.holding_paths):
            try:
                w=load_workbook(p,read_only=True,data_only=True)
                for s in w:
                    for row in s.iter_rows(min_row=1,max_row=min(5,s.max_row),values_only=True):
                        if row and str(row[0]).strip().lower()=="record type" and len(row)>1:
                            for rr in s.iter_rows(min_row=2,values_only=True):
                                if rr and str(rr[0]).strip().lower() in ("sell","grant","purchase") and len(rr)>1:symbols.add(str(rr[1]).strip().upper())
                            break
                w.close()
            except Exception:pass
        # show every stock history worksheet and map sheet name to ticker symbol;
        # default to same-name sheet, while retaining a manual symbol field.
        symbols=sorted(symbols) or sorted([n.upper() for n in names if n.upper() not in {"EXCHANGERATE","INR","DIVIDEND","FA VALUATION","G&L"}])
        ttk.Label(self.map_inner,text="Symbol",background="#ffffff",font=("Segoe UI",9,"bold")).grid(row=0,column=0,sticky="w",padx=4,pady=3)
        ttk.Label(self.map_inner,text="Price history sheet",background="#ffffff",font=("Segoe UI",9,"bold")).grid(row=0,column=1,sticky="w",padx=4,pady=3)
        self.symbol_entries={}
        for i,sym in enumerate(symbols,1):
            sv=tk.StringVar(value=sym); sh=tk.StringVar(value=next((n for n in names if n.upper()==sym),""))
            ttk.Entry(self.map_inner,textvariable=sv,width=13).grid(row=i,column=0,sticky="ew",padx=4,pady=3)
            ttk.Combobox(self.map_inner,textvariable=sh,values=names,state="readonly",width=27).grid(row=i,column=1,sticky="ew",padx=4,pady=3)
            self.sheet_vars[sym]=sh;self.symbol_entries[sym]=sv

    def _add_gl(self):
        ps=filedialog.askopenfilenames(title="Select G&L Expanded workbook(s)",filetypes=[("Excel workbooks","*.xlsx *.xlsm")])
        for p in ps:
            if p not in self.gl_paths:self.gl_paths.append(p);self.gl_tree.insert("","end",iid=p,values=(Path(p).name,))
        self._refresh_sheet_maps()
    def _remove_gl(self):
        for iid in self.gl_tree.selection():
            if iid in self.gl_paths:self.gl_paths.remove(iid)
            self.gl_tree.delete(iid)
        self._refresh_sheet_maps()
    def _add_holdings(self):
        ps=filedialog.askopenfilenames(title="Select ByStatus Expanded holdings workbook(s)",filetypes=[("Excel workbooks","*.xlsx *.xlsm")])
        for p in ps:
            if p not in self.holding_paths:self.holding_paths.append(p);self.holding_tree.insert("","end",iid=p,values=(Path(p).name,))
        self._refresh_sheet_maps()
    def _remove_holdings(self):
        for iid in self.holding_tree.selection():
            if iid in self.holding_paths:self.holding_paths.remove(iid)
            self.holding_tree.delete(iid)
        self._refresh_sheet_maps()
    def _refresh_sheet_maps(self):
        if self.market_path.get():
            try:
                w=load_workbook(self.market_path.get(),read_only=True,data_only=True);names=w.sheetnames;w.close();self._render_maps(names)
            except Exception:pass
    def _add_pdf(self):
        ps=filedialog.askopenfilenames(title="Select statement PDFs",filetypes=[("PDF statements","*.pdf")])
        for p in ps:
            if p not in self.pdf_paths:self.pdf_paths.append(p);self.pdf_tree.insert("","end",iid=p,values=(Path(p).name,))
    def _remove_pdf(self):
        for iid in self.pdf_tree.selection():
            if iid in self.pdf_paths:self.pdf_paths.remove(iid)
            self.pdf_tree.delete(iid)

    def _generate(self):
        try:
            y=int(self.fy.get())
            if not self.market_path.get() or not self.rate_path.get() or not self.rate_sheet.get():raise ValueError("Select both workbook sources and an INR rate sheet.")
            if not self.gl_paths:raise ValueError("Add at least one G&L Expanded sale-transaction workbook.")
            if not self.holding_paths:raise ValueError("Add at least one ByStatus Expanded holdings workbook so unsold acquisition lots can be included.")
            if not self.pdf_paths:raise ValueError("Add dated PDF statements to cross-check reconstructed shares at the reporting dates.")
            maps={}
            for old,var in self.sheet_vars.items():
                sym=self.symbol_entries[old].get().strip().upper(); sheet=var.get().strip()
                if sym and sheet:maps[sym]=sheet
            if not maps:raise ValueError("Map at least one symbol to a stock price-history worksheet.")
            out=filedialog.asksaveasfilename(title="Save new tax working workbook",defaultextension=".xlsx",initialfile=f"Tax_Working_FY{y}-{str(y+1)[-2:]}.xlsx",filetypes=[("Excel workbook","*.xlsx")])
            if not out:return
            self.status.configure(text="Calculating independently and assembling workbook…");self.update_idletasks()
            result=make_output(fy_start=y,gl_paths=self.gl_paths,holding_paths=self.holding_paths,market_path=self.market_path.get(),market_sheets=maps,rate_path=self.rate_path.get(),rate_sheet=self.rate_sheet.get(),rate_date_col=int(self.date_col.get()),rate_value_col=int(self.rate_col.get()),pdf_paths=self.pdf_paths,output_path=out)
            self.status.configure(text=f"Created {Path(out).name} — {result['issues']} review item(s).")
            messagebox.showinfo("Working file created",f"Saved new workbook:\n{out}\n\nSale lots in FY: {result['capital_gains']}\nFA holding lots: {result['fa_rows']}\nReview/error items: {result['issues']}\n\nOpen Error Report and manually validate all schedules before use.")
        except Exception as e:
            self.status.configure(text="Generation stopped — fix inputs and retry.")
            messagebox.showerror("Could not generate workbook",str(e))

def main():
    TaxWorkingApp().mainloop()
if __name__=="__main__":main()
