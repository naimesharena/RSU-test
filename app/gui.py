from __future__ import annotations
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
import sys

from openpyxl import load_workbook
from .core import make_output, ensure_daily_feed_data, normalize_data_root

class TaxWorkingApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Foreign Assets & Income Tax Working Tool")
        self.geometry("1080x800")
        self.minsize(920,700)
        self.configure(bg="#f3f6fa")
        self.market_path=tk.StringVar();self.rate_path=tk.StringVar();self.fy=tk.IntVar(value=2025)
        self.rate_sheet=tk.StringVar();self.date_col=tk.StringVar(value="1");self.rate_col=tk.StringVar(value="2")
        self.data_root=tk.StringVar(value="")
        self.use_repo_rates=tk.BooleanVar(value=True);self.rate_currency=tk.StringVar(value="USD")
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
        ttk.Label(card,text="2  Stock and exchange-rate sources",style="Section.TLabel").pack(anchor="w")
        self.file_row(card,"Stock / market-data workbook (optional)",self.market_path,self._choose_market)
        feedrow=ttk.Frame(card,style="Card.TFrame");feedrow.pack(fill="x",pady=(7,0))
        ttk.Label(feedrow,text="Feed folder (optional local override)",background="#ffffff",width=30).pack(side="left")
        ttk.Entry(feedrow,textvariable=self.data_root,state="readonly").pack(side="left",fill="x",expand=True,padx=7)
        ttk.Button(feedrow,text="Browse",command=self._choose_data_root).pack(side="left")
        mode=ttk.Frame(card,style="Card.TFrame");mode.pack(fill="x",pady=(5,0))
        ttk.Radiobutton(mode,text="Auto feeds: historical exchangerate + daily SBI TT BUY; marked RBI fallback",variable=self.use_repo_rates,value=True,command=self._source_mode_changed).pack(side="left")
        ttk.Radiobutton(mode,text="Manual workbook",variable=self.use_repo_rates,value=False,command=self._source_mode_changed).pack(side="left",padx=(12,0))
        currency=ttk.Frame(card,style="Card.TFrame");currency.pack(fill="x",pady=(5,0))
        ttk.Label(currency,text="Feed currency: USD",background="#ffffff").pack(side="left")
        ttk.Label(currency,text="Source transactions are USD. SBI TT BUY is primary; RBI reference is only a flagged fallback when no earlier SBI quote exists.",background="#ffffff",foreground="#607086",wraplength=670).pack(side="left",padx=8)
        self.file_row(card,"Manual INR rate workbook",self.rate_path,self._choose_rates)
        opts=ttk.Frame(card,style="Card.TFrame");opts.pack(fill="x",pady=(5,0))
        ttk.Label(opts,text="Manual rate sheet").pack(side="left")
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
        ttk.Label(right,text="Inputs are optional: missing sale, holdings or PDF sources produce a draft with explicit Error Report notices. Open a tab to add/remove each source type.",background="#ffffff",foreground="#607086",wraplength=450).pack(anchor="w",pady=(5,8))
        self.files_notebook=ttk.Notebook(right);self.files_notebook.pack(fill="both",expand=True)
        self.gl_tab=ttk.Frame(self.files_notebook,padding=8);self.holding_tab=ttk.Frame(self.files_notebook,padding=8);self.pdf_tab=ttk.Frame(self.files_notebook,padding=8)
        self.files_notebook.add(self.gl_tab,text="G&L Sales (0)")
        self.files_notebook.add(self.holding_tab,text="ByStatus Holdings (0)")
        self.files_notebook.add(self.pdf_tab,text="PDF Statements (0)")
        self.gl_tree=self._build_file_tab(self.gl_tab,"G&L Expanded — sale transactions","Add G&L sale workbook(s)",self._add_gl,self._remove_gl)
        self.holding_tree=self._build_file_tab(self.holding_tab,"ByStatus Expanded — Sellable holdings lots","Add ByStatus workbook(s)",self._add_holdings,self._remove_holdings)
        self.pdf_tree=self._build_file_tab(self.pdf_tab,"PDF statements — balances and income activity","Add PDF statement(s)",self._add_pdf,self._remove_pdf)
        self._update_file_tabs()
        note=ttk.Label(main,text="Important: draft working tool only. Validate source completeness, applicable Schedule FA instructions, conversion rules, capital-gains classification, FTC and notified AY forms with a qualified tax professional.",style="Sub.TLabel",wraplength=1020)
        note.pack(anchor="w",pady=(12,0))
        self._load_live_feed()

    def file_row(self,parent,label,var,command):
        r=ttk.Frame(parent,style="Card.TFrame");r.pack(fill="x",pady=(8,0))
        ttk.Label(r,text=label,background="#ffffff",width=26).pack(side="left")
        ttk.Entry(r,textvariable=var,state="readonly").pack(side="left",fill="x",expand=True,padx=7)
        ttk.Button(r,text="Browse",command=command).pack(side="left")

    def _build_file_tab(self,parent,heading,add_label,add_command,remove_command):
        ttk.Label(parent,text=heading,style="Section.TLabel").pack(anchor="w",pady=(0,6))
        controls=ttk.Frame(parent,style="Card.TFrame");controls.pack(fill="x",pady=(0,6))
        ttk.Button(controls,text=add_label,command=add_command).pack(side="left")
        ttk.Button(controls,text="Remove selected",command=remove_command).pack(side="left",padx=6)
        tree=ttk.Treeview(parent,columns=("file",),show="headings",height=8,selectmode="extended")
        tree.heading("file",text="Selected files (filenames shown here)");tree.column("file",width=420,anchor="w")
        scroll=ttk.Scrollbar(parent,orient="vertical",command=tree.yview);tree.configure(yscrollcommand=scroll.set)
        tree.pack(side="left",fill="both",expand=True);scroll.pack(side="right",fill="y")
        return tree

    def _update_file_tabs(self):
        if not hasattr(self,"files_notebook"):return
        self.files_notebook.tab(self.gl_tab,text=f"G&L Sales ({len(self.gl_paths)})")
        self.files_notebook.tab(self.holding_tab,text=f"ByStatus Holdings ({len(self.holding_paths)})")
        self.files_notebook.tab(self.pdf_tab,text=f"PDF Statements ({len(self.pdf_paths)})")

    def _load_live_feed(self):
        if not self.use_repo_rates.get():return
        self.status.configure(text="Fetching latest stock and USD exchange data from the daily-feed repository…")
        self.update_idletasks()
        try:
            root,issues=ensure_daily_feed_data()
            self.data_root.set(str(root))
            self._activate_feed_directory()
            self.status.configure(text=("Daily-feed repository loaded." if not issues else
                                        f"Daily feed loaded with {len(issues)} refresh warning(s); see Error Report after generation."))
        except Exception as exc:
            self.status.configure(text=f"Live feed unavailable: {exc}. You can select a local feed folder or continue with review warnings.")

    def _choose_data_root(self):
        selected=filedialog.askdirectory(title="Choose a local daily-feed checkout or its data folder")
        if not selected:return
        root=normalize_data_root(selected)
        self.data_root.set(str(root) if root else selected)
        self.use_repo_rates.set(True)
        self._activate_feed_directory()

    def _activate_feed_directory(self):
        root=normalize_data_root(self.data_root.get())
        if not root:return
        self.data_root.set(str(root))
        stock=root/"stock-history"/"US_Stock_History.xlsx"
        if stock.exists():
            self.market_path.set(str(stock))
            try:
                w=load_workbook(stock,read_only=True,data_only=True);names=w.sheetnames;w.close()
                self._render_maps(names)
            except Exception as e:messagebox.showwarning("Stock feed",f"Could not load repository stock workbook: {e}")
        elif self.use_repo_rates.get():
            self.status.configure(text="Feed folder selected; stock-history workbook not found. Add files manually or continue with report warnings.")

    def _source_mode_changed(self):
        if self.use_repo_rates.get():self._load_live_feed()
        else:self.status.configure(text="Manual workbook mode selected. The custom exchange-rate sheet will be used.")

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
        self.use_repo_rates.set(False)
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
        self._refresh_sheet_maps();self._update_file_tabs()
    def _remove_gl(self):
        for iid in self.gl_tree.selection():
            if iid in self.gl_paths:self.gl_paths.remove(iid)
            self.gl_tree.delete(iid)
        self._refresh_sheet_maps();self._update_file_tabs()
    def _add_holdings(self):
        ps=filedialog.askopenfilenames(title="Select ByStatus Expanded holdings workbook(s)",filetypes=[("Excel workbooks","*.xlsx *.xlsm")])
        for p in ps:
            if p not in self.holding_paths:self.holding_paths.append(p);self.holding_tree.insert("","end",iid=p,values=(Path(p).name,))
        self._refresh_sheet_maps();self._update_file_tabs()
    def _remove_holdings(self):
        for iid in self.holding_tree.selection():
            if iid in self.holding_paths:self.holding_paths.remove(iid)
            self.holding_tree.delete(iid)
        self._refresh_sheet_maps();self._update_file_tabs()
    def _refresh_sheet_maps(self):
        if self.market_path.get():
            try:
                w=load_workbook(self.market_path.get(),read_only=True,data_only=True);names=w.sheetnames;w.close();self._render_maps(names)
            except Exception:pass
    def _add_pdf(self):
        ps=filedialog.askopenfilenames(title="Select statement PDFs",filetypes=[("PDF statements","*.pdf")])
        for p in ps:
            if p not in self.pdf_paths:self.pdf_paths.append(p);self.pdf_tree.insert("","end",iid=p,values=(Path(p).name,))
        self._update_file_tabs()
        if ps:self.files_notebook.select(self.pdf_tab)
    def _remove_pdf(self):
        for iid in self.pdf_tree.selection():
            if iid in self.pdf_paths:self.pdf_paths.remove(iid)
            self.pdf_tree.delete(iid)
        self._update_file_tabs()

    def _generate(self):
        try:
            y=int(self.fy.get())
            # Every source type is optional. The engine produces the requested tabs
            # and records missing inputs/rates/sheets in Error Report instead of aborting.
            maps={}
            for old,var in self.sheet_vars.items():
                sym=self.symbol_entries[old].get().strip().upper(); sheet=var.get().strip()
                if sym and sheet:maps[sym]=sheet
            out=filedialog.asksaveasfilename(title="Save new tax working workbook",defaultextension=".xlsx",initialfile=f"Tax_Working_FY{y}-{str(y+1)[-2:]}.xlsx",filetypes=[("Excel workbook","*.xlsx")])
            if not out:return
            self.status.configure(text="Calculating independently and assembling workbook…");self.update_idletasks()
            result=make_output(fy_start=y,gl_paths=self.gl_paths,holding_paths=self.holding_paths,market_path=self.market_path.get() or None,market_sheets=maps,rate_path=self.rate_path.get() or None,rate_sheet=self.rate_sheet.get(),rate_date_col=int(self.date_col.get() or 1),rate_value_col=int(self.rate_col.get() or 2),pdf_paths=self.pdf_paths,output_path=out,data_root=self.data_root.get() or None,rate_currency=self.rate_currency.get().strip().upper() or "USD",use_repo_rates=self.use_repo_rates.get())
            self.status.configure(text=f"Created {Path(out).name} — {result['issues']} review item(s).")
            messagebox.showinfo("Working file created",f"Saved new workbook:\n{out}\n\nSale lots in FY: {result['capital_gains']}\nFA holding lots: {result['fa_rows']}\nReview/error items: {result['issues']}\n\nOpen Error Report and manually validate all schedules before use.")
        except Exception as e:
            self.status.configure(text="Generation stopped — fix inputs and retry.")
            messagebox.showerror("Could not generate workbook",str(e))

def main():
    TaxWorkingApp().mainloop()
if __name__=="__main__":main()
