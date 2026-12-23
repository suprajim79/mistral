"""Formulaires rapides : réception d'un BL, sortie de pièces et historique des BL."""
import tkinter as tk
from tkinter import ttk,messagebox,simpledialog
import stock_parc as s
import quick_stock_data as d
from form_controls import DateField,NamedField,fit_window,restore_grab

class QuickStock(tk.Toplevel):
    def __init__(self,app,inbound,ref=""):
        super().__init__(app)
        self.app,self.inbound,self.lines=app,inbound,[]
        self.title("Saisir un bon de livraison" if inbound else "Sortir des pièces")
        self.transient(app);fit_window(self,890,660,710,440)
        self.parts={p["ref"]:dict(p) for p in s.con.execute("select * from parts order by ref collate nocase")}
        self.labels={f"{k} — {p['name']}":k for k,p in self.parts.items()}
        self.v={k:tk.StringVar(value=v) for k,v in dict(day=s.fmt(s.today()),supplier="",number="",plate="",notes="",ref="",label="",qty="1",price="").items()}
        self.update_price=tk.BooleanVar(value=True)
        self.last_known=None
        outer=ttk.Frame(self,padding=12);outer.pack(fill="both",expand=True)
        heading=ttk.Label(outer,text=self.title(),font=("Segoe UI",18,"bold"));heading.pack(anchor="w",pady=(0,8))
        hdr=ttk.LabelFrame(outer,text="Bon de livraison" if inbound else "Destination des pièces",padding=8);hdr.pack(fill="x")
        def field(parent,k,label,row,col=0,values=None,width=26):
            ttk.Label(parent,text=label).grid(row=row,column=col,sticky="w",padx=(0,5),pady=3)
            if k=="day":w=DateField(parent,self.v[k],width=15)
            elif k in ("supplier","plate"):w=NamedField(parent,self.v[k],k,width=width,initial_values=values)
            elif k=="ref":
                w=ttk.Frame(parent);cb=ttk.Combobox(w,textvariable=self.v[k],values=values,width=width-5);cb.pack(side="left",fill="x",expand=True)
                ttk.Button(w,text="+",width=3,command=self.new_article).pack(side="left",padx=(4,0))
                w.grid(row=row,column=col+1,sticky="ew",padx=(0,10),pady=3);parent.columnconfigure(col+1,weight=1);return cb
            else:w=ttk.Entry(parent,textvariable=self.v[k],width=width) if values is None else ttk.Combobox(parent,textvariable=self.v[k],values=values,width=width)
            w.grid(row=row,column=col+1,sticky="ew",padx=(0,10),pady=3)
            parent.columnconfigure(col+1,weight=1);return w
        if inbound:
            sups=sorted(set(s.lists_all(s.con)["supplier"]+[r[0] for r in s.con.execute("select name from suppliers") if r[0]]),key=str.casefold)
            first=field(hdr,"number","N° de BL *",0); field(hdr,"supplier","Fournisseur *",0,2,sups)
        else:
            plates=[r[0] for r in s.con.execute("select distinct plate from cust_vehicles where active=1 order by plate") if r[0]]
            first=field(hdr,"plate","Véhicule",0,0,plates)
            ttk.Label(hdr,text="Véhicule ou motif obligatoire").grid(row=0,column=2,columnspan=2,sticky="w")
        field(hdr,"day","Date",1);field(hdr,"notes","Notes" if inbound else "Motif / n° OR",1,2)
        line=ttk.LabelFrame(outer,text="Ajouter un article",padding=8);line.pack(fill="x",pady=8)
        self.refbox=field(line,"ref","Référence / article",0,0,list(self.labels),36)
        self.labelbox=field(line,"label","Désignation",1,0,width=36)
        self.qtybox=field(line,"qty","Quantité",0,2,width=10)
        if inbound:
            self.pricebox=field(line,"price","Prix unitaire HT €",1,2,width=12)
        else:
            self.labelbox.configure(state="readonly")
        self.stock=ttk.Label(line,text="Saisissez une référence ou choisissez dans la liste." if inbound else "Choisissez une référence existante.");self.stock.grid(row=2,column=0,columnspan=3,sticky="w",pady=3)
        ttk.Button(line,text="+ Ajouter la ligne",command=self.add).grid(row=2,column=3,sticky="e",pady=3)
        self.refbox.bind("<<ComboboxSelected>>",self.lookup)
        self.refbox.bind("<FocusOut>",self.lookup)
        self.refbox.bind("<KeyRelease>",self.filter)
        for w in [self.qtybox]+([self.pricebox] if inbound else []):
            w.bind("<Return>",lambda e:self.add())
        cols=[("ref","Référence",140),("label","Désignation",265),("qty","Qté",70)]
        if inbound:cols.extend([("price","Prix unit. HT",110),("total","Total HT",110)])
        f,self.tv=s.make_tree(outer,cols,5); f.pack(fill="both",expand=True)
        self.tv.bind("<Double-1>",lambda e:self.edit())
        bar=ttk.Frame(outer);bar.pack(side="bottom",fill="x",pady=5,before=f)
        ttk.Button(bar,text="Modifier ligne",command=self.edit).pack(side="left")
        ttk.Button(bar,text="Retirer ligne",command=self.remove).pack(side="left",padx=5)
        self.total=ttk.Label(bar,text="",font=("Segoe UI",13,"bold"));self.total.pack(side="right")
        if inbound:
            check=ttk.Checkbutton(outer,text="Actualiser le prix d’achat de chaque article (sans modifier son prix de vente)",variable=self.update_price);check.pack(side="bottom",anchor="w",before=bar)
        bottom=ttk.Frame(outer);bottom.pack(side="bottom",fill="x",pady=(8,0),before=heading)
        ttk.Button(bottom,text="Annuler",command=self.close).pack(side="right",padx=4)
        ttk.Button(bottom,text="Enregistrer le BL" if inbound else "Valider les sorties",style="Accent.TButton",command=self.save).pack(side="right",padx=4)
        if inbound:ttk.Button(bottom,text="Historique BL directs",command=lambda:BLHistory(self.app,self)).pack(side="left")
        self.protocol("WM_DELETE_WINDOW",self.close)
        if ref:self.v["ref"].set(ref);self.lookup()
        self.render();self.grab_set();(first.combo if isinstance(first,NamedField) else first).focus_set()

    def new_article(self):
        ref=self.ref();prev=self.grab_current()
        initial={"ref":ref,"name":self.v["label"].get(),"sup":self.v["supplier"].get(),"buy":self.v["price"].get()} if ref not in self.parts else {}
        try:new=self.app.part_form(None,initial=initial,receipt=False)
        finally:restore_grab(prev)
        if new:
            self.parts={p["ref"]:dict(p) for p in s.con.execute("select * from parts order by ref collate nocase")}
            self.labels={f"{k} — {p['name']}":k for k,p in self.parts.items()}
            self.refbox.configure(values=list(self.labels));self.v["ref"].set(new);self.lookup()
    def ref(self):
        val=self.labels.get(self.v["ref"].get(),self.v["ref"].get().strip())
        if val in self.parts:return val
        matches=[r for r in self.parts if r.casefold()==val.casefold()]
        return matches[0] if len(matches)==1 else val
    def filter(self,e=None):
        q=self.v["ref"].get().strip().casefold()
        self.refbox.configure(values=[x for x in self.labels if q in x.casefold()])
        if self.ref() in self.parts:self.lookup()
        else:
            if self.last_known:
                self.v["label"].set("");self.v["price"].set("");self.last_known=None
            self.stock.configure(text="Nouvel article : renseignez la désignation." if self.inbound else "Référence inconnue.")
    def lookup(self,e=None):
        ref=self.ref()
        if ref in self.parts:
            p=self.parts[ref]
            self.last_known=ref
            self.v["label"].set(p["name"])
            self.stock.configure(text=f"Stock actuel : {p['qty']} • {p['loc'] or 'Emplacement non renseigné'}")
            if self.inbound:
                self.v["price"].set(s.eur(p["buy_cents"] or 0,False))
                if not self.v["supplier"].get():self.v["supplier"].set(p["sup"] or "")
    def add(self):
        ref=self.ref()
        try:
            if not ref:raise ValueError("Saisissez une référence.")
            p=self.parts.get(ref)
            label=(p["name"] if p else self.v["label"].get().strip())
            if not p and not self.inbound:raise ValueError("Choisissez une référence existante.")
            if not label:raise ValueError("Renseignez la désignation.")
            qty=d.quantity(self.v["qty"].get())
            price=self.v["price"].get()
            if self.inbound:d.price(price)
            if not self.inbound and sum(l["qty"] for l in self.lines if l["ref"]==ref)+qty>p["qty"]:
                raise ValueError(f"Stock insuffisant : {p['qty']} disponible(s).")
            self.lines.append(dict(ref=ref,label=label,qty=qty,price=price))
        except (ValueError,ArithmeticError) as e:
            messagebox.showwarning("Article",str(e),parent=self);return
        for k,v in (("ref",""),("label",""),("qty","1"),("price","")):self.v[k].set(v)
        self.last_known=None;self.stock.configure(text="Ajoutez une autre référence ou enregistrez.");self.refbox.configure(values=list(self.labels));self.refbox.focus_set();self.render()
    def selected(self):
        x=self.tv.selection()
        return int(x[0]) if x else None
    def remove(self):
        i=self.selected()
        if i is not None:self.lines.pop(i);self.render()
    def edit(self):
        i=self.selected()
        if i is None:return
        l=self.lines[i]
        # Modification dans une boîte dédiée ; aucune ligne n'est perdue si Annuler.
        fields=[("qty","Quantité",l["qty"])]
        if self.inbound: fields.extend([("price","Prix unitaire HT",l["price"])])
        def check(a):
            try:d.quantity(a["qty"]); self.inbound and d.price(a["price"])
            except (ValueError,ArithmeticError) as e:return str(e)
        a=s.ask(self,"Modifier "+l["ref"],fields,check)
        if a:
            self.lines[i]=dict(l,qty=d.quantity(a["qty"]),price=a.get("price",l["price"]));self.render()
    def render(self):
        self.tv.delete(*self.tv.get_children());total=0
        for i,l in enumerate(self.lines):
            row=(l["ref"],l["label"],l["qty"])
            if self.inbound:
                p=d.price(l["price"]);total+=p*l["qty"];row+=(s.eur(p),s.eur(p*l["qty"]))
            self.tv.insert("","end",iid=str(i),values=row)
        self.total.configure(text=f"Total HT : {s.eur(total)}" if self.inbound else f"{sum(x['qty'] for x in self.lines)} pièce(s)")
    def close(self):
        if (self.lines or self.v["ref"].get()) and not messagebox.askyesno("Fermer","Abandonner la saisie non enregistrée ?",parent=self):return
        self.destroy()
    def save(self):
        if self.v["ref"].get().strip():
            return messagebox.showinfo("Article non ajouté","Ajoutez la ligne en cours avant d’enregistrer.",parent=self)
        hdr={k:v.get() for k,v in self.v.items()};hdr["update_price"]=self.update_price.get()
        try:
            (d.receive if self.inbound else d.issue)(s.con,hdr,self.lines)
        except Exception as e:
            return messagebox.showerror("Enregistrement impossible",str(e),parent=self)
        self.destroy();self.app.refresh()

class BLHistory(tk.Toplevel):
    def __init__(self,app,parent=None):
        super().__init__(parent or app);self.app=app;self.title("Historique des BL directs");self.geometry("850x540");self.transient(parent or app)
        self.previous_grab=self.grab_current()
        self.protocol("WM_DELETE_WINDOW",self.close)
        box=ttk.Frame(self,padding=10);box.pack(fill="both",expand=True)
        self.q=tk.StringVar()
        row=ttk.Frame(box);row.pack(fill="x",pady=4)
        ttk.Label(row,text="Rechercher BL / fournisseur :").pack(side="left")
        ttk.Entry(row,textvariable=self.q).pack(side="left",fill="x",expand=True,padx=6)
        ttk.Button(row,text="Annuler le BL",command=self.cancel).pack(side="right")
        f,self.tv=s.make_tree(box,[("day","Date",90),("num","N° BL",120),("sup","Fournisseur",180),("total","Total HT",100),("etat","État",110)],6);f.pack(fill="both",expand=True)
        self.tv.bind("<<TreeviewSelect>>",lambda e:self.detail())
        f,self.detailtv=s.make_tree(box,[("ref","Référence",125),("name","Désignation",240),("qty","Qté",70),("price","Prix HT",105),("total","Total HT",110)],5);f.pack(fill="both",expand=True,pady=8)
        self.note=ttk.Label(box,wraplength=790);self.note.pack(anchor="w")
        self.q.trace_add("write",lambda *a:self.refresh())
        self.refresh();self.grab_set()
    def close(self):
        prev=self.previous_grab;self.destroy()
        if prev and prev.winfo_exists():prev.grab_set()
    def selected(self):
        x=self.tv.selection();return int(x[0]) if x else None
    def refresh(self):
        self.tv.delete(*self.tv.get_children());q=self.q.get().casefold()
        for b in s.con.execute("""select b.*,coalesce((select sum(qty*price_cents) from direct_bl_lines where bl_id=b.id),0) total from direct_bl b order by day desc,id desc"""):
            if q in f"{b['number']} {b['supplier']} {b['day']}".casefold():
                self.tv.insert("","end",iid=str(b["id"]),values=(s.fmt(b["day"]),b["number"],b["supplier"],s.eur(b["total"]),"Annulé" if b["cancelled"] else "Reçu"),tags=("ko" if b["cancelled"] else "ok",))
        self.detail()
    def detail(self):
        self.detailtv.delete(*self.detailtv.get_children());bid=self.selected();self.note.configure(text="")
        if bid is None:return
        b=s.con.execute("select * from direct_bl where id=?",(bid,)).fetchone()
        self.note.configure(text=(b["notes"] or "")+("\nAnnulé : "+(b["cancel_reason"] or "") if b["cancelled"] else ""))
        for l in s.con.execute("select * from direct_bl_lines where bl_id=? order by id",(bid,)):
            self.detailtv.insert("","end",values=(l["ref"],l["label"],l["qty"],s.eur(l["price_cents"]),s.eur(l["qty"]*l["price_cents"])))
    def cancel(self):
        bid=self.selected()
        if not bid:return messagebox.showinfo("BL","Sélectionnez un BL.",parent=self)
        if not messagebox.askyesno("Annuler le BL","Le stock sera diminué des quantités reçues. Les tarifs d’achat ne seront pas restaurés. Le BL restera dans l’historique. Continuer ?",parent=self):return
        reason=simpledialog.askstring("Annulation","Motif :",parent=self)
        if not reason:return
        try:d.cancel(s.con,bid,reason)
        except Exception as e:return messagebox.showerror("Annulation impossible",str(e),parent=self)
        self.refresh();self.app.refresh()
