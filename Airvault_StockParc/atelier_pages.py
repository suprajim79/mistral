# -*- coding: utf-8 -*-
"""Interfaces intégrées des modules métier Atelier."""
import tkinter as tk
from tkinter import ttk,messagebox,filedialog
from datetime import date,datetime,timedelta
from decimal import Decimal
import os,json,csv,zipfile,tempfile
import stock_parc as s
import atelier_data as d
from form_controls import entity_map,value_label,DateField

def maps(table,include=None):
    return entity_map({"cust_vehicles":"vehicle","customers":"customer","mechanics":"mechanic"}[table],include)
def label(mapping,value):return next((k for k,v in mapping.items() if v==value),"")
def dtparts(v,default=False):
    if v:return s.fmt(v[:10]),v[11:16]
    return (s.fmt(s.today()),"08:00") if default else ("","")
def amount(cents):return f"{Decimal(cents or 0)/100:.2f}".replace(".",",")
def pretty_dt(v):return (s.fmt(v[:10])+" "+v[11:16]) if v else ""
def fval(row,k,default=""):return row[k] if row and row[k] is not None else default
def children(tv,rows):
    sel=tv.selection();tv.delete(*tv.get_children())
    for i,vals,tag in rows:tv.insert("","end",iid=str(i),values=vals,tags=(tag,) if tag else ())
    if sel and tv.exists(sel[0]):tv.selection_set(sel[0])
def selected(tv,parent,info=True):
    ids=tv.selection()
    if not ids and info:messagebox.showinfo("Sélection","Sélectionnez une ligne.",parent=parent)
    return int(ids[0]) if ids else None
def bar(parent,items):
    f=ttk.Frame(parent);f.pack(fill="x",pady=4)
    for txt,fn in items:ttk.Button(f,text=txt,command=fn).pack(side="left",padx=3)
    return f
def title(parent,txt):ttk.Label(parent,text=txt,font=("Segoe UI",20,"bold"),foreground="#1d2f4d").pack(anchor="w",pady=(0,6))
def make(parent,cols,height=5):
    fr,tv=s.make_tree(parent,cols,height=height);fr.pack(fill="both",expand=True);return tv
def err(parent,fn):
    try:return fn()
    except Exception as e:
        try:s.con.rollback()
        except Exception:pass
        messagebox.showerror("Atelier",str(e),parent=parent);return None

class Page(ttk.Frame):
    def __init__(self,parent,app,heading,cols,actions):
        super().__init__(parent,padding=8);self.app=app;title(self,heading)
        bar(self,actions)
        self.q=tk.StringVar()
        row=ttk.Frame(self);row.pack(fill="x",pady=3);ttk.Label(row,text="Recherche :").pack(side="left");ttk.Entry(row,textvariable=self.q,width=32).pack(side="left",padx=6)
        self.tv=make(self,cols,6);self.q.trace_add("write",lambda *a:self.refresh())
    def match(self,*vals):return self.q.get().strip().lower() in " ".join(str(x or "") for x in vals).lower()
    def choose(self):return selected(self.tv,self)
    def apply(self,fn,*args):
        try:fn(s.con,*args)
        except Exception as e:
            s.con.rollback();messagebox.showerror("Atelier",str(e),parent=self);return False
        self.refresh();return True

class PackagesPage(Page):
    def __init__(self,parent,app):
        super().__init__(parent,app,"Forfaits",[("name","Forfait",230),("desc","Description",310),("ht","Total HT",90),("state","État",85)],
            [("Nouveau forfait",lambda:self.edit(None)),("Modifier",lambda:self.edit(self.choose())),("Désactiver",self.archive)])
        b=ttk.LabelFrame(self,text="Composition du forfait (pièces, main-d’œuvre et prestations)",padding=5);b.pack(fill="both",expand=True,pady=6)
        bar(b,[("Ajouter une ligne",lambda:self.line(None)),("Modifier la ligne",lambda:self.line(selected(self.lines,self))),("Supprimer",self.delete_line)])
        self.lines=make(b,[("kind","Type",90),("ref","Référence",105),("label","Désignation",230),("qty","Qté",70),("pu","PU HT",85),("vat","TVA %",65)],5)
        self.tv.bind("<<TreeviewSelect>>",lambda e:self.detail());self.tv.bind("<Double-1>",lambda e:self.edit(self.choose()));self.lines.bind("<Double-1>",lambda e:self.line(selected(self.lines,self)))
    def refresh(self):
        rows=[]
        for p in s.con.execute("select * from packages order by active desc,name"):
            if self.match(p["name"],p["description"]):
                tot=s.calc(d.package_lines(s.con,p["id"]))["ht"];rows.append((p["id"],(p["name"],p["description"],s.eur(tot),"Actif" if p["active"] else "Inactif"),"ok" if p["active"] else "wa"))
        children(self.tv,rows);self.detail()
    def detail(self):
        i=selected(self.tv,self,False)
        children(self.lines,[(r["id"],(r["kind"],r["ref"],r["label"],s.qfmt(r["qty"]),s.eur(r["price_cents"]),r["vat"]),"") for r in s.con.execute("select * from package_lines where package_id=? order by id",(i,))])
    def edit(self,pid):
        p=s.con.execute("select * from packages where id=?",(pid,)).fetchone() if pid else None
        a=s.ask(self,"Forfait",[("name","Nom *",fval(p,"name")),("description","Description",fval(p,"description"),"textarea"),("active","Actif",bool(fval(p,"active",1)),"check")])
        if a:self.apply(d.package_save,pid,a)
    def archive(self):
        i=self.choose()
        if i and messagebox.askyesno("Forfait","Désactiver ce forfait ?",parent=self):self.apply(lambda c: (c.execute("update packages set active=0 where id=?",(i,)),c.commit()))
    def line(self,lid):
        i=self.choose()
        if not i:return
        r=s.con.execute("select * from package_lines where id=? and package_id=?",(lid,i)).fetchone() if lid else None
        parts=entity_map("part");labor=entity_map("labor")
        cur=value_label(parts,fval(r,"ref")) if fval(r,"kind")=="piece" else ""
        def changed(k,v):
            if k=="part" and parts.get(v[k].get()):
                p=s.part_get(s.con,parts[v[k].get()]);v["kind"].set("piece");v["ref"].set(p["ref"]);v["label"].set(p["name"]);v["unit"].set(p["unit"]);v["price"].set(amount(p["sale_cents"]));v["sup"].set(p["sup"] or "")
            if k=="labor" and labor.get(v[k].get()):
                p=s.con.execute("select * from labor where id=?",(labor[v[k].get()],)).fetchone()
                v["kind"].set("mo");v["ref"].set(p["rate_code"]);v["label"].set(p["label"]);v["qty"].set(p["hours"]);v["unit"].set("h");v["price"].set(amount(s.labor_rate(s.con,p)))
        fields=[("kind","Type",fval(r,"kind","prestation"),"choice",["piece","mo","prestation","texte"]),("part","Pièce du stock",cur,"entity",parts,"part"),
               ("labor","Opération de main-d’œuvre","","entity",labor,"labor"),("ref","Référence",fval(r,"ref")),("label","Désignation *",fval(r,"label")),("qty","Quantité / temps",fval(r,"qty","1")),("unit","Unité",fval(r,"unit")),
               ("price","Prix unitaire HT €",amount(fval(r,"price_cents",0))),("vat","TVA %",fval(r,"vat","20")),("sup","Fournisseur",fval(r,"sup"))]
        a=s.ask(self,"Ligne de forfait",fields,on_change=changed)
        if a:
            try:a["price_cents"]=s.to_cents(s.dec(a["price"],"Prix"))
            except ValueError as e:return messagebox.showerror("Forfait",str(e),parent=self)
            self.apply(d.package_line_save,i,lid,a)
    def delete_line(self):
        i=selected(self.lines,self)
        if i and messagebox.askyesno("Forfait","Supprimer cette ligne ?",parent=self):self.apply(d.package_line_delete,i)

class PurchasePage(Page):
    def __init__(self,parent,app):
        super().__init__(parent,app,"Commandes fournisseurs / BL",[("id","N°",55),("sup","Fournisseur",180),("ref","Référence",140),("date","Créée le",100),("due","Livraison prévue",115),("amount","Total HT",100),("status","État",95)],
            [("BL direct",app.quick_bl),("BL directs reçus",app.quick_bl_history),("Nouvelle commande",lambda:self.edit(None)),("Modifier",lambda:self.edit(self.choose())),("Marquer commandée",lambda:self.mark("Commandée")),("Annuler",lambda:self.mark("Annulée"))])
        b=ttk.LabelFrame(self,text="Articles commandés / réception",padding=5);b.pack(fill="both",expand=True,pady=5)
        bar(b,[("Ajouter article",lambda:self.line(None)),("Modifier",lambda:self.line(selected(self.lines,self))),("Supprimer",self.delete_line),("Réceptionner (BL)",self.receive),("Historique des BL",self.receipts)])
        self.lines=make(b,[("ref","Référence",120),("name","Désignation",260),("qty","Commandé",90),("received","Reçu",70),("left","Reste",70),("price","Prix achat HT",100)],5)
        self.tv.bind("<<TreeviewSelect>>",lambda e:self.detail());self.tv.bind("<Double-1>",lambda e:self.edit(self.choose()))
    def refresh(self):
        rows=[]
        for o in s.con.execute("select o.*,coalesce((select sum(ordered*price_cents) from purchase_lines where order_id=o.id),0) as total from purchase_orders o order by id desc"):
            if self.match(o["supplier"],o["reference"],o["status"],o["id"]):rows.append((o["id"],(o["id"],o["supplier"],o["reference"],s.fmt(o["created"]),s.fmt(o["expected"]),s.eur(o["total"]),o["status"]),"ok" if o["status"]=="Reçue" else "wa" if o["status"]=="Partielle" else ""))
        children(self.tv,rows);self.detail()
    def detail(self):
        i=selected(self.tv,self,False)
        children(self.lines,[(l["id"],(l["ref"],l["label"],l["ordered"],l["received"],l["ordered"]-l["received"],s.eur(l["price_cents"])),"ok" if l["received"]==l["ordered"] else "") for l in s.con.execute("select * from purchase_lines where order_id=?",(i,))])
    def edit(self,i):
        o=s.con.execute("select * from purchase_orders where id=?",(i,)).fetchone() if i else None
        sups=sorted(set([r[0] for r in s.con.execute("select name from suppliers")]+s.lists_all(s.con)["supplier"]))
        a=s.ask(self,"Commande fournisseur",[("supplier","Fournisseur *",fval(o,"supplier"),"combo",sups),("reference","Référence fournisseur",fval(o,"reference")),("created","Date de commande",s.fmt(fval(o,"created",s.today()))),("expected","Date prévue",s.fmt(fval(o,"expected",None))),("notes","Notes",fval(o,"notes"),"textarea")])
        if a:self.apply(d.purchase_save,i,a)
    def mark(self,status):
        i=self.choose()
        if i and messagebox.askyesno("Commande",f"Passer cette commande à l’état « {status} » ?",parent=self):self.apply(d.purchase_mark,i,status)
    def line(self,lid):
        i=self.choose()
        if not i:return
        l=s.con.execute("select * from purchase_lines where id=?",(lid,)).fetchone() if lid else None
        parts=entity_map("part")
        cur=value_label(parts,fval(l,"ref"))
        def change(k,v):
            if k=="part" and parts.get(v[k].get()):v["price"].set(amount(s.part_get(s.con,parts[v[k].get()])["buy_cents"]))
        a=s.ask(self,"Article à commander",[("part","Article *",cur,"entity",parts,"part"),("qty","Quantité",fval(l,"ordered",1)),("price","Prix d’achat HT €",amount(fval(l,"price_cents",0)))],lambda x:None if parts.get(x["part"]) else "Choisissez un article.",change)
        if a:self.apply(d.purchase_line_save,i,lid,parts[a["part"]],a["qty"],a["price"])
    def delete_line(self):
        i=selected(self.lines,self)
        if i and messagebox.askyesno("Commande","Supprimer cette ligne ?",parent=self):self.apply(d.purchase_line_delete,i)
    def receive(self):
        i=selected(self.lines,self)
        if not i:return
        l=s.con.execute("select * from purchase_lines where id=?",(i,)).fetchone()
        a=s.ask(self,"Réception en stock",[("qty","Quantité reçue",l["ordered"]-l["received"]),("bl","N° de BL", ""),("day","Date",s.fmt(s.today()))])
        if a:self.apply(d.purchase_receive,i,a["qty"],a["bl"],a["day"])
    def receipts(self):
        i=self.choose()
        if not i:return
        w=tk.Toplevel(self);w.title("Historique des réceptions");w.geometry("700x380")
        tv=make(w,[("date","Date",90),("ref","Référence",110),("qty","Quantité",70),("bl","N° BL",220)],10)
        children(tv,[(r["id"],(s.fmt(r["day"]),r["ref"],r["quantity"],r["bl"]),"") for r in s.con.execute("select r.*,l.ref from purchase_receipts r join purchase_lines l on l.id=r.line_id where l.order_id=? order by r.day,r.id",(i,))])

class TowingPage(Page):
    def __init__(self,parent,app):
        super().__init__(parent,app,"Dépannages",[("date","Départ",135),("plate","Véhicule",100),("dep","Lieu départ",160),("arr","Lieu arrivée",160),("km","Distance km",80),("cause","Cause",185),("status","État",80)],
            [("Nouveau dépannage",lambda:self.edit(None)),("Modifier la fiche",lambda:self.edit(self.choose()))])
        box=ttk.PanedWindow(self,orient="horizontal");box.pack(fill="both",expand=True,pady=5)
        a=ttk.LabelFrame(box,text="Achats extérieurs (TTC)",padding=5); box.add(a,weight=1)
        bar(a,[("Ajouter",lambda:self.purchase(None)),("Modifier",lambda:self.purchase(selected(self.purchases,self))),("Supprimer",lambda:self.delete_child("towing_purchases",self.purchases))])
        self.purchases=make(a,[("day","Date",80),("sup","Fournisseur",110),("name","Libellé",150),("amt","TTC",80)],5)
        self.total=ttk.Label(a,text="Total : 0,00 €");self.total.pack(anchor="e")
        b=ttk.LabelFrame(box,text="Justificatifs : scans / photos",padding=5);box.add(b,weight=1)
        bar(b,[("Ajouter",self.add_docs),("Ouvrir",self.open_doc),("Exporter",self.export_doc),("Supprimer",lambda:self.delete_child("towing_docs",self.docs))])
        self.docs=make(b,[("kind","Type",95),("name","Fichier",190),("size","Taille",70)],5)
        self.tv.bind("<<TreeviewSelect>>",lambda e:self.detail());self.tv.bind("<Double-1>",lambda e:self.edit(self.choose()))
    def refresh(self):
        rows=[]
        for x in s.con.execute("select t.*,v.plate from towing t left join cust_vehicles v on v.id=t.vehicle_id order by t.start_at desc"):
            if self.match(x["plate"],x["departure"],x["arrival"],x["cause"],x["status"]):
                rows.append((x["id"],(pretty_dt(x["start_at"]),x["plate"] or "",x["departure"],x["arrival"],x["distance"] or "",x["cause"],x["status"]),"wa" if x["status"]=="En cours" else "ok" if x["status"]=="Terminé" else ""))
        children(self.tv,rows);self.detail()
    def detail(self):
        i=selected(self.tv,self,False)
        ps=s.con.execute("select * from towing_purchases where towing_id=? order by day,id",(i,)).fetchall()
        children(self.purchases,[(r["id"],(s.fmt(r["day"]),r["supplier"],r["label"],s.eur(r["amount_cents"])),"") for r in ps]);self.total.configure(text="Total : "+s.eur(sum(r["amount_cents"] for r in ps)))
        children(self.docs,[(r["id"],(r["kind"],r["filename"],f"{r['size']/1024:.0f} Ko"),"") for r in s.con.execute("select id,kind,filename,length(content) as size from towing_docs where towing_id=?",(i,))])
    def edit(self,i):
        x=s.con.execute("select * from towing where id=?",(i,)).fetchone() if i else None
        vm,cm,mm=maps("cust_vehicles",fval(x,"vehicle_id",None)),maps("customers"),maps("mechanics",fval(x,"mechanic_id",None))
        sd,st=dtparts(fval(x,"start_at"),True);ed,et=dtparts(fval(x,"end_at"))
        fields=[("vehicle","Véhicule dépanné",label(vm,fval(x,"vehicle_id",None)),"entity",vm,"vehicle","customer"),("customer","Client",label(cm,fval(x,"customer_id",None)),"entity",cm,"customer"),("mechanic","Mécanicien",label(mm,fval(x,"mechanic_id",None)),"entity",mm,"mechanic"),
            ("departure","Lieu de départ *",fval(x,"departure")),("arrival","Lieu d’arrivée",fval(x,"arrival")),
            ("start_day","Date départ",sd),("start_time","Heure départ",st),("end_day","Date arrivée",ed),("end_time","Heure arrivée",et),
            ("odo_start","Compteur départ (facultatif)",fval(x,"odo_start")),("odo_end","Compteur arrivée (facultatif)",fval(x,"odo_end")),("distance","Distance km (vide = compteurs)",fval(x,"distance")),
            ("cause","Cause du dépannage *",fval(x,"cause"),"textarea"),("notes","Travaux / remarques",fval(x,"notes"),"textarea"),("status","État",fval(x,"status","En cours"),"choice",list(d.TOW_STATUS))]
        def changed(k,vs):
            if k=="vehicle" and vm.get(vs[k].get()):
                owner=s.con.execute("select owner_id from cust_vehicles where id=?",(vm[vs[k].get()],)).fetchone()[0]
                if owner:vs["customer"].set(label(cm,owner))
        a=s.ask(self,"Fiche dépannage",fields,on_change=changed)
        if a:self.apply(d.towing_save,i,{**a,"vehicle_id":vm[a["vehicle"]],"customer_id":cm[a["customer"]],"mechanic_id":mm[a["mechanic"]]})
    def purchase(self,pid):
        i=self.choose()
        if not i:return
        p=s.con.execute("select * from towing_purchases where id=? and towing_id=?",(pid,i)).fetchone() if pid else None
        a=s.ask(self,"Achat extérieur",[("day","Date",s.fmt(fval(p,"day",s.today()))),("supplier","Fournisseur / commerçant",fval(p,"supplier")),("label","Libellé *",fval(p,"label")),("price","Montant TTC €",amount(fval(p,"amount_cents",0)))])
        if a:self.apply(d.towing_purchase,i,pid,a)
    def add_docs(self):
        i=self.choose()
        if not i:return
        files=filedialog.askopenfilenames(parent=self,filetypes=[("PDF / images","*.pdf *.jpg *.jpeg *.png *.webp")])
        if not files:return
        a=s.ask(self,"Type de justificatif",[("kind","Type","Ticket de caisse","choice",["Ticket de caisse","Repas","Fiche dépannage","Facture","Photo","Autre"])])
        if a:
            for path in files:
                if not self.apply(d.towing_doc_add,i,path,a["kind"]):break
    def doc(self):
        i=selected(self.docs,self)
        return s.con.execute("select * from towing_docs where id=?",(i,)).fetchone() if i else None
    def open_doc(self):
        r=self.doc()
        if r:
            def work():
                path=os.path.join(tempfile.mkdtemp(prefix="atelier_"),os.path.basename(r["filename"]));open(path,"wb").write(r["content"]);s.open_file(path)
            err(self,work)
    def export_doc(self):
        r=self.doc()
        if r:
            path=filedialog.asksaveasfilename(parent=self,initialfile=r["filename"],defaultextension=os.path.splitext(r["filename"])[1])
            if path:err(self,lambda:open(path,"wb").write(r["content"]))
    def delete_child(self,table,tv):
        i=selected(tv,self)
        if i and messagebox.askyesno("Dépannage","Supprimer cet élément ?",parent=self):self.apply(d.towing_child_delete,table,i)

class LoansPage(Page):
    def __init__(self,parent,app):
        super().__init__(parent,app,"Planning location / prêt",[("plate","Véhicule prêté",120),("client","Client",200),("start","Départ",140),("end","Retour prévu",140),("returned","Retour effectif",140),("status","État",100)],
            [("Nouveau prêt / location",lambda:self.edit(None)),("Modifier / restituer",lambda:self.edit(self.choose()))])
        self.tv.bind("<Double-1>",lambda e:self.edit(self.choose()))
    def refresh(self):
        rows=[]
        for l in s.con.execute("select l.*,v.plate,c.name from loans l join cust_vehicles v on l.vehicle_id=v.id join customers c on l.customer_id=c.id order by l.start_at desc"):
            if self.match(l["plate"],l["name"],l["status"]):rows.append((l["id"],(l["plate"],l["name"],pretty_dt(l["start_at"]),pretty_dt(l["end_at"]),pretty_dt(l["returned_at"]),l["status"]),"ko" if l["status"]=="Prêté" and l["end_at"]<datetime.now().strftime("%Y-%m-%d %H:%M") else "ok" if l["status"]=="Restitué" else ""))
        children(self.tv,rows)
    def edit(self,i):
        x=s.con.execute("select * from loans where id=?",(i,)).fetchone() if i else None
        vm,cm=maps("cust_vehicles",fval(x,"vehicle_id",None)),maps("customers")
        sd,st=dtparts(fval(x,"start_at"),True);ed,et=dtparts(fval(x,"end_at"),True);rd,rt=dtparts(fval(x,"returned_at"))
        if not x:et="17:00"
        a=s.ask(self,"Prêt / location",[("vehicle","Véhicule mis à disposition *",label(vm,fval(x,"vehicle_id",None)),"entity",vm,"vehicle"),("customer","Client *",label(cm,fval(x,"customer_id",None)),"entity",cm,"customer"),("repair","Véhicule du client",label(vm,fval(x,"repair_vehicle_id",None)),"entity",vm,"vehicle","customer"),
            ("start_day","Date départ",sd),("start_time","Heure départ",st),("end_day","Date retour prévue",ed),("end_time","Heure retour prévue",et),("return_day","Date retour réelle",rd),("return_time","Heure retour réelle",rt),("odo_start","Km départ",fval(x,"odo_start")),("odo_end","Km retour",fval(x,"odo_end")),("status","État",fval(x,"status","Réservé"),"choice",list(d.LOAN_STATUS)),("notes","Notes / état des lieux",fval(x,"notes"),"textarea")])
        if a:self.apply(d.loan_save,i,{**a,"vehicle_id":vm[a["vehicle"]],"customer_id":cm[a["customer"]],"repair_vehicle_id":vm[a["repair"]]})

class TreasuryPage(Page):
    def __init__(self,parent,app):
        super().__init__(parent,app,"Trésorerie — règlements clients",[("n","Facture",130),("client","Client",210),("due","Échéance",95),("ttc","Total TTC",95),("paid","Encaissé",95),("left","Reste",95),("status","État",90)],
            [("Ajouter un règlement",self.pay),("Copier une relance",self.reminder)])
        b=ttk.LabelFrame(self,text="Règlements enregistrés",padding=5);b.pack(fill="both",expand=True,pady=5)
        self.payments=make(b,[("day","Date",95),("amt","Montant",95),("mode","Mode",140),("ref","Référence",120),("notes","Notes",200)],5)
        self.tv.bind("<<TreeviewSelect>>",lambda e:self.detail());self.tv.bind("<Double-1>",lambda e:self.pay())
    def refresh(self):
        rows=[]
        for i in s.con.execute("select i.*,c.name from invoices i left join customers c on c.id=i.customer_id where i.kind='facture' and i.status<>'draft' order by issue_date desc"):
            if not self.match(i["number"],i["name"]):continue
            paid=d.payment_total(s.con,i["id"]);left=i["total_ttc"]-paid
            rows.append((i["id"],(i["number"],i["name"],s.fmt(i["due_date"]),s.eur(i["total_ttc"]),s.eur(paid),s.eur(left),"Soldée" if left<=0 else "Partielle" if paid else "À encaisser"),"ok" if left<=0 else "ko" if i["due_date"] and i["due_date"]<s.today() else ""))
        children(self.tv,rows);self.detail()
    def detail(self):
        i=selected(self.tv,self,False)
        children(self.payments,[(p["id"],(s.fmt(p["day"]),s.eur(p["amount_cents"]),p["method"],p["reference"],p["notes"]),"") for p in s.con.execute("select * from payments where invoice_id=? order by day,id",(i,))])
    def pay(self):
        i=self.choose()
        if not i:return
        inv=s.inv_get(s.con,i);left=inv["total_ttc"]-d.payment_total(s.con,i)
        if left<=0:return messagebox.showinfo("Règlement","Cette facture est déjà soldée.",parent=self)
        a=s.ask(self,"Règlement",[("day","Date",s.fmt(s.today())),("amount","Montant €",amount(left)),("method","Mode",inv["pay_method"] or s.PAY_METHODS[0],"choice",s.PAY_METHODS),("reference","Référence", ""),("notes","Notes","")])
        if a:self.apply(d.payment_add,i,a)
    def reminder(self):
        i=self.choose()
        if not i:return
        inv=s.inv_get(s.con,i);left=inv["total_ttc"]-d.payment_total(s.con,i)
        if left<=0:return messagebox.showinfo("Relance","Cette facture est soldée.",parent=self)
        txt=f"Bonjour,\nSauf erreur de notre part, la facture {inv['number']} présente un solde de {s.eur(left)} (échéance : {s.fmt(inv['due_date'])}). Merci de bien vouloir procéder au règlement.\nCordialement,\n{s.company_get(s.con).get('co_name','')}"
        self.clipboard_clear();self.clipboard_append(txt);messagebox.showinfo("Relance","Message copié dans le presse-papiers. Vérifiez-le avant de l’envoyer.",parent=self)

class FinancePage(ttk.Frame):
    def __init__(self,parent,app,accounting=False):
        super().__init__(parent,padding=10);self.accounting=accounting;title(self,"Export comptable préparatoire" if accounting else "Statistiques")
        row=ttk.Frame(self);row.pack(fill="x",pady=5);self.start=tk.StringVar(value=s.fmt(date.today().replace(month=1,day=1).isoformat()));self.end=tk.StringVar(value=s.fmt(s.today()))
        for label_,var in (("Du",self.start),("Au",self.end)):
            ttk.Label(row,text=label_).pack(side="left",padx=4);DateField(row,var,width=12).pack(side="left")
        ttk.Button(row,text="Actualiser",command=self.refresh).pack(side="left",padx=8)
        ttk.Button(row,text="Exporter CSV ventes et règlements",command=self.export).pack(side="left",padx=6)
        self.kpi=ttk.Label(self,font=("Segoe UI",13,"bold"),wraplength=950,justify="left");self.kpi.pack(anchor="w",pady=10)
        self.tv=make(self,[("n","Numéro",125),("date","Émission",95),("kind","Type",95),("ht","HT",110),("tva","TVA",90),("ttc","TTC",110),("status","État",100)],12)
        ttk.Label(self,text="Export de préparation pour le comptable ; pas un FEC certifié ni une déclaration fiscale.",foreground="#667085",wraplength=850).pack(anchor="w",pady=6)
    def period(self):
        a,b=s.parse_date(self.start.get()),s.parse_date(self.end.get())
        if not a or not b or a>b:raise ValueError("Période invalide.")
        return a,b
    def refresh(self):
        try:a,b=self.period()
        except ValueError as e:return messagebox.showerror("Période",str(e),parent=self)
        rows,pays=d.financial_rows(s.con,a,b)
        ht,tva,ttc=(sum(i[k] for i in rows) for k in ("total_ht","total_tva","total_ttc"))
        paid=sum(p["amount_cents"] for p in pays)
        stock=s.con.execute("select coalesce(sum(qty*buy_cents),0) from parts").fetchone()[0]
        margin=known=missing=0
        for inv in rows:
            for l in s.invoice_lines(s.con,inv["id"]):
                if l["kind"]!="piece":continue
                if l.get("cost_cents") is None or l["cost_cents"]<=0:missing+=1;continue
                qty=Decimal(l["qty"]);cost=int((qty*l["cost_cents"]).quantize(Decimal(1),s.ROUND_HALF_UP))
                margin+=s.calc([l])["ht"]-cost;known+=1
        self.kpi.configure(text=f"Ventes nettes d’avoirs HT : {s.eur(ht)}   |   TVA : {s.eur(tva)}   |   TTC : {s.eur(ttc)}\nEncaissements : {s.eur(paid)}   |   Stock valorisé au coût actuel : {s.eur(stock)}\nMarge brute pièces documentées : {s.eur(margin)} ({known} lignes avec coût figé ; {missing} sans coût connu) — hors main-d’œuvre et charges.")
        children(self.tv,[(i["id"],(i["number"],s.fmt(i["issue_date"]),i["kind"],s.eur(i["total_ht"]),s.eur(i["total_tva"]),s.eur(i["total_ttc"]),s.INV_STATUS[i["status"]]),"") for i in rows])
    def export(self):
        try:a,b=self.period()
        except ValueError as e:return messagebox.showerror("Export",str(e),parent=self)
        rows,pays=d.financial_rows(s.con,a,b);path=filedialog.asksaveasfilename(parent=self,defaultextension=".csv",initialfile=f"atelier_export_{a}_{b}.csv",filetypes=[("CSV","*.csv")])
        if not path:return
        def write():
            with open(path,"w",newline="",encoding="utf-8-sig") as f:
                w=csv.writer(f,delimiter=";");w.writerow(["Journal","Date","Numéro","Type","Client","HT","TVA","TTC","Règlement","Mode","Référence"])
                for i in rows:
                    cust=json.loads(i["customer_json"] or "{}")
                    w.writerow(["VENTES",i["issue_date"],i["number"],i["kind"],cust.get("name",""),amount(i["total_ht"]),amount(i["total_tva"]),amount(i["total_ttc"]),"","",""])
                for p in pays:w.writerow(["REGLEMENTS",p["day"],p["number"],"Règlement","","","","",amount(p["amount_cents"]),p["method"],p["reference"]])
            messagebox.showinfo("Export","CSV enregistré.",parent=self)
        err(self,write)

class PrivacyPage(Page):
    def __init__(self,parent,app):
        super().__init__(parent,app,"Données clients — export et gestion des contacts",[("name","Nom",230),("city","Ville",150),("phone","Téléphone",130),("email","E-mail",200)],
                         [("Exporter les données et pièces",self.export),("Effacer coordonnées facultatives",self.clear)])
        ttk.Label(self,text="L’export contient les données connues dans Atelier. Les comptes rendus et factures conservés ne sont pas supprimés ; vérifier les obligations et les pièces externes avant toute réponse à une demande.",wraplength=900).pack(anchor="w",pady=8)
    def refresh(self):
        children(self.tv,[(r["id"],(r["name"],r["city"],r["phone"],r["email"]),"") for r in s.con.execute("select * from customers order by name") if self.match(r["name"],r["city"],r["email"])])
    def export(self):
        i=self.choose()
        if not i:return
        path=filedialog.asksaveasfilename(parent=self,defaultextension=".zip",initialfile=f"donnees_client_{i}.zip")
        if not path:return
        def write():
            with zipfile.ZipFile(path,"w",zipfile.ZIP_DEFLATED) as z:
                z.writestr("donnees.json",json.dumps(d.customer_export(s.con,i),ensure_ascii=False,indent=2))
                for r in s.con.execute("select t.id,t.filename,t.content from towing_docs t join towing x on x.id=t.towing_id where x.customer_id=?",(i,)):z.writestr(f"depannages/{r['id']}_{os.path.basename(r['filename'])}",r["content"])
                for r in s.con.execute("select number from invoices where customer_id=? and number is not null and status<>'draft'",(i,)):
                    p=os.path.join(s.INVOICES,r["number"]+".pdf")
                    if os.path.isfile(p):z.write(p,"factures/"+os.path.basename(p))
            messagebox.showinfo("Export","Archive enregistrée. Elle contient des données personnelles.",parent=self)
        err(self,write)
    def clear(self):
        i=self.choose()
        if i and messagebox.askyesno("Données client","Effacer le téléphone, l’e-mail et les notes de la fiche actuelle ? Les factures et autres documents restent inchangés.",parent=self):self.apply(d.customer_contact_clear,i)
