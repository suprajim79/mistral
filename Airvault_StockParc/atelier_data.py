# -*- coding: utf-8 -*-
"""Modules métiers V10 : forfaits, commandes, dépannages, prêts, règlements et exports."""
import os, json, sqlite3, csv
import directories as directory
from datetime import datetime, date
from decimal import Decimal
from contextlib import contextmanager
CAP_DOC = 8*1024*1024

@contextmanager
def tx(c):
    try:
        c.execute("begin immediate")
        yield
        c.commit()
    except Exception:
        c.rollback(); raise

def init_modules(c):
    statements=[
    """create table if not exists packages(id integer primary key autoincrement,name text not null,
        description text default '',active integer default 1)""",
    """create table if not exists package_lines(id integer primary key autoincrement,package_id integer not null references packages(id) on delete cascade,
        kind text not null,ref text default '',label text not null,qty text default '1',unit text default '',price_cents integer default 0,vat text default '20',sup text default '')""",
    """create table if not exists purchase_orders(id integer primary key autoincrement,supplier text not null,created text not null,
        expected text, status text not null default 'Brouillon',reference text default '',notes text default '')""",
    """create table if not exists purchase_lines(id integer primary key autoincrement,order_id integer not null references purchase_orders(id) on delete cascade,
        ref text not null,label text not null,ordered integer not null check(ordered>0),received integer not null default 0,
        price_cents integer default 0)""",
    """create table if not exists purchase_receipts(id integer primary key autoincrement,line_id integer not null references purchase_lines(id),
        day text not null,quantity integer not null,bl text default '',move_id integer)""",
    """create table if not exists towing(id integer primary key autoincrement,vehicle_id integer references cust_vehicles(id),
        customer_id integer references customers(id),mechanic_id integer references mechanics(id),
        start_at text not null,end_at text,departure text not null,arrival text default '',odo_start integer,odo_end integer,
        distance text,cause text not null,notes text default '',status text default 'En cours')""",
    """create table if not exists towing_purchases(id integer primary key autoincrement,towing_id integer not null references towing(id) on delete cascade,
        day text not null,supplier text default '',label text not null,amount_cents integer not null)""",
    """create table if not exists towing_docs(id integer primary key autoincrement,towing_id integer not null references towing(id) on delete cascade,
        filename text not null,kind text not null,added text not null,content blob not null)""",
    """create table if not exists loans(id integer primary key autoincrement,vehicle_id integer not null references cust_vehicles(id),
        customer_id integer not null references customers(id),repair_vehicle_id integer references cust_vehicles(id),
        start_at text not null,end_at text not null,returned_at text,odo_start integer,odo_end integer,
        status text default 'Réservé',notes text default '')""",
    """create table if not exists payments(id integer primary key autoincrement,invoice_id integer not null references invoices(id),
        day text not null,amount_cents integer not null check(amount_cents>0),method text default '',reference text default '',notes text default '')""",
    "create index if not exists pay_invoice_ix on payments(invoice_id)",
    "create index if not exists purchase_lines_ix on purchase_lines(order_id)",
    "create index if not exists towing_vehicle_ix on towing(vehicle_id)",
    "create index if not exists loans_vehicle_ix on loans(vehicle_id,start_at,end_at)"
    ]
    for sql in statements:c.execute(sql)
    import quick_stock_data
    quick_stock_data.init(c)
    # Reconstituer uniquement les règlements complets explicitement enregistrés dans V9.
    c.execute("""insert into payments(invoice_id,day,amount_cents,method,reference,notes)
        select i.id,coalesce(i.paid_date,i.issue_date,i.created),i.total_ttc,coalesce(i.pay_method,''),'V9','Règlement marqué payé avant V10'
        from invoices i where i.kind='facture' and i.status='paid' and i.total_ttc>0
        and not exists(select 1 from payments p where p.invoice_id=i.id)""")

def text(d,k):return str(d.get(k) or "").strip()

def num_optional(v,label):
    import stock_parc as s
    return None if v is None or str(v).strip()=="" else s.to_int(v,label)

def timestamp(day,clock,required=True):
    import stock_parc as s
    if not day and not clock and not required:return None
    d=s.parse_date(str(day or ""))
    if not d:raise ValueError("Date invalide (JJ/MM/AAAA).")
    try:h=datetime.strptime(str(clock),"%H:%M").strftime("%H:%M")
    except ValueError:raise ValueError("Heure invalide (HH:MM).")
    return d+" "+h

def package_save(c,pid,d):
    name=text(d,"name")
    if not name:raise ValueError("Le nom du forfait est obligatoire.")
    vals=(name,text(d,"description"),int(bool(d.get("active",True))))
    with tx(c):
        if pid:c.execute("update packages set name=?,description=?,active=? where id=?",vals+(pid,))
        else:pid=c.execute("insert into packages(name,description,active) values(?,?,?)",vals).lastrowid
    return pid

def package_create_full(c,name,description,lines):
    import stock_parc as s
    if not name.strip():raise ValueError("Nom du forfait obligatoire.")
    if not lines:raise ValueError("Ajoutez au moins une ligne.")
    clean=s.lines_clean(lines)
    with tx(c):
        pid=c.execute("insert into packages(name,description,active) values(?,?,1)",(name.strip(),description.strip())).lastrowid
        for line in clean:
            directory.ensure_supplier(c,line.get("sup"))
            vals=tuple(line[k] for k in ("kind","ref","label","qty","unit","price_cents","vat","sup"))
            c.execute("insert into package_lines(kind,ref,label,qty,unit,price_cents,vat,sup,package_id) values(?,?,?,?,?,?,?,?,?)",vals+(pid,))
    return pid


def package_lines(c,pid):
    return [dict(r) for r in c.execute("select kind,ref,label,qty,unit,price_cents,vat,sup from package_lines where package_id=? order by id",(pid,))]

def package_line_save(c,pid,lid,d):
    import stock_parc as s
    clean=s.lines_clean([d])[0]
    with tx(c):
        directory.ensure_supplier(c,clean.get("sup"))
        vals=tuple(clean[k] for k in ("kind","ref","label","qty","unit","price_cents","vat","sup"))
        if lid:c.execute("update package_lines set kind=?,ref=?,label=?,qty=?,unit=?,price_cents=?,vat=?,sup=? where id=? and package_id=?",vals+(lid,pid))
        else:c.execute("insert into package_lines(kind,ref,label,qty,unit,price_cents,vat,sup,package_id) values(?,?,?,?,?,?,?,?,?)",vals+(pid,))

def package_line_delete(c,lid):
    with tx(c):c.execute("delete from package_lines where id=?",(lid,))

def purchase_save(c,oid,d):
    import stock_parc as s
    supplier=text(d,"supplier")
    if not supplier:raise ValueError("Choisissez le fournisseur.")
    expected=s.opt_date(d.get("expected"),"Date prévue")
    vals=(supplier,s.pd(d.get("created")),expected,text(d,"reference"),text(d,"notes"))
    with tx(c):
        directory.ensure_supplier(c,supplier)
        if oid:
            row=c.execute("select status from purchase_orders where id=?",(oid,)).fetchone()
            if not row or row[0] in ("Reçue","Annulée"):raise ValueError("Commande clôturée.")
            c.execute("update purchase_orders set supplier=?,created=?,expected=?,reference=?,notes=? where id=?",vals+(oid,))
        else:oid=c.execute("insert into purchase_orders(supplier,created,expected,reference,notes) values(?,?,?,?,?)",vals).lastrowid
    return oid

def purchase_line_save(c,oid,lid,ref,qty,price):
    import stock_parc as s
    qty=s.to_int(qty,"Quantité",1); cents=s.to_cents(s.dec(price,"Prix d’achat"))
    if cents<0:raise ValueError("Prix négatif.")
    with tx(c):
        order=c.execute("select status from purchase_orders where id=?",(oid,)).fetchone()
        if not order or order[0] not in ("Brouillon","Commandée"):raise ValueError("Commande non modifiable.")
        p=s.part_get(c,ref)
        if lid:
            line=c.execute("select received from purchase_lines where id=? and order_id=?",(lid,oid)).fetchone()
            if not line or line[0]:raise ValueError("La ligne a déjà été réceptionnée.")
            c.execute("update purchase_lines set ref=?,label=?,ordered=?,price_cents=? where id=?",(ref,p["name"],qty,cents,lid))
        else:c.execute("insert into purchase_lines(order_id,ref,label,ordered,price_cents) values(?,?,?,?,?)",(oid,ref,p["name"],qty,cents))

def purchase_line_delete(c,lid):
    with tx(c):
        row=c.execute("select l.received,o.status from purchase_lines l join purchase_orders o on o.id=l.order_id where l.id=?",(lid,)).fetchone()
        if not row or row["received"] or row["status"] not in ("Brouillon","Commandée"):raise ValueError("Ligne non supprimable.")
        c.execute("delete from purchase_lines where id=?",(lid,))

def purchase_mark(c,oid,status):
    with tx(c):
        o=c.execute("select status from purchase_orders where id=?",(oid,)).fetchone()
        if not o or o[0] not in ("Brouillon","Commandée"):raise ValueError("Commande non modifiable.")
        if status=="Commandée" and not c.execute("select 1 from purchase_lines where order_id=?",(oid,)).fetchone():raise ValueError("Ajoutez au moins une ligne.")
        if status not in ("Commandée","Annulée"):raise ValueError("État invalide.")
        c.execute("update purchase_orders set status=? where id=?",(status,oid))

def purchase_receive(c,lid,qty,bl,day):
    import stock_parc as s
    q=s.to_int(qty,"Quantité reçue",1); day=s.pd(day)
    with tx(c):
        l=c.execute("select l.*,o.supplier,o.status from purchase_lines l join purchase_orders o on o.id=l.order_id where l.id=?",(lid,)).fetchone()
        if not l or l["status"] not in ("Commandée","Partielle"):raise ValueError("Commande non réceptionnable.")
        if q>l["ordered"]-l["received"]:raise ValueError("Quantité supérieure au restant à recevoir.")
        import quick_stock_data
        if bl and quick_stock_data.matching_bl(c,bl,l["supplier"]):
            raise ValueError("Ce BL a déjà été enregistré en réception directe.")
        p=s.part_get(c,l["ref"])
        c.execute("update parts set qty=qty+? where ref=?",(q,l["ref"]))
        move=c.execute("insert into moves(date,type,ref,name,qty,bl,sup,note) values(?,?,?,?,?,?,?,?)",(day,"in",l["ref"],p["name"],q,bl,l["supplier"],f"Commande fournisseur #{l['order_id']}")).lastrowid
        c.execute("update purchase_lines set received=received+? where id=?",(q,lid))
        c.execute("insert into purchase_receipts(line_id,day,quantity,bl,move_id) values(?,?,?,?,?)",(lid,day,q,bl,move))
        left=c.execute("select coalesce(sum(ordered-received),0) from purchase_lines where order_id=?",(l["order_id"],)).fetchone()[0]
        c.execute("update purchase_orders set status=? where id=?",("Reçue" if left==0 else "Partielle",l["order_id"]))
        s.sync_lists(c)

TOW_STATUS=("En cours","Terminé","Annulé")
def towing_save(c,tid,d):
    import stock_parc as s
    start=timestamp(d.get("start_day"),d.get("start_time")); end=timestamp(d.get("end_day"),d.get("end_time"),False)
    if end and end<start:raise ValueError("L’arrivée doit être après le départ.")
    dep,arr,cause=text(d,"departure"),text(d,"arrival"),text(d,"cause")
    if not dep or not cause:raise ValueError("Le lieu de départ et la cause sont obligatoires.")
    a,b=num_optional(d.get("odo_start"),"Compteur départ"),num_optional(d.get("odo_end"),"Compteur arrivée")
    if a is not None and b is not None and b<a:raise ValueError("Compteur arrivée inférieur au départ.")
    dist=s.dec(d["distance"],"Distance") if text(d,"distance") else (Decimal(b-a) if a is not None and b is not None else None)
    if dist is not None and (not dist.is_finite() or dist<0):raise ValueError("Distance invalide.")
    status=d.get("status","En cours")
    if status not in TOW_STATUS:raise ValueError("État invalide.")
    if status=="Terminé" and (not end or not arr or dist is None):raise ValueError("Renseignez l’arrivée, l’heure et la distance avant de terminer.")
    vals=(d.get("vehicle_id") or None,d.get("customer_id") or None,d.get("mechanic_id") or None,start,end,dep,arr,a,b,str(dist) if dist is not None else None,cause,text(d,"notes"),status)
    with tx(c):
        if tid:c.execute("update towing set vehicle_id=?,customer_id=?,mechanic_id=?,start_at=?,end_at=?,departure=?,arrival=?,odo_start=?,odo_end=?,distance=?,cause=?,notes=?,status=? where id=?",vals+(tid,))
        else:tid=c.execute("insert into towing(vehicle_id,customer_id,mechanic_id,start_at,end_at,departure,arrival,odo_start,odo_end,distance,cause,notes,status) values(?,?,?,?,?,?,?,?,?,?,?,?,?)",vals).lastrowid
    return tid

def towing_purchase(c,tid,pid,d):
    import stock_parc as s
    label=text(d,"label"); amount=s.to_cents(s.dec(d.get("price"),"Montant TTC"))
    if not label or amount<=0:raise ValueError("Libellé et montant positif obligatoires.")
    vals=(s.pd(d.get("day")),text(d,"supplier"),label,amount)
    with tx(c):
        directory.ensure_supplier(c,vals[1])
        if pid:c.execute("update towing_purchases set day=?,supplier=?,label=?,amount_cents=? where id=? and towing_id=?",vals+(pid,tid))
        else:c.execute("insert into towing_purchases(day,supplier,label,amount_cents,towing_id) values(?,?,?,?,?)",vals+(tid,))

def towing_doc_add(c,tid,path,kind):
    size=os.path.getsize(path)
    if size<=0 or size>CAP_DOC:raise ValueError("Fichier vide ou supérieur à 8 Mo ; scannez avec une résolution plus faible.")
    name=os.path.basename(path)
    if os.path.splitext(name)[1].lower() not in (".pdf",".jpg",".jpeg",".png",".webp"):raise ValueError("Choisissez un PDF ou une image.")
    with open(path,"rb") as f:raw=f.read(CAP_DOC+1)
    if len(raw)>CAP_DOC:raise ValueError("Document trop volumineux.")
    with tx(c):c.execute("insert into towing_docs(towing_id,filename,kind,added,content) values(?,?,?,?,?)",(tid,name,kind,date.today().isoformat(),raw))

def towing_child_delete(c,table,i):
    if table not in ("towing_purchases","towing_docs"):raise ValueError("Type invalide.")
    with tx(c):c.execute(f"delete from {table} where id=?",(i,))

LOAN_STATUS=("Réservé","Prêté","Restitué","Annulé")
def loan_save(c,lid,d):
    start=timestamp(d.get("start_day"),d.get("start_time")); end=timestamp(d.get("end_day"),d.get("end_time"))
    if end<=start:raise ValueError("La fin doit être après le début.")
    vid,cid=d.get("vehicle_id"),d.get("customer_id")
    if not vid or not cid:raise ValueError("Véhicule de prêt et client obligatoires.")
    if vid==d.get("repair_vehicle_id"):raise ValueError("Le véhicule de prêt doit être différent du véhicule réparé.")
    status=d.get("status","Réservé")
    if status not in LOAN_STATUS:raise ValueError("État invalide.")
    a,b=num_optional(d.get("odo_start"),"Km départ"),num_optional(d.get("odo_end"),"Km retour")
    if a is not None and b is not None and b<a:raise ValueError("Km retour inférieur au départ.")
    returned=timestamp(d.get("return_day"),d.get("return_time"),False)
    if returned and returned<start:raise ValueError("Retour antérieur au départ.")
    if status=="Restitué" and (returned is None or b is None):raise ValueError("Renseignez date, heure et kilométrage du retour.")
    with tx(c):
        if status in ("Réservé","Prêté") and c.execute("select 1 from loans where vehicle_id=? and id<>? and status in ('Réservé','Prêté') and start_at<? and end_at>?",(vid,lid or -1,end,start)).fetchone():raise ValueError("Ce véhicule est déjà réservé sur cette période.")
        vals=(vid,cid,d.get("repair_vehicle_id") or None,start,end,returned,a,b,status,text(d,"notes"))
        if lid:c.execute("update loans set vehicle_id=?,customer_id=?,repair_vehicle_id=?,start_at=?,end_at=?,returned_at=?,odo_start=?,odo_end=?,status=?,notes=? where id=?",vals+(lid,))
        else:lid=c.execute("insert into loans(vehicle_id,customer_id,repair_vehicle_id,start_at,end_at,returned_at,odo_start,odo_end,status,notes) values(?,?,?,?,?,?,?,?,?,?)",vals).lastrowid
    return lid

def payment_total(c,iid):
    return c.execute("select coalesce(sum(amount_cents),0) from payments where invoice_id=?",(iid,)).fetchone()[0]

def payment_add(c,iid,d):
    import stock_parc as s
    day=s.pd(d.get("day"),"Date du règlement"); amt=s.to_cents(s.dec(d.get("amount"),"Montant"))
    if amt<=0:raise ValueError("Montant strictement positif.")
    with tx(c):
        inv=s.inv_get(c,iid)
        if inv["kind"]!="facture" or inv["status"]=="draft":raise ValueError("Seule une facture émise peut être réglée.")
        remaining=inv["total_ttc"]-payment_total(c,iid)
        if amt>remaining:raise ValueError("Le montant dépasse le reste à encaisser.")
        if day<inv["issue_date"] or day>s.today():raise ValueError("Date de règlement hors période.")
        c.execute("insert into payments(invoice_id,day,amount_cents,method,reference,notes) values(?,?,?,?,?,?)",(iid,day,amt,text(d,"method"),text(d,"reference"),text(d,"notes")))
        if amt==remaining:c.execute("update invoices set status='paid',paid_date=? where id=?",(day,iid))

def financial_rows(c,start,end):
    rows=c.execute("select * from invoices where status<>'draft' and kind in ('facture','avoir') and issue_date between ? and ? order by issue_date,number",(start,end)).fetchall()
    pay=c.execute("select p.*,i.number from payments p join invoices i on i.id=p.invoice_id where p.day between ? and ? order by p.day,p.id",(start,end)).fetchall()
    return rows,pay

def customer_export(c,cid):
    def records(sql,args=(cid,)):return [dict(r) for r in c.execute(sql,args)]
    out={"client":records("select * from customers where id=?"),"vehicles":records("select * from cust_vehicles where owner_id=?"),
         "documents":records("select * from invoices where customer_id=?"),"appointments":records("select * from appointments where customer_id=?"),
         "depannages":records("select * from towing where customer_id=?"),"prets":records("select * from loans where customer_id=?"),
         "reglements":records("select p.* from payments p join invoices i on i.id=p.invoice_id where i.customer_id=?")}
    out["lignes_documents"]=records("select l.* from invoice_lines l join invoices i on i.id=l.invoice_id where i.customer_id=?")
    return out

def customer_contact_clear(c,cid):
    # Ne supprime ni identité, ni pièces commerciales, ni instantanés archivés.
    with tx(c):c.execute("update customers set email='',phone='',notes='' where id=?",(cid,))
