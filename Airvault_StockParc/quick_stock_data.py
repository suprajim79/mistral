"""Entrées par BL direct et sorties multi-articles, atomiques sur la base partagée."""
from collections import Counter
import stock_parc as s
from atelier_data import tx

def init(c):
    c.execute("""create table if not exists direct_bl(
      id integer primary key autoincrement, number text not null, supplier text not null,
      day text not null, notes text not null default '', cancelled text, cancel_reason text)""")
    c.execute("""create table if not exists direct_bl_lines(
      id integer primary key autoincrement, bl_id integer not null references direct_bl(id),
      ref text not null, label text not null, qty integer not null check(qty>0),
      price_cents integer not null check(price_cents>=0), move_id integer not null unique references moves(id),
      cancel_move_id integer references moves(id))""")
    c.execute("create index if not exists direct_bl_lines_ix on direct_bl_lines(bl_id)")

def norm(value):
    return " ".join(str(value or "").split()).casefold()

def quantity(value):
    q=s.to_int(value,"Quantité",1)
    if q>1000000000: raise ValueError("Quantité trop grande.")
    return q

def price(value):
    p=s.dec(value,"Prix d’achat HT")
    if not p.is_finite() or p<0 or p>1000000000: raise ValueError("Prix d’achat HT invalide.")
    return s.to_cents(p)

def clean_lines(lines, inbound):
    if not lines: raise ValueError("Ajoutez au moins un article.")
    out=[]
    for line in lines:
        ref=str(line.get("ref") or "").strip()
        if not ref: raise ValueError("Référence obligatoire.")
        x=dict(line,ref=ref,qty=quantity(line.get("qty")))
        if inbound:
            x["label"]=str(line.get("label") or "").strip()
            x["price_cents"]=price(line.get("price"))
        out.append(x)
    return out

def matching_bl(c,number,supplier):
    return any(norm(r["number"])==norm(number) and norm(r["supplier"])==norm(supplier)
               for r in c.execute("select number,supplier from direct_bl where cancelled is null"))

def receive(c, header, lines):
    number=str(header.get("number") or "").strip()
    supplier=str(header.get("supplier") or "").strip()
    if not number or not supplier: raise ValueError("N° de BL et fournisseur obligatoires.")
    day=s.pd(header.get("day")); notes=str(header.get("notes") or "").strip()
    lines=clean_lines(lines,True)
    with tx(c):
        if matching_bl(c,number,supplier):
            raise ValueError("Ce BL est déjà enregistré pour ce fournisseur.")
        # Anciennes réceptions (V9/V10, commandes). Un BL direct ne doit pas les doubler.
        for r in c.execute("""select bl,sup from moves m where type='in' and bl<>'' and not exists
              (select 1 from direct_bl_lines l where l.move_id=m.id)"""):
            if norm(r["bl"])==norm(number) and norm(r["sup"])==norm(supplier):
                raise ValueError("Ce BL existe déjà dans les mouvements ou les commandes. Vérifiez l’historique.")
        bid=c.execute("insert into direct_bl(number,supplier,day,notes) values(?,?,?,?)",(number,supplier,day,notes)).lastrowid
        for line in lines:
            ref,q,p=line["ref"],line["qty"],line["price_cents"]
            row=c.execute("select * from parts where ref=?",(ref,)).fetchone()
            if row:
                label=row["name"]
                c.execute("update parts set qty=qty+? where ref=?",(q,ref))
                if header.get("update_price"):
                    c.execute("update parts set buy_cents=? where ref=?",(p,ref))
            else:
                label=line["label"]
                if not label: raise ValueError(f"{ref} : désignation obligatoire pour un nouvel article.")
                # Préserver les tarifs de vente des articles existants ; nouvel article à compléter si nécessaire.
                c.execute("""insert into parts(ref,name,qty,min,unit,sup,buy_cents,sale_cents)
                             values(?,?,?,0,'pièces',?,?,0)""",(ref,label,q,supplier,p))
            mid=c.execute("""insert into moves(date,type,ref,name,qty,bl,sup,note) values(?,?,?,?,?,?,?,?)""",
                          (day,"in",ref,label,q,number,supplier,f"BL direct #{bid}"+(f" — {notes}" if notes else ""))).lastrowid
            c.execute("insert into direct_bl_lines(bl_id,ref,label,qty,price_cents,move_id) values(?,?,?,?,?,?)",(bid,ref,label,q,p,mid))
        s.sync_lists(c)
    return bid

def issue(c,header,lines):
    day=s.pd(header.get("day")); plate=str(header.get("plate") or "").strip().upper()
    note=str(header.get("notes") or "").strip()
    if not plate and not note: raise ValueError("Indiquez le véhicule ou le motif de sortie.")
    lines=clean_lines(lines,False)
    totals=Counter()
    for line in lines: totals[line["ref"]]+=line["qty"]
    with tx(c):
        for ref,q in totals.items():
            p=s.part_get(c,ref)
            if p["qty"]<q: raise ValueError(f"Stock insuffisant : {ref}, demandé {q}, disponible {p['qty']}.")
        for ref,q in totals.items():
            p=s.part_get(c,ref)
            c.execute("update parts set qty=qty-? where ref=?",(q,ref))
            c.execute("insert into moves(date,type,ref,name,qty,plate,note) values(?,?,?,?,?,?,?)",(day,"out",ref,p["name"],q,plate,note))

def cancel(c,bid,reason):
    reason=str(reason or "").strip()
    if not reason: raise ValueError("Précisez le motif d’annulation.")
    with tx(c):
        b=c.execute("select * from direct_bl where id=?",(bid,)).fetchone()
        if not b or b["cancelled"]: raise ValueError("BL déjà annulé ou introuvable.")
        lines=c.execute("select * from direct_bl_lines where bl_id=?",(bid,)).fetchall()
        counts=Counter()
        for l in lines: counts[l["ref"]]+=l["qty"]
        for ref,q in counts.items():
            if s.part_get(c,ref)["qty"]<q: raise ValueError(f"Annulation impossible : stock insuffisant pour {ref}.")
        for l in lines:
            c.execute("update parts set qty=qty-? where ref=?",(l["qty"],l["ref"]))
            mid=c.execute("insert into moves(date,type,ref,name,qty,bl,sup,note) values(?,?,?,?,?,?,?,?)",
                (s.today(),"out",l["ref"],l["label"],l["qty"],b["number"],b["supplier"],f"Annulation BL direct #{bid} : {reason}")).lastrowid
            c.execute("update direct_bl_lines set cancel_move_id=? where id=?",(mid,l["id"]))
        c.execute("update direct_bl set cancelled=?,cancel_reason=? where id=?",(s.today(),reason,bid))
