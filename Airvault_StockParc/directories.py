"""Répertoires partagés : rapprochement des fournisseurs historiques et chauffeurs."""
def norm(name):return " ".join(str(name or "").split()).casefold()

def find_name(c,table,name):
    if table not in ("suppliers","drivers"):raise ValueError("Répertoire inconnu.")
    key=norm(name)
    return next((r for r in c.execute(f"select * from {table} order by id") if norm(r["name"])==key),None)

def ensure_supplier(c,name):
    name=str(name or "").strip()
    if not name:return None
    existing=find_name(c,"suppliers",name)
    if existing:return existing["id"]
    return c.execute("insert into suppliers(name) values(?)",(name,)).lastrowid

def sync_suppliers(c,history=False):
    """Les fiches détaillées existantes sont prioritaires ; aucun contact n'est écrasé."""
    existing={norm(r["name"]) for r in c.execute("select name from suppliers")}
    candidates=[r[0] for r in c.execute("select name from lists where kind='supplier' order by name collate nocase")]
    # Anciennes commandes, BL, achats externes et factures peuvent contenir un
    # fournisseur qui ne figure plus dans les listes de stock.
    if history:
        for t,col in (("purchase_orders","supplier"),("direct_bl","supplier"),("towing_purchases","supplier"),("invoice_lines","sup"),("package_lines","sup")):
            if c.execute("select 1 from sqlite_master where type='table' and name=?",(t,)).fetchone():
                cols={r[1] for r in c.execute(f"pragma table_info({t})")}
                if col in cols:candidates.extend(r[0] for r in c.execute(f"select distinct {col} from {t} where {col}<>''"))
    for name in candidates:
        key=norm(name)
        if key and key not in existing:
            c.execute("insert into suppliers(name) values(?)",(str(name).strip(),));existing.add(key)
    c.execute("insert or ignore into lists(kind,name) select 'supplier',name from suppliers where name<>''")

def supplier_names(c):
    names={}
    for r in c.execute("select name from suppliers order by name collate nocase"):
        if norm(r[0]):names.setdefault(norm(r[0]),r[0])
    for r in c.execute("select name from lists where kind='supplier' order by name collate nocase"):
        if norm(r[0]):names.setdefault(norm(r[0]),r[0])
    return sorted(names.values(),key=str.casefold)

def sync_drivers(c):
    existing={norm(r[0]) for r in c.execute("select name from drivers")}
    for r in c.execute("select distinct driver from cust_vehicles where driver is not null and driver<>''"):
        n=str(r[0]).strip();key=norm(n)
        if key and key not in existing:
            c.execute("insert into drivers(name) values(?)",(n,));existing.add(key)

def init(c):
    c.execute("""create table if not exists drivers(
      id integer primary key autoincrement,name text not null,phone text default '',
      notes text default '',active integer not null default 1)""")
    sync_drivers(c)
    # Récupération historique unique. Les listes et mouvements restent synchronisés
    # au quotidien, sans réimporter un ancien nom de commande après renommage.
    if not c.execute("select 1 from settings where key='supplier_directory_migrated'").fetchone():
        sync_suppliers(c,True)
        c.execute("insert into settings(key,value) values('supplier_directory_migrated','1')")
    else:sync_suppliers(c)

def driver_names(c):
    return [r[0] for r in c.execute("select name from drivers where active=1 order by name collate nocase")]

def driver_save(c,ident,d):
    from atelier_data import tx
    name=str(d.get("name") or "").strip()
    if not name:raise ValueError("Le nom du chauffeur est obligatoire.")
    with tx(c):
        other=find_name(c,"drivers",name)
        if other and other["id"]!=ident:raise ValueError("Ce chauffeur existe déjà.")
        data=(name,str(d.get("phone") or "").strip(),str(d.get("notes") or "").strip(),int(bool(d.get("active",True))))
        if ident:
            old=c.execute("select name from drivers where id=?",(ident,)).fetchone()
            if not old:raise ValueError("Chauffeur introuvable.")
            c.execute("update drivers set name=?,phone=?,notes=?,active=? where id=?",data+(ident,))
            if old[0]!=name:
                # Nom actuel sur fiche véhicule seulement ; le nom de l'appelant
                # enregistré dans l'agenda reste un témoignage historique.
                for v in c.execute("select id,driver from cust_vehicles").fetchall():
                    if norm(v["driver"])==norm(old[0]):c.execute("update cust_vehicles set driver=? where id=?",(name,v["id"]))
        else:ident=c.execute("insert into drivers(name,phone,notes,active) values(?,?,?,?)",data).lastrowid
    return ident
