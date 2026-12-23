# -*- coding: utf-8 -*-
"""Airvault Garage - clients, véhicules, articles (stock.db), main d'œuvre T1/T2/T3, devis, ordres de réparation, factures, avoirs.
Interface unifiée, même base de données que « Stock et Parc PL » (stock.db).
Dépendances : pip install openpyxl reportlab pillow"""
import sys, os, re, json, subprocess
if __name__=="__main__" and len(sys.argv)>1 and sys.argv[1]=="--atelier-install":
    from update_install import main as install_main
    sys.exit(install_main(sys.argv[2:]))
from app_version import VERSION
from remote_updates import Updates
import stock_parc as core
import appearance as ap
import directories as directory
from form_controls import entity_map,value_label
from stock_parc import *  # base, services, éditeur de documents, formulaires...
from quick_stock_view import QuickStock, BLHistory
from garage_views import Dashboard, AgendaView, LegacyPanel, install_wheel
from atelier_pages import PackagesPage, PurchasePage, TowingPage, LoansPage, TreasuryPage, FinancePage, PrivacyPage

# ---- palette de l’atelier
BAR, BAR_HI = "#3a76c4", "#5b93d9"
SIDE_BG, SEC_BG, SEC_HI = "#eef3fa", "#dce7f5", "#c9dbf1"
HEAD_BG, ROW_ALT, LINK, GREY = "#c4d7ee", "#eaf2fb", "#1a56c8", "#8a8f98"


def sortkey(t):
    t = str(t).strip()
    if re.fullmatch(r"\d\d/\d\d/\d{4}", t): return (0, t[6:] + t[3:5] + t[:2])
    try: return (1, float(t.replace("\u202f", "").replace("\u00a0", "").replace(" ", "").replace("€", "").replace(",", ".")))
    except ValueError: return (2, t.lower())


class Browser(tk.Frame):
    """Page de liste : titre, « Rechercher : », grille triable (clic sur les titres), lignes alternées."""
    def __init__(self, parent, title, cols, rows_fn, hint="", on_open=None):
        super().__init__(parent, bg="white")
        self.cols, self.rows_fn, self.hint, self.sort_col, self.sort_desc = cols, rows_fn, hint, None, False
        tk.Label(self, text=title, font=("Segoe UI", 20, "bold"), fg=GREY, bg="white").pack(anchor="w", padx=6, pady=(4, 0))
        row = tk.Frame(self, bg="white"); row.pack(fill="x", padx=6, pady=4)
        tk.Label(row, text="Rechercher :", font=("Segoe UI", 12, "bold"), bg="white").pack(side="left")
        self.q = tk.StringVar(); self.q.trace_add("write", lambda *a: self.refresh())
        ttk.Entry(row, textvariable=self.q, width=36).pack(side="left", padx=8)
        self.hint_lbl = tk.Label(row, text="", bg="white", justify="left", font=("Segoe UI", 9)); self.hint_lbl.pack(side="left", padx=8)
        self.bottom = tk.Frame(self, bg="white"); self.bottom.pack(side="bottom", fill="x", padx=6, pady=4)
        self.count = tk.Label(self.bottom, text="", bg="white", fg=GREY); self.count.pack(side="right")
        fr = tk.Frame(self, bg="white"); fr.pack(fill="both", expand=True, padx=6)
        self.tv = ttk.Treeview(fr, columns=[c[0] for c in cols], show="headings", selectmode="browse")
        for i, (k, t, w) in enumerate(cols):
            self.tv.heading(k, text=t, command=lambda i=i: self.sort_by(i)); self.tv.column(k, width=w, anchor="w")
        sb = ttk.Scrollbar(fr,orient="vertical",command=self.tv.yview); hs=ttk.Scrollbar(fr,orient="horizontal",command=self.tv.xview); self.tv.configure(yscrollcommand=sb.set,xscrollcommand=hs.set)
        self.tv.grid(row=0,column=0,sticky="nsew"); sb.grid(row=0,column=1,sticky="ns"); hs.grid(row=1,column=0,sticky="ew"); fr.columnconfigure(0,weight=1); fr.rowconfigure(0,weight=1)
        self.tv.tag_configure("alt", background=ROW_ALT); self.tv.tag_configure("ok", foreground="#157f3b")
        self.tv.tag_configure("wa", background="#fff0d6"); self.tv.tag_configure("ko", background="#fde7e5")
        if on_open: self.tv.bind("<Double-1>", lambda e: on_open())
        self.refresh()

    def sort_by(self, i):
        self.sort_desc = (not self.sort_desc) if self.sort_col == i else False; self.sort_col = i; self.refresh()

    def selected(self):
        s = self.tv.selection(); return s[0] if s else None

    def refresh(self):
        keep = self.selected(); tv = self.tv; tv.delete(*tv.get_children())
        rows = self.rows_fn(self.q.get().strip().lower())
        if self.sort_col is not None: rows.sort(key=lambda r: sortkey(r[1][self.sort_col]), reverse=self.sort_desc)
        for n, (iid, vals, tag) in enumerate(rows): tv.insert("", "end", iid=str(iid), values=vals, tags=(tag,) if tag else (("alt",) if n % 2 else ()))
        for i, (k, t, w) in enumerate(self.cols): tv.heading(k, text=t + ((" ▼" if self.sort_desc else " ▲") if i == self.sort_col else ""))
        if keep and tv.exists(keep): tv.selection_set(keep)
        self.count.config(text=f"{len(rows)} élément(s)")
        self.hint_lbl.config(text=self.hint() if callable(self.hint) else self.hint)


class Placeholder(tk.Frame):
    def __init__(self, parent, title, text):
        super().__init__(parent, bg="white")
        tk.Label(self, text=title, font=("Segoe UI", 20, "bold"), fg=GREY, bg="white").pack(anchor="w", padx=6, pady=(4, 20))
        tk.Label(self, text=text, bg="white", justify="left", font=("Segoe UI", 11)).pack(anchor="w", padx=12)
    def refresh(self): pass


class ListsDialog(tk.Toplevel):
    """Familles, emplacements, unités, fournisseurs : les listes déroulantes des fiches articles."""
    def __init__(self, app):
        super().__init__(app); self.title("Listes (familles, emplacements, unités, fournisseurs)"); self.transient(app); self.app = app; self.lb = {}
        for i, (kind, title) in enumerate(LISTS.items()):
            box = ttk.LabelFrame(self, text=title, padding=6); box.grid(row=0, column=i, sticky="nsew", padx=6, pady=6)
            lb = tk.Listbox(box, exportselection=False, width=22, height=14); lb.pack(fill="both", expand=True); self.lb[kind] = lb
            bar = ttk.Frame(box); bar.pack(fill="x", pady=(6, 0))
            for t, cmd in (("Ajouter", self.new), ("Renommer", self.ren), ("Supprimer", self.delete)): ttk.Button(bar, text=t, command=lambda k=kind, c=cmd: c(k)).pack(side="left", padx=2)
        self.load(); self.grab_set()

    def load(self):
        data = lists_all(con)
        for k, lb in self.lb.items():
            lb.delete(0, "end")
            for n in data[k]: lb.insert("end", n)

    def pick(self, k):
        lb = self.lb[k]
        if not lb.curselection(): messagebox.showinfo("Listes", "Sélectionnez d’abord une valeur.", parent=self); return None
        return lb.get(lb.curselection()[0])

    def act(self, fn, *a):
        try: fn(con, *a)
        except (ValueError, sqlite3.IntegrityError) as e: con.rollback(); messagebox.showerror("Listes", str(e), parent=self)
        self.load(); self.app.refresh()

    def new(self, k):
        s = simpledialog.askstring("Ajouter", f"Nouvelle valeur pour « {LISTS[k]} » :", parent=self)
        if s and s.strip(): self.act(list_add, k, s)

    def ren(self, k):
        old = self.pick(k)
        s = old and simpledialog.askstring("Renommer", "Nouveau nom :", initialvalue=old, parent=self)
        if s and s.strip(): self.act(list_rename, k, old, s)

    def delete(self, k):
        v = self.pick(k)
        if v and messagebox.askyesno("Supprimer", f"Retirer « {v} » de la liste ?", parent=self): self.act(list_delete, k, v)


class GarageApp(tk.Tk):
    # formulaires et actions communs réutilisés tels quels depuis l'ancienne interface
    customer_form = core.App.customer_form
    run = core.App.run
    sel = core.App.sel
    open_dir = core.App.open_dir
    report_callback_exception = core.App.report_callback_exception
    allow_firewall = core.App.allow_firewall
    ftp_settings = core.App.ftp_settings

    MODULES = [("home", "⌂", "Accueil"), ("agenda", "📅", "Agenda"), ("vehicles", "🚗", "Véhicules"), ("fleet", "🚛", "Parc / Entretiens"), ("drivers","", "Chauffeurs"), ("customers", "👤", "Clients"), ("suppliers", "🏭", "Fournisseurs"), ("parts", "📦", "Stock / Articles"), ("history", "↔", "Mouvements de stock"), ("tools", "🛠", "Atelier / Outillage"), ("labor", "⏱", "Main d'oeuvre"),
               ("packages", "🧰", "Forfaits"), ("towing", "🚚", "Dépannages"), ("orders", "📘", "Commandes / BL"), ("quotes", "📄", "Devis"), ("repairs", "🔧", "Ordre de réparation"),
               ("invoices", "🧾", "Factures"), ("credits", "↩", "Avoirs"), ("treasury","", "Trésorerie"), ("stats","","Statistiques"), ("accounting","","Comptabilité"), ("privacy","","Données clients"), ("planning", "🗓", "Planning Travail"), ("loans", "🔑", "Planning Loc/Prêt"), ("settings", "⚙", "Paramètres")]

    def __init__(self, minimized=False):
        super().__init__(); self.site=site_load(); self._shortcut_title=None; self.geometry("1400x820"); install_wheel(self); self.update_identity()
        try: self.iconbitmap(default=res(ICON))
        except Exception: pass
        try: self.state("zoomed")
        except Exception: pass
        st = ttk.Style()
        try: st.theme_use("clam")
        except Exception: pass
        st.configure("Treeview", rowheight=22, font=("Segoe UI", 9)); st.configure("Treeview.Heading", background=HEAD_BG, font=("Segoe UI", 9), relief="raised")
        self.configure(bg="white")
        ap.install(self)
        self.inv_filter = tk.StringVar(value="Toutes"); self.show_inactive = tk.BooleanVar(value=False)
        self.updates=Updates(self)
        self.build_menu()
        body = tk.Frame(self, bg="white"); body.pack(fill="both", expand=True)
        sidehost=tk.Frame(body,bg=SIDE_BG,width=232); sidehost.pack(side="left",fill="y"); sidehost.pack_propagate(False)
        sc=ScrollFrame(sidehost); sc.pack(fill="both",expand=True)
        self.side=tk.Frame(sc.body,bg=SIDE_BG); self.side.pack(fill="both",expand=True)
        self.main = tk.Frame(body, bg="white"); self.main.pack(side="left", fill="both", expand=True)
        self.status_lbl = ttk.Label(self,foreground="#667085",anchor="w"); self.status_lbl.pack(side="bottom",fill="x",padx=8,pady=2); self.update_identity()
        self.views, self.panels, self.btns, self.current = {}, {}, {}, None
        tk.Label(self.side,text="ATELIER",bg=SIDE_BG,fg="#1d2f4d",font=("Segoe UI",16,"bold"),anchor="w").pack(fill="x",padx=13,pady=(12,8))
        for key, icon, label in self.MODULES:
            if key in ("vehicles","customers","quotes","settings"):
                tk.Label(self.side,text={"vehicles":"ATELIER","customers":"GESTION","quotes":"FACTURATION","settings":"CONFIGURATION"}[key],bg=SIDE_BG,fg=GREY,font=("Segoe UI",9,"bold"),anchor="w").pack(fill="x",padx=12,pady=(9,2))
            b = tk.Button(self.side, text=f"  {label}", anchor="w", bd=0, highlightthickness=0, relief="flat", bg=SEC_BG, activebackground=SEC_HI, fg="#1d2f4d", font=("Segoe UI", 11, "bold"),
                          command=lambda k=key: self.show(k)); b.pack(fill="x", pady=1, ipady=3,padx=5); b._appearance_role="nav"; self.btns[key] = b
        self.dv = con.execute("pragma data_version").fetchone()[0]; self.after(2000, self.poll)
        self.protocol("WM_DELETE_WINDOW", self.quit_app); self.show("parts" if "--stock" in sys.argv else "home")
        ap.apply(self)
        if FTP_STATE["msg"]: self.after(800, lambda: messagebox.showwarning("Serveur FTP", FTP_STATE["msg"], parent=self))
        if minimized and self.site.get("configured"): self.iconify()
        self.after(180,self.ensure_setup)

    # ----- barre de menus -----
    def build_menu(self):
        bar = tk.Frame(self, bg=BAR); bar._appearance_role="top"; bar.pack(fill="x")
        def menu(label, items):
            mb = tk.Menubutton(bar, text=label, bg=BAR, fg="white", activebackground=BAR_HI, activeforeground="white", relief="flat", padx=12, pady=4); m = tk.Menu(mb, tearoff=0); mb["menu"] = m
            for it in items:
                if it is None: m.add_separator()
                else: m.add_command(label=it[0], command=it[1])
            mb.pack(side="left"); return m
        m = menu("Paramètres", [("Apparence (thème et logo)…", lambda:ap.settings(self)),("Identité et adresse du site…",self.edit_site), ("Nom commercial…",self.edit_garage_name), ("Mon entreprise…", self.edit_company), ("Mécaniciens",lambda:self.show("mechanics")), ("Agenda du site (identifiant)…",self.edit_agenda_key), ("Rattacher les anciens rendez-vous…",self.assign_legacy_appointments), ("Taux horaires de main d'œuvre…", self.edit_rates), ("Listes (familles, emplacements, unités)…", lambda: ListsDialog(self)), None,
                                ("Accès smartphone (adresse, code, IP fixe)…", self.phone_settings), ("Serveur FTP (base de données partagée)…", self.ftp_settings), ("Autoriser le pare-feu Windows (Wi-Fi + Tailscale)…", self.allow_firewall), ("Paramètres avancés (sauvegardes, import)…", lambda:self.show("settings"))])
        self.v_start = tk.BooleanVar(value=startup_enabled())
        if sys.platform == "win32": m.add_checkbutton(label="Lancer avec Windows", variable=self.v_start, command=self.toggle_startup)
        menu("Données", [("Dossier de la base de données (commun aux logiciels)…", self.choose_data_dir), None, ("Dossier des sauvegardes automatiques", lambda: self.open_dir(AUTOBAK)), ("Dossier des PDF de factures", lambda: self.open_dir(INVOICES)), None, ("Créer une copie de la base maintenant", self.manual_backup)])
        menu("Stocks", [("Saisir un BL",self.quick_bl),("Sortir des pièces",self.quick_out),("Historique BL directs",self.quick_bl_history),("Articles / stock",lambda:self.show("parts")),("Historique des mouvements",lambda:self.show("history"))])
        menu("Statistiques", [("Chiffre d’affaires et encaissements",lambda:self.show("stats"))])
        menu("Trésorerie", [("Factures à encaisser",self.to_collect),("Règlements et relances",lambda:self.show("treasury"))])
        menu("Comptabilité", [("Export préparatoire CSV",lambda:self.show("accounting"))])
        menu("Données clients", [("Export et gestion des contacts",lambda:self.show("privacy"))])
        menu("Mises à jour", [("Vérifier (version "+VERSION+")",self.updates.check),("Publier une nouvelle version…",self.updates.publish_dialog),None,("Créer / exporter la clé publique…",self.updates.export_key),("Importer la clé publique officielle…",self.updates.import_key)])
        menu("Autres", [("Parc / Entretiens",lambda:self.show("fleet")),("Atelier / Outillage",lambda:self.show("tools")), None, ("À propos", lambda: messagebox.showinfo("Atelier "+VERSION, f"Atelier {VERSION}\nBase : {DB}\nPDF : {INVOICES}", parent=self))])
        self.theme_button=ttk.Button(bar,text="Mode sombre" if self.appearance["theme"]=="Clair" else "Mode clair",command=lambda:ap.change_theme(self)); self.theme_button.pack(side="right",padx=5)
        self.brand_label=tk.Label(bar,text=self.display_name(),bg=BAR,fg="#ffffff",font=("Segoe UI",10,"bold")); self.brand_label.pack(side="right",padx=12)
        self.update_identity()

    def display_name(self):
        co=company_get(con)
        return get_setting(con,"garage_name","") or co.get("co_name") or "Atelier"

    def update_identity(self):
        co=company_get(con); name=co.get("co_name") or ""
        city=self.site.get("city") or co.get("co_city") or ""
        self.base_title=("Atelier "+name if name else "Atelier")+(f" - {city}" if city else "")
        self.title(self.base_title)
        if hasattr(self,"brand_label"): self.brand_label.configure(text=self.display_name())
        if hasattr(self,"status_lbl"): self.status_lbl.configure(text=f"Atelier {VERSION}  |  Base : {DB}"+ftp_suffix())

    def ensure_setup(self):
        if startup_enabled():
            try: set_startup(True)  # met à jour le chemin V9 si le démarrage automatique était déjà activé
            except OSError: pass
        if not self.site.get("configured"):
            self.edit_site(first=True)
        else:
            if not self.site.get("agenda_key") and core.site_agenda_key(self.site):
                try:
                    self.site["agenda_key"]=core.site_agenda_key(self.site); site_save(self.site)
                except OSError: pass
            self.sync_shortcut()

    def edit_agenda_key(self):
        if not self.site.get("configured"):
            return messagebox.showinfo("Agenda du site","Renseignez d’abord l’identité du site.",parent=self)
        old=core.site_agenda_key(self.site)
        d=ask(self,"Agenda du site",[("key","Identifiant commun à tous les PC du même atelier",old or "")],
              lambda d:None if core.site_agenda_key({**self.site,"agenda_key":d["key"]}) and d["key"].strip() else "Identifiant obligatoire.")
        if d is None:return
        new=core.site_agenda_key({**self.site,"agenda_key":d["key"]})
        if new==old:return
        if not messagebox.askyesno("Agenda du site","Changer d’identifiant sélectionne un AUTRE agenda. Les rendez-vous de l’ancien identifiant restent conservés. Continuer ?",parent=self):return
        try:
            site={**self.site,"agenda_key":new};site_save(site);self.site=site;self.refresh()
        except OSError as e:messagebox.showerror("Agenda du site",str(e),parent=self)

    def assign_legacy_appointments(self):
        if not core.site_agenda_key():return messagebox.showinfo("Agenda du site","Configurez d’abord l’identité de cet atelier.",parent=self)
        rows=con.execute("select id,day,start_time,title,kind from appointments where site_key is null order by day,start_time").fetchall()
        if not rows:return messagebox.showinfo("Anciens rendez-vous","Aucun rendez-vous sans atelier.",parent=self)
        d=tk.Toplevel(self);d.title("Rattacher les anciens rendez-vous");d.transient(self)
        from form_controls import fit_window,restore_grab
        previous=self.grab_current()
        ttk.Label(d,text="Sélectionnez uniquement les rendez-vous de votre atelier : "+self.site.get("city",""),wraplength=620).pack(fill="x",padx=12,pady=10)
        footer=ttk.Frame(d);footer.pack(side="bottom",fill="x",padx=12,pady=10)
        f,tv=make_tree(d,[("date","Date",110),("hour","Heure",80),("kind","Type",130),("title","Motif",300)],height=12)
        f.pack(fill="both",expand=True,padx=12)
        tv.configure(selectmode="extended")
        for r in rows:tv.insert("","end",iid=str(r["id"]),values=(fmt(r["day"]),r["start_time"],r["kind"],r["title"]))
        def close():d.destroy();restore_grab(previous)
        def save():
            ids=[int(i) for i in tv.selection()]
            if not ids:return
            if messagebox.askyesno("Agenda",f"Rattacher {len(ids)} rendez-vous à cet atelier ?",parent=d):
                if self.run(core.appointment_assign_legacy,ids):close()
        ttk.Button(footer,text="Tout sélectionner",command=lambda:tv.selection_set(tv.get_children())).pack(side="left")
        ttk.Button(footer,text="Annuler",command=close).pack(side="right")
        ttk.Button(footer,text="Rattacher la sélection",style="Accent.TButton",command=save).pack(side="right",padx=6)
        d.protocol("WM_DELETE_WINDOW",close);fit_window(d,720,480);d.grab_set();d.wait_window()

    def edit_site(self,first=False):
        co=company_get(con)
        d=ask(self,"Bienvenue — identité de l’atelier" if first else "Identité et adresse du site",[
            ("co_name","Nom de l’entreprise *",co.get("co_name","")),
            ("site_address","Adresse du site *",self.site.get("address") or co.get("co_address","")),
            ("site_zip","Code postal du site *",self.site.get("zip") or co.get("co_zip","")),
            ("site_city","Ville du site *",self.site.get("city") or co.get("co_city",""))],
            lambda d:None if all(d.get(k) for k in ("co_name","site_address","site_zip","site_city")) else "Complétez le nom et l’adresse du site.")
        if not d: return
        legal={"co_name":d["co_name"]} if co.get("co_name")!=d["co_name"] else {}
        for k,site in (("co_address","site_address"),("co_zip","site_zip"),("co_city","site_city")):
            if not co.get(k): legal[k]=d[site]
        if legal and not self.run(set_settings,legal): return
        try:
            newsite={"configured":True,"address":d["site_address"],"zip":d["site_zip"],"city":d["site_city"]}
            newsite["agenda_key"]=core.site_agenda_key(self.site) or core.site_agenda_key(newsite)
            site_save(newsite); self.site=newsite; self.update_identity(); self.sync_shortcut(); self.refresh()
        except (OSError,ValueError) as e: messagebox.showerror("Identité du site",str(e),parent=self)

    def edit_company(self):
        core.App.edit_company(self); self.update_identity(); self.sync_shortcut()

    def sync_shortcut(self):
        if sys.platform!="win32" or not self.site.get("configured") or self._shortcut_title==self.base_title: return
        try:
            from windows_shortcut import sync_shortcut
            sync_shortcut(self.base_title,APP_DIR,CONFIG,res(ICON),FROZEN); self._shortcut_title=self.base_title
        except Exception as e:
            # L'application reste utilisable même si le Bureau est protégé.
            if hasattr(self,"status_lbl"): self.status_lbl.configure(text=f"Raccourci Bureau non mis à jour : {e}")

    def edit_garage_name(self):
        d=ask(self,"Nom affiché du garage",[("garage_name","Nom commercial",get_setting(con,"garage_name",""))])
        if d is not None: self.run(set_settings,d); self.update_identity()


    def toggle_startup(self):
        try: set_startup(self.v_start.get())
        except Exception as e: self.v_start.set(not self.v_start.get()); messagebox.showerror("Démarrage", str(e), parent=self)

    def choose_data_dir(self):
        if not messagebox.askyesno("Dossier des données", f"Base actuellement utilisée :\n{DB}\n\nTous les logiciels Airvault de ce PC lisent le dossier choisi ici : c’est ce qui garantit que Stock et Garage voient les mêmes pièces.\n\nChanger de dossier ?", parent=self): return
        p = filedialog.askdirectory(parent=self, title="Dossier de la base de données", initialdir=BASE)
        if not p: return
        try: target = set_data_dir(p)
        except (ValueError, OSError) as e: return messagebox.showerror("Dossier des données", str(e), parent=self)
        messagebox.showinfo("Dossier des données", f"Enregistré. Base utilisée après redémarrage :\n{target}\n\n(Si aucune base n’existait dans ce dossier, vos données actuelles y ont été copiées.)\nFermez puis relancez tous les logiciels Airvault.", parent=self)

    def phone_settings(self):
        def chk(d):
            if d["fixed_ip"] and not valid_ip(d["fixed_ip"]): return "Adresse IP invalide (exemple : 192.168.1.50)."
            n = num(d["port"], None)
            if not n or not 1024 <= n <= 65535: return "Le port doit être compris entre 1024 et 65535."
        d = ask(self, "Accès smartphone", [("on", "Autoriser l’application Android à se connecter", get_setting(con, "server_on", "1") == "1", "check"), ("port", "Port", get_setting(con, "port", "8765")),
                                           ("fixed_ip", "IP fixe du PC (facultatif)", get_setting(con, "fixed_ip", ""))], chk)
        if not d: return
        if not self.run(set_settings, {"server_on": "1" if d["on"] else "0", "port": d["port"], "fixed_ip": d["fixed_ip"]}): return
        server_stop(); err = server_start(int(d["port"])) if d["on"] else None
        messagebox.showinfo("Accès smartphone", err or phone_status(con), parent=self)

    def manual_backup(self):
        try: snapshot(con); messagebox.showinfo("Sauvegarde", f"Copie créée dans :\n{AUTOBAK}", parent=self)
        except ValueError as e: messagebox.showerror("Sauvegarde", str(e), parent=self)

    def open_stock_ui(self): self.show("parts")

    def quit_app(self):
        server_stop(); self.destroy()

    def poll(self):
        try:
            dv = con.execute("pragma data_version").fetchone()[0]
            if (FTP_ON and ftp_poll(con)) or dv != self.dv: self.dv = con.execute("pragma data_version").fetchone()[0]; self.refresh()
            self.update_identity()
        except Exception: pass
        if self._shortcut_title and self._shortcut_title!=self.base_title: self.sync_shortcut()
        self.after(2000, self.poll)

    def refresh(self):
        self.update_identity()
        v = self.views.get(self.current)
        if v: v[0].refresh()

    # ----- navigation -----
    def show(self, key):
        if self.current:
            self.views[self.current][0].pack_forget(); self.panels[self.current].pack_forget(); old_btn=self.btns.get(self.current,self.btns["settings"]);old_btn._selected=False; ap.recolor(self,old_btn)
        if key not in self.views:
            view, actions, extras = getattr(self, "build_" + key)()
            panel = tk.Frame(self.side, bg=SIDE_BG)
            for text, fn in actions:
                l = tk.Label(panel, text=text, fg=LINK, bg=SIDE_BG, cursor="hand2", font=("Segoe UI", 9), anchor="w"); l.pack(fill="x", padx=14, pady=2)
                l.bind("<Button-1>", lambda e, f=fn: f()); l.bind("<Enter>", lambda e, l=l: l.config(font=("Segoe UI", 9, "underline"))); l.bind("<Leave>", lambda e, l=l: l.config(font=("Segoe UI", 9)))
            if extras: extras(panel)
            self.views[key], self.panels[key] = (view,), panel
        self.current = key; btn=self.btns.get(key,self.btns["settings"]);btn._selected=True; ap.recolor(self,btn)
        self.panels[key].pack(after=btn, fill="x", pady=(0, 6)); self.views[key][0].pack(fill="both", expand=True); self.views[key][0].refresh(); ap.recolor(self,self.views[key][0],True); ap.recolor(self,self.panels[key],True)

    def cur(self, key=None):
        """Identifiant sélectionné dans la liste affichée."""
        b = self.views[key or self.current][0]; s = b.selected()
        if not s: messagebox.showinfo("Sélection", "Sélectionnez d’abord une ligne dans la liste.", parent=self); return None
        return s if (key or self.current)=="parts" else int(s) if s.lstrip("-").isdigit() else s

    @staticmethod
    def like(q, *vals): return q in " ".join(str(v or "") for v in vals).lower()

    # ================= Véhicules =================
    def build_vehicles(self):
        def rows(q):
            out = []
            for v in con.execute("""select v.*, c.name as owner, (select count(*) from invoices i where i.vehicle_id=v.id and i.kind='devis') nd, (select count(*) from invoices i where i.vehicle_id=v.id and i.kind='or') no,
                                    (select count(*) from invoices i where i.vehicle_id=v.id and i.kind='facture') nf from cust_vehicles v left join customers c on c.id=v.owner_id order by v.plate"""):
                if not v["active"] and not self.show_inactive.get(): continue
                if q and norm_plate(q) not in norm_plate(v["plate"]) and not self.like(q, v["park_no"], v["owner"], v["brand"], v["model"], v["version"], v["vin"]): continue
                out.append((v["id"], (v["nd"] or "", v["no"] or "", v["nf"] or "", v["park_no"] or "", v["plate"], v["owner"], v["brand"], v["model"], v["version"], v["vin"]), "" if v["active"] else "wa"))
            return out
        b = Browser(self.main, "Véhicule", [("d", "Devis", 50), ("o", "OR", 40), ("f", "Facture", 55), ("park", "N° parc", 70), ("plate", "Immatriculation", 120), ("owner", "Propriétaire", 220), ("brand", "Marque", 120),
                                            ("model", "Modèle", 140), ("version", "Version", 200), ("vin", "N° Série", 160)], rows,
                    hint="Pour retrouver un véhicule, saisissez les lettres ou chiffres contenus dans l’immatriculation, le n° de parc ou le nom.", on_open=self.edit_vehicle)
        tk.Label(b.bottom, text="Pour établir un document pour le véhicule sélectionné :", bg="white").pack(side="left")
        for t, k in (("Devis", "devis"), ("Ordre de réparation", "or"), ("Facture", "facture")): ttk.Button(b.bottom, text=t, command=lambda k=k: self.doc_for_vehicle(k)).pack(side="left", padx=4)
        ttk.Button(b.bottom,text="Historique",command=self.vehicle_history).pack(side="left",padx=4)
        ttk.Button(b.bottom,text="Entretiens",command=self.vehicle_maintenance).pack(side="left",padx=4)
        return b, [("Ajouter un véhicule", lambda: self.vehicle_form(None)), ("Modifier ce véhicule", self.edit_vehicle), ("Archiver ce véhicule", self.del_vehicle),("Rendez-vous / rappel",self.vehicle_appointment)], \
            lambda p: tk.Checkbutton(p, text="Afficher les véhicules inactifs", variable=self.show_inactive, bg=SIDE_BG, anchor="w", command=self.refresh).pack(fill="x", padx=10, pady=8)

    def vehicle_form(self, vid, owner_id=None):
        v = con.execute("select * from cust_vehicles where id=?", (vid,)).fetchone() if vid else None
        cmap = entity_map("customer")
        g = lambda k, d="": (v[k] if v and v[k] is not None else d)
        cur = next((l for l, i in cmap.items() if i == (v["owner_id"] if v else owner_id)), "")
        brands = [r[0] for r in con.execute("select distinct brand from cust_vehicles where brand<>'' order by brand")]

        def chk(d):
            if not d["plate"]: return "L’immatriculation est obligatoire."
            if d["owner"] not in cmap: return "Choisissez le propriétaire."
            if d["first_reg"] and not parse_date(d["first_reg"]): return "Date invalide (JJ/MM/AAAA)."
            if d["km"] and num(d["km"], None) is None: return "Kilométrage : nombre entier attendu."
        d = ask(self, "Véhicule", [("plate", "Immatriculation *", g("plate")), ("park_no", "N° de parc", g("park_no")), ("owner", "Propriétaire (facultatif)", cur, "entity", cmap, "customer"), ("brand", "Marque", g("brand"), "combo", brands),
                                   ("model", "Modèle", g("model")), ("version", "Version", g("version")), ("vin", "N° de série (VIN)", g("vin")),
                                   ("first_reg", "1re mise en circulation (JJ/MM/AAAA)", fmt(g("first_reg", None)) if v else ""), ("fuel", "Énergie", g("fuel"), "choice", ["", "Essence", "Diesel", "Hybride", "Électrique", "GPL", "Autre"]),
                                   ("km", "Kilométrage", g("km", 0)), ("driver","Chauffeur",g("driver")), ("extra_km","Préavis supplémentaire (km)",g("extra_km",0)), ("extra_days","Préavis supplémentaire (jours)",g("extra_days",0)), ("notes", "Notes", g("notes"),"textarea"), ("active", "Véhicule actif", bool(g("active", 1)), "check")], chk)
        if not d: return None
        try: new = veh_save(con, vid, {**d, "owner_id": cmap[d["owner"]]})
        except (ValueError, sqlite3.IntegrityError) as e: messagebox.showerror("Véhicule", str(e), parent=self); return None
        self.refresh(); return new

    def edit_vehicle(self):
        i = self.cur("vehicles")
        if i: self.vehicle_form(i)

    def del_vehicle(self):
        i = self.cur("vehicles")
        if i and messagebox.askyesno("Archiver", "Archiver ce véhicule ? Les entretiens, factures et rendez-vous seront conservés.", parent=self): self.run(veh_delete, i)

    def doc_for_vehicle(self, kind):
        i = self.cur("vehicles")
        if not i: return
        v = con.execute("select * from cust_vehicles where id=?", (i,)).fetchone()
        self.new_doc(kind, {"customer_id": v["owner_id"], "vehicle_id": v["id"], "km": v["km"] or ""})

    def vehicle_maintenance(self):
        i=self.cur("vehicles")
        if i: self.show("fleet"); self.views["fleet"][0].select_vehicle(i)

    def vehicle_appointment(self):
        i=self.cur("vehicles")
        if i: self.appointment_form(None,vehicle_id=i)

    def vehicle_history(self):
        i = self.cur("vehicles")
        if not i: return
        w = tk.Toplevel(self); w.title("Historique du véhicule"); w.geometry("760x380"); w.transient(self)
        fr, tv = make_tree(w, [("t", "Type", 140), ("n", "Numéro", 110), ("d", "Date", 90), ("km", "Km", 80), ("ttc", "Total TTC", 100), ("s", "État", 130)]); fr.pack(fill="both", expand=True, padx=8, pady=8)
        for r in con.execute("select * from invoices where vehicle_id=? order by coalesce(issue_date, created) desc", (i,)):
            tv.insert("", "end", values=(DOC_TITLE[r["kind"]], r["number"] or "(brouillon)", fmt(r["issue_date"] or r["created"]), r["km"] or "", eur(r["total_ttc"]), self.state_text(r)[0]))

    # ================= Clients =================
    def build_customers(self):
        def rows(q):
            return [(c["id"], (c["name"], "Entreprise" if c["is_company"] else "Particulier", c["siren"], c["address"], c["zip"], c["city"], c["phone"], c["email"]), "")
                    for c in con.execute("select * from customers order by name collate nocase") if not q or self.like(q, c["name"], c["siren"], c["city"], c["phone"], c["email"], c["zip"])]
        b = Browser(self.main, "Clients", [("n", "Nom", 240), ("t", "Type", 90), ("s", "SIREN", 100), ("a", "Adresse", 220), ("z", "CP", 60), ("v", "Ville", 150), ("p", "Téléphone", 110), ("e", "E-mail", 200)], rows,
                    hint="Saisissez une partie du nom, du SIREN, de la ville ou du téléphone.", on_open=self.edit_customer)
        return b, [("Ajouter un client", lambda: self.customer_form(None)), ("Modifier ce client", self.edit_customer), ("Supprimer ce client", self.del_customer)], None

    def edit_customer(self):
        i = self.cur("customers")
        if i: self.customer_form(i)

    def del_customer(self):
        i = self.cur("customers")
        if i and messagebox.askyesno("Supprimer", "Supprimer ce client ?", parent=self): self.run(customer_delete, i)

    # ================= Fournisseurs =================
    def build_suppliers(self):
        def rows(q):
            return [(s["id"], (s["name"], s["contact"], s["phone"], s["email"], s["zip"], s["city"]), "") for s in con.execute("select * from suppliers order by name collate nocase")
                    if not q or self.like(q, s["name"], s["contact"], s["city"], s["phone"], s["email"])]
        b = Browser(self.main, "Fournisseurs", [("n", "Nom", 240), ("c", "Contact", 160), ("p", "Téléphone", 110), ("e", "E-mail", 220), ("z", "CP", 60), ("v", "Ville", 150)], rows, on_open=self.edit_supplier)
        return b, [("Ajouter un fournisseur", lambda: self.supplier_form(None)), ("Modifier ce fournisseur", self.edit_supplier), ("Supprimer ce fournisseur", self.del_supplier)], None

    def supplier_form(self, sid, initial=""):
        s = con.execute("select * from suppliers where id=?", (sid,)).fetchone() if sid else None
        g = lambda k: (s[k] if s else "")
        d = ask(self, "Fournisseur", [("name", "Nom *", g("name") if sid else initial), ("contact", "Contact", g("contact")), ("phone", "Téléphone", g("phone")), ("email", "E-mail", g("email")), ("address", "Adresse", g("address")),
                                      ("zip", "Code postal", g("zip")), ("city", "Ville", g("city")), ("notes", "Notes", g("notes"))], lambda d: None if d["name"] else "Le nom est obligatoire.")
        if d:
            try:new=supplier_save(con,sid,d)
            except (ValueError,sqlite3.Error) as e:messagebox.showerror("Fournisseur",str(e),parent=self);return None
            self.refresh();return new

    def edit_supplier(self):
        i = self.cur("suppliers")
        if i: self.supplier_form(i)

    def del_supplier(self):
        i = self.cur("suppliers")
        if i and messagebox.askyesno("Supprimer", "Supprimer ce fournisseur ?", parent=self): self.run(supplier_delete, i)

    # ================= Articles (stock.db) =================
    def build_parts(self):
        def rows(q):
            out = []
            for p in con.execute("select * from parts order by ref collate nocase"):
                if q and not self.like(q, p["ref"], p["name"], p["family"], p["loc"], p["sup"]): continue
                out.append((p["ref"], (p["ref"], p["name"], p["family"], p["loc"], p["sup"], p["qty"], p["unit"], eur(p["buy_cents"] or 0), eur(p["sale_cents"] or 0), p["min"]),
                            "ko" if p["qty"] <= 0 else "wa" if p["qty"] <= p["min"] else ""))
            return out
        b = Browser(self.main, "Articles", [("r", "Référence", 130), ("n", "Désignation", 300), ("f", "Famille", 120), ("l", "Emplacement", 110), ("s", "Fournisseur", 130), ("q", "Stock", 60), ("u", "Unité", 60),
                                            ("a", "Prix achat HT", 90), ("v", "Prix vente HT", 90), ("m", "Seuil", 50)], rows,
                    hint="Les articles sont ceux de la base de stock (stock.db). Rouge : rupture ; orange : stock bas.", on_open=self.edit_part)
        return b, [("Ajouter un article", lambda: self.part_form(None)), ("Modifier cet article", self.edit_part), ("Supprimer cet article", self.del_part), ("Saisir un BL (multi-articles)", lambda:self.quick_bl(b.selected() or "")), ("Entrée sans BL", self.stock_entry),
                   ("Sortir des pièces", lambda:self.quick_out(b.selected() or "")), ("Historique des mouvements",lambda:self.show("history")),("Exporter en Excel",lambda:save_xlsx(self,f"stock_{today()}.xlsx",[("Stock",rows_stock())])), ("Familles, emplacements, unités…", lambda: ListsDialog(self))], None

    def part_form(self, ref, initial=None, receipt=True):
        p = con.execute("select * from parts where ref=?", (ref,)).fetchone() if ref else None
        initial=initial or {}
        g = lambda k, d="": (p[k] if p and p[k] is not None else initial.get(k,d)); L = lists_all(con); price = lambda k: f"{(g(k, 0) or 0) / 100:.2f}".replace(".", ",") if p else initial.get("buy" if k=="buy_cents" else "sale","")
        def chk(d):
            if not d["name"] or (not p and not d["ref"]): return "La référence et la désignation sont obligatoires."
            if not p and con.execute("select 1 from parts where ref=?", (d["ref"],)).fetchone(): return "Cette référence existe déjà."
            for k in ("sale", "buy"):
                if d[k]:
                    try: dec(d[k], "Prix")
                    except ValueError as e: return str(e)
            if num(d["min"] or 0, None) is None or (not p and receipt and (num(d["qty"] or 0, None) is None or not parse_date(d["date"]))): return "Seuil, quantité ou date invalide."
        f = [("ref", "Référence *", g("ref"))] if not p else []
        f += [("name", "Désignation *", g("name")), ("family", "Famille", g("family"), "list", "family"), ("loc", "Emplacement", g("loc"), "list", "location"), ("unit", "Unité", g("unit", "pièces"), "list", "unit"),
              ("sup", "Fournisseur", g("sup"), "list", "supplier"), ("buy", "Prix d’achat HT (€)", price("buy_cents")), ("sale", "Prix de vente HT (€)", price("sale_cents")), ("min", "Seuil d’alerte", g("min", 0))]
        if not p and receipt: f += [("qty", "Quantité reçue (0 = aucune)", 0), ("bl", "N° de BL (vide = sans BL)", ""), ("date", "Date de réception", fmt(today()))]
        d = ask(self, "Article", f, chk)
        if not d: return
        if p: return ref if self.run(part_update,ref,d) else None
        return d["ref"] if self.run(part_create,{**d,"date":parse_date(d.get("date",fmt(today())))}) else None

    def edit_part(self):
        i = self.cur("parts")
        if i: self.part_form(i)

    def del_part(self):
        i = self.cur("parts")
        if i and messagebox.askyesno("Supprimer", f"Supprimer {i} ? L’historique des mouvements est conservé.", parent=self):
            con.execute("delete from parts where ref=?", (i,)); con.commit(); self.refresh()

    def quick_bl(self,ref=""): QuickStock(self,True,ref)
    def quick_out(self,ref=""): QuickStock(self,False,ref)
    def quick_bl_history(self): BLHistory(self)

    def stock_entry(self):
        i = self.cur("parts")
        if not i: return
        p = part_get(con, i)
        d = ask(self, f"Entrée de stock – {i} {p['name']}", [("qty", "Quantité reçue *", ""), ("bl", "N° de BL (vide = sans BL)", ""), ("date", "Date", fmt(today())), ("sup", "Fournisseur", p["sup"], "list", "supplier")],
                lambda d: "Quantité invalide." if not (num(d["qty"], None) or 0) > 0 else None if parse_date(d["date"]) else "Date invalide.")
        if d: self.run(stock_in, i, num(d["qty"]), d["bl"], parse_date(d["date"]), d["sup"])

    def stock_exit(self):
        i = self.cur("parts")
        if not i: return
        p = part_get(con, i)
        def chk(d):
            q = num(d["qty"], None)
            if not q or q <= 0: return "Quantité invalide."
            if q > p["qty"]: return f"Stock insuffisant : il reste {p['qty']}."
            if not d["note"] and not d["plate"]: return "Indiquez une immatriculation ou un motif."
            return None if parse_date(d["date"]) else "Date invalide."
        d = ask(self, f"Sortie de stock – {i} {p['name']}", [("qty", "Quantité sortie *", ""), ("plate","Véhicule","","combo",[""]+[v[0] for v in con.execute("select plate from cust_vehicles where active=1 order by plate")]), ("note", "Motif / n° OR", ""), ("date", "Date", fmt(today()))], chk)
        if d: self.run(stock_out, i, num(d["qty"]), d["plate"], d["note"], parse_date(d["date"]))

    # ================= Main d'oeuvre =================
    def build_labor(self):
        def rows(q):
            rates = rates_get(con); out = []
            for r in con.execute("select * from labor order by label collate nocase"):
                if q and not self.like(q, r["ref"], r["label"], r["rate_code"]): continue
                out.append((r["id"], (r["ref"], r["label"], f"{r['rate_code']} – {rates.get(r['rate_code'],{}).get('label',r['rate_code'])}"+(" (perso.)" if r["hourly_cents"] is not None else ""), eur(labor_rate(con,r,rates)), qfmt(r["hours"]), eur(labor_price(con, r, rates))), ""))
            return out
        hint = lambda: "   ".join(f"{k} : {eur(v['cents'])}/h" for k, v in rates_get(con).items())
        b = Browser(self.main, "Main d'oeuvre", [("r", "Réf.", 90), ("l", "Opération", 360), ("t", "Taux", 175), ("hourly", "Tarif HT / h", 105), ("h", "Temps (h)", 80), ("p", "Prix HT", 100)], rows, hint=hint, on_open=self.edit_labor)
        ttk.Button(b.bottom,text="Modifier les tarifs horaires",style="Accent.TButton",command=self.edit_rates).pack(side="left",padx=5)
        ttk.Button(b.bottom,text="Modifier l’opération",command=self.edit_labor).pack(side="left",padx=5)
        ttk.Button(b.bottom,text="+ Ajouter une opération",command=lambda:self.labor_form(None)).pack(side="left",padx=5)
        return b, [("Ajouter une opération", lambda: self.labor_form(None)), ("Modifier cette opération", self.edit_labor), ("Supprimer cette opération", self.del_labor),
                   ("Modifier les taux horaires", self.edit_rates)], None

    def edit_rates(self):
        r = rates_get(con); f = []
        for k in RATE_CODES: f += [(k + "_l", f"{k} – libellé", r[k]["label"]), (k + "_p", f"{k} – taux horaire HT (€)", f"{r[k]['cents'] / 100:.2f}".replace(".", ","))]
        def chk(d):
            try:
                for k in RATE_CODES:
                    r=dec(d[k+"_p"],f"Taux {k}")
                    if not r.is_finite() or r<0 or r>1000000:return f"Taux {k} invalide."
            except ValueError as e: return str(e)
        d = ask(self, "Taux horaires de main d'œuvre", f, chk)
        if d: self.run(rates_set, {k: (d[k + "_l"], d[k + "_p"]) for k in RATE_CODES})

    def labor_form(self, lid):
        r = con.execute("select * from labor where id=?", (lid,)).fetchone() if lid else None; rates = rates_get(con)
        lbl = {k: f"{k} – {v['label']} ({eur(v['cents'])}/h)" for k, v in rates.items()}
        def chk(d):
            try:
                if not d["label"]: return "La désignation est obligatoire."
                h=dec(d["hours"],"Temps")
                if not h.is_finite() or h<=0:return "Le temps doit être positif."
                if d["hourly"]:
                    rate=dec(d["hourly"],"Tarif horaire")
                    if not rate.is_finite() or rate<0 or rate>1000000:return "Tarif horaire invalide."
            except ValueError as e: return str(e)
        d = ask(self, "Opération de main d'œuvre", [("ref", "Référence", r["ref"] if r else ""), ("label", "Désignation *", r["label"] if r else ""),
                                                   ("rate", "Taux", lbl.get(r["rate_code"],lbl["T1"]) if r else lbl["T1"], "choice", list(lbl.values())), ("hours", "Temps (heures)", qfmt(r["hours"]) if r else "1"),
                                                    ("hourly","Tarif HT/h personnalisé (vide = taux sélectionné)",eur(r["hourly_cents"],False) if r and r["hourly_cents"] is not None else "")], chk)
        if d:
            try:new=labor_save(con,lid,{**d,"rate_code":d["rate"][:2]})
            except (ValueError,sqlite3.Error) as e:messagebox.showerror("Main d’œuvre",str(e),parent=self);return None
            self.refresh();return new

    def edit_labor(self):
        i = self.cur("labor")
        if i: self.labor_form(i)

    def del_labor(self):
        i = self.cur("labor")
        if i and messagebox.askyesno("Supprimer", "Supprimer cette opération du catalogue ?", parent=self): self.run(labor_delete, i)

    # ================= Documents : devis, OR, factures, avoirs =================
    def state_text(self, i):
        """(texte d'état, étiquette de couleur) d'un document."""
        if i["kind"] in ("devis", "or"): return (i["doc_state"] or "En cours"), ("ok" if i["doc_state"] else "")
        late = i["status"] == "issued" and i["kind"] == "facture" and i["due_date"] and i["due_date"] < today()
        soon = i["status"] == "issued" and i["kind"] == "facture" and i["due_date"] and i["due_date"] <= (date.today() + timedelta(days=7)).isoformat()
        return ("En retard" if late else INV_STATUS[i["status"]]), ("ko" if late else "wa" if soon else "ok" if i["status"] == "paid" else "")

    def doc_rows(self, kinds, q):
        out = []; flt = self.inv_filter.get() if "facture" in kinds else "Toutes"
        for i in con.execute("select i.*, v.plate as plate, c.name as cname from invoices i left join cust_vehicles v on v.id=i.vehicle_id left join customers c on c.id=i.customer_id "
                             "where i.kind in (%s) order by case when i.number is null then 0 else 1 end, coalesce(i.issue_date, i.created) desc, i.id desc" % ",".join("'%s'" % k for k in kinds)):
            name = json.loads(i["customer_json"])["name"] if i["customer_json"] else (i["cname"] or "—"); st, tag = self.state_text(i)
            if flt == "Brouillons" and i["status"] != "draft" or flt == "À encaisser" and not (i["status"] == "issued" and i["kind"] == "facture") or flt == "En retard" and st != "En retard" or flt == "Payées" and i["status"] != "paid": continue
            if q and not self.like(q, i["number"], name, i["plate"]): continue
            out.append((i["id"], (i["number"] or "(brouillon)", fmt(i["issue_date"] or i["created"]), name, i["plate"] or "", eur(i["total_ht"]), eur(i["total_ttc"]), fmt(i["due_date"]), st), tag))
        return out

    def doc_browser(self, title, kinds, on_open):
        return Browser(self.main, title, [("n", "Numéro", 120), ("d", "Date", 85), ("c", "Client", 260), ("v", "Véhicule", 110), ("h", "Total HT", 100), ("t", "Total TTC", 100), ("e", "Échéance", 90), ("s", "État", 130)],
                       lambda q: self.doc_rows(kinds, q), hint="Saisissez le numéro, le nom du client ou l’immatriculation.", on_open=on_open)

    def build_quotes(self):
        return self.doc_browser("Devis", ("devis",), lambda: self.doc_edit("quotes")), [("Nouveau devis", lambda: self.new_doc("devis")), ("Modifier ce devis", lambda: self.doc_edit("quotes")),
                ("Transformer en ordre de réparation", lambda: self.doc_to("quotes", "or")), ("Transformer en facture", lambda: self.doc_to("quotes", "facture")),
                ("Imprimer / PDF", lambda: self.doc_pdf("quotes")), ("Supprimer ce devis", lambda: self.doc_del("quotes"))], None

    def build_repairs(self):
        return self.doc_browser("Ordre de réparation", ("or",), lambda: self.doc_edit("repairs")), [("Nouvel ordre de réparation", lambda: self.new_doc("or")), ("Modifier cet OR", lambda: self.doc_edit("repairs")),
                ("Facturer cet OR", lambda: self.doc_to("repairs", "facture")), ("Imprimer / PDF", lambda: self.doc_pdf("repairs")), ("Supprimer cet OR", lambda: self.doc_del("repairs"))], None

    def build_invoices(self):
        def extras(p):
            for t in ("Toutes", "Brouillons", "À encaisser", "En retard", "Payées"):
                tk.Radiobutton(p, text=t, variable=self.inv_filter, value=t, bg=SIDE_BG, anchor="w", command=self.refresh).pack(fill="x", padx=10)
        return self.doc_browser("Factures", ("facture",), lambda: self.doc_open("invoices")), [("Nouvelle facture", lambda: self.new_doc("facture")), ("Modifier le brouillon", lambda: self.doc_edit("invoices")),
                ("Émettre (numéroter)", lambda: self.doc_issue("invoices")), ("Imprimer / PDF", lambda: self.doc_pdf("invoices")), ("Marquer payée", lambda: self.doc_pay("invoices")),
                ("Créer un avoir", lambda: self.doc_credit("invoices")), ("Supprimer le brouillon", lambda: self.doc_del("invoices")),
                ("Exporter en Excel", lambda: save_xlsx(self, f"factures_{today()}.xlsx", [("Factures", rows_invoices())]))], extras

    def build_credits(self):
        return self.doc_browser("Avoirs", ("avoir",), lambda: self.doc_open("credits")), [("Modifier le brouillon", lambda: self.doc_edit("credits")), ("Émettre (numéroter)", lambda: self.doc_issue("credits")),
                ("Imprimer / PDF", lambda: self.doc_pdf("credits")), ("Supprimer le brouillon", lambda: self.doc_del("credits"))], None

    def new_doc(self, kind, preset=None):
        if kind == "facture" and company_missing(company_get(con)) and messagebox.askyesno("Mon entreprise", "Les informations de votre entreprise sont incomplètes (obligatoires sur la facture).\nLes saisir maintenant ?", parent=self): self.edit_company()
        DocEditor(self, None, kind, preset); self.show({"devis": "quotes", "or": "repairs", "facture": "invoices"}[kind]) if self.current in ("vehicles",) else self.refresh()

    def doc(self, key):
        i = self.cur(key)
        return con.execute("select * from invoices where id=?", (i,)).fetchone() if i else None

    def doc_edit(self, key):
        d = self.doc(key)
        if not d: return
        if d["status"] != "draft": return messagebox.showinfo("Document", "Une facture émise n’est plus modifiable : créez un avoir pour la corriger.", parent=self)
        if d["doc_state"]: return messagebox.showinfo("Document", f"Ce document est déjà « {d['doc_state']} » : il n’est plus modifiable.", parent=self)
        DocEditor(self, d["id"]); self.refresh()

    def doc_open(self, key):
        d = self.doc(key)
        if d: self.doc_edit(key) if d["status"] == "draft" else self.doc_pdf(key)

    def doc_del(self, key):
        d = self.doc(key)
        if d and messagebox.askyesno("Supprimer", "Supprimer ce document ?", parent=self): self.run(invoice_delete, d["id"])

    def doc_to(self, key, to):
        d = self.doc(key)
        if not d: return
        if not messagebox.askyesno("Transformer", f"Créer {'un ordre de réparation' if to == 'or' else 'une facture (brouillon)'} à partir de {d['number']} ?", parent=self): return
        try: new = doc_convert(con, d["id"], to)
        except (ValueError, sqlite3.IntegrityError) as e: return messagebox.showerror("Transformer", str(e), parent=self)
        self.refresh(); DocEditor(self, new); self.show("repairs" if to == "or" else "invoices")

    def doc_pdf(self, key):
        d = self.doc(key)
        if not d: return
        try: open_file(invoice_pdf(con, d["id"]))
        except Exception as e: messagebox.showerror("PDF", str(e), parent=self)

    def doc_issue(self, key):
        d = self.doc(key)
        if not d: return
        if d["status"] != "draft": return messagebox.showinfo("Document", "Ce document est déjà émis.", parent=self)
        ls = invoice_lines(con, d["id"]); stock = d["kind"] == "facture" and any(l["kind"] == "piece" and l["ref"] and con.execute("select 1 from parts where ref=?", (l["ref"],)).fetchone() for l in ls)
        f = [("date", "Date d’émission (JJ/MM/AAAA)", fmt(today()))] + ([("stock", "Sortir du stock les pièces facturées", True, "check")] if stock else []) + [("ok", "Je confirme : numéro définitif, plus de modification possible", False, "check")]
        r = ask(self, "Émettre", f, lambda x: "Date invalide (JJ/MM/AAAA)." if not parse_date(x["date"]) else None if x["ok"] else "Cochez la confirmation.")
        if not r: return
        try: number = invoice_issue(con, d["id"], parse_date(r["date"]), r.get("stock", False))
        except (ValueError, sqlite3.IntegrityError) as e: return messagebox.showerror("Émission impossible", str(e), parent=self)
        self.refresh()
        try: p = invoice_pdf(con, d["id"]); messagebox.showinfo("Émission", f"{number} émise.\nPDF archivé :\n{p}", parent=self); open_file(p)
        except Exception as e: messagebox.showwarning("Émission", f"{number} est émise, mais le PDF n’a pas pu être créé :\n{e}\nUtilisez « Imprimer / PDF » pour le recréer.", parent=self)

    def doc_pay(self, key):
        d = self.doc(key)
        if not d: return
        r = ask(self, "Paiement reçu", [("date", "Date du paiement (JJ/MM/AAAA)", fmt(today()))], lambda x: None if parse_date(x["date"]) else "Date invalide.")
        if r: self.run(invoice_paid, d["id"], parse_date(r["date"]))

    def doc_credit(self, key):
        d = self.doc(key)
        if d and messagebox.askyesno("Avoir", f"Créer un brouillon d’avoir annulant la facture {d['number']} ?\nVous pourrez ajuster les lignes avant de l’émettre.", parent=self):
            try: new = credit_note_create(con, d["id"])
            except (ValueError, sqlite3.IntegrityError) as e: return messagebox.showerror("Avoir", str(e), parent=self)
            self.refresh(); DocEditor(self, new); self.show("credits")

    def to_collect(self):
        self.inv_filter.set("À encaisser"); self.show("invoices"); self.refresh()

    # ================= Modules livrés ensuite =================
    def soon(self, title, lines):
        return Placeholder(self.main, title, lines), [], None

    def build_packages(self): return PackagesPage(self.main,self),[],None
    def build_orders(self): return PurchasePage(self.main,self),[],None
    def build_towing(self): return TowingPage(self.main,self),[],None
    def build_home(self): return Dashboard(self.main,self), [], None
    def build_fleet(self): return LegacyPanel(self.main,self,"fleet"), [], None
    def build_tools(self): return LegacyPanel(self.main,self,"tools"), [], None
    def build_history(self): return LegacyPanel(self.main,self,"hist"), [], None
    def build_settings(self): return LegacyPanel(self.main,self,"settings"), [("Apparence : thème et logo",lambda:ap.settings(self)),("Identité et adresse du site",self.edit_site),("Nom commercial",self.edit_garage_name),("Données de l’entreprise",self.edit_company),("Mécaniciens",lambda:self.show("mechanics")),("Taux horaires",self.edit_rates),("Tester le FTP",lambda:self.views["settings"][0].test_saved_ftp())], None
    def build_agenda(self): return AgendaView(self.main,self), [("Nouveau rendez-vous",lambda:self.appointment_form(None)),("Rappel chauffeur",lambda:self.appointment_form(None,kind="Rappel chauffeur"))], None

    def show_selected(self,key,i):
        self.show(key); view=self.views[key][0]
        if view.tv.exists(str(i)): view.tv.selection_set(str(i)); view.tv.see(str(i))

    def build_mechanics(self):
        def rows(q):
            return [(m["id"],(m["name"],m["speciality"],m["phone"],"Actif" if m["active"] else "Inactif",m["notes"]),"ok" if m["active"] else "wa")
                for m in con.execute("select * from mechanics order by active desc,name") if not q or self.like(q,m["name"],m["speciality"],m["phone"])]
        b=Browser(self.main,"Mécaniciens",[("name","Nom",200),("spec","Spécialité",200),("phone","Téléphone",140),("status","État",90),("notes","Notes",220)],rows,on_open=self.edit_mechanic)
        return b,[("Ajouter un mécanicien",lambda:self.mechanic_form(None)),("Modifier",self.edit_mechanic),("Désactiver",self.deactivate_mechanic)],None

    def mechanic_form(self,mid):
        m=con.execute("select * from mechanics where id=?",(mid,)).fetchone() if mid else None
        g=lambda k,d="":m[k] if m else d
        d=ask(self,"Mécanicien",[("name","Nom *",g("name")),("speciality","Spécialité",g("speciality")),("phone","Téléphone",g("phone")),("notes","Notes",g("notes"),"textarea"),("active","Actif",bool(g("active",1)),"check")],lambda d:None if d["name"] else "Le nom est obligatoire.")
        if d:
            try:new=mechanic_save(con,mid,d)
            except (ValueError,sqlite3.Error) as e:messagebox.showerror("Mécanicien",str(e),parent=self);return None
            self.refresh();return new

    def edit_mechanic(self):
        mid=self.cur("mechanics")
        if mid: self.mechanic_form(mid)

    def deactivate_mechanic(self):
        mid=self.cur("mechanics")
        if mid and messagebox.askyesno("Mécanicien","Désactiver ce mécanicien ? Les rendez-vous existants restent associés.",parent=self):
            self.run(lambda c:(c.execute("update mechanics set active=0 where id=?",(mid,)),c.commit()))

    def build_drivers(self):
        def rows(q):
            return [(d["id"],(d["name"],d["phone"],"Actif" if d["active"] else "Inactif",d["notes"]),"ok" if d["active"] else "wa")
                for d in con.execute("select * from drivers order by active desc,name collate nocase") if not q or self.like(q,d["name"],d["phone"],d["notes"])]
        b=Browser(self.main,"Chauffeurs",[("name","Nom",230),("phone","Téléphone",160),("active","État",100),("notes","Notes",300)],rows,on_open=self.edit_driver)
        return b,[("Ajouter un chauffeur",lambda:self.driver_form(None)),("Modifier ce chauffeur",self.edit_driver),("Désactiver",self.deactivate_driver)],None

    def driver_form(self,did=None,initial=""):
        r=con.execute("select * from drivers where id=?",(did,)).fetchone() if did else None
        g=lambda k,d="":r[k] if r else d
        d=ask(self,"Chauffeur",[("name","Nom *",g("name",initial)),("phone","Téléphone",g("phone")),("notes","Notes",g("notes"),"textarea"),("active","Actif",bool(g("active",1)),"check")],lambda d:None if d["name"] else "Le nom est obligatoire.")
        if not d:return None
        try:new=directory.driver_save(con,did,d)
        except (ValueError,sqlite3.Error) as e:messagebox.showerror("Chauffeur",str(e),parent=self);return None
        self.refresh();return new

    def edit_driver(self):
        i=self.cur("drivers")
        if i:self.driver_form(i)

    def deactivate_driver(self):
        i=self.cur("drivers")
        if i and messagebox.askyesno("Chauffeur","Désactiver ce chauffeur ? Les fiches historiques sont conservées.",parent=self):
            self.run(lambda c:(c.execute("update drivers set active=0 where id=?",(i,)),c.commit()))

    def appointment_form(self,aid=None,day=None,kind="Rendez-vous",vehicle_id=None):
        if not core.site_agenda_key():
            messagebox.showinfo("Agenda","Configurez d’abord l’identité de votre atelier.",parent=self); return
        a=con.execute("select * from appointments where id=? and site_key=?",(aid,core.site_agenda_key())).fetchone() if aid else None
        if aid and not a: return
        g=lambda k,d="":(a[k] if a[k] is not None else d) if a else d
        cm=entity_map("customer")
        vm=entity_map("vehicle",g("vehicle_id",vehicle_id))
        mm=entity_map("mechanic",g("mechanic_id"))
        def owner_of(vid):
            r=con.execute("select owner_id from cust_vehicles where id=?",(vid,)).fetchone() if vid else None
            return r[0] if r else None
        lab=lambda mapping,i:next((k for k,v in mapping.items() if v==i),"")
        selected_vid=g("vehicle_id",vehicle_id)
        def change(key,vs):
            if key=="vehicle":
                owner=owner_of(vm.get(vs["vehicle"].get()))
                if owner: vs["customer"].set(lab(cm,owner))
                row=con.execute("select driver from cust_vehicles where id=?",(vm.get(vs["vehicle"].get()),)).fetchone()
                if row and row[0] and not vs["caller"].get():vs["caller"].set(row[0])
        def check(d):
            day_iso=parse_date(d["day"])
            if not day_iso: return "Date invalide."
            if not d["title"]: return "Le motif est obligatoire."
            try:
                begin,end=("00:00","23:59") if d["all_day"] else tuple(datetime.strptime(d[k],"%H:%M").strftime("%H:%M") for k in ("start_time","end_time"))
            except ValueError: return "Heure invalide (HH:MM)."
            if begin>=end: return "La fin doit être après le début."
            owner=owner_of(vm.get(d["vehicle"]))
            if owner and cm.get(d["customer"]) not in (owner,None): return "Ce client ne correspond pas au véhicule."
            mid=mm.get(d["mechanic"])
            if mid and d["kind"]=="Rendez-vous" and d["status"] not in ("Terminé","Annulé"):
                a2=con.execute("select title,start_time,end_time from appointments where site_key=? and day=? and mechanic_id=? and id<>? and kind='Rendez-vous' and status not in ('Terminé','Annulé') and start_time<? and end_time>? limit 1",(core.site_agenda_key(),day_iso,mid,aid or -1,end,begin)).fetchone()
                if a2: return f"Ce mécanicien a déjà un rendez-vous de {a2['start_time']} à {a2['end_time']} : {a2['title']}."
        d=ask(self,"Rendez-vous / rappel chauffeur",[
            ("kind","Type",g("kind",kind),"choice",list(AGENDA_KINDS)),("day","Date (JJ/MM/AAAA)",fmt(g("day",(day or date.today()).isoformat()))),
            ("all_day","Toute la journée",bool((g("start_time"),g("end_time"))==("00:00","23:59") if a else kind!="Rendez-vous"),"check"),
            ("start_time","Début (HH:MM)",g("start_time","08:00")),("end_time","Fin (HH:MM)",g("end_time","08:30")),
            ("title","Motif / problème signalé *",g("title")),("vehicle","Véhicule",lab(vm,selected_vid),"entity",vm,"vehicle","customer"),
            ("customer","Client",lab(cm,g("customer_id",owner_of(selected_vid))),"entity",cm,"customer"),
            ("caller","Nom du chauffeur / contact",g("caller")),("mechanic","Mécanicien",lab(mm,g("mechanic_id")),"entity",mm,"mechanic"),
            ("status","État",g("status","Prévu"),"choice",list(AGENDA_STATUS)),("notes","Détails de l’appel / travail à faire",g("notes"),"textarea")],
            check,change)
        if not d: return
        if d["all_day"]: d["start_time"],d["end_time"]="00:00","23:59"
        try:
            new=appointment_save(con,aid,{**d,"vehicle_id":vm[d["vehicle"]],"customer_id":cm[d["customer"]],"mechanic_id":mm[d["mechanic"]]})
        except (ValueError,sqlite3.Error) as e:
            messagebox.showerror("Agenda",str(e),parent=self); return
        self.refresh()
        if self.current=="agenda":
            view=self.views["agenda"][0]; view.day=date.fromisoformat(parse_date(d["day"])); view.refresh()
            if view.tv.exists(str(new)): view.tv.selection_set(str(new)); view.tv.see(str(new))

    def build_planning(self): return AgendaView(self.main,self), [("Nouveau rendez-vous",lambda:self.appointment_form(None))], None
    def build_loans(self): return LoansPage(self.main,self),[],None
    def build_treasury(self): return TreasuryPage(self.main,self),[],None
    def build_stats(self): return FinancePage(self.main,self),[],None
    def build_accounting(self): return FinancePage(self.main,self,accounting=True),[],None
    def build_privacy(self): return PrivacyPage(self.main,self),[],None


def main():
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_ID)
    except Exception:
        pass
    try: initialize_database(con)
    except Exception as e:
        root=tk.Tk(); root.withdraw(); messagebox.showerror("Initialisation de la base",str(e),parent=root); root.destroy(); return
    if get_setting(con, "server_on", "1") == "1": server_start(num(get_setting(con, "port", "8765"), 8765) or 8765)
    GarageApp(minimized="--startup" in sys.argv).mainloop()


if __name__ == "__main__":
    main()
