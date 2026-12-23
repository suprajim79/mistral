# -*- coding: utf-8 -*-
"""Pages intégrées à la fenêtre Garage : accueil, agenda, ancien parc/atelier/stock."""
import tkinter as tk
from tkinter import ttk, messagebox
from datetime import date, timedelta
import calendar,os,json,tempfile
import stock_parc as s
import appearance as ap

BG = "#ffffff"
BLUE = "#3a76c4"
DARK = "#1d2f4d"
MONTHS = ["janvier","février","mars","avril","mai","juin","juillet","août","septembre","octobre","novembre","décembre"]
DAYS = ["Lun.","Mar.","Mer.","Jeu.","Ven.","Sam.","Dim."]


def install_wheel(root):
    """Route chaque cran vers le conteneur sous le pointeur, y compris les boutons du menu."""
    tag="AirvaultWheel"
    def mapped(e):
        w=e.widget
        try:
            tags=w.bindtags()
            if tag not in tags:w.bindtags((tag,)+tags)
        except (tk.TclError,AttributeError):pass
    def wheel(e):
        try:
            x,y=root.winfo_pointerxy()
            # Les coordonnées de l'événement sont plus fiables pour une molette
            # physique; la position courante sert de recours.
            ex,ey=getattr(e,"x_root",None),getattr(e,"y_root",None)
            if isinstance(ex,int) and isinstance(ey,int) and ex>=0 and ey>=0:x,y=ex,ey
            w=root.winfo_containing(x,y) or e.widget
            n=-1 if getattr(e,"num",0)==4 or getattr(e,"delta",0)>0 else 1
            delta=getattr(e,"delta",0)
            if abs(delta)>=120:n*=max(1,abs(delta)//120)
            shift=bool(getattr(e,"state",0)&1)
            while w is not None:
                if isinstance(w,s.ScrollFrame):
                    w.canvas.yview_scroll(n*3,"units");return "break"
                if isinstance(w,tk.Canvas) and isinstance(w.master,s.ScrollFrame):
                    w.yview_scroll(n*3,"units");return "break"
                if isinstance(w,(ttk.Treeview,tk.Listbox,tk.Text,tk.Canvas)):
                    axis="x" if shift and hasattr(w,"xview_scroll") else "y"
                    bounds=getattr(w,axis+"view")()
                    if (n<0 and bounds[0]>0) or (n>0 and bounds[1]<1):
                        getattr(w,axis+"view_scroll")(n*3,"units");return "break"
                w=getattr(w,"master",None)
        except (tk.TclError,AttributeError,TypeError):pass
    root.bind_all("<Map>",mapped,add="+")
    for event in ("<MouseWheel>","<Button-4>","<Button-5>"):
        root.bind_class(tag,event,wheel)
        root.bind_all(event,wheel,add="+")


class PageHost(ttk.Frame):
    """Conteneur compatible avec les constructeurs d'onglets V9, sans nouvelle fenêtre."""
    def add(self,child,**kwargs): child.pack(fill="both",expand=True)


class LegacyPanel(ttk.Frame):
    """Les actions éprouvées de l'ancien écran sont hébergées dans Garage."""
    def __init__(self,parent,app,kind):
        super().__init__(parent); self.app=app; self.kind=kind
        self.nb=PageHost(self); self.nb.pack(fill="both",expand=True,padx=5,pady=5)
        getattr(self,"build_"+kind)()
    def refresh(self):
        fn=getattr(self,"refresh_"+self.kind,None)
        if fn: fn()
        elif self.kind=="settings": self.update_srv()
        self.app.update_identity()
    def add_veh(self): self.app.vehicle_form(None); self.refresh()
    def edit_veh(self):
        v=self.veh()
        if v: self.app.vehicle_form(v["id"]); self.refresh()
    def del_veh(self):
        v=self.veh()
        if v and messagebox.askyesno("Archiver",f"Archiver {v['plate']} ? Les entretiens, factures et rendez-vous seront conservés.",parent=self):
            self.run(s.veh_delete,v["id"])
    def select_vehicle(self,vid):
        self.refresh()
        if self.tv_veh.exists(str(vid)):
            self.tv_veh.selection_set(str(vid)); self.tv_veh.see(str(vid)); self.refresh_tasks()
    def restore(self):
        s.App.restore(self)
        self.app.update_identity()
    def run(self,fn,*args):
        return s.App.run(self,fn,*args)

# Réutilisation des modules stock V9 avec leurs formulaires et exports existants.
for _name in (
    "build_fleet","refresh_fleet","refresh_tasks","veh","task_fields","add_task","task","edit_task","done_task","del_task",
    "build_tools","refresh_tools","refresh_docs","tool_fields","tool","add_tool","edit_tool","del_tool","add_doc","doc","open_doc","del_doc",
    "build_hist","refresh_hist","del_move","build_settings","toggle_startup","port","update_srv","toggle_server","ftp_settings",
    "allow_firewall","apply_port","new_token","test_saved_ftp","merge_files","export_json","backup","import_json","sel","open_dir"):
    setattr(LegacyPanel,_name,getattr(s.App,_name))
LegacyPanel.task_check=staticmethod(s.App.task_check)
LegacyPanel.tool_check=staticmethod(s.App.tool_check)


def section(parent,title,action=None,command=None):
    f=ttk.LabelFrame(parent,text=title,padding=6)
    if action: ttk.Button(f,text=action,command=command).pack(anchor="e",pady=(0,4))
    return f


def calendar_grid(parent,app,day,weeks,by,choose,selected=None,compact=True):
    """Calendrier mensuel ou hebdomadaire ; contenu réel, couleurs selon le statut."""
    for child in parent.winfo_children():child.destroy()
    for r in range(1,8):parent.rowconfigure(r,weight=0,uniform="")
    for col,name in enumerate(DAYS):
        parent.columnconfigure(col,weight=1,uniform="week")
        ttk.Label(parent,text=name,anchor="center",font=("Segoe UI",9,"bold")).grid(row=0,column=col,sticky="ew",pady=2)
    for row,week in enumerate(weeks,1):
        parent.rowconfigure(row,weight=1,uniform="calendar-week")
        for col,dt in enumerate(week):
            aa=[x for x in by.get(dt.isoformat(),[]) if x["status"] not in ("Terminé","Annulé")]
            reminders=sum(x["kind"]=="Rappel chauffeur" for x in aa)
            style=("MonthSelected" if dt==selected else "MonthOther" if dt.month!=day.month else
                   "MonthReminder" if reminders else "MonthToday" if dt==date.today() else "MonthEvent" if aa else "MonthDay")
            if compact:
                txt=str(dt.day)+(" ·"+str(len(aa)) if aa else "")
            else:
                preview=[]
                for x in aa[:2]:
                    prefix="•" if x["kind"]=="Rappel chauffeur" else (x["start_time"] if x["start_time"]!="00:00" else "J.")
                    title=x["title"] or ""
                    preview.append(prefix+" "+(title[:13]+"…" if len(title)>14 else title))
                if len(aa)>2:preview=preview[:1]+[f"+ {len(aa)-1} autres"]
                txt=str(dt.day)+("\n"+"\n".join(preview) if preview else "\n ")
            b=ttk.Button(parent,text=txt,style=("Compact"+style if compact else style)+".TButton",width=4 if compact else 9,command=lambda dt=dt:choose(dt))
            b.grid(row=row,column=col,sticky="nsew",padx=1,pady=1)

def month_rows(c,day,mechanic=None):
    weeks=calendar.Calendar(firstweekday=0).monthdatescalendar(day.year,day.month)
    by={}
    for a in s.appointment_rows(c,weeks[0][0].isoformat(),weeks[-1][-1].isoformat(),mechanic):
        by.setdefault(a["day"],[]).append(a)
    return weeks,by

LAYOUT=os.path.join(os.path.dirname(s.CONFIG),"home_layout.json")

def load_layout():
    try:
        with open(LAYOUT,encoding="utf-8") as f:raw=json.load(f)
        return [max(.15,min(.85,float(v))) for v in raw] if len(raw)==3 else [.48,.48,.56]
    except (OSError,ValueError,TypeError):return [.48,.48,.56]

def save_layout(values):
    os.makedirs(os.path.dirname(LAYOUT),exist_ok=True)
    fd,tmp=tempfile.mkstemp(dir=os.path.dirname(LAYOUT),suffix=".tmp")
    try:
        with os.fdopen(fd,"w",encoding="utf-8") as f:json.dump(values,f)
        os.replace(tmp,LAYOUT)
    finally:
        if os.path.exists(tmp):os.remove(tmp)

def splitter(parent,orient):
    pw=tk.PanedWindow(parent,orient=orient,sashwidth=9,showhandle=True,handlesize=7,handlepad=12,sashrelief="flat",bd=0,opaqueresize=True,bg="#dce3ed")
    pw._appearance_role="sash";return pw


class Dashboard(ttk.Frame):
    def __init__(self,parent,app):
        super().__init__(parent,padding=10); self.app=app
        body=ttk.Frame(self);body.pack(fill="both",expand=True)
        self.banner=tk.Canvas(body,height=97,highlightthickness=0,bd=0);self.banner._appearance_role="watermark";self.banner.pack(fill="x",pady=(0,8))
        self.banner.bind("<Configure>",lambda e:self.draw_banner())
        actions=ttk.Frame(body);actions.pack(fill="x",pady=(0,8))
        ttk.Button(actions,text="+ Saisir un BL",style="Accent.TButton",command=app.quick_bl).pack(side="left",padx=(0,7))
        ttk.Button(actions,text="Sortir des pièces",style="Accent.TButton",command=app.quick_out).pack(side="left",padx=(0,7))
        ttk.Button(actions,text="+ Rappel chauffeur",command=lambda:app.appointment_form(None,kind="Rappel chauffeur")).pack(side="left")
        ttk.Button(actions,text="Historique BL",command=app.quick_bl_history).pack(side="right")
        ttk.Button(actions,text="Réinitialiser les vues",command=self.reset_layout).pack(side="right",padx=5)
        cards=ttk.Frame(body); cards.pack(fill="x",pady=(0,8)); self.metrics=[]
        for i,label in enumerate(("Références à commander","Entretiens proches","Entretiens dépassés","RDV / rappels à traiter")):
            f=ttk.LabelFrame(cards,text=label,padding=8); f.grid(row=0,column=i,sticky="nsew",padx=3); cards.columnconfigure(i,weight=1)
            a=ttk.Label(f,text="0",font=("Segoe UI",23,"bold"),foreground=("#b42318" if i==2 else BLUE)); a.pack(anchor="w"); self.metrics.append(a)
        self.home_month=date.today().replace(day=1);self.home_day=None;self.priority_rows=[]
        self.hpan=splitter(body,tk.HORIZONTAL);self.hpan.pack(fill="both",expand=True)
        self.lpan=splitter(self.hpan,tk.VERTICAL);self.rpan=splitter(self.hpan,tk.VERTICAL)
        self.hpan.add(self.lpan,minsize=270,stretch="always");self.hpan.add(self.rpan,minsize=290,stretch="always")
        stock=section(self.lpan,"Stock — réapprovisionnement","Ouvrir les articles",lambda:app.show("parts"));self.lpan.add(stock,minsize=100,stretch="always")
        f,self.stock=s.make_tree(stock,[("ref","Référence",100),("name","Désignation",155),("qty","Stock",48),("min","Seuil",48),("supplier","Fournisseur",100)],height=3);f.pack(fill="both",expand=True)
        self.stock.bind("<Double-1>",lambda e:app.show_selected("parts",self.stock.selection()[0]) if self.stock.selection() else None)
        maint=section(self.lpan,"Entretiens — échéances","Ouvrir le parc",lambda:app.show("fleet"));self.lpan.add(maint,minsize=100,stretch="always")
        f,self.maint=s.make_tree(maint,[("plate","Véhicule",100),("label","Entretien",145),("remaining","Échéance",105),("next","Prochain",95),("state","État",72)],height=4);f.pack(fill="both",expand=True)
        self.maint.bind("<Double-1>",self.open_maintenance)
        month=ttk.LabelFrame(self.rpan,text="Agenda mensuel",padding=5);self.rpan.add(month,minsize=255,stretch="always")
        nav=ttk.Frame(month);nav.pack(fill="x")
        ttk.Button(nav,text="‹",width=3,command=lambda:self.month_step(-1)).pack(side="left")
        self.month_title=ttk.Label(nav,font=("Segoe UI",12,"bold"));self.month_title.pack(side="left",expand=True)
        ttk.Button(nav,text="›",width=3,command=lambda:self.month_step(1)).pack(side="right")
        legend=ttk.Frame(month);legend.pack(side="bottom",fill="x")
        ttk.Label(legend,text="· nombre de RDV | fond ambre : rappel",font=("Segoe UI",8)).pack(side="left")
        ttk.Button(legend,text="Ouvrir l’agenda",command=self.open_home_month).pack(side="right")
        self.monthbox=ttk.Frame(month);self.monthbox.pack(fill="both",expand=True,pady=2)
        agenda=ttk.LabelFrame(self.rpan,text="Rendez-vous / rappels",padding=5);self.rpan.add(agenda,minsize=120,stretch="always")
        nav=ttk.Frame(agenda);nav.pack(fill="x",pady=(0,4))
        self.agenda_title=ttk.Label(nav,text="Priorités",font=("Segoe UI",10,"bold"));self.agenda_title.pack(side="left")
        ttk.Button(nav,text="Priorités",command=self.show_priorities).pack(side="right")
        ttk.Button(nav,text="+ RDV",command=lambda:app.appointment_form(None,day=self.home_day or date.today())).pack(side="right",padx=3)
        f,self.agenda=s.make_tree(agenda,[("date","Date",78),("time","Horaire",78),("kind","Type",90),("title","Motif",140),("plate","Véhicule",90),("mech","Mécanicien",90)],height=4);f.pack(fill="both",expand=True)
        self.agenda.bind("<Double-1>",self.open_agenda)
        self.panes=(self.hpan,self.lpan,self.rpan)
        self.layout=load_layout();self._layout_ready=False
        for pw in self.panes:
            pw.bind("<ButtonRelease-1>",self.layout_changed,add="+")
        self.bind("<Map>",lambda e:self.after_idle(self.apply_layout) if e.widget is self else None,add="+")
    def apply_layout(self,force=False):
        if self._layout_ready and not force:return
        if not self.winfo_ismapped() or self.hpan.winfo_width()<100:return
        # donner à chaque panedwindow sa taille réelle avant d'appliquer les ratios.
        self.update_idletasks()
        for i,pw in enumerate(self.panes):
            try:
                dim=pw.winfo_width() if i==0 else pw.winfo_height()
                if dim>100:
                    pos=int(dim*self.layout[i])
                    pw.sash_place(0,pos,0) if i==0 else pw.sash_place(0,0,pos)
            except tk.TclError:pass
        self._layout_ready=True
    def layout_changed(self,e):
        if not e.widget.identify(e.x,e.y):return
        vals=[]
        for i,pw in enumerate(self.panes):
            try:
                xy=pw.sash_coord(0);dim=pw.winfo_width() if i==0 else pw.winfo_height()
                vals.append(max(.15,min(.85,xy[0 if i==0 else 1]/max(dim,1))))
            except tk.TclError:return
        self.layout=vals
        try:save_layout(vals)
        except OSError:pass
    def reset_layout(self):
        self.layout=[.48,.48,.56];self.apply_layout(True)
        try:save_layout(self.layout)
        except OSError:pass
    def month_step(self,n):
        cur=self.home_month
        self.home_month=(cur+timedelta(days=32)).replace(day=1) if n>0 else (cur-timedelta(days=1)).replace(day=1)
        self.draw_month()
    def draw_month(self):
        self.month_title.configure(text=f"{MONTHS[self.home_month.month-1].capitalize()} {self.home_month.year}")
        weeks,by=month_rows(s.con,self.home_month)
        calendar_grid(self.monthbox,self.app,self.home_month,weeks,by,self.select_home_day,self.home_day,True)
    def select_home_day(self,day):
        self.home_day=day;self.home_month=day.replace(day=1);self.draw_month();self.show_home_events()
    def show_priorities(self):
        self.home_day=None;self.draw_month();self.show_home_events()
    def open_home_month(self):
        self.app.show("agenda")
        view=self.app.views["agenda"][0];view.mode.set("Mois");view.day=self.home_day or self.home_month;view.refresh()
    def show_home_events(self):
        self.agenda.delete(*self.agenda.get_children());td=date.today()
        if self.home_day:
            rows=s.appointment_rows(s.con,self.home_day.isoformat(),self.home_day.isoformat())
            self.agenda_title.configure(text=s.fmt(self.home_day.isoformat()))
        else:rows=self.priority_rows;self.agenda_title.configure(text="Priorités (7 jours + retards)")
        for a in rows:
            tag="ok" if a["status"]=="Terminé" else "ko" if a["day"]<td.isoformat() and a["status"]!="Annulé" else "wa" if a["kind"]=="Rappel chauffeur" else ""
            self.agenda.insert("","end",iid=str(a["id"]),values=(s.fmt(a["day"]),"Journée" if (a["start_time"],a["end_time"])==("00:00","23:59") else a["start_time"]+"–"+a["end_time"],a["kind"],a["title"],a["plate"] or "",a["mechanic"] or ""),tags=(tag,))
    def draw_banner(self):
        canvas=self.banner;p=ap.palette(self.app);width=canvas.winfo_width();height=canvas.winfo_height()
        canvas.configure(bg=p["bg"]);canvas.delete("all")
        ap.watermark(canvas,self.app,width,height)
        canvas.create_text(4,8,text="Accueil",font=("Segoe UI",24,"bold"),fill=p["text"],anchor="nw")
        canvas.create_text(5,46,text=self.app.display_name(),font=("Segoe UI",13,"bold"),fill=p["text"],anchor="nw")
        td=date.today();canvas.create_text(5,72,text=f"{td.day} {MONTHS[td.month-1]} {td.year} — Priorités de l’atelier",font=("Segoe UI",10),fill=p["muted"],anchor="nw")
    def open_maintenance(self,e=None):
        sel=self.maint.selection()
        if sel: self.app.show("fleet"); self.app.views["fleet"][0].select_vehicle(self.taskmap[sel[0]])
    def open_agenda(self,e=None):
        sel=self.agenda.selection()
        if sel: self.app.appointment_form(int(sel[0]))
    def refresh(self):
        c=s.con
        self.draw_banner(); td=date.today()
        for t in (self.stock,self.maint,self.agenda): t.delete(*t.get_children())
        ps=c.execute("select * from parts where qty<=min order by qty,ref").fetchall()
        for p in ps: self.stock.insert("","end",iid=p["ref"],values=(p["ref"],p["name"],p["qty"],p["min"],p["sup"]),tags=("ko" if p["qty"]<=0 else "wa",))
        upcoming, late=[],[]; self.taskmap={}
        for v,ts in s.fleet(c):
            for t,kl,dd,_ in ts:
                overdue=(kl is not None and kl<0) or (dd is not None and dd<0)
                soon=(kl is not None and kl<=5000) or (dd is not None and dd<=30)
                if overdue or soon: (late if overdue else upcoming).append((v,t,kl,dd))
        for arr,tag,state in ((late,"ko","Dépassé"),(upcoming,"wa","À prévoir")):
            for v,t,kl,dd in sorted(arr,key=lambda x:(x[2] if x[2] is not None else 10**12,x[3] if x[3] is not None else 10**12)):
                iid=str(t["id"]); self.taskmap[iid]=v["id"]
                rest=" / ".join([f"{s.kfmt(kl)} km" for _ in [0] if kl is not None]+[f"{dd} j" for _ in [0] if dd is not None])
                self.maint.insert("","end",iid=iid,values=(v["plate"],t["label"],rest,s.next_text(t),state),tags=(tag,))
        end=(td+timedelta(days=6)).isoformat()
        self.priority_rows=[a for a in s.appointment_rows(c,"0001-01-01",end) if a["status"] not in ("Terminé","Annulé")]
        self.draw_month();self.show_home_events()
        for l,n in zip(self.metrics,(len(ps),len(upcoming),len(late),len(self.priority_rows))):l.configure(text=str(n))



class AgendaView(ttk.Frame):
    def __init__(self,parent,app):
        super().__init__(parent,padding=10); self.app=app; self.day=date.today(); self.mode=tk.StringVar(value="Mois"); self.filter=tk.StringVar(value="Tous")
        head=ttk.Frame(self); head.pack(fill="x",pady=(0,8))
        self.title_lbl=ttk.Label(head,text="Agenda",font=("Segoe UI",19,"bold"),foreground=DARK);self.title_lbl.pack(side="left")
        ttk.Button(head,text="〈",width=3,command=lambda:self.step(-1)).pack(side="left",padx=(14,3))
        ttk.Button(head,text="Aujourd’hui",command=self.today).pack(side="left")
        ttk.Button(head,text="〉",width=3,command=lambda:self.step(1)).pack(side="left",padx=3)
        ttk.Label(head,textvariable=self.mode).pack_forget()
        for label in ("Semaine","Mois"):
            ttk.Radiobutton(head,text=label,variable=self.mode,value=label,command=self.refresh).pack(side="left",padx=3)
        self.mechanic=ttk.Combobox(head,textvariable=self.filter,state="readonly",width=18); self.mechanic.pack(side="right"); self.mechanic.bind("<<ComboboxSelected>>",lambda e:self.refresh())
        ttk.Label(head,text="Mécanicien :").pack(side="right",padx=4)
        self.period=ttk.Label(self,font=("Segoe UI",13,"bold"),foreground=DARK); self.period.pack(anchor="w")
        self.legacy_btn=ttk.Button(self,text="anciens rendez-vous",command=app.assign_legacy_appointments)
        self.gridbox=ttk.Frame(self); self.gridbox.pack(fill="both",expand=True,pady=5)
        actions=ttk.Frame(self); actions.pack(fill="x",pady=4)
        for label,fn in [("+ Rendez-vous",lambda:self.app.appointment_form(None,day=self.day)),
                 ("+ Rappel chauffeur",lambda:self.app.appointment_form(None,day=self.day,kind="Rappel chauffeur")),
                 ("Modifier",self.edit),("Terminer",self.finish),("Supprimer",self.delete)]:
            ttk.Button(actions,text=label,command=fn).pack(side="left",padx=3)
        self.listlabel=ttk.Label(self,font=("Segoe UI",11,"bold")); self.listlabel.pack(anchor="w",pady=4)
        f,self.tv=s.make_tree(self,[("time","Horaire",110),("kind","Type",125),("title","Motif / problème signalé",210),("vehicle","Véhicule",110),("customer","Client",140),("mech","Mécanicien",115),("status","État",90)],height=5); f.pack(fill="both",expand=True)
        self.tv.bind("<Double-1>",lambda e:self.edit()); self.tv.bind("<<TreeviewSelect>>",lambda e:self.detail())
        self.notes=tk.Text(self,height=2,wrap="word",background="#fff5ce",relief="flat",padx=7,pady=5); self.notes.pack(fill="x",pady=4); self.notes.configure(state="disabled")
    def today(self): self.day=date.today(); self.refresh()
    def step(self,n):
        if self.mode.get()=="Semaine": self.day+=timedelta(days=7*n)
        else:
            start=self.day.replace(day=1); self.day=(start+timedelta(days=32)).replace(day=1) if n>0 else (start-timedelta(days=1)).replace(day=1)
        self.refresh()
    def select_day(self,d): self.day=d; self.refresh()
    def selected(self):
        sel=self.tv.selection()
        if not sel: messagebox.showinfo("Agenda","Sélectionnez un rendez-vous.",parent=self); return None
        return int(sel[0])
    def edit(self):
        i=self.selected()
        if i: self.app.appointment_form(i)
    def finish(self):
        i=self.selected()
        if i and messagebox.askyesno("Agenda","Marquer ce rendez-vous / rappel terminé ?",parent=self):
            self.app.run(s.appointment_finish,i)
    def delete(self):
        i=self.selected()
        if i and messagebox.askyesno("Agenda","Supprimer ce rendez-vous / rappel ?",parent=self): self.app.run(s.appointment_delete,i)
    def detail(self):
        a=self.rows.get(self.tv.selection()[0]) if self.tv.selection() else None
        self.notes.configure(state="normal"); self.notes.delete("1.0","end")
        if a: self.notes.insert("1.0",((f"Chauffeur/contact : {a['caller']}\n") if a["caller"] else "")+(a["notes"] or ""))
        self.notes.configure(state="disabled")
    def refresh(self):
        c=s.con; old=self.filter.get()
        self.title_lbl.configure(text="Agenda — "+(self.app.site.get("city") or "atelier"))
        legacy=c.execute("select count(*) from appointments where site_key is null").fetchone()[0]
        if legacy:
            self.legacy_btn.configure(text=f"{legacy} ancien(s) rendez-vous sans atelier — rattacher")
            self.legacy_btn.pack(fill="x",before=self.gridbox,pady=2)
        else:self.legacy_btn.pack_forget()
        mm={"Tous":None}; mm.update({f"{m['name']} (#{m['id']})":m["id"] for m in c.execute("select * from mechanics order by name")})
        self.mechanic.configure(values=list(mm)); self.filter.set(old if old in mm else "Tous"); mid=mm[self.filter.get()]
        if self.mode.get()=="Mois":
            weeks=calendar.Calendar(firstweekday=0).monthdatescalendar(self.day.year,self.day.month)
            self.period.configure(text=f"{MONTHS[self.day.month-1].capitalize()} {self.day.year}")
        else:
            start=self.day-timedelta(days=self.day.weekday()); weeks=[[start+timedelta(days=i) for i in range(7)]]
            self.period.configure(text=f"Semaine {start.isocalendar()[1]} — {s.fmt(start.isoformat())} au {s.fmt(weeks[0][-1].isoformat())}")
        allrows=s.appointment_rows(c,weeks[0][0].isoformat(),weeks[-1][-1].isoformat(),mid); by={}
        for a in allrows: by.setdefault(a["day"],[]).append(a)
        calendar_grid(self.gridbox,self.app,self.day,weeks,by,self.select_day,self.day,self.mode.get()=="Semaine")
        self.listlabel.configure(text=f"Rendez-vous du {s.fmt(self.day.isoformat())}")
        keep=self.tv.selection(); self.tv.delete(*self.tv.get_children()); self.rows={}
        for a in by.get(self.day.isoformat(),[]):
            iid=str(a["id"]); self.rows[iid]=a
            tag="ok" if a["status"]=="Terminé" else "wa" if a["kind"]=="Rappel chauffeur" else ""
            self.tv.insert("","end",iid=iid,values=("Journée" if (a["start_time"],a["end_time"])==("00:00","23:59") else f"{a['start_time']}–{a['end_time']}",a["kind"],a["title"],a["plate"] or "",a["customer"] or "",a["mechanic"] or "",a["status"]),tags=(tag,))
        if keep and self.tv.exists(keep[0]): self.tv.selection_set(keep[0])
        self.detail()
