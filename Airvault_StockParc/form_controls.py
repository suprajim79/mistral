"""Composants de saisie homogènes : calendrier français et création d'entités."""
import tkinter as tk
from tkinter import ttk,messagebox
from datetime import date,datetime
import calendar

MONTHS=("Janvier","Février","Mars","Avril","Mai","Juin","Juillet","Août","Septembre","Octobre","Novembre","Décembre")

def restore_grab(previous):
    if previous:
        try:
            if previous.winfo_exists():previous.grab_set()
        except tk.TclError:pass

def fit_window(w,desired_w,desired_h,min_w=500,min_h=300):
    """Dimension initiale bornée à l'écran ; le pied de page reste fixe."""
    sw,sh=w.winfo_screenwidth(),w.winfo_screenheight()
    width=max(300,min(desired_w,sw-32));height=max(190,min(desired_h,sh-100))
    w.minsize(min(min_w,width),min(min_h,height))
    w.geometry(f"{width}x{height}")

class CalendarPopup(tk.Toplevel):
    def __init__(self,parent,var):
        super().__init__(parent);self.var=var;self.title("Choisir une date");self.transient(parent.winfo_toplevel());self.resizable(False,False)
        self.previous=self.grab_current()
        initial=None
        for fmt in ("%d/%m/%Y","%Y-%m-%d"):
            try:initial=datetime.strptime(var.get().strip(),fmt).date();break
            except ValueError:pass
        self.selected=initial
        initial=initial or date.today()
        self.year=tk.StringVar(value=str(initial.year));self.month=tk.StringVar(value=MONTHS[initial.month-1])
        frame=ttk.Frame(self,padding=10);frame.pack(fill="both",expand=True)
        nav=ttk.Frame(frame);nav.pack(fill="x")
        ttk.Button(nav,text="‹",width=3,command=lambda:self.step(-1)).pack(side="left")
        m=ttk.Combobox(nav,textvariable=self.month,values=MONTHS,state="readonly",width=12);m.pack(side="left",padx=4)
        y=ttk.Combobox(nav,textvariable=self.year,values=[str(n) for n in range(1900,2101)],width=6);y.pack(side="left")
        m.bind("<<ComboboxSelected>>",lambda e:self.draw());y.bind("<<ComboboxSelected>>",lambda e:self.draw())
        y.bind("<Return>",lambda e:(self.draw(),"break")[1]);y.bind("<KeyRelease>",lambda e:self.draw() if len(self.year.get())==4 and self.year.get().isdigit() else None)
        ttk.Button(nav,text="›",width=3,command=lambda:self.step(1)).pack(side="left",padx=(4,0))
        self.days=ttk.Frame(frame);self.days.pack(fill="both",expand=True,pady=8)
        row=ttk.Frame(frame);row.pack(fill="x")
        ttk.Button(row,text="Aujourd'hui",command=lambda:self.choose(date.today())).pack(side="left")
        ttk.Button(row,text="Effacer",command=lambda:self.choose(None)).pack(side="left",padx=4)
        ttk.Button(row,text="Annuler",command=self.close).pack(side="right")
        self.protocol("WM_DELETE_WINDOW",self.close);self.bind("<Escape>",lambda e:self.close())
        self.draw()
        self.update_idletasks()
        x=min(parent.winfo_rootx(),self.winfo_screenwidth()-self.winfo_reqwidth()-15)
        y0=min(parent.winfo_rooty()+parent.winfo_height(),self.winfo_screenheight()-self.winfo_reqheight()-45)
        self.geometry(f"+{max(0,x)}+{max(0,y0)}");self.grab_set()
    def period(self):
        try:return max(1,min(9999,int(self.year.get()))),MONTHS.index(self.month.get())+1
        except (ValueError,TypeError):return date.today().year,date.today().month
    def step(self,n):
        y,m=self.period();m+=n
        if m==0:y-=1;m=12
        if m==13:y+=1;m=1
        if 1<=y<=9999:self.year.set(str(y));self.month.set(MONTHS[m-1]);self.draw()
    def draw(self):
        y,m=self.period()
        for w in self.days.winfo_children():w.destroy()
        for i,k in enumerate(("Lu","Ma","Me","Je","Ve","Sa","Di")):
            ttk.Label(self.days,text=k,anchor="center").grid(row=0,column=i,pady=(0,4))
            self.days.columnconfigure(i,weight=1)
        for i,week in enumerate(calendar.monthcalendar(y,m),1):
            for j,n in enumerate(week):
                if not n:continue
                dt=date(y,m,n)
                sty="Accent.TButton" if dt==self.selected else "TButton"
                ttk.Button(self.days,text=str(n),width=3,style=sty,command=lambda dt=dt:self.choose(dt)).grid(row=i,column=j,sticky="nsew",padx=1,pady=1)
    def choose(self,dt):
        self.var.set(dt.strftime("%d/%m/%Y") if dt else "");self.close()
    def close(self):
        prev=self.previous;self.destroy();restore_grab(prev)

class DateField(ttk.Frame):
    def __init__(self,parent,var,width=14):
        super().__init__(parent);self.var=var
        self.entry=ttk.Entry(self,textvariable=var,width=width);self.entry.pack(side="left")
        self.button=ttk.Button(self,text="Calendrier",command=self.open);self.button.pack(side="left",padx=(4,0))
    def open(self):
        if getattr(self,"popup",None) and self.popup.winfo_exists():self.popup.lift();return
        self.popup=CalendarPopup(self,self.var)

def is_date(key,label):
    return key in ("date","day","created","expected","first_reg","service_date") or key.endswith(("_day","_date")) or "JJ/MM/AAAA" in label

def entity_map(kind,include=None):
    import stock_parc as s
    if kind=="customer":
        return {"":None,**{f"{r['name']} — {r['city'] or ''} (#{r['id']})":r["id"] for r in s.con.execute("select * from customers order by name collate nocase")}}
    if kind=="vehicle":
        return {"":None,**{f"{r['plate']} — {r['brand'] or ''} {r['model'] or ''} (#{r['id']})":r["id"] for r in s.con.execute("select * from cust_vehicles where active=1 or id=? order by plate",(include,))}}
    if kind=="mechanic":
        return {"":None,**{f"{r['name']} (#{r['id']})":r["id"] for r in s.con.execute("select * from mechanics where active=1 or id=? order by name collate nocase",(include,))}}
    if kind=="part":
        return {"":None,**{f"{r['ref']} — {r['name']}":r["ref"] for r in s.con.execute("select * from parts order by ref collate nocase")}}
    if kind=="labor":
        return {"":None,**{f"{r['ref']} — {r['label']} (#{r['id']})":r["id"] for r in s.con.execute("select * from labor order by label collate nocase")}}
    if kind=="package":
        return {"":None,**{f"{r['name']} (#{r['id']})":r["id"] for r in s.con.execute("select * from packages where active=1 order by name collate nocase")}}
    raise ValueError("Type de fiche inconnu.")

def value_label(mapping,ident):
    return next((k for k,v in mapping.items() if v==ident),"")

NAMES={"customer":"client","vehicle":"véhicule","mechanic":"mécanicien","part":"article","labor":"opération","plate":"véhicule","supplier":"fournisseur","driver":"chauffeur"}

def named_values(kind):
    import stock_parc as s
    from directories import supplier_names,driver_names
    if kind=="supplier":return [""]+supplier_names(s.con)
    if kind=="driver":return [""]+driver_names(s.con)
    if kind=="plate":return [""]+[r[0] for r in s.con.execute("select distinct plate from cust_vehicles where active=1 order by plate")]
    if kind=="part":return list(entity_map("part"))
    if kind=="labor":return list(entity_map("labor"))
    raise ValueError("Liste inconnue.")

def app_for(widget):return widget._root()

def create_record(parent,kind,owner_id=None,initial=""):
    app=app_for(parent);prev=parent.grab_current()
    try:
        if kind in ("vehicle","plate"):return app.vehicle_form(None,owner_id)
        if kind=="customer":return app.customer_form(None)
        if kind=="mechanic":return app.mechanic_form(None)
        if kind=="supplier":return app.supplier_form(None,initial=initial)
        if kind=="driver":return app.driver_form(None,initial=initial)
        if kind=="part":return app.part_form(None,receipt=False)
        if kind=="labor":return app.labor_form(None)
        if kind=="package":
            w=parent
            while w is not None:
                if hasattr(w,"package_form"):return w.package_form()
                w=getattr(w,"master",None)
    except Exception as e:
        messagebox.showerror("Nouvelle fiche",str(e),parent=parent)
    finally:restore_grab(prev)

def created_name(kind,ident):
    import stock_parc as s
    if kind=="plate":
        row=s.con.execute("select plate from cust_vehicles where id=?",(ident,)).fetchone()
    elif kind=="supplier":row=s.con.execute("select name from suppliers where id=?",(ident,)).fetchone()
    elif kind=="driver":row=s.con.execute("select name from drivers where id=?",(ident,)).fetchone()
    elif kind in ("part","labor"):return value_label(entity_map(kind),ident)
    else:return ""
    return row[0] if row else ""

class NamedField(ttk.Frame):
    def __init__(self,parent,var,kind,width=32,on_change=None,readonly=False,initial_values=None):
        super().__init__(parent);self.var=var;self.kind=kind;self.on_change=on_change
        self.combo=ttk.Combobox(self,textvariable=var,values=initial_values if initial_values is not None else named_values(kind),width=width,state="readonly" if readonly else "normal")
        self.combo.pack(side="left",fill="x",expand=True)
        self.button=ttk.Button(self,text="+",width=3,command=self.add);self.button.pack(side="left",padx=(4,0))
        if on_change:
            self.combo.bind("<<ComboboxSelected>>",lambda e:on_change())
            if not readonly:self.combo.bind("<FocusOut>",lambda e:on_change())
    def add(self):
        initial=self.var.get() if self.kind in ("driver","supplier") and self.var.get() not in named_values(self.kind) else ""
        ident=create_record(self,self.kind,initial=initial)
        if ident is not None:
            self.combo["values"]=named_values(self.kind);self.var.set(created_name(self.kind,ident))
            if self.on_change:self.on_change()
