"""Préférences graphiques locales au poste, distinctes de la base FTP."""
import os,json,tempfile
import tkinter as tk
from tkinter import ttk,messagebox
import stock_parc as s

LOGOS=("Logo Bati-Recyclage","Logo Transports Rivière Biron","Aucun logo")
FILES={LOGOS[0]:"bati_recyclage.png",LOGOS[1]:"transports_riviere_biron.png"}
PREF=os.path.join(os.path.dirname(s.CONFIG),"appearance.json")
PALETTES={
    "Clair":dict(bg="#f4f6fa",panel="#ffffff",side="#ffffff",text="#202b3c",muted="#64748b",nav="#223753",accent="#2563b6",accentfg="#ffffff",line="#dce3ed",selected="#e5effc",warn="#a75c13",bad="#b42318",ok="#157f3b",warnbg="#fff8e4",badbg="#fff1ef",alt="#f1f5fa",bar="#ffffff"),
    "Sombre":dict(bg="#171e27",panel="#222c39",side="#111820",text="#ffffff",muted="#aab8ca",nav="#d3dce9",accent="#3476c5",accentfg="#ffffff",line="#374353",selected="#344252",warn="#ffffff",bad="#ff8c80",ok="#91dca5",warnbg="#403825",badbg="#4b2d32",alt="#283443",bar="#111820")}
def load():
    try:
        with open(PREF,encoding="utf-8") as f:a=json.load(f)
    except (OSError,ValueError):a={}
    return dict(theme=a.get("theme") if a.get("theme") in PALETTES else "Clair",logo=a.get("logo") if a.get("logo") in LOGOS else LOGOS[2])
def save(prefs):
    os.makedirs(os.path.dirname(PREF),exist_ok=True)
    fd,tmp=tempfile.mkstemp(dir=os.path.dirname(PREF),suffix=".tmp")
    try:
        with os.fdopen(fd,"w",encoding="utf-8") as f:json.dump(prefs,f,ensure_ascii=False)
        os.replace(tmp,PREF)
    finally:
        if os.path.exists(tmp):os.remove(tmp)
def palette(app):return PALETTES[app.appearance["theme"]]

def style(app):
    p=palette(app);st=ttk.Style(app)
    st.theme_use("clam")
    st.configure(".",background=p["bg"],foreground=p["text"],fieldbackground=p["panel"],bordercolor=p["line"],lightcolor=p["line"],darkcolor=p["line"],troughcolor=p["bg"],font=("Segoe UI",10),selectbackground=p["selected"],selectforeground=p["text"])
    st.configure("TFrame",background=p["bg"]);st.configure("TLabel",background=p["bg"],foreground=p["text"])
    st.configure("TLabelframe",background=p["bg"],bordercolor=p["line"]);st.configure("TLabelframe.Label",background=p["bg"],foreground=p["text"],font=("Segoe UI",10,"bold"))
    st.configure("TButton",background="#275c99" if app.appearance["theme"]=="Sombre" else p["panel"],foreground=p["text"],padding=(9,5),bordercolor=p["line"])
    st.map("TButton",background=[("disabled",p["panel"]),("active",p["accent"] if app.appearance["theme"]=="Sombre" else p["selected"]),("pressed",p["accent"] if app.appearance["theme"]=="Sombre" else p["selected"])],foreground=[("disabled",p["muted"])])
    st.configure("Accent.TButton",background=p["accent"],foreground=p["accentfg"],font=("Segoe UI",10,"bold"),padding=(13,9))
    st.map("Accent.TButton",background=[("active",p["accent"]),("pressed",p["accent"])],foreground=[("active",p["accentfg"])])
    for name in ("TEntry","TCombobox","TSpinbox"):
        st.configure(name,fieldbackground=p["panel"],foreground=p["text"],insertcolor=p["text"],arrowcolor=p["text"])
        st.map(name,fieldbackground=[("readonly",p["panel"]),("disabled",p["bg"])],foreground=[("readonly",p["text"]),("disabled",p["muted"])],selectbackground=[("!disabled",p["selected"])],selectforeground=[("!disabled",p["text"])])
    for name,bg,fg in (
        ("MonthDay",p["panel"],p["text"]),("MonthEvent",p["selected"],p["text"]),("MonthReminder",p["warnbg"],p["warn"]),
        ("MonthSelected",p["accent"],p["accentfg"]),("MonthOther",p["alt"],p["muted"]),("MonthToday",p["accent"],p["accentfg"])):
        st.configure(name+".TButton",background=bg,foreground=fg,padding=(3,3),font=("Segoe UI",9),bordercolor=p["line"],anchor="center")
        for key in (name,"Compact"+name):
            if key!=name:st.configure(key+".TButton",background=bg,foreground=fg,padding=(2,1),font=("Segoe UI",9),bordercolor=p["line"],anchor="center")
            st.map(key+".TButton",background=[("active",p["selected"] if name not in ("MonthSelected","MonthToday") else p["accent"])],foreground=[("active",p["text"] if name not in ("MonthSelected","MonthToday") else p["accentfg"])])
    st.configure("Treeview",background=p["panel"],fieldbackground=p["panel"],foreground=p["text"],rowheight=25,font=("Segoe UI",9),bordercolor=p["line"])
    st.configure("Treeview.Heading",background=p["alt"],foreground=p["text"],font=("Segoe UI",9,"bold"),relief="flat")
    st.map("Treeview",background=[("selected",p["selected"])],foreground=[("selected",p["text"])])
    st.map("Treeview.Heading",background=[("active",p["selected"])])
    st.configure("TNotebook",background=p["bg"]);st.configure("TNotebook.Tab",background=p["alt"],foreground=p["text"]);st.map("TNotebook.Tab",background=[("selected",p["panel"])])
    for sb in ("TScrollbar","Vertical.TScrollbar","Horizontal.TScrollbar"):
        st.configure(sb,background=p["line"],arrowcolor=p["text"],troughcolor=p["bg"],bordercolor=p["line"],lightcolor=p["line"],darkcolor=p["line"])
        st.map(sb,background=[("active",p["selected"]),("pressed",p["accent"])])
    st.configure("TCheckbutton",background=p["bg"],foreground=p["text"],indicatorcolor=p["panel"])
    st.configure("TRadiobutton",background=p["bg"],foreground=p["text"],indicatorcolor=p["panel"])
    for x in ("TCheckbutton","TRadiobutton"):st.map(x,background=[("active",p["bg"])],indicatorcolor=[("selected",p["accent"])])
    app.option_add("*TCombobox*Listbox.background",p["panel"]);app.option_add("*TCombobox*Listbox.foreground",p["text"]);app.option_add("*TCombobox*Listbox.selectBackground",p["selected"]);app.option_add("*TCombobox*Listbox.selectForeground",p["text"])

def recolor(app,w,recursive=False):
    """Met en couleurs les anciens widgets Tk et les tags d'alerte, même dans les dialogues."""
    p=palette(app)
    try:
        if isinstance(w,ttk.Treeview):
            w.tag_configure("alt",background=p["alt"])
            w.tag_configure("ok",foreground=p["ok"])
            w.tag_configure("wa",background=p["warnbg"],foreground=p["warn"])
            w.tag_configure("ko",background=p["badbg"],foreground=p["bad"])
        if not hasattr(w,"_appearance_original"):
            w._appearance_original={}
            for opt in ("background","foreground","activebackground","activeforeground","selectbackground","selectforeground","insertbackground","highlightbackground","selectcolor","disabledforeground"):
                if opt in w.keys():w._appearance_original[opt]=str(w.cget(opt)).lower()
        orig=w._appearance_original
        bg=orig.get("background","");fg=orig.get("foreground","")
        role=getattr(w,"_appearance_role",None)
        bgroles={"#3a76c4":"bar","#eef3fa":"side","#dce7f5":"side","#c9dbf1":"selected","#fff5ce":"warnbg","#fff2c0":"warnbg","#e5eef9":"selected","#f0f3f6":"alt"}
        if role=="nav":newbg=p["accent"] if getattr(w,"_selected",False) and app.appearance["theme"]=="Sombre" else p["selected"] if getattr(w,"_selected",False) else p["side"]
        elif role=="calendar-selected":newbg=p["accent"]
        elif role=="watermark":newbg=p["bg"]
        elif role=="sash":newbg=p["line"]
        elif bg in bgroles:newbg=p[bgroles[bg]]
        elif isinstance(w,(tk.Entry,tk.Listbox,tk.Text,tk.Menu)):newbg=p["panel"]
        elif isinstance(w,tk.Label) and isinstance(w.master,tk.Frame) and getattr(w.master,"_appearance_role",None)=="top":newbg=p["bar"]
        else:newbg=p["bg"]
        if "background" in orig and not isinstance(w,ttk.Widget):w.configure(background=newbg)
        if "foreground" in orig:
            if role=="calendar-selected":newfg=p["accentfg"]
            elif role=="nav":newfg=p["accentfg"] if getattr(w,"_selected",False) and app.appearance["theme"]=="Sombre" else p["accent"] if getattr(w,"_selected",False) else p["nav"]
            elif fg in ("#667085","#8a8f98"):newfg=p["muted"]
            elif fg in ("#1a56c8","#3a76c4"):newfg="#c7ddfa" if app.appearance["theme"]=="Sombre" else p["accent"]
            elif fg=="#b42318":newfg=p["bad"]
            elif fg=="#157f3b":newfg=p["ok"]
            elif fg:newfg=p["text"]
            else:newfg=None
            if newfg:w.configure(foreground=newfg)
        for k,r in (("activebackground","selected"),("activeforeground","text"),("selectbackground","selected"),("selectforeground","text"),("insertbackground","text"),("highlightbackground","line"),("selectcolor","panel"),("disabledforeground","muted")):
            if k in orig and not isinstance(w,ttk.Widget): w.configure(**{k:p[r]})
    except (tk.TclError,AttributeError):pass
    if recursive:
        try:
            for c in w.winfo_children():recolor(app,c,True)
        except tk.TclError:pass

def install(app):
    app.appearance=load();style(app)
    app.bind_all("<Map>",lambda e:recolor(app,e.widget),add="+")

def change_theme(app):
    app.appearance["theme"]="Sombre" if app.appearance["theme"]=="Clair" else "Clair"
    try:save(app.appearance)
    except OSError as e:messagebox.showerror("Apparence",str(e),parent=app)
    apply(app)

def apply(app):
    style(app);recolor(app,app,True)
    if hasattr(app,"theme_button"):app.theme_button.configure(text="Mode clair" if app.appearance["theme"]=="Sombre" else "Mode sombre")
    if hasattr(app,"views") and "home" in app.views:app.views["home"][0].draw_banner()

def settings(app):
    w=tk.Toplevel(app);w.transient(app);w.title("Apparence de l’atelier")
    box=ttk.Frame(w,padding=18);box.pack(fill="both",expand=True)
    theme=tk.StringVar(value=app.appearance["theme"]);logo=tk.StringVar(value=app.appearance["logo"])
    ttk.Label(box,text="Thème de l’interface",font=("Segoe UI",12,"bold")).pack(anchor="w")
    for x in PALETTES:ttk.Radiobutton(box,text=x,variable=theme,value=x).pack(anchor="w")
    ttk.Label(box,text="Logo en filigrane sur l’accueil",font=("Segoe UI",12,"bold")).pack(anchor="w",pady=(14,4))
    for x in LOGOS:ttk.Radiobutton(box,text=x,variable=logo,value=x).pack(anchor="w")
    preview=ttk.Label(box);preview.pack(fill="x",pady=12)
    def draw(*_):
        try:
            from PIL import Image,ImageTk
            if logo.get() not in FILES:preview.configure(image="",text="Sans logo");return
            im=Image.open(s.res(os.path.join("logos",FILES[logo.get()])));im.thumbnail((340,110))
            preview.image=ImageTk.PhotoImage(im,master=w);preview.configure(image=preview.image,text="")
        except Exception:preview.configure(image="",text="Aperçu indisponible")
    logo.trace_add("write",draw);draw()
    def commit():
        prefs=dict(theme=theme.get(),logo=logo.get())
        try:save(prefs)
        except OSError as e:return messagebox.showerror("Apparence",str(e),parent=w)
        app.appearance=prefs;apply(app);w.destroy()
    bar=ttk.Frame(box);bar.pack(fill="x")
    ttk.Button(bar,text="Enregistrer",command=commit,style="Accent.TButton").pack(side="right")
    ttk.Button(bar,text="Annuler",command=w.destroy).pack(side="right",padx=5)
    w.grab_set()

def watermark(canvas, app, width, height):
    """Image affichée sur l'arrière-plan de l'espace titre; transparence alpha à 20 %."""
    p=palette(app)
    name=FILES.get(app.appearance.get("logo"))
    if not name or width<420:return
    try:
        from PIL import Image,ImageTk,ImageEnhance
        im=Image.open(s.res(os.path.join("logos",name))).convert("RGBA")
        im.thumbnail((min(440,width//2),max(30,height-12)),Image.Resampling.LANCZOS)
        alpha=im.getchannel("A")
        if app.appearance["theme"]=="Sombre" and name==FILES[LOGOS[1]]:
            rgb=ImageEnhance.Brightness(im.convert("RGB")).enhance(1.55)
            rgb=Image.blend(rgb,Image.new("RGB",rgb.size,(218,233,255)),0.48)
            im=rgb.convert("RGBA");im.putalpha(alpha.point(lambda x:int(x*0.76)))
        else:im.putalpha(alpha.point(lambda x:int(x*(0.32 if app.appearance["theme"]=="Sombre" else 0.23))))
        canvas._logo=ImageTk.PhotoImage(im,master=canvas)
        canvas.create_image(width-12,height//2,anchor="e",image=canvas._logo)
    except Exception:pass
