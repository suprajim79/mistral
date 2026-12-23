"""Publication FTP signée et vérification périodique non bloquante côté client."""
import os,sys,shutil,json,tempfile,uuid,queue,threading,subprocess
from pathlib import Path
import tkinter as tk
from tkinter import ttk,messagebox,filedialog,simpledialog
import ftplib
import stock_parc as s
import release_security as r
from app_version import VERSION

LATEST="latest.json"
FOLDER="updates"
INTERVAL=120000

def session(create=False):
    cfg=s.ftp_load()
    if not cfg.get("enabled"):raise ValueError("Activez d’abord le FTP dans les paramètres.")
    sess=s.FtpSession(cfg)
    try:sess.cd(FOLDER,create=create);return sess
    except Exception:sess.close();raise

def fetch_manifest(sess):
    buf=bytearray()
    def collect(block):
        if len(buf)+len(block)>r.MAX_MANIFEST:raise ValueError("Manifeste trop volumineux.")
        buf.extend(block)
    try:sess.ftp.retrbinary("RETR "+LATEST,collect)
    except ftplib.error_perm as e:
        if str(e).startswith("550"):return None
        raise
    return bytes(buf)

def check_release(open_session=session):
    pub=r.trusted();sess=open_session(False)
    try:
        raw=fetch_manifest(sess)
        if raw is None:return None
        m=r.verified(raw,pub)
        return (raw,m) if r.version_tuple(m["version"])>r.version_tuple(VERSION) else None
    finally:sess.close()

def publish(path,version,notes,open_session=session):
    k=r.private_key()
    raw=r.sign_release(path,version,notes,k);m=r.verified(raw,k.public_key())
    sess=open_session(True);tmp="latest-"+uuid.uuid4().hex+".tmp"
    try:
        old=fetch_manifest(sess)
        if old is not None:
            om=r.verified(old,k.public_key())
            if r.version_tuple(m["version"])<=r.version_tuple(om["version"]):
                raise ValueError(f"Le FTP propose déjà la version {om['version']}. Publiez un numéro supérieur.")
        # Le fichier est immuable et nommé par le code de version et l'empreinte.
        sess.upload(str(path),m["file"])
        # Relire le fichier serveur en flux, avant d'annoncer sa disponibilité.
        import hashlib
        h=hashlib.sha256();size=0
        def verify_chunk(block):
            nonlocal size
            size+=len(block)
            if size>m["size"]:raise ValueError("Le fichier sur le FTP est trop volumineux.")
            h.update(block)
        sess.ftp.retrbinary("RETR "+m["file"],verify_chunk)
        if size!=m["size"] or h.hexdigest()!=m["sha256"]:raise ValueError("Contrôle du fichier FTP incorrect. Publication annulée.")
        sess.write(tmp,raw)
        # Certains FTP autorisent un renommage remplaçant le fichier, d'autres non.
        try:sess.ftp.rename(tmp,LATEST)
        except ftplib.error_perm:
            if old is None:raise
            sess.delete(LATEST)
            try:sess.ftp.rename(tmp,LATEST)
            except Exception:
                # Restaurer l'annonce précédente si possible.
                try:sess.write(LATEST,old)
                except Exception:pass
                raise
        return m
    finally:
        try:sess.delete(tmp)
        except Exception:pass
        sess.close()

def download(raw,progress=None,open_session=session):
    m=r.verified(raw,r.trusted());r.KEYDIR.mkdir(parents=True,exist_ok=True)
    stage=Path(tempfile.mkdtemp(prefix="stage-",dir=r.KEYDIR));sess=None
    try:
        sess=open_session(False);total=0
        with (stage/m["file"]).open("wb") as f:
            def write(block):
                nonlocal total
                total+=len(block)
                if total>m["size"]:raise ValueError("Taille de téléchargement incorrecte.")
                f.write(block)
                if progress:progress(total,m["size"])
            sess.ftp.retrbinary("RETR "+m["file"],write)
        r.verify_file(stage/m["file"],m)
        r.atomic(stage/"manifest.json",raw)
        return stage,m
    except Exception:
        shutil.rmtree(stage,ignore_errors=True);raise
    finally:
        if sess:sess.close()

class Updates:
    def __init__(self,app):
        self.app=app;self.events=queue.Queue();self.busy=False;self.seen=set();self.pending=None;self.progress=None
        app.after(300,self.drain)
        app.after(7000,self.automatic)
    def automatic(self):
        if r.TRUST.exists() and s.ftp_load().get("enabled") and not self.busy:
            self.check(False)
        self.app.after(INTERVAL,self.automatic)
    def worker(self,kind,func,manual=True):
        if self.busy:
            if manual:messagebox.showinfo("Mises à jour","Une opération est déjà en cours.",parent=self.app)
            return
        self.busy=True
        def do():
            try:self.events.put(("done",kind,func(),manual))
            except Exception as e:self.events.put(("error",kind,str(e),manual))
        threading.Thread(target=do,daemon=True,name="AtelierUpdates").start()
    def drain(self):
        try:
            while True:
                event=self.events.get_nowait()
                if event[0]=="progress":
                    if self.progress:
                        _,done,total=event
                        self.progress[1].configure(value=done/total*100)
                        self.progress[2].configure(text=f"{done/1048576:.1f} / {total/1048576:.1f} Mio")
                    continue
                state,kind,value,manual=event;self.busy=False
                if self.progress:
                    self.progress[0].destroy();self.progress=None
                if state=="error":
                    if manual:messagebox.showerror("Mises à jour",value,parent=self.app)
                elif kind=="check":
                    if value is None:
                        if manual:messagebox.showinfo("Mises à jour",f"Version installée : {VERSION}. Aucune version plus récente disponible.",parent=self.app)
                    else:
                        raw,m=value
                        if manual or m["version"] not in self.seen:self.pending=(raw,m)
                elif kind=="publish":
                    messagebox.showinfo("Publication",f"Version {value['version']} publiée et contrôlée. Les postes de confiance seront avertis automatiquement.",parent=self.app)
                elif kind=="download":self.launch(*value)
        except queue.Empty:pass
        if self.pending and not self.app.grab_current():
            raw,m=self.pending;self.pending=None;self.seen.add(m["version"])
            self.offer(raw,m)
        self.app.after(300,self.drain)
    def check(self,manual=True):
        if not r.TRUST.exists():
            if manual:messagebox.showinfo("Mises à jour","Importez une fois la clé publique de votre responsable depuis le menu Mises à jour.",parent=self.app)
            return
        self.worker("check",check_release,manual)
    def offer(self,raw,m):
        text=f"Une nouvelle version d’Atelier est disponible : {m['version']}.\nVersion actuelle : {VERSION}.\nTaille : {m['size']/1048576:.1f} Mio.\n\n"+(m["notes"] or "Pas de notes de version.")+"\n\nTélécharger maintenant ? L'installation vous sera proposée après vérification."
        if messagebox.askyesno("Nouvelle version d’Atelier",text,parent=self.app):
            self.start_download(raw)
    def start_download(self,raw):
        if self.busy:return
        w=tk.Toplevel(self.app);w.title("Téléchargement de la mise à jour");w.transient(self.app)
        ttk.Label(w,text="Téléchargement et vérification de la signature…",padding=14).pack()
        bar=ttk.Progressbar(w,length=350,mode="determinate");bar.pack(padx=16,pady=4)
        l=ttk.Label(w,text="Connexion…");l.pack(pady=8);w.protocol("WM_DELETE_WINDOW",lambda:None)
        self.progress=(w,bar,l)
        # Limiter la cadence des événements envoyés au thread graphique.
        last=[0]
        def progress(done,total):
            if done-last[0]>=262144 or done==total:
                last[0]=done;self.events.put(("progress",done,total))
        self.worker("download",lambda:download(raw,progress))
    def launch(self,stage,m):
        if sys.platform!="win32" or not getattr(sys,"frozen",False):
            messagebox.showinfo("Téléchargement vérifié",f"Fichier téléchargé dans :\n{stage/m['file']}\n\nInstallation automatique disponible dans Atelier.exe sous Windows.",parent=self.app);return
        if not messagebox.askyesno("Installer la nouvelle version",f"Le téléchargement {m['version']} est vérifié.\n\nFermer Atelier, remplacer uniquement son EXE, conserver une copie de l’ancien et relancer ?\nLes données, le FTP, les préférences et la configuration de l’entreprise ne seront pas modifiés.",parent=self.app):return
        if self.app.grab_current():
            messagebox.showwarning("Mise à jour","Terminez vos saisies ouvertes, puis vérifiez de nouveau la mise à jour.",parent=self.app);return
        try:
            helper=Path(stage)/"Atelier-update-helper.exe"
            shutil.copy2(sys.executable,helper)
            env=dict(os.environ,PYINSTALLER_RESET_ENVIRONMENT="1")
            # Le helper s'exécute depuis une copie : il attend la fermeture d'Atelier.exe.
            subprocess.Popen([str(helper),"--atelier-install",str(stage),sys.executable,str(os.getpid())],cwd=str(stage),env=env)
        except Exception as e:
            messagebox.showerror("Installation impossible",str(e),parent=self.app);return
        self.app.quit_app()
    def export_key(self):
        try:
            exists=r.PRIVATE.exists()
            if not exists and not messagebox.askyesno("Créer la clé de publication","À faire UNIQUEMENT sur le PC responsable des mises à jour. La clé privée y restera. Créer une clé de publication ?",parent=self.app):return
            k=r.private_key(create=True);public=r.key_bytes(k.public_key())
            if not r.TRUST.exists():r.atomic(r.TRUST,public)
            dest=filedialog.asksaveasfilename(parent=self.app,title="Exporter uniquement la clé publique",initialfile="Atelier-cle-publique.pem",defaultextension=".pem",filetypes=[("Clé publique PEM","*.pem")])
            if not dest:return
            if Path(dest).resolve()==r.PRIVATE.resolve():raise ValueError("Ne remplacez pas la clé privée.")
            r.atomic(dest,public)
            messagebox.showinfo("Clé publique",f"Remettez ce fichier .pem aux collègues par un moyen de confiance, pas en le prenant sur le FTP.\n\nEmpreinte SHA-256 :\n{r.fingerprint(k.public_key())}",parent=self.app)
        except Exception as e:messagebox.showerror("Clé de publication",str(e),parent=self.app)
    def import_key(self):
        p=filedialog.askopenfilename(parent=self.app,title="Importer la clé publique officielle",filetypes=[("Clé publique PEM","*.pem"),("Tous les fichiers","*.*")])
        if not p:return
        try:
            pub=r.parse_public(Path(p).read_bytes());fp=r.fingerprint(pub)
            if r.TRUST.exists() and r.fingerprint(r.trusted())==fp:
                messagebox.showinfo("Clé publique","Cette clé est déjà approuvée.",parent=self.app);return
            warning="ATTENTION : cette opération remplacera une autorité de publication déjà approuvée.\n\n" if r.TRUST.exists() else ""
            if not messagebox.askyesno("Approuver la clé de publication",warning+"Vérifiez que l’empreinte correspond exactement à celle remise par le responsable (au téléphone ou en personne) :\n\n"+fp+"\n\nFaire confiance à cette clé ?",parent=self.app):return
            r.atomic(r.TRUST,r.key_bytes(pub));self.seen.clear()
            messagebox.showinfo("Mises à jour","Clé approuvée. Les vérifications automatiques sont activées.",parent=self.app)
            self.check(False)
        except Exception as e:messagebox.showerror("Clé publique",str(e),parent=self.app)
    def publish_dialog(self):
        if self.busy:return
        try:r.private_key()
        except Exception as e:messagebox.showerror("Publication",str(e),parent=self.app);return
        path=filedialog.askopenfilename(parent=self.app,title="Choisir le nouvel Atelier.exe compilé",filetypes=[("Exécutable","*.exe")])
        if not path:return
        try:
            receipt=Path(path).with_name("Atelier.release.json")
            meta=json.loads(receipt.read_text(encoding="utf-8"))
            version=meta["version"];r.version_tuple(version)
            size,sha=r.file_identity(path)
            if size!=meta["size"] or sha!=meta["sha256"]:raise ValueError("Le fichier et sa fiche de compilation ne correspondent pas.")
            if r.version_tuple(version)<r.version_tuple(VERSION):raise ValueError(f"Choisissez une version au moins égale à {VERSION}.")
        except Exception as e:
            return messagebox.showerror("Publication",f"Choisissez dist/Atelier.exe avec son fichier Atelier.release.json (créé par build_exe.bat).\n{e}",parent=self.app)
        notes=simpledialog.askstring("Notes de version",f"Version {version} — message à afficher aux collègues :",parent=self.app)
        if notes is None:return
        if not messagebox.askyesno("Confirmer la publication",f"Publier Atelier {version} sur le dossier FTP de l’atelier ? Tous les postes configurés recevront une alerte.",parent=self.app):return
        w=tk.Toplevel(self.app);w.title("Publication de la mise à jour");w.transient(self.app)
        ttk.Label(w,text="Envoi sur le FTP, puis contrôle de l’intégrité…",padding=14).pack()
        bar=ttk.Progressbar(w,length=350,mode="indeterminate");bar.pack(padx=16,pady=4);bar.start(15)
        l=ttk.Label(w,text="Cette opération peut prendre plusieurs minutes.");l.pack(pady=8)
        w.protocol("WM_DELETE_WINDOW",lambda:None);self.progress=(w,bar,l)
        self.worker("publish",lambda:publish(path,version,notes))
