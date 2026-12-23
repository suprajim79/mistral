"""Mode d'installation dédié, exécuté depuis une copie de l'ancien EXE, avant ouverture SQLite."""
import os,sys,shutil,time,tempfile,subprocess,ctypes
from pathlib import Path
from release_security import KEYDIR, trusted, verified, verify_file, version_tuple
from app_version import VERSION

def show(title,text,error=False):
    ctypes.windll.user32.MessageBoxW(None,str(text),title,0x10 if error else 0x40)

def wait_parent(pid):
    from ctypes import wintypes
    k=ctypes.WinDLL("kernel32",use_last_error=True)
    k.OpenProcess.argtypes=[wintypes.DWORD,wintypes.BOOL,wintypes.DWORD];k.OpenProcess.restype=wintypes.HANDLE
    k.WaitForSingleObject.argtypes=[wintypes.HANDLE,wintypes.DWORD];k.WaitForSingleObject.restype=wintypes.DWORD
    k.CloseHandle.argtypes=[wintypes.HANDLE]
    h=k.OpenProcess(0x00100000,False,pid)
    if h:
        try:
            if k.WaitForSingleObject(h,90000)!=0:raise RuntimeError("Atelier n’a pas été fermé à temps.")
        finally:k.CloseHandle(h)

def install(stage,target,replace=os.replace,relaunch=None):
    """Vérification, sauvegarde contiguë, remplacement atomique. Aucune base/config touchée."""
    stage=Path(stage);target=Path(target)
    m=verified((stage/"manifest.json").read_bytes(),trusted())
    if version_tuple(m["version"])<=version_tuple(VERSION):raise ValueError("Mise à jour non plus récente.")
    candidate=stage/m["file"];verify_file(candidate,m)
    if not target.is_file() or target.suffix.lower()!=".exe":raise ValueError("EXE actuel introuvable.")
    fd,tmp=tempfile.mkstemp(dir=target.parent,prefix=".Atelier-new-",suffix=".tmp");os.close(fd);tmp=Path(tmp)
    fd,btmp=tempfile.mkstemp(dir=target.parent,prefix=".Atelier-backup-",suffix=".tmp");os.close(fd);btmp=Path(btmp)
    backup=target.with_name(target.stem+".avant-mise-a-jour.exe")
    try:
        shutil.copy2(candidate,tmp);verify_file(tmp,m)
        shutil.copy2(target,btmp);replace(btmp,backup)
        # PyInstaller onefile : le lanceur peut conserver le fichier verrouillé quelques secondes.
        deadline=time.monotonic()+60
        while True:
            try:replace(tmp,target);break
            except PermissionError:
                if time.monotonic()>=deadline:raise
                time.sleep(.5)
        if relaunch:
            try:relaunch(target)
            except Exception:
                # Si le nouveau processus ne peut même pas démarrer, restaurer immédiatement l'ancien.
                shutil.copy2(backup,tmp);replace(tmp,target)
                raise
        return m,backup
    finally:
        for p in (tmp,btmp):
            try:p.unlink()
            except FileNotFoundError:pass

def main(args):
    if sys.platform!="win32" or not getattr(sys,"frozen",False):return 2
    try:
        if len(args)!=3:raise ValueError("Paramètres d’installation invalides.")
        stage=Path(args[0]).resolve();target=Path(args[1]).resolve();pid=int(args[2])
        if stage.parent!=KEYDIR.resolve() or not stage.name.startswith("stage-"):raise ValueError("Dossier d’installation non autorisé.")
        wait_parent(pid)
        def relaunch(path):
            env=dict(os.environ,PYINSTALLER_RESET_ENVIRONMENT="1")
            subprocess.Popen([str(path)],cwd=str(path.parent),env=env)
        m,backup=install(stage,target,relaunch=relaunch)
        # Ne pas supprimer le helper en cours : le client nettoiera les vieux dossiers plus tard.
        return 0
    except Exception as e:
        show("Mise à jour Atelier",f"Installation interrompue : {e}\nL’ancienne application reste disponible dans son dossier (copie avant mise à jour si créée).",True)
        return 1
