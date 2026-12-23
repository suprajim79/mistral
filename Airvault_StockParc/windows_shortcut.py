# -*- coding: utf-8 -*-
"""Raccourci Bureau Windows géré par Atelier (aucun renommage de l'exécutable)."""
import os, sys, json, re, subprocess, base64, tempfile

# WScript.Shell gère le chemin réel du Bureau (y compris OneDrive).
_PS = r"""
$ErrorActionPreference='Stop'
$d = [Console]::In.ReadToEnd() | ConvertFrom-Json
$w = New-Object -ComObject WScript.Shell
$desktop = $w.SpecialFolders.Item('Desktop')
if (-not (Test-Path -LiteralPath $desktop)) { throw 'Bureau introuvable' }
$path = Join-Path $desktop ($d.name + '.lnk')
function SameTarget($p) {
  if (-not (Test-Path -LiteralPath $p)) {return $false}
  $l = $w.CreateShortcut($p)
  return (($l.TargetPath -ieq $d.target) -and ($l.Arguments -eq $d.args))
}
# Un raccourci appartenant à un autre programme n'est jamais écrasé.
$base = $path; $n = 2
while ((Test-Path -LiteralPath $path) -and -not (SameTarget $path)) {
  $path = Join-Path $desktop ($d.name + ' (' + $n + ').lnk'); $n++
}
$l = $w.CreateShortcut($path)
$l.TargetPath = $d.target; $l.Arguments = $d.args; $l.WorkingDirectory = $d.work
$l.IconLocation = $d.icon; $l.Description = 'Atelier - gestion du site'
$l.Save()
# On ne retire que le raccourci précédemment enregistré par cette application et dans ce Bureau.
if ($d.old -and ($d.old -ine $path) -and ((Split-Path -Parent $d.old) -ieq $desktop) -and (SameTarget $d.old)) {
  Remove-Item -LiteralPath $d.old
}
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
Write-Output $path
"""

def sync_shortcut(title,app_dir,config,icon,frozen):
    if sys.platform!="win32": return
    name=re.sub(r'[<>:"/\\|?*\x00-\x1f]'," ",title).strip(" .")[:140] or "Atelier"
    target=sys.executable
    args=""
    if not frozen:
        pythonw=os.path.join(os.path.dirname(target),"pythonw.exe")
        if os.path.isfile(pythonw): target=pythonw
        args=subprocess.list2cmdline([os.path.join(app_dir,"airvault_garage.py")])
    data={}
    try:
        with open(config,encoding="utf-8") as f: data=json.load(f)
    except FileNotFoundError: pass
    entry={"name":name,"target":target,"args":args,"work":app_dir,
           "icon":(sys.executable if frozen else icon)+",0","old":data.get("managed_shortcut","")}
    # Entrée ASCII JSON pour éviter les soucis de codepage dans PowerShell Windows.
    enc=base64.b64encode(_PS.encode("utf-16-le")).decode("ascii")
    proc=subprocess.run(["powershell.exe","-NoProfile","-NonInteractive","-EncodedCommand",enc],input=json.dumps(entry,ensure_ascii=True).encode("ascii"),capture_output=True,timeout=15,creationflags=getattr(subprocess,"CREATE_NO_WINDOW",0))
    if proc.returncode: raise RuntimeError(proc.stderr.decode("utf-8","replace").strip() or "Création du raccourci impossible.")
    path=proc.stdout.decode("utf-8","replace").strip()
    if not path or not path.lower().endswith(".lnk"): raise RuntimeError("Chemin du raccourci non retourné.")
    if data.get("managed_shortcut")==path: return
    # Relire avant mise à jour pour conserver les paramètres FTP et les autres réglages locaux.
    try:
        with open(config,encoding="utf-8") as f:data=json.load(f)
    except FileNotFoundError:pass
    data["managed_shortcut"]=path
    os.makedirs(os.path.dirname(config),exist_ok=True)
    fd,tmp=tempfile.mkstemp(dir=os.path.dirname(config),suffix=".tmp")
    try:
        with os.fdopen(fd,"w",encoding="utf-8") as f:json.dump(data,f,ensure_ascii=False)
        os.replace(tmp,config)
    finally:
        if os.path.exists(tmp):os.remove(tmp)
