"""Outil de compilation : choisir une version puis créer la fiche SHA de publication."""
import sys,json
from pathlib import Path
from release_security import version_tuple,file_identity
from app_version import VERSION
if len(sys.argv)>1 and sys.argv[1]=="--receipt":
    p=Path("dist/Atelier.exe");size,sha=file_identity(p)
    # Relire le fichier version (ce processus est distinct de la phase de choix).
    Path("dist/Atelier.release.json").write_text(json.dumps({"version":VERSION,"size":size,"sha256":sha},indent=2),encoding="utf-8")
    print("Fiche de publication : dist/Atelier.release.json")
else:
    v=input(f"Version a compiler [{VERSION}] : ").strip() or VERSION
    version_tuple(v)
    Path("app_version.py").write_text(f'VERSION = "{v}"\n',encoding="utf-8")
    # Supprimer le cache éventuel avant une seconde compilation très rapide.
    for p in Path("__pycache__").glob("app_version.*.pyc"):p.unlink()
    print("Compilation de la version",v)
