"""Format de publication Atelier. La signature Ed25519 couvre la version et le SHA-256."""
import os, re, json, hashlib, base64, tempfile
from pathlib import Path
from cryptography.hazmat.primitives import serialization
from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey, Ed25519PublicKey
from cryptography.exceptions import InvalidSignature

MAX_EXE=300*1024*1024
MAX_MANIFEST=32768
ROOT=Path(os.environ.get("APPDATA") or Path.home())/"AirvaultGarage"
KEYDIR=ROOT/"updates"
PRIVATE=KEYDIR/"publisher_private.pem"
TRUST=KEYDIR/"trusted_public.pem"

def version_tuple(v):
    if not isinstance(v,str) or not re.fullmatch(r"(0|[1-9][0-9]{0,3})\.(0|[1-9][0-9]{0,3})\.(0|[1-9][0-9]{0,3})",v):
        raise ValueError("Version attendue : 10.1.0 (trois nombres).")
    return tuple(map(int,v.split(".")))

def canonical(d):
    return json.dumps(d,ensure_ascii=False,sort_keys=True,separators=(",",":")).encode("utf-8")

def atomic(path,data):
    path=Path(path);path.parent.mkdir(parents=True,exist_ok=True)
    fd,tmp=tempfile.mkstemp(dir=path.parent,prefix=".atelier-")
    try:
        with os.fdopen(fd,"wb") as w:w.write(data)
        os.replace(tmp,path)
    finally:
        if os.path.exists(tmp):os.remove(tmp)

def key_bytes(pub):
    return pub.public_bytes(serialization.Encoding.PEM,serialization.PublicFormat.SubjectPublicKeyInfo)

def parse_public(data):
    pub=serialization.load_pem_public_key(data)
    if not isinstance(pub,Ed25519PublicKey):raise ValueError("Clé publique Ed25519 attendue.")
    return pub

def fingerprint(pub):
    raw=pub.public_bytes(serialization.Encoding.Raw,serialization.PublicFormat.Raw)
    return hashlib.sha256(raw).hexdigest().upper()

def private_key(create=False):
    if not PRIVATE.exists() and create:
        KEYDIR.mkdir(parents=True,exist_ok=True)
        k=Ed25519PrivateKey.generate()
        raw=k.private_bytes(serialization.Encoding.PEM,serialization.PrivateFormat.PKCS8,serialization.NoEncryption())
        # Création exclusive : ne jamais écraser une clé de publication existante.
        fd=os.open(PRIVATE,os.O_WRONLY|os.O_CREAT|os.O_EXCL,0o600)
        with os.fdopen(fd,"wb") as f:f.write(raw)
    if not PRIVATE.exists():raise ValueError("Créez d’abord la clé de publication.")
    k=serialization.load_pem_private_key(PRIVATE.read_bytes(),password=None)
    if not isinstance(k,Ed25519PrivateKey):raise ValueError("Clé de publication invalide.")
    return k

def trusted():
    if not TRUST.exists():raise ValueError("Importez la clé publique officielle de l’atelier.")
    return parse_public(TRUST.read_bytes())

def file_identity(path):
    h=hashlib.sha256();size=0
    with open(path,"rb") as f:
        if f.read(2)!=b"MZ":raise ValueError("L’exécutable doit être un fichier Windows valide (MZ).")
        f.seek(0)
        for block in iter(lambda:f.read(1024*1024),b""):
            size+=len(block)
            if size>MAX_EXE:raise ValueError("Exécutable trop volumineux (300 Mio maximum).")
            h.update(block)
    if size<1024:raise ValueError("Exécutable incomplet.")
    return size,h.hexdigest()

def validate(m):
    if not isinstance(m,dict) or set(m)!={"app","version","file","size","sha256","notes"}:raise ValueError("Manifest invalide.")
    if m["app"]!="Atelier":raise ValueError("La publication ne concerne pas Atelier.")
    version_tuple(m["version"])
    if type(m["size"]) is not int or not 1024<=m["size"]<=MAX_EXE:raise ValueError("Taille de mise à jour invalide.")
    if not isinstance(m["sha256"],str) or not re.fullmatch("[0-9a-f]{64}",m["sha256"]):raise ValueError("SHA-256 invalide.")
    if m["file"]!=f"Atelier-{m['version']}-{m['sha256'][:16]}.exe":raise ValueError("Nom de fichier de publication invalide.")
    if not isinstance(m["notes"],str) or len(m["notes"])>4000:raise ValueError("Notes de version invalides.")
    return m

def sign_release(path,version,notes,key):
    version_tuple(version);size,sha=file_identity(path)
    m=validate(dict(app="Atelier",version=version,file=f"Atelier-{version}-{sha[:16]}.exe",size=size,sha256=sha,notes=notes or ""))
    return canonical({"manifest":m,"signature":base64.b64encode(key.sign(canonical(m))).decode("ascii")})

def verified(raw,pub):
    if not isinstance(raw,bytes) or len(raw)>MAX_MANIFEST:raise ValueError("Manifest trop volumineux ou absent.")
    try:
        envelope=json.loads(raw)
        if set(envelope)!={"manifest","signature"}:raise ValueError("Enveloppe de publication invalide.")
        m=validate(envelope["manifest"])
        sig=base64.b64decode(envelope["signature"],validate=True)
        pub.verify(sig,canonical(m))
    except (InvalidSignature,ValueError,TypeError,KeyError,AttributeError) as e:
        raise ValueError("Publication non valide : signature non reconnue ou manifeste corrompu.") from e
    return m

def verify_file(path,m):
    size,sha=file_identity(path)
    if size!=m["size"] or sha!=m["sha256"]:raise ValueError("Le fichier téléchargé ne correspond pas à la publication signée.")
    return True
