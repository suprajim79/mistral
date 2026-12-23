# -*- coding: utf-8 -*-
"""Stock, Parc poids lourds et Atelier - Airvault.
Tkinter + SQLite (inclus avec Python) ; export Excel : pip install openpyxl
Les données sont dans stock.db (et le dossier documents\\) à côté de ce script / de l'exe.
Un petit serveur local intégré permet à l'application Android de lire et modifier la même base."""
import sqlite3, json, calendar, os, sys, shutil, socket, threading, secrets, base64, mimetypes, hmac, time, zipfile, subprocess, tempfile, re, io, uuid, ftplib
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP, InvalidOperation
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs, quote
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog
from form_controls import DateField,NamedField,is_date,entity_map,value_label,create_record,restore_grab,fit_window
import directories as directory

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
except ImportError:
    Workbook = None

if __name__ == "__main__":
    from airvault_garage import main
    main()
    sys.exit(0)

FROZEN = getattr(sys, "frozen", False)
# dossier des données : à côté du .exe une fois compilé, à côté du script sinon
APP_DIR = os.path.dirname(sys.executable) if FROZEN else os.path.dirname(os.path.abspath(__file__))
CONFIG = os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"), "AirvaultGarage", "config.json")  # commun à tous les logiciels Airvault de ce PC


def _data_dir():
    """Dossier de stock.db : celui choisi dans la configuration du PC, sinon le dossier du programme."""
    try:
        with open(CONFIG, encoding="utf-8") as f: d = json.load(f).get("data_dir")
        if d and os.path.isdir(d): return d
    except Exception:
        pass
    return APP_DIR


BASE = _data_dir()
RES = getattr(sys, "_MEIPASS", APP_DIR)  # ressources embarquées dans l'exe (icône, page mobile)
FTP_DEFAULT = {"enabled": False, "host": "", "port": 21, "user": "", "password": "", "folder": "/airvault", "tls": False, "passive": True}


def ftp_load():
    """Réglages FTP (dans la configuration du PC, pas dans la base : on doit les connaître avant d'ouvrir la base)."""
    cfg = dict(FTP_DEFAULT)
    try:
        with open(CONFIG, encoding="utf-8") as f: cfg.update(json.load(f).get("ftp") or {})
    except Exception:
        pass
    return cfg


def ftp_save(cfg):
    data = {}
    try:
        with open(CONFIG, encoding="utf-8") as f: data = json.load(f)
    except Exception:
        pass
    data["ftp"] = cfg; os.makedirs(os.path.dirname(CONFIG), exist_ok=True)
    with open(CONFIG, "w", encoding="utf-8") as f: json.dump(data, f)


FTP = ftp_load()
FTP_ON = bool(FTP.get("enabled") and FTP.get("host"))
FTP_DIR = os.path.join(BASE, "ftp_cache")  # copie de travail locale quand la base est sur un serveur FTP
DB = os.path.join(FTP_DIR, "stock.db") if FTP_ON else os.path.join(BASE, "stock.db")
DOCS = os.path.join(BASE, "documents")  # PDF associés aux outils de l'atelier
ICON = "icone_appli_airvault.ico"
APP_ID = "Airvault.StockParc"
TITLE = "Stock et Parc PL - Airvault"

# (entretien, tous les km, tous les mois) - modifiables ensuite dans l'application
DEF = [("Vidange moteur", 50000, 12), ("Vidange boîte", 150000, 24), ("Vidange pont", 150000, 24),
       ("Contrôle technique (Mines)", 0, 12), ("Tachygraphe (étalonnage)", 0, 24), ("Freins / plaquettes", 60000, 12)]
ETAT = ["OK", "À prévoir", "En retard"]
TAGS = ["ok", "wa", "ko"]
# listes déroulantes gérées dans l'onglet « Listes » : type -> titre ; type -> colonne de la table parts
LISTS = {"family": "Familles", "location": "Emplacements", "unit": "Unités", "supplier": "Fournisseurs"}
PCOL = {"family": "family", "location": "loc", "unit": "unit", "supplier": "sup"}
DEF_UNITS = ["pièces", "Litres", "kg", "mètres", "boîtes", "lots", "paires"]
DOC_KINDS = ["Homologation", "Contrôle", "Facture", "Garantie", "Notice", "Autre"]


# ================= FTP : la base de données (et ses sauvegardes) sur un serveur =================
# SQLite ne sait pas travailler directement sur un serveur FTP : le logiciel garde une COPIE DE TRAVAIL locale (ftp_cache\stock.db) et la
# synchronise avec le serveur. Avant chaque écriture : verrou sur le serveur + récupération de la dernière version. Après : envoi.
# Si le serveur est injoignable, les écritures sont refusées (lecture seule) plutôt que de créer deux versions divergentes.
FTP_STATE = {"msg": "", "busy": False, "last_check": 0.0, "pending": None, "pending_ver": "", "pending_base": "", "last_backup": 0.0}
FTP_LOCK_TTL = 60  # un verrou plus ancien que 60 s est considéré comme périmé (poste planté)
FTP_ME = f"{socket.gethostname()}-{os.getpid()}"
_ftp_mutex = threading.RLock()


class FtpSession:
    """Une connexion FTP (ou FTPS explicite) positionnée dans le dossier de travail du serveur."""
    def __init__(self, cfg=None):
        c = cfg or FTP
        try:
            ftp = (ftplib.FTP_TLS if c.get("tls") else ftplib.FTP)()
            ftp.connect(c["host"], int(c["port"]), timeout=12); ftp.login(c["user"], c["password"])
            if c.get("tls"): ftp.prot_p()
            ftp.set_pasv(bool(c.get("passive", True))); self.ftp = ftp; self.cd(c.get("folder") or "/")
        except (OSError, ftplib.Error) as e:
            raise ValueError(f"Serveur FTP injoignable ou refusé : {e}")

    def cd(self, folder, create=True):
        f = self.ftp; folder = folder.replace("\\", "/")
        if folder.startswith("/"): f.cwd("/")
        for part in [x for x in folder.split("/") if x]:
            try: f.cwd(part)
            except ftplib.error_perm:
                if not create: raise
                f.mkd(part); f.cwd(part)

    def read(self, name):
        buf = io.BytesIO()
        try: self.ftp.retrbinary("RETR " + name, buf.write)
        except ftplib.error_perm: return None  # 550 : fichier absent
        return buf.getvalue()

    def write(self, name, data): self.ftp.storbinary("STOR " + name, io.BytesIO(data))

    def download(self, name, path):
        try:
            with open(path, "wb") as f: self.ftp.retrbinary("RETR " + name, f.write)
        except ftplib.error_perm:
            try: os.remove(path)
            except OSError: pass
            return False
        return True

    def upload(self, path, name):
        with open(path, "rb") as f: self.ftp.storbinary("STOR " + name + ".part", f)  # envoi sous un nom temporaire puis renommage
        self.delete(name); self.ftp.rename(name + ".part", name)

    def delete(self, name):
        try: self.ftp.delete(name)
        except ftplib.error_perm: pass

    def names(self):
        try: return [os.path.basename(n) for n in self.ftp.nlst()]
        except ftplib.error_perm: return []

    def close(self):
        try: self.ftp.quit()
        except Exception:
            try: self.ftp.close()
            except Exception: pass


def _ver_path(): return os.path.join(FTP_DIR, "last.ver")
def _dirty_path(): return os.path.join(FTP_DIR, "dirty")


def _last_ver():
    try:
        with open(_ver_path(), encoding="utf-8") as f: return f.read().strip()
    except OSError: return ""


def _set_ver(v):
    os.makedirs(FTP_DIR, exist_ok=True)
    with open(_ver_path(), "w", encoding="utf-8") as f: f.write(v or "")


def _set_dirty(on):
    if on: os.makedirs(FTP_DIR, exist_ok=True); open(_dirty_path(), "w").close()
    else:
        try: os.remove(_dirty_path())
        except OSError: pass


def ftp_test(cfg):
    """Teste login, écriture, lecture et suppression d’un fichier UNIQUE, sans toucher stock.db."""
    if not cfg.get("host") or not cfg.get("user"): raise ValueError("Le serveur et l’utilisateur sont obligatoires.")
    name = "airvault_test_"+uuid.uuid4().hex+".tmp"
    sess = FtpSession(cfg)
    try:
        token = secrets.token_bytes(24); sess.write(name,token)
        if sess.read(name) != token: raise ValueError("Le fichier de test ne peut pas être relu correctement.")
        # Ne pas masquer un échec de suppression.
        sess.ftp.delete(name)
        return "stock.db" in sess.names()
    except (OSError,ftplib.Error) as e:
        try: sess.delete(name)
        except Exception: pass
        raise ValueError(f"Test FTP impossible : {e}")
    finally:
        try: sess.delete(name)
        except Exception: pass
        sess.close()


def ftp_remote_ver(s):
    b = s.read("stock.db.ver")
    return b.decode("utf-8", "ignore").strip() if b else ""


def ftp_lock(s):
    """Prend le verrou d'écriture sur le serveur (fichier stock.db.lock). Attend jusqu'à 8 s si un autre poste écrit."""
    end = time.time() + 8
    while True:
        raw, busy = s.read("stock.db.lock"), False
        if raw:
            try:
                owner, ts = raw.decode("utf-8", "ignore").split("|"); busy = owner != FTP_ME and time.time() - float(ts) < FTP_LOCK_TTL
            except ValueError: busy = False
        if not busy:
            s.write("stock.db.lock", f"{FTP_ME}|{time.time()}".encode()); time.sleep(0.25)
            if (s.read("stock.db.lock") or b"").decode("utf-8", "ignore").split("|")[0] == FTP_ME: return
        if time.time() > end: raise ValueError("La base est en cours de modification par un autre poste. Réessayez dans un instant.")
        time.sleep(0.7)


def ftp_unlock(s):
    try: s.delete("stock.db.lock")
    except Exception: pass


def _apply_db(path, conn):
    """Remplace le contenu de la base de conn par celui du fichier path."""
    src = sqlite3.connect(path)
    try:
        if not {"parts", "moves"} <= {r[0] for r in src.execute("select name from sqlite_master")}: raise ValueError("Le fichier de base reçu du serveur est invalide.")
        if unified_schema(conn) and not unified_schema(src): raise ValueError("Le serveur utilise une ancienne version de la base. Mettez tous les postes à jour.")
        src.backup(conn)
    finally: src.close()


def _push(s, conn):
    os.makedirs(FTP_DIR, exist_ok=True); snap = os.path.join(FTP_DIR, "push.tmp"); dst = sqlite3.connect(snap)
    try: sqlite3.Connection.backup(conn, dst)
    finally: dst.close()
    s.upload(snap, "stock.db"); ver = uuid.uuid4().hex; s.write("stock.db.ver", ver.encode()); _set_ver(ver); _set_dirty(False)
    try: os.remove(snap)
    except OSError: pass


def _pull(s, conn):
    rv = ftp_remote_ver(s); os.makedirs(FTP_DIR, exist_ok=True); tmp = os.path.join(FTP_DIR, "pull.tmp")
    if not s.download("stock.db", tmp): return False
    _apply_db(tmp, conn); _set_ver(rv or _last_ver())
    try: os.remove(tmp)
    except OSError: pass
    return True


def _reconcile(s, conn):
    """Met la copie locale à jour avant d'écrire : envoie nos modifications restées en attente, ou récupère celles des autres postes."""
    rv, lv = ftp_remote_ver(s), _last_ver()
    if not rv: _push(s, conn); return  # serveur vide : on y dépose la base
    if os.path.exists(_dirty_path()):
        if rv == lv: _push(s, conn); return  # personne d'autre n'a écrit : on envoie
        os.makedirs(AUTOBAK, exist_ok=True)  # conflit : modifications locales non envoyées ET nouvelle version sur le serveur
        keep = os.path.join(AUTOBAK, f"stock_conflit-ftp_{datetime.now():%Y%m%d-%H%M%S}.db"); d = sqlite3.connect(keep)
        try: sqlite3.Connection.backup(conn, d)
        finally: d.close()
        _set_dirty(False); _pull(s, conn)
        FTP_STATE["msg"] = f"Conflit de synchronisation : vos modifications non envoyées sont conservées dans {keep} (Paramètres avancés > Fusionner des sauvegardes)."
        return
    if rv != lv: _pull(s, conn)


def ftp_before_write(conn):
    """Appelé juste avant la première écriture d'une transaction. Lève ValueError (écriture annulée) si le serveur est injoignable ou occupé."""
    if not _ftp_mutex.acquire(timeout=30): raise ValueError("Synchronisation FTP occupée, réessayez dans un instant.")
    s, locked = None, False
    try:
        try:
            s = FtpSession(); ftp_lock(s); locked = True; _reconcile(s, conn)
        except (OSError, ftplib.Error) as e:
            raise ValueError(f"Serveur FTP injoignable : écriture annulée ({e})")
        conn._ftp = s
    except BaseException:
        if s:
            if locked: ftp_unlock(s)
            s.close()
        _ftp_mutex.release(); raise


def ftp_after_commit(conn):
    s, conn._ftp = conn._ftp, None
    try:
        try: _push(s, conn)
        except Exception as e:  # les données sont déjà enregistrées localement : on réessaiera
            _set_dirty(True); FTP_STATE["msg"] = f"Modifications enregistrées localement mais pas encore envoyées au serveur FTP ({e}). Nouvel essai automatique."
    finally:
        ftp_unlock(s); s.close(); _ftp_mutex.release()


def ftp_abort(conn):
    s, conn._ftp = conn._ftp, None
    if s: ftp_unlock(s); s.close(); _ftp_mutex.release()


def ftp_startup():
    """Avant l'ouverture de la base : récupère la base du serveur, ou l'y dépose si le serveur est vide."""
    os.makedirs(FTP_DIR, exist_ok=True); os.makedirs(AUTOBAK, exist_ok=True)
    try: s = FtpSession()
    except ValueError as e:
        FTP_STATE["msg"] = f"{e}\nLa base est en lecture seule (dernière copie locale) tant que le serveur est injoignable."; return
    locked = False
    try:
        has_db, rv, lv, local, dirty = "stock.db" in s.names(), ftp_remote_ver(s), _last_ver(), os.path.exists(DB), os.path.exists(_dirty_path())
        stamp = f"{datetime.now():%Y%m%d-%H%M%S}"
        if has_db and (rv != lv or not local):
            if local: shutil.copy2(DB, os.path.join(AUTOBAK, f"stock_cache-avant-synchro_{stamp}.db"))
            tmp = DB + ".dl"
            if not s.download("stock.db", tmp): raise ValueError("Téléchargement de la base impossible.")
            try: os.remove(DB + "-journal")
            except OSError: pass
            os.replace(tmp, DB); _set_ver(rv); _set_dirty(False)
            if dirty and local: FTP_STATE["msg"] = f"Vos modifications non envoyées (avant la reconnexion) sont conservées dans {AUTOBAK} (stock_cache-avant-synchro_{stamp}.db) : utilisez « Fusionner des sauvegardes »."
        elif has_db and dirty or not has_db:
            seed = DB if local else (os.path.join(BASE, "stock.db") if os.path.exists(os.path.join(BASE, "stock.db")) else None)
            if seed:
                if seed != DB: shutil.copy2(seed, DB)
                ftp_lock(s); locked = True; c = sqlite3.connect(DB)
                try: _push(s, c)
                finally: c.close()
    except (OSError, ftplib.Error, ValueError, sqlite3.Error) as e:
        FTP_STATE["msg"] = f"Synchronisation FTP au démarrage impossible : {e}"
    finally:
        if locked: ftp_unlock(s)
        s.close()


def ftp_push_now(conn):
    """Après la création / migration du schéma au démarrage : synchronise puis envoie la base."""
    if not FTP_ON or not _ftp_mutex.acquire(timeout=30): return
    s, locked = None, False
    try:
        s = FtpSession(); ftp_lock(s); locked = True; _reconcile(s, conn); _push(s, conn)
    except Exception as e:
        FTP_STATE["msg"] = f"Synchronisation FTP impossible : {e}"
    finally:
        if s:
            if locked: ftp_unlock(s)
            s.close()
        _ftp_mutex.release()


def _retry_dirty(s):
    if not _ftp_mutex.acquire(timeout=5): return
    locked = False; c = None
    try:
        ftp_lock(s); locked = True; c = open_db(); c.guard = False; _reconcile(s, c)
        if not os.path.exists(_dirty_path()) and FTP_STATE["msg"].startswith("Modifications enregistrées localement"): FTP_STATE["msg"] = ""
    finally:
        if c: c.close()
        if locked: ftp_unlock(s)
        _ftp_mutex.release()


def _ftp_check():
    """Tâche de fond : le serveur a-t-il une version plus récente ? Si oui, la télécharge (appliquée ensuite par ftp_poll)."""
    try:
        s = FtpSession()
        try:
            rv, lv = ftp_remote_ver(s), _last_ver()
            if os.path.exists(_dirty_path()): _retry_dirty(s)
            elif rv and rv != lv:
                tmp = os.path.join(FTP_DIR, "pull_bg.tmp")
                if s.download("stock.db", tmp) and ftp_remote_ver(s) == rv: FTP_STATE.update(pending=tmp, pending_ver=rv, pending_base=lv)
        finally: s.close()
        if FTP_STATE["msg"].startswith("Serveur FTP injoignable"): FTP_STATE["msg"] = ""
    except (OSError, ftplib.Error, ValueError) as e:
        FTP_STATE["msg"] = f"Serveur FTP injoignable : {e}"
    finally:
        FTP_STATE["busy"] = False


def ftp_poll(conn):
    """À appeler régulièrement depuis l'interface (fil principal). Retourne True si la base locale vient d'être mise à jour depuis le serveur."""
    if not FTP_ON: return False
    changed, p = False, FTP_STATE["pending"]
    if p:
        FTP_STATE["pending"] = None
        if os.path.exists(p) and _last_ver() == FTP_STATE["pending_base"] and not conn.in_transaction and _ftp_mutex.acquire(blocking=False):
            try: _apply_db(p, conn); _set_ver(FTP_STATE["pending_ver"]); changed = True
            except Exception as e: FTP_STATE["msg"] = str(e)
            finally: _ftp_mutex.release()
        try: os.remove(p)
        except OSError: pass
    if time.time() - FTP_STATE["last_check"] > 15 and not FTP_STATE["busy"]:
        FTP_STATE["last_check"] = time.time(); FTP_STATE["busy"] = True; threading.Thread(target=_ftp_check, daemon=True).start()
    return changed


def ftp_suffix():
    """Fin du titre de fenêtre : état de la synchronisation FTP."""
    if not FTP_ON: return ""
    return f"  –  FTP ⚠ {FTP_STATE['msg'].splitlines()[0][:80]}" if FTP_STATE["msg"] else f"  –  FTP {FTP['host']} ✓"


def ftp_backup_async(path, force=False):
    """Envoie une copie de sauvegarde sur le serveur (dossier backups\\), au plus une toutes les 30 min sauf force. Garde les 60 dernières de chaque type."""
    if not FTP_ON or (not force and time.time() - FTP_STATE["last_backup"] < 1800): return
    FTP_STATE["last_backup"] = time.time()

    def work():
        try:
            s = FtpSession()
            try:
                s.cd("backups"); s.upload(path, os.path.basename(path)); names = s.names()
                for prefix in ("stock_", "sauvegarde"):
                    for n in sorted(x for x in names if x.startswith(prefix) and not x.endswith(".part"))[:-60]: s.delete(n)
            finally: s.close()
        except Exception:
            pass
    threading.Thread(target=work, daemon=True).start()


# ---------- sauvegarde automatique avant toute écriture ----------
AUTOBAK = os.path.join(BASE, "sauvegardes_auto")  # copies de la base prises juste avant chaque écriture
INVOICES = os.path.join(BASE, "factures_pdf")      # PDF des factures émises (archivage)
KEEP_BACKUPS = 300                                 # nombre de copies conservées (les plus anciennes sont supprimées)
WRITE_RE = re.compile(r"\s*(insert|update|delete|replace|create|alter|drop|begin)\b", re.I)


def snapshot(c):
    """Copie complète de la base dans sauvegardes_auto\\. Lève ValueError si la copie échoue (l'écriture est alors annulée)."""
    try:
        os.makedirs(AUTOBAK, exist_ok=True)
        name = f"stock_{datetime.now():%Y%m%d-%H%M%S-%f}"[:-3] + f"-{secrets.token_hex(1)}.db"
        dst = sqlite3.connect(os.path.join(AUTOBAK, name))
        try: sqlite3.Connection.backup(c, dst)
        finally: dst.close()
        olds = sorted(f for f in os.listdir(AUTOBAK) if f.startswith("stock_") and f.endswith(".db"))
        for f in olds[:-KEEP_BACKUPS]:
            try: os.remove(os.path.join(AUTOBAK, f))
            except OSError: pass
        if FTP_ON: ftp_backup_async(os.path.join(AUTOBAK, name))
    except Exception as e:
        raise ValueError(f"Sauvegarde automatique impossible, écriture annulée : {e}")


class Conn(sqlite3.Connection):
    """Connexion qui, avant la première écriture de chaque transaction : se synchronise avec le serveur FTP (si actif) puis sauvegarde la base ; après le commit : envoie la base au serveur."""
    guard = True
    _ftp = None

    def execute(self, sql, *a):
        if self.guard and not self.in_transaction and WRITE_RE.match(sql):
            if FTP_ON: ftp_before_write(self)
            try: snapshot(self)
            except BaseException:
                if self._ftp is not None: ftp_abort(self)
                raise
        return super().execute(sql, *a)

    def commit(self):
        super().commit()
        if self._ftp is not None: ftp_after_commit(self)

    def rollback(self):
        super().rollback()
        if self._ftp is not None: ftp_abort(self)

    def close(self):
        if self._ftp is not None: ftp_abort(self)
        super().close()


def open_db():
    c = sqlite3.connect(DB, timeout=10, factory=Conn)
    c.row_factory = sqlite3.Row
    c.execute("pragma foreign_keys=on")
    return c


if FTP_ON: ftp_startup()  # récupère (ou dépose) la base sur le serveur avant de l'ouvrir
con = open_db()  # connexion de l'interface PC (le serveur ouvre ses propres connexions)


def res(name): return os.path.join(RES, name)


# ---------- utilitaires ----------
def today(): return date.today().isoformat()
def fmt(iso): return datetime.strptime(iso, "%Y-%m-%d").strftime("%d/%m/%Y") if iso else ""
def kfmt(n): return f"{n:,}".replace(",", " ")


def parse_date(s):
    for f in ("%d/%m/%Y", "%Y-%m-%d"):
        try: return datetime.strptime(s.strip(), f).date().isoformat()
        except ValueError: pass
    return None


def num(s, d=0):
    s = str(s).strip().replace(" ", "").replace("\u00a0", "")
    if s == "": return d
    try: return int(s)
    except ValueError: return None


def add_months(d, n):
    y, m = d.year + (d.month - 1 + n) // 12, (d.month - 1 + n) % 12 + 1
    return date(y, m, min(d.day, calendar.monthrange(y, m)[1]))


def chk(v, t):
    """Retourne (km restants, jours restants, niveau 0=OK 1=à prévoir 2=en retard)."""
    kl = t["last_km"] + t["every_km"] - v["km"] if t["every_km"] else None
    dd = (add_months(date.fromisoformat(t["last_date"]), t["every_months"]) - date.today()).days if t["every_months"] else None
    lvl = 0
    if (kl is not None and kl < 0) or (dd is not None and dd < 0): lvl = 2
    elif (kl is not None and kl <= t["warn_km"] + v["extra_km"]) or (dd is not None and dd <= t["warn_days"] + v["extra_days"]): lvl = 1
    return kl, dd, lvl


def due_text(kl, dd):
    p = []
    if kl is not None: p.append(f"{kfmt(-kl)} km dépassés" if kl < 0 else f"dans {kfmt(kl)} km")
    if dd is not None: p.append(f"{-dd} j de retard" if dd < 0 else f"dans {dd} j")
    return " / ".join(p)


def next_text(t):
    p = []
    if t["every_km"]: p.append(kfmt(t["last_km"] + t["every_km"]) + " km")
    if t["every_months"]: p.append(fmt(add_months(date.fromisoformat(t["last_date"]), t["every_months"]).isoformat()))
    return " / ".join(p)


def etat_stock(p): return "Rupture" if p["qty"] <= 0 else "Stock bas" if p["qty"] <= p["min"] else "OK"



# ---------- base de données : structure, réglages, listes ----------
def get_setting(c, k, d=None):
    r = c.execute("select value from settings where key=?", (k,)).fetchone()
    return r[0] if r else d


def set_setting(c, k, v):
    c.execute("insert or replace into settings(key,value) values(?,?)", (k, str(v))); c.commit()


def sync_lists(c):
    """Toute valeur déjà utilisée par une pièce est automatiquement ajoutée aux listes."""
    for kind, col in PCOL.items():
        c.execute(f"insert or ignore into lists(kind,name) select '{kind}', {col} from parts where {col} is not null and {col}<>''")
    c.execute("insert or ignore into lists(kind,name) select 'supplier', sup from moves where sup is not null and sup<>''")
    directory.sync_suppliers(c)


def site_load():
    """Identité du site LOCAL au PC, même si les données sont sur un FTP partagé."""
    try:
        with open(CONFIG,encoding="utf-8") as f: return dict(json.load(f).get("site") or {})
    except (OSError,ValueError,TypeError): return {}


def site_save(site):
    data={}
    try:
        with open(CONFIG,encoding="utf-8") as f: data=json.load(f)
    except FileNotFoundError: pass
    data["site"]=site
    os.makedirs(os.path.dirname(CONFIG),exist_ok=True)
    fd,tmp=tempfile.mkstemp(dir=os.path.dirname(CONFIG),suffix=".tmp")
    try:
        with os.fdopen(fd,"w",encoding="utf-8") as f: json.dump(data,f,ensure_ascii=False)
        os.replace(tmp,CONFIG)
    finally:
        if os.path.exists(tmp): os.remove(tmp)


def site_agenda_key(site=None):
    """Le même identifiant sur différents postes d'un atelier donne le même agenda."""
    import unicodedata
    site = site_load() if site is None else site
    if not site.get("configured"): return None
    raw = site.get("agenda_key") or " ".join(str(site.get(k) or "") for k in ("zip","city","address"))
    return " ".join(re.sub(r"[^a-z0-9]+"," ",unicodedata.normalize("NFKD",raw).encode("ascii","ignore").decode().lower()).split()) or None


def unified_schema(c):
    r=c.execute("select type from sqlite_master where name='vehicles'").fetchone()
    return bool(r and r[0]=="view" and c.execute("select 1 from sqlite_master where name='appointments'").fetchone() and c.execute("select 1 from sqlite_master where name='direct_bl'").fetchone() and c.execute("select 1 from sqlite_master where name='drivers'").fetchone() and "site_key" in {r[1] for r in c.execute("pragma table_info(appointments)")} and "hourly_cents" in {r[1] for r in c.execute("pragma table_info(labor)")})


def initialize_database(c):
    """Sauvegarde et migre sous le même verrou FTP que l'envoi, si FTP actif."""
    if not FTP_ON:
        if os.path.getsize(DB)>0: snapshot(c)
        init_db(c); return
    sess=None; locked=False
    try:
        sess=FtpSession(); ftp_lock(sess); locked=True
        _reconcile(sess,c)
        if os.path.getsize(DB)>0: snapshot(c)
        init_db(c)
        try: _push(sess,c)
        except Exception as e:
            _set_dirty(True); FTP_STATE["msg"]=f"Migration enregistrée en local, en attente d’envoi FTP : {e}"
    except Exception as e:
        if not unified_schema(c): raise ValueError(f"Impossible d’initialiser la base V10. Connectez le FTP et fermez les autres postes avant la migration : {e}") from e
        FTP_STATE["msg"]=f"Serveur FTP injoignable ou incompatible : {e}"
    finally:
        if sess:
            if locked: ftp_unlock(sess)
            sess.close()


def init_db(c=None):
    c = c or con; prev = getattr(c, "guard", True); c.guard = False
    try: _init_db(c)
    finally: c.guard = prev


def _init_db(c):
    c.executescript("""
    create table if not exists parts(ref text primary key, name text, loc text default '', qty integer default 0, min integer default 0);
    create table if not exists moves(id integer primary key autoincrement, date text, type text, ref text, name text, qty integer,
        bl text default '', sup text default '', plate text default '', note text default '');
    create table if not exists vehicles(id integer primary key autoincrement, plate text unique, model text default '', driver text default '',
        km integer default 0, extra_km integer default 0, extra_days integer default 0);
    create table if not exists tasks(id integer primary key autoincrement, vehicle_id integer references vehicles(id) on delete cascade,
        label text, every_km integer default 0, every_months integer default 0, warn_km integer default 2000, warn_days integer default 30,
        last_km integer default 0, last_date text);
    create table if not exists lists(kind text not null, name text not null, primary key(kind, name));
    create table if not exists settings(key text primary key, value text);
    create table if not exists tools(id integer primary key autoincrement, ref text default '', name text, brand text default '', serial text default '',
        buy_date text, ctrl_date text, ctrl_months integer default 0, note text default '');
    create table if not exists tool_docs(id integer primary key autoincrement, tool_id integer references tools(id) on delete cascade,
        kind text default 'Autre', filename text, path text, added text);
 
    create table if not exists customers(id integer primary key autoincrement, name text not null, is_company integer default 1, siren text default '', vat text default '',
        address text default '', zip text default '', city text default '', country text default 'France', delivery text default '', email text default '', phone text default '',
        pay_days integer, notes text default '');
    create table if not exists invoices(id integer primary key autoincrement, kind text default 'facture', status text default 'draft', number text, year integer, seq integer,
        customer_id integer references customers(id), created text, issue_date text, service_date text, due_date text, pay_days integer default 0, pay_method text default '',
        po_number text default '', notes text default '', credit_of integer references invoices(id), total_ht integer default 0, total_tva integer default 0, total_ttc integer default 0,
        paid_date text, seller_json text, customer_json text);
    create table if not exists invoice_lines(id integer primary key autoincrement, invoice_id integer not null references invoices(id) on delete cascade, pos integer default 0,
        kind text default 'prestation', ref text default '', label text, qty text default '1', unit text default '', price_cents integer default 0, vat text default '20');
    create unique index if not exists inv_seq on invoices(kind, year, seq) where number is not null;
    create trigger if not exists inv_no_delete before delete on invoices when old.status<>'draft'
        begin select raise(abort, 'Une facture émise ne peut pas être supprimée (numérotation continue) : créez un avoir.'); end;
    create trigger if not exists inv_no_edit before update on invoices when old.status<>'draft' and (new.number is not old.number or new.issue_date is not old.issue_date
        or new.total_ht is not old.total_ht or new.total_tva is not old.total_tva or new.total_ttc is not old.total_ttc or new.customer_json is not old.customer_json
        or new.seller_json is not old.seller_json or new.kind is not old.kind or new.credit_of is not old.credit_of or new.customer_id is not old.customer_id)
        begin select raise(abort, 'Une facture émise ne peut plus être modifiée : créez un avoir.'); end;
    create trigger if not exists line_no_ins before insert on invoice_lines when (select status from invoices where id=new.invoice_id)<>'draft'
        begin select raise(abort, 'Une facture émise ne peut plus être modifiée.'); end;
    create trigger if not exists line_no_upd before update on invoice_lines when (select status from invoices where id=old.invoice_id)<>'draft'
        begin select raise(abort, 'Une facture émise ne peut plus être modifiée.'); end;
    create trigger if not exists line_no_del before delete on invoice_lines when (select status from invoices where id=old.invoice_id)<>'draft'
        begin select raise(abort, 'Une facture émise ne peut plus être modifiée.'); end;
    create table if not exists suppliers(id integer primary key autoincrement, name text not null, contact text default '', phone text default '', email text default '',
        address text default '', zip text default '', city text default '', notes text default '');
    create table if not exists cust_vehicles(id integer primary key autoincrement, park_no text default '', plate text not null, owner_id integer references customers(id), brand text default '',
        model text default '', version text default '', vin text default '', first_reg text, fuel text default '', km integer default 0, notes text default '', active integer default 1);
    create table if not exists labor(id integer primary key autoincrement, ref text default '', label text not null, rate_code text default 'T1', hours text default '1');
    """)
    cols = {r[1] for r in c.execute("pragma table_info(parts)")}  # mise à jour d'une ancienne base
    for col in ("family", "unit", "sup"):
        if col not in cols: c.execute(f"alter table parts add column {col} text default ''")
    for col in ("sale_cents", "buy_cents"):  # prix de vente / d'achat HT des articles (en centimes)
        if col not in cols: c.execute(f"alter table parts add column {col} integer default 0")
    icols = {r[1] for r in c.execute("pragma table_info(invoices)")}
    for col, ddl in (("vehicle_id", "integer"), ("km", "integer default 0"), ("doc_state", "text default ''"), ("source_id", "integer"), ("vehicle_json", "text")):
        if col not in icols: c.execute(f"alter table invoices add column {col} {ddl}")
    if "park_no" not in {r[1] for r in c.execute("pragma table_info(cust_vehicles)")}: c.execute("alter table cust_vehicles add column park_no text default ''")  # N° de parc
    if "sup" not in {r[1] for r in c.execute("pragma table_info(invoice_lines)")}:  # fournisseur de la pièce, figé sur la ligne
        c.execute("alter table invoice_lines add column sup text default ''")
        c.execute("update invoice_lines set sup=coalesce((select sup from parts where ref=invoice_lines.ref),'') where kind='piece' and invoice_id in (select id from invoices where status='draft')")
    if get_setting(c, "seeded") is None:  # premier lancement de cette version
        for u in DEF_UNITS: c.execute("insert or ignore into lists(kind,name) values('unit',?)", (u,))
        c.execute("update parts set unit='pièces' where unit is null or unit=''")
        c.execute("insert or replace into settings(key,value) values('seeded','1')")
    if not get_setting(c, "token"): c.execute("insert or replace into settings(key,value) values('token',?)", (f"{secrets.randbelow(10 ** 6):06d}",))
    sync_lists(c); c.commit()
    migrate_unified_vehicles(c)


def migrate_unified_vehicles(c):
    """V10 : garage = référentiel unique ; préserve les ID garage et les ID entretiens."""
    try:
        c.execute("begin immediate")
        cols = {r[1] for r in c.execute("pragma table_info(cust_vehicles)")}
        for col, ddl in (("driver", "text default ''"), ("extra_km", "integer default 0"), ("extra_days", "integer default 0")):
            if col not in cols: c.execute(f"alter table cust_vehicles add column {col} {ddl}")
        legacy = c.execute("select type from sqlite_master where name='vehicles'").fetchone()
        if legacy and legacy[0] == "table":
            # Garage prioritaire pour les champs communs ; ancien parc enrichit la fiche.
            by_plate = {}
            for v in c.execute("select id,plate from cust_vehicles order by id"):
                by_plate.setdefault(norm_plate(v["plate"]), v["id"])
            mapping = {}
            for v in c.execute("select * from vehicles order by id").fetchall():
                key = norm_plate(v["plate"]); gid = by_plate.get(key)
                if gid is None:
                    gid = c.execute("insert into cust_vehicles(plate,model,driver,km,extra_km,extra_days) values(?,?,?,?,?,?)",
                        (v["plate"],v["model"],v["driver"],v["km"],v["extra_km"],v["extra_days"])).lastrowid
                    by_plate[key] = gid
                else:
                    c.execute("update cust_vehicles set model=case when coalesce(model,'')='' then ? else model end, "
                        "driver=case when coalesce(driver,'')='' then ? else driver end, "
                        "extra_km=max(coalesce(extra_km,0),?), extra_days=max(coalesce(extra_days,0),?) where id=?",
                        (v["model"],v["driver"],v["extra_km"] or 0,v["extra_days"] or 0,gid))
                mapping[v["id"]] = gid
            tasks = [dict(t) for t in c.execute("select * from tasks")]
            c.execute("alter table tasks rename to tasks_v9_migration")
            c.execute("""create table tasks(id integer primary key autoincrement,
                vehicle_id integer not null references cust_vehicles(id) on delete cascade,
                label text, every_km integer default 0, every_months integer default 0,
                warn_km integer default 2000, warn_days integer default 30,
                last_km integer default 0, last_date text)""")
            for t in tasks:
                c.execute("insert into tasks(id,vehicle_id,label,every_km,every_months,warn_km,warn_days,last_km,last_date) values(?,?,?,?,?,?,?,?,?)",
                    (t["id"],mapping[t["vehicle_id"]],t["label"],t["every_km"],t["every_months"],t["warn_km"],t["warn_days"],t["last_km"],t["last_date"]))
            c.execute("drop table tasks_v9_migration")
            c.execute("drop table vehicles")
        # Projection SQL en lecture seule pour les exportations historiques ; aucune seconde table de véhicules active.
        c.execute("create view if not exists vehicles as select id,plate,model,driver,km,extra_km,extra_days from cust_vehicles")
        c.execute("create index if not exists tasks_vehicle_ix on tasks(vehicle_id)")
        c.execute("""create table if not exists mechanics(
            id integer primary key autoincrement, name text not null, phone text default '',
            speciality text default '', notes text default '', active integer not null default 1)""")
        c.execute("""create table if not exists appointments(
            id integer primary key autoincrement, day text not null, start_time text not null, end_time text not null,
            title text not null, vehicle_id integer references cust_vehicles(id) on delete set null,
            customer_id integer references customers(id) on delete set null,
            mechanic_id integer references mechanics(id) on delete set null,
            status text not null default 'Prévu', notes text default '', kind text default 'Rendez-vous', caller text default '')""")
        acols = {r[1] for r in c.execute("pragma table_info(appointments)")}
        if "kind" not in acols: c.execute("alter table appointments add column kind text default 'Rendez-vous'")
        if "caller" not in acols: c.execute("alter table appointments add column caller text default ''")
        if "site_key" not in acols: c.execute("alter table appointments add column site_key text")
        c.execute("create index if not exists appointments_site_day_ix on appointments(site_key,day,start_time)")
        c.execute("create index if not exists appointments_day_ix on appointments(day,start_time)")
        if "hourly_cents" not in {r[1] for r in c.execute("pragma table_info(labor)")}: c.execute("alter table labor add column hourly_cents integer")
        from atelier_data import init_modules
        init_modules(c)
        directory.init(c)
        if "cost_cents" not in {r[1] for r in c.execute("pragma table_info(invoice_lines)")}:
            c.execute("alter table invoice_lines add column cost_cents integer")
        c.execute("""create trigger if not exists inv_v10_lock before update on invoices
            when old.status<>'draft' and (
              new.status not in ('issued','paid') or (old.status='paid' and new.status<>'paid')
              or new.service_date is not old.service_date or new.due_date is not old.due_date
              or new.pay_days is not old.pay_days or new.pay_method is not old.pay_method
              or new.po_number is not old.po_number or new.notes is not old.notes
              or new.vehicle_id is not old.vehicle_id or new.km is not old.km
              or new.vehicle_json is not old.vehicle_json or new.year is not old.year
              or new.seq is not old.seq or new.created is not old.created
              or new.doc_state is not old.doc_state or new.source_id is not old.source_id
              or (old.status='paid' and new.paid_date is not old.paid_date))
              begin select raise(abort,'Une facture émise ne peut plus être modifiée.'); end""")
        c.execute("""create trigger if not exists line_v10_lock before update on invoice_lines
            when (select status from invoices where id=new.invoice_id)<>'draft'
            begin select raise(abort,'Une facture émise ne peut plus être modifiée.'); end""")
        c.commit()
    except Exception:
        c.rollback(); raise


def lists_all(c):
    out = {k: [] for k in LISTS}
    for r in c.execute("select kind,name from lists order by name collate nocase"): out.setdefault(r[0], []).append(r[1])
    out["supplier"]=directory.supplier_names(c)
    return out


def list_add(c, kind, name):
    name = (name or "").strip()
    if kind not in LISTS or not name: raise ValueError("Valeur invalide.")
    c.execute("insert or ignore into lists(kind,name) values(?,?)", (kind, name))
    if kind=="supplier":directory.ensure_supplier(c,name)
    c.commit()


def list_usage(c, kind, name):
    n = c.execute(f"select count(*) from parts where {PCOL[kind]}=?", (name,)).fetchone()[0]
    return n


def list_rename(c, kind, old, new):
    new = (new or "").strip()
    if kind not in LISTS or not new: raise ValueError("Valeur invalide.")
    if new == old: return
    if kind=="supplier":
        r=directory.find_name(c,"suppliers",old)
        if r:
            supplier_save(c,r["id"],{**dict(r),"name":new});return
    c.execute(f"update parts set {PCOL[kind]}=? where {PCOL[kind]}=?", (new, old))
    if kind == "supplier": c.execute("update moves set sup=? where sup=?", (new, old))
    c.execute("delete from lists where kind=? and name=?", (kind, old))
    c.execute("insert or ignore into lists(kind,name) values(?,?)", (kind, new)); c.commit()


def list_delete(c, kind, name):
    if kind=="supplier":
        r=directory.find_name(c,"suppliers",name)
        if r:return supplier_delete(c,r["id"])
    n = list_usage(c, kind, name)
    if n: raise ValueError(f"« {name} » est utilisé par {n} référence(s). Changez-les d’abord (ou renommez la valeur).")
    c.execute("delete from lists where kind=? and name=?", (kind, name)); c.commit()


# ---------- règles métier (utilisées par l'interface PC ET par l'application Android) ----------
def to_int(v, label, minv=0):
    n = num(v, None)
    if n is None: raise ValueError(f"{label} : nombre entier attendu.")
    if n < minv: raise ValueError(f"{label} doit être au moins {minv}.")
    return n


def pd(s, label="Date"):
    if s is None or str(s).strip() == "": return today()
    r = parse_date(str(s))
    if not r: raise ValueError(f"{label} invalide (JJ/MM/AAAA).")
    return r


def opt_date(s, label):
    return None if s is None or str(s).strip() == "" else pd(s, label)


def txt(d, k): return str(d.get(k) or "").strip()


def part_get(c, ref):
    r = c.execute("select * from parts where ref=?", (ref,)).fetchone()
    if not r: raise ValueError(f"Référence inconnue : {ref}")
    return r


def money_opt(d, k, label):
    """Montant en euros saisi (virgule acceptée) -> centimes ; None si absent ou vide."""
    v = d.get(k)
    return None if v is None or str(v).strip() == "" else to_cents(dec(v, label))


def part_create(c, d):
    """Nouvelle référence. d : ref, name, family, loc, unit, sup, min, qty, bl (facultatif), date."""
    ref, name = txt(d, "ref"), txt(d, "name")
    if not ref or not name: raise ValueError("La référence et la désignation sont obligatoires.")
    if c.execute("select 1 from parts where ref=?", (ref,)).fetchone(): raise ValueError(f"La référence {ref} existe déjà.")
    mn, qty, day = to_int(d.get("min") or 0, "Seuil d’alerte"), to_int(d.get("qty") or 0, "Quantité"), pd(d.get("date"))
    fam, loc, unit, sup = txt(d, "family"), txt(d, "loc"), txt(d, "unit"), txt(d, "sup")
    sale, buy = money_opt(d, "sale", "Prix de vente") or 0, money_opt(d, "buy", "Prix d’achat") or 0
    c.execute("insert into parts(ref,name,loc,qty,min,family,unit,sup,sale_cents,buy_cents) values(?,?,?,?,?,?,?,?,?,?)", (ref, name, loc, qty, mn, fam, unit, sup, sale, buy))
    if qty > 0:  # entrée initiale : avec ou sans n° de BL
        c.execute("insert into moves(date,type,ref,name,qty,bl,sup) values(?,?,?,?,?,?,?)", (day, "in", ref, name, qty, txt(d, "bl"), sup))
    sync_lists(c); c.commit()


def part_update(c, ref, d):
    part_get(c, ref); name = txt(d, "name")
    if not name: raise ValueError("La désignation est obligatoire.")
    c.execute("update parts set name=?, family=?, loc=?, unit=?, sup=?, min=? where ref=?",
              (name, txt(d, "family"), txt(d, "loc"), txt(d, "unit"), txt(d, "sup"), to_int(d.get("min") or 0, "Seuil d’alerte"), ref))
    for k, col in (("sale", "sale_cents"), ("buy", "buy_cents")):
        if k in d: c.execute(f"update parts set {col}=? where ref=?", (money_opt(d, k, "Prix") or 0, ref))
    sync_lists(c); c.commit()


def stock_in(c, ref, qty, bl="", day=None, sup=""):
    p = part_get(c, ref); q = to_int(qty, "Quantité", 1); day = pd(day)
    c.execute("update parts set qty=qty+? where ref=?", (q, ref))
    c.execute("insert into moves(date,type,ref,name,qty,bl,sup) values(?,?,?,?,?,?,?)", (day, "in", ref, p["name"], q, (bl or "").strip(), (sup or "").strip()))
    sync_lists(c); c.commit()


def stock_out(c, ref, qty, plate="", note="", day=None):
    q = to_int(qty, "Quantité", 1); day = pd(day)
    plate, note = (plate or "").strip().upper(), (note or "").strip()
    if not plate and not note: raise ValueError("Indiquez une immatriculation ou un motif.")
    try:
        c.execute("begin immediate")
        p = part_get(c, ref)
        if q > p["qty"]: raise ValueError(f"Stock insuffisant : il reste {p['qty']} × {ref}.")
        c.execute("update parts set qty=qty-? where ref=?", (q, ref))
        c.execute("insert into moves(date,type,ref,name,qty,plate,note) values(?,?,?,?,?,?,?)", (day,"out",ref,p["name"],q,plate,note))
        c.commit()
    except Exception:
        c.rollback(); raise


def vehicle_create(c, d):
    plate = txt(d, "plate").upper()
    if not plate: raise ValueError("L’immatriculation est obligatoire.")
    km = to_int(d.get("km", 0), "Kilométrage")
    try:
        c.execute("begin immediate")
        if any(norm_plate(r["plate"]) == norm_plate(plate) for r in c.execute("select plate from cust_vehicles")):
            raise ValueError("Cette immatriculation existe déjà.")
        cur = c.execute("insert into cust_vehicles(plate,model,driver,km) values(?,?,?,?)", (plate,txt(d,"model"),txt(d,"driver"),km))
        # Comportement mobile historique : créer les tâches selon les réglages par défaut.
        for l, ek, em in DEF:
            c.execute("insert into tasks(vehicle_id,label,every_km,every_months,last_km,last_date) values(?,?,?,?,?,?)",(cur.lastrowid,l,ek,em,km,today()))
        directory.sync_drivers(c)
        c.commit(); return cur.lastrowid
    except Exception:
        c.rollback(); raise


def vehicle_update(c, vid, d):
    try:
        c.execute("begin immediate")
        v = c.execute("select * from cust_vehicles where id=? and active=1", (vid,)).fetchone()
        if not v: raise ValueError("Véhicule introuvable ou archivé.")
        km = to_int(d.get("km", v["km"]), "Kilométrage")
        c.execute("update cust_vehicles set model=?, driver=?, km=? where id=?", (txt(d,"model") if "model" in d else v["model"],txt(d,"driver") if "driver" in d else v["driver"],km,vid))
        directory.sync_drivers(c)
        c.commit()
    except Exception:
        c.rollback(); raise


def task_done(c, tid):
    t = c.execute("select * from tasks where id=?", (tid,)).fetchone()
    if not t: raise ValueError("Entretien introuvable.")
    v = c.execute("select * from cust_vehicles where id=?", (t["vehicle_id"],)).fetchone()
    c.execute("update tasks set last_km=?, last_date=? where id=?", (v["km"], today(), tid)); c.commit()


def tool_state(t):
    """(niveau 0/1/2, texte d'échéance, date du prochain contrôle ISO) - contrôle à prévoir 30 jours avant."""
    if t["ctrl_months"] and t["ctrl_date"]:
        nx = add_months(date.fromisoformat(t["ctrl_date"]), t["ctrl_months"]); dd = (nx - date.today()).days
        return (2 if dd < 0 else 1 if dd <= 30 else 0), (f"{-dd} j de retard" if dd < 0 else f"dans {dd} j"), nx.isoformat()
    return 0, "", ""


def tool_save(c, tid, d):
    name = txt(d, "name")
    if not name: raise ValueError("La désignation de l’outil est obligatoire.")
    buy, ctrl = opt_date(d.get("buy_date"), "Date d’achat"), opt_date(d.get("ctrl_date"), "Date de contrôle")
    months = to_int(d.get("ctrl_months") or 0, "Périodicité de contrôle")
    if months and not ctrl: raise ValueError("Indiquez la date du dernier contrôle pour calculer le prochain.")
    vals = (txt(d, "ref"), name, txt(d, "brand"), txt(d, "serial"), buy, ctrl, months, txt(d, "note"))
    if tid: c.execute("update tools set ref=?, name=?, brand=?, serial=?, buy_date=?, ctrl_date=?, ctrl_months=?, note=? where id=?", vals + (tid,))
    else: tid = c.execute("insert into tools(ref,name,brand,serial,buy_date,ctrl_date,ctrl_months,note) values(?,?,?,?,?,?,?,?)", vals).lastrowid
    c.commit(); return tid


def tool_delete(c, tid):
    shutil.rmtree(os.path.join(DOCS, f"outil_{tid}"), ignore_errors=True)
    c.execute("delete from tools where id=?", (tid,)); c.commit()


def safe_name(n):
    n = os.path.basename(str(n).replace("\\", "/")).strip() or "document"
    return "".join("_" if ch in '<>:"/\\|?*' or ord(ch) < 32 else ch for ch in n)


def doc_add(c, tool_id, filename, data, kind="Autre"):
    if not c.execute("select 1 from tools where id=?", (tool_id,)).fetchone(): raise ValueError("Outil introuvable.")
    if not data: raise ValueError("Fichier vide.")
    folder = os.path.join(DOCS, f"outil_{tool_id}"); os.makedirs(folder, exist_ok=True)
    stem, ext = os.path.splitext(safe_name(filename)); final, n = stem + ext, 1
    while os.path.exists(os.path.join(folder, final)): n += 1; final = f"{stem}_{n}{ext}"
    with open(os.path.join(folder, final), "wb") as f: f.write(data)
    c.execute("insert into tool_docs(tool_id,kind,filename,path,added) values(?,?,?,?,?)",
              (tool_id, kind if kind in DOC_KINDS else "Autre", final, f"outil_{tool_id}/{final}", today())); c.commit()


def doc_file(row): return os.path.join(DOCS, *row["path"].split("/"))


def doc_delete(c, did):
    r = c.execute("select * from tool_docs where id=?", (did,)).fetchone()
    if not r: raise ValueError("Document introuvable.")
    try: os.remove(doc_file(r))
    except OSError: pass
    c.execute("delete from tool_docs where id=?", (did,)); c.commit()


def fleet(c=None):
    """[(véhicule, [(tâche, kl, dd, lvl), ...]), ...]"""
    c = c or con; out = []
    for v in c.execute("select * from cust_vehicles where active=1 order by plate").fetchall():
        ts = [(t, *chk(v, t)) for t in c.execute("select * from tasks where vehicle_id=? order by id", (v["id"],))]
        out.append((v, ts))
    return out


def every_text(t):
    return " / ".join(x for x in [f"{kfmt(t['every_km'])} km" if t["every_km"] else "", f"{t['every_months']} mois" if t["every_months"] else ""] if x) or "—"


# ---------- données pour l'application Android (JSON) ----------
def summary(c):
    n = c.execute("select count(*), coalesce(sum(qty),0), coalesce(sum(qty<=min),0) from parts").fetchone()
    return {"refs": n[0], "pieces": n[1], "low": n[2], "maint": sum(1 for _, ts in fleet(c) for t in ts if t[3] > 0),
            "tools": sum(1 for t in c.execute("select * from tools") if tool_state(t)[0] > 0)}


def part_json(p):
    return {"ref": p["ref"], "name": p["name"] or "", "family": p["family"] or "", "loc": p["loc"] or "", "unit": p["unit"] or "", "sup": p["sup"] or "",
            "qty": p["qty"], "min": p["min"], "etat": etat_stock(p), "lvl": 2 if p["qty"] <= 0 else 1 if p["qty"] <= p["min"] else 0}


def vehicles_json(c):
    out = []
    for v, ts in fleet(c):
        out.append({"id": v["id"], "plate": v["plate"], "model": v["model"], "driver": v["driver"], "km": v["km"],
                    "alerts": sum(1 for t in ts if t[3] > 0), "lvl": max([t[3] for t in ts], default=0),
                    "tasks": [{"id": t["id"], "label": t["label"], "every": every_text(t), "last": f"{kfmt(t['last_km'])} km · {fmt(t['last_date'])}",
                               "next": next_text(t), "lvl": lvl, "etat": ETAT[lvl], "due": due_text(kl, dd)} for t, kl, dd, lvl in ts]})
    return out


def tools_json(c):
    out = []
    for t in c.execute("select * from tools order by name collate nocase"):
        lvl, due, nx = tool_state(t)
        out.append({"id": t["id"], "ref": t["ref"], "name": t["name"], "brand": t["brand"], "serial": t["serial"], "note": t["note"],
                    "buy_date": t["buy_date"] or "", "ctrl_date": t["ctrl_date"] or "", "ctrl_months": t["ctrl_months"], "next": nx, "lvl": lvl,
                    "etat": ETAT[lvl] if nx else "", "due": due,
                    "docs": [{"id": d["id"], "kind": d["kind"], "filename": d["filename"], "added": d["added"]}
                             for d in c.execute("select * from tool_docs where tool_id=? order by id", (t["id"],))]})
    return out


def moves_json(c, q="", limit=500):
    q, out = (q or "").lower(), []
    for m in c.execute("select * from moves order by date desc, id desc"):
        if q in " ".join(str(m[k]) for k in ("ref", "name", "bl", "sup", "plate", "note")).lower():
            out.append({"id": m["id"], "date": m["date"], "type": m["type"], "ref": m["ref"], "name": m["name"], "qty": m["qty"], "bl": m["bl"],
                        "sup": m["sup"], "plate": m["plate"], "note": m["note"]})
            if len(out) >= limit: break
    return out


# ---------- données d'export ----------
def rows_stock():
    r, tot = [["Date", "Référence", "Désignation", "Famille", "Emplacement", "Fournisseur", "Unité", "Quantité", "Seuil d’alerte", "État"]], 0
    for p in con.execute("select * from parts order by ref"):
        r.append([fmt(today()), p["ref"], p["name"], p["family"], p["loc"], p["sup"], p["unit"], p["qty"], p["min"], etat_stock(p)]); tot += p["qty"]
    r.append(["", "", "", "", "", "", "TOTAL pièces", tot, "", ""])
    return r


def rows_moves():
    r = [["Date", "Type", "Référence", "Désignation", "Quantité", "N° BL", "Fournisseur", "Immatriculation", "Motif"]]
    for m in con.execute("select * from moves order by date, id"):
        r.append([fmt(m["date"]), "Entrée" if m["type"] == "in" else "Sortie", m["ref"], m["name"], m["qty"],
                  m["bl"] or ("Sans BL" if m["type"] == "in" else ""), m["sup"], m["plate"], m["note"]])
    return r


def rows_tools():
    r = [["Référence", "Outil", "Marque", "N° de série", "Date d’achat", "Dernier contrôle", "Tous les (mois)", "Prochain contrôle", "État", "Documents"]]
    for t in con.execute("select * from tools order by name collate nocase"):
        lvl, due, nx = tool_state(t)
        docs = ", ".join(f"{d['kind']} ({d['filename']})" for d in con.execute("select * from tool_docs where tool_id=?", (t["id"],)))
        r.append([t["ref"], t["name"], t["brand"], t["serial"], fmt(t["buy_date"]), fmt(t["ctrl_date"]), t["ctrl_months"] or "", fmt(nx),
                  (ETAT[lvl] + " — " + due) if nx else "", docs])
    return r


def rows_fleet():
    data = fleet()
    labels = list(dict.fromkeys(t["label"] for _, ts in data for t, *_ in ts))
    syn = [["Immatriculation", "Modèle", "Chauffeur", "Km actuel"] + labels]
    det = [["Immatriculation", "Modèle", "Chauffeur", "Km actuel", "Entretien", "Tous les (km)", "Tous les (mois)", "Dernier km",
            "Dernière date", "Prochain km", "Prochaine date", "Km restants", "Jours restants", "État"]]
    for v, ts in data:
        by = {t["label"]: (t, kl, dd, lvl) for t, kl, dd, lvl in ts}
        row = [v["plate"], v["model"], v["driver"], v["km"]]
        for l in labels:
            if l in by:
                t, kl, dd, lvl = by[l]; nx = next_text(t)
                row.append(ETAT[lvl] + (" — échéance : " + nx if nx else ""))
            else: row.append("")
        syn.append(row)
        for t, kl, dd, lvl in ts:
            det.append([v["plate"], v["model"], v["driver"], v["km"], t["label"], t["every_km"] or "", t["every_months"] or "", t["last_km"],
                        fmt(t["last_date"]), t["last_km"] + t["every_km"] if t["every_km"] else "",
                        fmt(add_months(date.fromisoformat(t["last_date"]), t["every_months"]).isoformat()) if t["every_months"] else "",
                        "" if kl is None else kl, "" if dd is None else dd, ETAT[lvl]])
    return syn, det



def dump_state(c):
    """Contenu d'une base (la nôtre ou un fichier .db) sous forme de dictionnaire, au même format que la sauvegarde web (.json)."""
    cols = {r[1] for r in c.execute("pragma table_info(parts)")}
    sel = ",".join(k if k in cols else f"'' as {k}" for k in ("ref", "name", "loc", "qty", "min", "family", "unit", "sup", "sale_cents", "buy_cents"))
    st = {"parts": [dict(r) for r in c.execute(f"select {sel} from parts")],
          "moves": [dict(r) for r in c.execute("select date,type,ref,name,qty,bl,sup,plate,note from moves order by date,id")], "vehicles": []}
    for v in c.execute("select * from vehicles").fetchall():
        st["vehicles"].append({"plate": v["plate"], "model": v["model"], "driver": v["driver"], "km": v["km"], "extraKm": v["extra_km"], "extraDays": v["extra_days"],
                               "tasks": [{"label": t["label"], "everyKm": t["every_km"], "everyMonths": t["every_months"], "warnKm": t["warn_km"], "warnDays": t["warn_days"],
                                          "lastKm": t["last_km"], "lastDate": t["last_date"]} for t in c.execute("select * from tasks where vehicle_id=? order by id", (v["id"],))]})
    return st


def state_to_db(d):
    """Import historique : stock/mouvements remplacés ; parc fusionné sans perdre fiches commerciales ni liens."""
    try:
        con.execute("begin immediate")
        if con.execute("select 1 from direct_bl_lines limit 1").fetchone():
            raise ValueError("L’import JSON historique remplacerait les mouvements liés aux BL directs. Utilisez une sauvegarde ZIP complète.")
        old_prices = {r["ref"]:(r["sale_cents"],r["buy_cents"]) for r in con.execute("select ref,sale_cents,buy_cents from parts")}
        for t in ("moves","parts"): con.execute(f"delete from {t}")
        for x in d["parts"]:
            a,b = old_prices.get(x["ref"],(0,0))
            con.execute("insert or replace into parts(ref,name,loc,qty,min,family,unit,sup,sale_cents,buy_cents) values(?,?,?,?,?,?,?,?,?,?)",
                (x["ref"],x["name"],x.get("loc",""),x.get("qty",0),x.get("min",0),x.get("family",""),x.get("unit","") or "pièces",x.get("sup",""),
                 int(x["sale_cents"]) if x.get("sale_cents") not in (None,"") else a,int(x["buy_cents"]) if x.get("buy_cents") not in (None,"") else b))
        for m in d["moves"]:
            con.execute("insert into moves(date,type,ref,name,qty,bl,sup,plate,note) values(?,?,?,?,?,?,?,?,?)",
                (m["date"],m["type"],m["ref"],m.get("name",""),m["qty"],m.get("bl",""),m.get("sup",""),m.get("plate",""),m.get("note","")))
        mapping = {norm_plate(r["plate"]):r["id"] for r in con.execute("select id,plate from cust_vehicles")}
        for v in d.get("vehicles",[]):
            key = norm_plate(v["plate"]); vid = mapping.get(key)
            if vid is None:
                vid = con.execute("insert into cust_vehicles(plate,model,driver,km,extra_km,extra_days) values(?,?,?,?,?,?)",
                    (v["plate"],v.get("model",""),v.get("driver",""),v.get("km",0),v.get("extraKm",0),v.get("extraDays",0))).lastrowid
                mapping[key] = vid
            for t in v.get("tasks",[]):
                vals = (t.get("everyKm",0),t.get("everyMonths",0),t.get("warnKm",2000),t.get("warnDays",30),t.get("lastKm",0),t.get("lastDate") or today())
                old = con.execute("select * from tasks where vehicle_id=? and label=? order by last_date desc,last_km desc limit 1",(vid,t["label"])).fetchone()
                if not old:
                    con.execute("insert into tasks(vehicle_id,label,every_km,every_months,warn_km,warn_days,last_km,last_date) values(?,?,?,?,?,?,?,?)",(vid,t["label"],*vals))
                elif (vals[-1],vals[-2]) > (old["last_date"] or "",old["last_km"] or 0):
                    con.execute("update tasks set every_km=?,every_months=?,warn_km=?,warn_days=?,last_km=?,last_date=? where id=?",(*vals,old["id"]))
        sync_lists(con); directory.sync_drivers(con); con.commit()
    except Exception:
        con.rollback(); raise


def merge_states(a, b):
    """Fusionne b dans a. Retourne (état fusionné, mouvements ajoutés, références ajoutées, véhicules ajoutés).
    - mouvements : ceux déjà présents ne sont pas dupliqués (deux mouvements identiques dans un même fichier sont conservés)
    - quantités : recalculées à partir des mouvements (entrées - sorties)
    - véhicules : même immatriculation = km le plus élevé, et pour chaque entretien on garde le plus récent."""
    from collections import Counter
    key = lambda m: (m["date"], m["type"], m["ref"], m["qty"], m.get("bl", ""), m.get("sup", ""), m.get("plate", ""), m.get("note", ""))
    need = Counter(map(key, b["moves"])); need.subtract(Counter(map(key, a["moves"])))
    moves, add_m = list(a["moves"]), 0
    for m in b["moves"]:
        if need[key(m)] > 0: moves.append(m); need[key(m)] -= 1; add_m += 1
    moves.sort(key=lambda m: m["date"])
    parts, add_p = {p["ref"]: dict(p) for p in a["parts"]}, 0
    for p in b["parts"]:
        if p["ref"] not in parts: parts[p["ref"]] = dict(p); add_p += 1
        else:
            q = parts[p["ref"]]
            for k in ("name", "loc", "family", "unit", "sup"): q[k] = q.get(k) or p.get(k, "")
            for k in ("sale_cents","buy_cents"):
                if q.get(k) in (None,""): q[k] = p.get(k,"")
    net = {}
    for m in moves: net[m["ref"]] = net.get(m["ref"], 0) + (m["qty"] if m["type"] == "in" else -m["qty"])
    for r, p in parts.items():
        if r in net: p["qty"] = max(0, net[r])
    vs, add_v = {norm_plate(v["plate"]): {**v, "tasks": list(v.get("tasks", []))} for v in a["vehicles"]}, 0
    for v in b["vehicles"]:
        x = vs.get(norm_plate(v["plate"]))
        if not x: vs[norm_plate(v["plate"])] = {**v, "tasks": list(v.get("tasks", []))}; add_v += 1; continue
        x["km"] = max(x.get("km", 0), v.get("km", 0)); x["model"] = x.get("model") or v.get("model", ""); x["driver"] = x.get("driver") or v.get("driver", "")
        for t in v.get("tasks", []):
            i = next((i for i, o in enumerate(x["tasks"]) if o["label"] == t["label"]), None)
            if i is None: x["tasks"].append(t)
            elif (t.get("lastDate", ""), t.get("lastKm", 0)) > (x["tasks"][i].get("lastDate", ""), x["tasks"][i].get("lastKm", 0)): x["tasks"][i] = t
    return {"parts": list(parts.values()), "moves": moves, "vehicles": list(vs.values())}, add_m, add_p, add_v


# ================= FACTURATION =================
COMPANY_ID = [("co_name", "Raison sociale / nom *", ""), ("co_legal", "Forme juridique (SARL, SAS, EI…) *", ""), ("co_capital", "Capital social (€, sociétés)", ""),
              ("co_address", "Adresse du siège *", ""), ("co_zip", "Code postal *", ""), ("co_city", "Ville *", ""), ("co_siren", "N° SIREN (9 chiffres) *", ""),
              ("co_siret", "N° SIRET", ""), ("co_rcs", "RCS / RNE (ex. RCS Poitiers 123 456 789)", ""), ("co_vat", "N° TVA intracommunautaire", ""),
              ("co_phone", "Téléphone", ""), ("co_email", "E-mail", "")]
COMPANY_PAY = [("co_iban", "IBAN", ""), ("co_bic", "BIC", ""), ("pay_days", "Délai de paiement par défaut (jours)", "30"),
               ("late_rate", "Pénalités de retard (taux)", "3 fois le taux d’intérêt légal"), ("recovery_fee", "Indemnité de recouvrement, clients pros (€)", "40"),
               ("discount_text", "Escompte pour paiement anticipé", "Aucun escompte pour paiement anticipé."), ("default_vat", "Taux de TVA par défaut (%)", "20"),
               ("co_insurance", "Assurance professionnelle (artisans : assureur et zone)", ""),
               ("co_franchise", "TVA non applicable, art. 293 B du CGI (franchise en base)", "0", "check"),
               ("co_vat_debits", "Option pour le paiement de la TVA d’après les débits", "0", "check"),
               ("pdf_supplier", "Afficher le fournisseur des pièces sur les PDF (devis, OR, factures)", "1", "check")]
VAT_RATES = ["20", "10", "5.5", "2.1", "0"]
PAY_METHODS = ["Virement bancaire", "Chèque", "Espèces", "Carte bancaire", "Prélèvement"]
INV_STATUS = {"draft": "Brouillon", "issued": "Émise", "paid": "Payée"}


def set_settings(c, d):
    """Plusieurs réglages en une seule écriture (donc une seule sauvegarde automatique)."""
    for k, v in d.items(): c.execute("insert or replace into settings(key,value) values(?,?)", (k, str(v)))
    c.commit()


def company_get(c):
    co = {k: d for k, _, d, *_ in COMPANY_ID + COMPANY_PAY}
    for k, v in c.execute("select key,value from settings where key like 'co\\_%' escape '\\' or key in ('pay_days','late_rate','recovery_fee','discount_text','default_vat','pdf_supplier')"): co[k] = v or ""
    return co


def company_missing(co):
    miss = [lbl.rstrip(" *") for k, lbl, _ in COMPANY_ID if k in ("co_name", "co_legal", "co_address", "co_zip", "co_city") and not co.get(k, "").strip()]
    if not re.fullmatch(r"\d{9}", re.sub(r"\s", "", co.get("co_siren", ""))): miss.append("N° SIREN (9 chiffres)")
    if co.get("co_franchise") != "1" and not co.get("co_vat", "").strip(): miss.append("N° TVA intracommunautaire (ou cochez la franchise en base)")
    return miss


# ----- montants : calcul exact en Decimal, arrondi au centime « demi supérieur » -----
def dec(s, label="Montant"):
    try: return Decimal(str(s).strip().replace(" ", "").replace("\u202f", "").replace("\u00a0", "").replace(",", "."))
    except InvalidOperation: raise ValueError(f"{label} invalide.")


def to_cents(d): return int((d * 100).quantize(Decimal(1), ROUND_HALF_UP))


def eur(c, sym=True):
    n = Decimal(int(c)) / 100
    return ("-" if c < 0 else "") + f"{abs(n):,.2f}".replace(",", " ").replace(".", ",") + (" €" if sym else "")


def qfmt(q): return format(Decimal(str(q)).normalize(), "f").replace(".", ",")


def calc(lines, franchise=False):
    """lines : dicts avec qty (texte), price_cents, vat. Retourne HT par ligne, détail par taux de TVA et totaux (en centimes)."""
    hts, groups = [], {}
    for l in lines:
        if l.get("kind") == "texte": hts.append(0); continue  # commentaire : ni montant ni TVA
        ht = int((Decimal(str(l["qty"])) * int(l["price_cents"])).quantize(Decimal(1), ROUND_HALF_UP)); hts.append(ht)
        r = "0" if franchise else format(Decimal(str(l["vat"])).normalize(), "f")
        groups[r] = groups.get(r, 0) + ht
    detail = [(r, b, int((Decimal(b) * Decimal(r) / 100).quantize(Decimal(1), ROUND_HALF_UP))) for r, b in sorted(groups.items(), key=lambda x: -Decimal(x[0]))]
    ht, tva = sum(hts), sum(v for _, _, v in detail)
    return {"lines": hts, "groups": detail, "ht": ht, "tva": tva, "ttc": ht + tva}


def lines_clean(lines):
    out = []
    for i, l in enumerate(lines):
        n = f"Ligne {i + 1}"
        if not txt(l, "label"): raise ValueError(f"{n} : la désignation est obligatoire.")
        if l.get("kind") == "texte":  # ligne de texte libre
            out.append({"kind": "texte", "ref": "", "label": txt(l, "label"), "sup": "", "qty": "0", "unit": "", "price_cents": 0, "vat": "0"}); continue
        q = dec(l.get("qty"), f"{n} : quantité")
        if q == 0: raise ValueError(f"{n} : la quantité ne peut pas être nulle.")
        v = dec(l.get("vat", "0"), f"{n} : TVA")
        if not 0 <= v <= 100: raise ValueError(f"{n} : taux de TVA invalide.")
        out.append({"kind": l.get("kind") if l.get("kind") in ("piece", "mo") else "prestation", "ref": txt(l, "ref"), "label": txt(l, "label"), "sup": txt(l, "sup") if l.get("kind") == "piece" else "", "qty": format(q.normalize(), "f"),
                    "unit": txt(l, "unit"), "price_cents": int(l.get("price_cents") or 0), "vat": format(v.normalize(), "f")})
    return out


# ----- clients -----
def customer_save(c, cid, d):
    name = txt(d, "name")
    if not name: raise ValueError("Le nom du client est obligatoire.")
    if not (txt(d, "address") and txt(d, "zip") and txt(d, "city")): raise ValueError("L’adresse complète du client (rue, code postal, ville) est obligatoire.")
    siren = re.sub(r"\s", "", txt(d, "siren")); is_co = 1 if d.get("is_company") in (1, True, "1", "Entreprise") else 0
    if siren and not re.fullmatch(r"\d{9}", siren): raise ValueError("Le SIREN doit comporter 9 chiffres.")
    days = None if str(d.get("pay_days") or "").strip() == "" else to_int(d.get("pay_days"), "Délai de paiement")
    v = (name, is_co, siren, txt(d, "vat"), txt(d, "address"), txt(d, "zip"), txt(d, "city"), txt(d, "country") or "France", txt(d, "delivery"), txt(d, "email"), txt(d, "phone"), days, txt(d, "notes"))
    if cid: c.execute("update customers set name=?, is_company=?, siren=?, vat=?, address=?, zip=?, city=?, country=?, delivery=?, email=?, phone=?, pay_days=?, notes=? where id=?", v + (cid,))
    else: cid = c.execute("insert into customers(name,is_company,siren,vat,address,zip,city,country,delivery,email,phone,pay_days,notes) values(?,?,?,?,?,?,?,?,?,?,?,?,?)", v).lastrowid
    c.commit(); return cid


def customer_delete(c, cid):
    n = c.execute("select count(*) from invoices where customer_id=?", (cid,)).fetchone()[0]
    if n: raise ValueError(f"Ce client a {n} facture(s) : il ne peut pas être supprimé (conservation légale des factures).")
    c.execute("delete from customers where id=?", (cid,)); c.commit()


# ----- factures -----
def inv_get(c, iid):
    r = c.execute("select * from invoices where id=?", (iid,)).fetchone()
    if not r: raise ValueError("Facture introuvable.")
    return r


DOC_PREFIX = {"facture": "F", "avoir": "AV", "devis": "D", "or": "OR"}
DOC_TITLE = {"facture": "Facture", "avoir": "Avoir", "devis": "Devis", "or": "Ordre de réparation"}


def next_seq(c, kind, year): return c.execute("select coalesce(max(seq),0)+1 from invoices where kind=? and year=?", (kind, year)).fetchone()[0]


def invoice_save(c, iid, d, lines):
    """Crée ou modifie un document EN COURS : facture/avoir (brouillon, numéro à l'émission), devis ou OR (numérotés dès la création).
    Une seule transaction, donc une seule sauvegarde avant écriture."""
    ls = lines_clean(lines); cid = d.get("customer_id")
    if not cid or not c.execute("select 1 from customers where id=?", (cid,)).fetchone(): raise ValueError("Choisissez un client.")
    sd, days = opt_date(d.get("service_date"), "Date de prestation"), to_int(d.get("pay_days") or 0, "Délai de paiement")
    kind = d.get("kind") or "facture"
    if kind not in ("facture", "devis", "or") and not (kind == "avoir" and iid): raise ValueError("Type de document invalide.")
    vid = d.get("vehicle_id") or None
    if vid and not c.execute("select 1 from cust_vehicles where id=?", (vid,)).fetchone(): raise ValueError("Véhicule introuvable.")
    km = to_int(d.get("km") or 0, "Kilométrage")
    tot = calc(ls, company_get(c).get("co_franchise") == "1")
    vals = (cid, sd, days, txt(d, "pay_method"), txt(d, "po_number"), txt(d, "notes"), vid, km, tot["ht"], tot["tva"], tot["ttc"])
    cur = inv_get(c, iid) if iid else None
    if cur and cur["status"] != "draft": raise ValueError("Seul un brouillon peut être modifié : créez un avoir pour corriger une facture émise.")
    if cur and cur["doc_state"]: raise ValueError(f"Ce document est déjà « {cur['doc_state']} » : il n’est plus modifiable.")
    try:
        if iid:
            c.execute("update invoices set customer_id=?, service_date=?, pay_days=?, pay_method=?, po_number=?, notes=?, vehicle_id=?, km=?, total_ht=?, total_tva=?, total_ttc=? where id=?", vals + (iid,))
            c.execute("delete from invoice_lines where invoice_id=?", (iid,))
        else:
            number = year = seq = day = None
            if kind in ("devis", "or"):  # numéro attribué tout de suite (verrou : pas de doublon)
                c.execute("begin immediate"); day = today(); year = int(day[:4]); seq = next_seq(c, kind, year); number = f"{DOC_PREFIX[kind]}-{year}-{seq:04d}"
            iid = c.execute("insert into invoices(kind,created,number,year,seq,issue_date,customer_id,service_date,pay_days,pay_method,po_number,notes,vehicle_id,km,total_ht,total_tva,total_ttc) "
                            "values(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)", (kind, today(), number, year, seq, day) + vals).lastrowid
        for n, l in enumerate(ls):
            sup = l.get("sup") or ""
            if l["kind"] == "piece" and not sup and l["ref"]:  # fournisseur de la fiche article, mémorisé sur la ligne
                r = c.execute("select sup from parts where ref=?", (l["ref"],)).fetchone(); sup = (r[0] if r else "") or ""
            directory.ensure_supplier(c,sup)
            c.execute("insert into invoice_lines(invoice_id,pos,kind,ref,label,qty,unit,price_cents,vat,sup) values(?,?,?,?,?,?,?,?,?,?)",
                      (iid, n, l["kind"], l["ref"], l["label"], l["qty"], l["unit"], l["price_cents"], l["vat"], sup))
        c.commit()
    except Exception:
        c.rollback(); raise
    return iid


def doc_convert(c, iid, to):
    """Devis -> OR ou facture ; OR -> facture. Le document source est marqué, la copie reprend client, véhicule et lignes."""
    src = inv_get(c, iid)
    if to not in {"devis": ("or", "facture"), "or": ("facture",)}.get(src["kind"], ()): raise ValueError("Cette transformation n’est pas possible.")
    if src["doc_state"]: raise ValueError(f"Ce document est déjà « {src['doc_state']} ».")
    ls = invoice_lines(c, iid)
    if not any(l["kind"] != "texte" for l in ls): raise ValueError("Ajoutez au moins une ligne (pièce, main d’œuvre ou prestation) avant de transformer le document.")
    tot = calc(ls, company_get(c).get("co_franchise") == "1")
    cu = c.execute("select pay_days from customers where id=?", (src["customer_id"],)).fetchone()
    try:
        c.execute("begin immediate")
        number = year = seq = day = None
        if to == "or": day = today(); year = int(day[:4]); seq = next_seq(c, "or", year); number = f"OR-{year}-{seq:04d}"
        new = c.execute("insert into invoices(kind,created,number,year,seq,issue_date,customer_id,pay_days,pay_method,po_number,notes,vehicle_id,km,source_id,total_ht,total_tva,total_ttc) "
                        "values(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)", (to, today(), number, year, seq, day, src["customer_id"], (cu["pay_days"] if cu and cu["pay_days"] else 0), src["pay_method"],
                        src["po_number"], src["notes"], src["vehicle_id"], src["km"], iid, tot["ht"], tot["tva"], tot["ttc"])).lastrowid
        for n, l in enumerate(ls):
            c.execute("insert into invoice_lines(invoice_id,pos,kind,ref,label,qty,unit,price_cents,vat,sup) values(?,?,?,?,?,?,?,?,?,?)",
                      (new, n, l["kind"], l["ref"], l["label"], l["qty"], l["unit"], l["price_cents"], l["vat"], l.get("sup", "")))
        c.execute("update invoices set doc_state=? where id=?", ("Transformé en OR" if to == "or" else "Facturé", iid))
        c.commit()
    except Exception:
        c.rollback(); raise
    return new


def invoice_lines(c, iid): return [dict(l) for l in c.execute("select * from invoice_lines where invoice_id=? order by pos, id", (iid,))]


def invoice_delete(c, iid):
    if inv_get(c, iid)["status"] != "draft": raise ValueError("Une facture émise ne peut pas être supprimée : créez un avoir.")
    c.execute("delete from invoices where id=?", (iid,)); c.commit()


def op_category(lines):
    lines = [l for l in lines if l["kind"] != "texte"]
    if not lines: return ""
    p, sv = any(l["kind"] == "piece" for l in lines), any(l["kind"] != "piece" for l in lines)
    return "Livraison de biens" if p and not sv else "Prestation de services" if sv and not p else "Livraison de biens et prestation de services"


def invoice_issue(c,iid,issue_date=None,move_stock=False):
    # La synchronisation, les validations et la consommation de stock sont sous le même verrou.
    try:
        c.execute("begin immediate")
        return _invoice_issue_locked(c,iid,issue_date,move_stock)
    except Exception:
        c.rollback();raise


def _invoice_issue_locked(c, iid, issue_date=None, move_stock=False):
    """Attribue le numéro définitif (séquence chronologique continue, sans trou) et fige la facture."""
    inv = inv_get(c, iid)
    if inv["kind"] not in ("facture", "avoir"): raise ValueError("Transformez d’abord ce document en facture.")
    if inv["status"] != "draft": raise ValueError("Cette facture est déjà émise.")
    day = pd(issue_date, "Date d’émission")
    if day > today(): raise ValueError("La date d’émission ne peut pas être dans le futur.")
    lines = invoice_lines(c, iid)
    if not any(l["kind"] != "texte" for l in lines): raise ValueError("Ajoutez au moins une ligne (pièce, main d’œuvre ou prestation) avant d’émettre la facture.")
    co = company_get(c); miss = company_missing(co)
    if miss: raise ValueError("Complétez d’abord « Mon entreprise » :\n- " + "\n- ".join(miss))
    cu = c.execute("select * from customers where id=?", (inv["customer_id"],)).fetchone()
    if not cu: raise ValueError("Client introuvable.")
    if cu["is_company"] and not re.fullmatch(r"\d{9}", re.sub(r"\s", "", cu["siren"] or "")):
        raise ValueError("Le SIREN du client (9 chiffres) est obligatoire pour une entreprise : mention obligatoire depuis le 1er septembre 2026.\nCompletez la fiche client.")
    kind = inv["kind"]
    last = c.execute("select max(issue_date) from invoices where kind=? and number is not null", (kind,)).fetchone()[0]
    if last and day < last: raise ValueError(f"La date est antérieure à la dernière facture émise ({fmt(last)}) : la numérotation doit rester chronologique.")
    tot = calc(lines, co.get("co_franchise") == "1")
    days = inv["pay_days"] or cu["pay_days"] or num(co.get("pay_days"), 30)
    due = None if kind == "avoir" else (date.fromisoformat(day) + timedelta(days=days)).isoformat()
    need = {}
    if move_stock and kind == "facture":
        for l in lines:
            if l["kind"] == "piece" and l["ref"] and c.execute("select 1 from parts where ref=?", (l["ref"],)).fetchone():
                q = Decimal(l["qty"])
                if q != q.to_integral_value(): raise ValueError(f"Quantité non entière pour la pièce {l['ref']} : impossible de sortir du stock.")
                if q > 0: need[l["ref"]] = need.get(l["ref"], 0) + int(q)
        for ref, q in need.items():
            p = part_get(c, ref)
            if q > p["qty"]: raise ValueError(f"Stock insuffisant pour {ref} : {p['qty']} disponible(s), {q} facturé(s).")
    year, prefix = int(day[:4]), "F" if kind == "facture" else "AV"
    try:
        if kind=="facture":
            c.execute("update invoice_lines set cost_cents=(select buy_cents from parts where ref=invoice_lines.ref) where invoice_id=? and kind='piece' and ref<>''",(iid,))
        else:
            c.execute("""update invoice_lines set cost_cents=(select old.cost_cents from invoice_lines old
                where old.invoice_id=? and old.kind='piece' and old.ref=invoice_lines.ref and old.label=invoice_lines.label order by old.pos limit 1)
                where invoice_id=? and kind='piece' and ref<>''""",(inv["credit_of"],iid))
        c.execute("update invoice_lines set sup=coalesce((select sup from parts where ref=invoice_lines.ref),'') where invoice_id=? and kind='piece' and coalesce(sup,'')=''", (iid,))
        seq = c.execute("select coalesce(max(seq),0)+1 from invoices where kind=? and year=?", (kind, year)).fetchone()[0]
        number = f"{prefix}-{year}-{seq:04d}"
        c.execute("update invoices set status='issued', number=?, year=?, seq=?, issue_date=?, service_date=?, due_date=?, total_ht=?, total_tva=?, total_ttc=?, seller_json=?, customer_json=?, vehicle_json=? where id=?",
                  (number, year, seq, day, inv["service_date"] or day, due, tot["ht"], tot["tva"], tot["ttc"], json.dumps(co, ensure_ascii=False), json.dumps(dict(cu), ensure_ascii=False), json.dumps(dict(c.execute("select * from cust_vehicles where id=?", (inv["vehicle_id"],)).fetchone() or {}), ensure_ascii=False), iid))
        for ref, q in need.items():
            p = part_get(c, ref)
            c.execute("update parts set qty=qty-? where ref=?", (q, ref))
            c.execute("insert into moves(date,type,ref,name,qty,note) values(?,?,?,?,?,?)", (day, "out", ref, p["name"], q, f"Facture {number}"))
        c.commit()
    except Exception:
        c.rollback(); raise
    return number


def invoice_paid(c,iid,day=None):
    from atelier_data import payment_add,payment_total
    inv=inv_get(c,iid)
    if inv["kind"]!="facture" or inv["status"]!="issued": raise ValueError("Seule une facture émise et non payée peut être marquée comme payée.")
    left=inv["total_ttc"]-payment_total(c,iid)
    if left<=0:
        c.execute("update invoices set status='paid',paid_date=? where id=?",(pd(day),iid)); c.commit()
    else: payment_add(c,iid,{"day":pd(day),"amount":str(Decimal(left)/100),"method":inv["pay_method"] or ""})


def credit_note_create(c, iid):
    """Brouillon d'avoir reprenant les lignes de la facture avec des quantités négatives (la facture émise n'est jamais modifiée)."""
    inv = inv_get(c, iid)
    if inv["kind"] != "facture" or inv["status"] == "draft": raise ValueError("Un avoir se crée à partir d’une facture émise.")
    ls = [l if l["kind"] == "texte" else {**l, "qty": format(-Decimal(l["qty"]), "f")} for l in invoice_lines(c, iid)]
    tot = calc(ls, company_get(c).get("co_franchise") == "1")
    try:
        new = c.execute("insert into invoices(kind,created,customer_id,pay_method,po_number,notes,credit_of,vehicle_id,km,total_ht,total_tva,total_ttc) values('avoir',?,?,?,?,?,?,?,?,?,?,?)",
                        (today(), inv["customer_id"], inv["pay_method"], inv["po_number"], "", iid, inv["vehicle_id"], inv["km"], tot["ht"], tot["tva"], tot["ttc"])).lastrowid
        for i, l in enumerate(ls):
            c.execute("insert into invoice_lines(invoice_id,pos,kind,ref,label,qty,unit,price_cents,vat,sup) values(?,?,?,?,?,?,?,?,?,?)", (new, i, l["kind"], l["ref"], l["label"], l["qty"], l["unit"], l["price_cents"], l["vat"], l.get("sup", "")))
        c.commit()
    except Exception:
        c.rollback(); raise
    return new


def rows_invoices():
    r = [["Numéro", "Type", "Date d’émission", "Client", "SIREN client", "Total HT", "TVA", "Total TTC", "Échéance", "Statut", "Date de paiement"]]
    for i in con.execute("select * from invoices where number is not null and kind in ('facture','avoir') order by issue_date, seq"):
        cu = json.loads(i["customer_json"] or "{}")
        r.append([i["number"], "Avoir" if i["kind"] == "avoir" else "Facture", fmt(i["issue_date"]), cu.get("name", ""), cu.get("siren", ""), i["total_ht"] / 100, i["total_tva"] / 100,
                  i["total_ttc"] / 100, fmt(i["due_date"]), INV_STATUS[i["status"]], fmt(i["paid_date"])])
    return r


# ----- Garage : véhicules clients, main d'œuvre T1/T2/T3, fournisseurs -----
RATE_CODES = ["T1", "T2", "T3", "TI", "TE"]
RATE_DEFAULT_LABELS = {"TI":"Travaux internes","TE":"Travaux externes"}


def rates_get(c):
    """Taux horaires HT : {'T1': {'label': ..., 'cents': ...}, ...}"""
    out = {}
    for k in RATE_CODES:
        out[k] = {"label": get_setting(c, "rate_label_" + k, RATE_DEFAULT_LABELS.get(k,"Taux "+k)) or RATE_DEFAULT_LABELS.get(k,"Taux "+k), "cents": to_cents(dec(get_setting(c, "rate_" + k, "0") or "0"))}
    return out


def rates_set(c, d):
    """d : {'T1': ('Mécanique', '55,00'), ...} ; une seule écriture."""
    vals = {}
    for k, (label, rate) in d.items():
        if k not in RATE_CODES:raise ValueError("Taux horaire inconnu.")
        r=dec(rate or "0", f"Taux {k}")
        if not r.is_finite() or r<0 or r>1000000:raise ValueError(f"Taux {k} invalide.")
        vals["rate_label_" + k] = label.strip() or RATE_DEFAULT_LABELS.get(k,"Taux "+k)
        vals["rate_" + k] = format(r.quantize(Decimal("0.01")), "f")
    set_settings(c, vals)


def labor_rate(c,row,rates=None):
    if row["hourly_cents"] is not None:return int(row["hourly_cents"])
    return (rates or rates_get(c)).get(row["rate_code"],{"cents":0})["cents"]


def labor_price(c, row, rates=None):
    """Prix HT en centimes d'une opération du catalogue : temps x taux horaire."""
    rates = rates or rates_get(c)
    return int((Decimal(str(row["hours"])) * labor_rate(c,row,rates)).quantize(Decimal(1), ROUND_HALF_UP))


def labor_save(c, lid, d):
    label = txt(d, "label")
    if not label: raise ValueError("La désignation de l’opération est obligatoire.")
    code = txt(d, "rate_code") or "T1"
    if code not in RATE_CODES: raise ValueError("Taux horaire inconnu (T1, T2, T3, TI ou TE).")
    h = dec(d.get("hours") or "1", "Temps")
    if not h.is_finite() or h <= 0: raise ValueError("Le temps doit être positif.")
    custom=txt(d,"hourly")
    hourly=None
    if custom:
        rate=dec(custom,"Tarif horaire personnalisé")
        if not rate.is_finite() or rate<0 or rate>1000000:raise ValueError("Tarif horaire personnalisé invalide.")
        hourly=to_cents(rate)
    v = (txt(d, "ref"), label, code, format(h.normalize(), "f"),hourly)
    if lid: c.execute("update labor set ref=?, label=?, rate_code=?, hours=?, hourly_cents=? where id=?", v + (lid,))
    else: lid = c.execute("insert into labor(ref,label,rate_code,hours,hourly_cents) values(?,?,?,?,?)", v).lastrowid
    c.commit(); return lid


def labor_delete(c, lid):
    c.execute("delete from labor where id=?", (lid,)); c.commit()


def supplier_save(c, sid, d):
    from atelier_data import tx
    name = txt(d,"name")
    if not name: raise ValueError("Le nom du fournisseur est obligatoire.")
    v=tuple([name]+[txt(d,k) for k in ("contact","phone","email","address","zip","city","notes")])
    with tx(c):
        existing=directory.find_name(c,"suppliers",name)
        if existing and existing["id"]!=sid:raise ValueError("Ce fournisseur existe déjà.")
        if sid:
            old=c.execute("select name from suppliers where id=?",(sid,)).fetchone()
            if not old:raise ValueError("Fournisseur introuvable.")
            c.execute("update suppliers set name=?,contact=?,phone=?,email=?,address=?,zip=?,city=?,notes=? where id=?",v+(sid,))
            if old[0]!=name:
                oldkey=directory.norm(old[0])
                # Articles, mouvements et listes suivent le changement comme dans V10.
                for t in ("parts","moves"):
                    for r in c.execute(f"select distinct sup from {t}").fetchall():
                        if directory.norm(r[0])==oldkey:c.execute(f"update {t} set sup=? where sup=?",(name,r[0]))
                for r in c.execute("select name from lists where kind='supplier'").fetchall():
                    if directory.norm(r[0])==oldkey:c.execute("delete from lists where kind='supplier' and name=?",(r[0],))
        else:sid=c.execute("insert into suppliers(name,contact,phone,email,address,zip,city,notes) values(?,?,?,?,?,?,?,?)",v).lastrowid
        c.execute("insert or ignore into lists(kind,name) values('supplier',?)",(name,))
    return sid

def supplier_delete(c,sid):
    from atelier_data import tx
    with tx(c):
        r=c.execute("select name from suppliers where id=?",(sid,)).fetchone()
        if not r:return
        key=directory.norm(r[0])
        for table,col in (("parts","sup"),("moves","sup"),("purchase_orders","supplier"),("direct_bl","supplier"),("towing_purchases","supplier"),("invoice_lines","sup"),("package_lines","sup")):
            if any(directory.norm(x[0])==key for x in c.execute(f"select distinct {col} from {table}")):
                raise ValueError(f"« {r[0]} » figure dans le stock ou l’historique. Conservez sa fiche.")
        c.execute("delete from suppliers where id=?",(sid,))
        for x in c.execute("select name from lists where kind='supplier'").fetchall():
            if directory.norm(x[0])==key:c.execute("delete from lists where kind='supplier' and name=?",(x[0],))


def norm_plate(p): return re.sub(r"[\s\-\.]", "", (p or "").upper())


def veh_save(c, vid, d):
    plate = txt(d,"plate").upper()
    if not plate: raise ValueError("L’immatriculation est obligatoire.")
    owner = d.get("owner_id") or None
    reg = opt_date(d.get("first_reg"), "Date de 1re mise en circulation")
    try:
        c.execute("begin immediate")
        if owner and not c.execute("select 1 from customers where id=?", (owner,)).fetchone(): raise ValueError("Propriétaire introuvable.")
        old = c.execute("select * from cust_vehicles where id=?", (vid,)).fetchone() if vid else None
        if vid and not old: raise ValueError("Véhicule introuvable.")
        for r in c.execute("select id,plate from cust_vehicles"):
            if r["id"] != vid and norm_plate(r["plate"]) == norm_plate(plate): raise ValueError("Cette immatriculation existe déjà.")
        v = (plate,txt(d,"park_no"),owner,txt(d,"brand"),txt(d,"model"),txt(d,"version"),txt(d,"vin").upper(),reg,txt(d,"fuel"),
             to_int(d.get("km") or 0,"Kilométrage"),txt(d,"notes"),1 if d.get("active",True) else 0,
             txt(d,"driver") if "driver" in d else (old["driver"] if old else ""),
             to_int(d.get("extra_km",old["extra_km"] if old else 0) or 0,"Préavis km"),
             to_int(d.get("extra_days",old["extra_days"] if old else 0) or 0,"Préavis jours"))
        cols = "plate,park_no,owner_id,brand,model,version,vin,first_reg,fuel,km,notes,active,driver,extra_km,extra_days"
        if vid: c.execute("update cust_vehicles set "+",".join(k+"=?" for k in cols.split(","))+" where id=?",v+(vid,))
        else: vid = c.execute("insert into cust_vehicles("+cols+") values("+",".join("?" for _ in v)+")",v).lastrowid
        directory.sync_drivers(c)
        c.commit(); return vid
    except Exception:
        c.rollback(); raise


def veh_delete(c, vid):
    # Archiver au lieu de supprimer les entretiens, l'agenda et les liens historiques.
    c.execute("update cust_vehicles set active=0 where id=?", (vid,)); c.commit()


AGENDA_STATUS = ("Prévu","En cours","Terminé","Annulé")
AGENDA_KINDS = ("Rendez-vous","Rappel chauffeur","À faire")


def mechanic_save(c, mid, d):
    name = txt(d,"name")
    if not name: raise ValueError("Le nom du mécanicien est obligatoire.")
    v = (name,txt(d,"phone"),txt(d,"speciality"),txt(d,"notes"),int(bool(d.get("active",True))))
    try:
        c.execute("begin immediate")
        if mid:
            if not c.execute("select 1 from mechanics where id=?",(mid,)).fetchone(): raise ValueError("Mécanicien introuvable.")
            c.execute("update mechanics set name=?,phone=?,speciality=?,notes=?,active=? where id=?",v+(mid,))
        else: mid = c.execute("insert into mechanics(name,phone,speciality,notes,active) values(?,?,?,?,?)",v).lastrowid
        c.commit(); return mid
    except Exception:
        c.rollback(); raise


def appointment_save(c, aid, d):
    site = site_agenda_key()
    if not site: raise ValueError("Renseignez l’identité de cet atelier dans Paramètres avant de créer un rendez-vous.")
    day = parse_date(txt(d,"day"))
    if not day: raise ValueError("Date invalide (JJ/MM/AAAA).")
    title = txt(d,"title")
    if not title: raise ValueError("Indiquez le motif du rendez-vous.")
    def tm(key):
        try: return datetime.strptime(txt(d,key),"%H:%M").strftime("%H:%M")
        except ValueError: raise ValueError("Heure invalide (HH:MM).")
    start,end = tm("start_time"),tm("end_time")
    if start >= end: raise ValueError("L’heure de fin doit être après l’heure de début.")
    vid,cid,mid = (d.get(k) or None for k in ("vehicle_id","customer_id","mechanic_id"))
    status = d.get("status","Prévu"); kind = d.get("kind","Rendez-vous")
    if kind not in AGENDA_KINDS: raise ValueError("Type de rendez-vous invalide.")
    if status not in AGENDA_STATUS: raise ValueError("État invalide.")
    try:
        c.execute("begin immediate")
        if aid and not c.execute("select 1 from appointments where id=? and site_key=?",(aid,site)).fetchone():
            raise ValueError("Ce rendez-vous n’appartient pas à cet atelier.")
        if vid:
            vehicle = c.execute("select owner_id from cust_vehicles where id=?",(vid,)).fetchone()
            if not vehicle: raise ValueError("Véhicule introuvable.")
            if vehicle["owner_id"]:
                if cid and cid != vehicle["owner_id"]: raise ValueError("Le client ne correspond pas au propriétaire du véhicule.")
                cid = vehicle["owner_id"]
        if cid and not c.execute("select 1 from customers where id=?",(cid,)).fetchone(): raise ValueError("Client introuvable.")
        if mid and not c.execute("select 1 from mechanics where id=?",(mid,)).fetchone(): raise ValueError("Mécanicien introuvable.")
        if mid and status not in ("Terminé","Annulé") and kind=="Rendez-vous":
            clash = c.execute("select title,start_time,end_time from appointments where site_key=? and day=? and mechanic_id=? and id<>? and status not in ('Terminé','Annulé') and kind='Rendez-vous' and start_time<? and end_time>? limit 1",(site,day,mid,aid or -1,end,start)).fetchone()
            if clash: raise ValueError(f"Ce mécanicien a déjà un rendez-vous de {clash['start_time']} à {clash['end_time']} : {clash['title']}.")
        vals = (day,start,end,title,vid,cid,mid,status,txt(d,"notes"),kind,txt(d,"caller"))
        if aid: c.execute("update appointments set day=?,start_time=?,end_time=?,title=?,vehicle_id=?,customer_id=?,mechanic_id=?,status=?,notes=?,kind=?,caller=? where id=? and site_key=?",vals+(aid,site))
        else: aid = c.execute("insert into appointments(day,start_time,end_time,title,vehicle_id,customer_id,mechanic_id,status,notes,kind,caller,site_key) values(?,?,?,?,?,?,?,?,?,?,?,?)",vals+(site,)).lastrowid
        c.commit(); return aid
    except Exception:
        c.rollback(); raise


def appointment_delete(c, aid):
    c.execute("delete from appointments where id=? and site_key=?",(aid,site_agenda_key())); c.commit()


def appointment_finish(c, aid):
    c.execute("update appointments set status='Terminé' where id=? and site_key=?",(aid,site_agenda_key())); c.commit()


def appointment_assign_legacy(c, ids):
    site=site_agenda_key()
    if not site: raise ValueError("Configurez d’abord l’identité du site.")
    try:
        c.execute("begin immediate")
        c.executemany("update appointments set site_key=? where id=? and site_key is null",[(site,i) for i in ids])
        c.commit()
    except Exception:
        c.rollback();raise


def appointment_rows(c, start, end, mechanic=None):
    q = """select a.*, v.plate, v.park_no, c.name as customer, m.name as mechanic
          from appointments a left join cust_vehicles v on a.vehicle_id=v.id
          left join customers c on a.customer_id=c.id left join mechanics m on a.mechanic_id=m.id
          where a.site_key=? and a.day between ? and ?"""
    params = [site_agenda_key(),start,end]
    if mechanic is not None: q += " and a.mechanic_id=?"; params.append(mechanic)
    return c.execute(q+" order by a.day,a.start_time,a.id",params).fetchall()


# ----- PDF -----
def invoice_view(c, iid):
    """Toutes les données d'un document. Facture/avoir émis : instantané figé à l'émission (vendeur, client, véhicule). Sinon : données actuelles."""
    inv = inv_get(c, iid); live = inv["status"] == "draft"
    if live:
        seller = company_get(c); r = c.execute("select * from customers where id=?", (inv["customer_id"],)).fetchone(); cust = dict(r) if r else {}
        r = c.execute("select * from cust_vehicles where id=?", (inv["vehicle_id"],)).fetchone() if inv["vehicle_id"] else None; veh = dict(r) if r else {}
    else:
        seller, cust = json.loads(inv["seller_json"]), json.loads(inv["customer_json"]); veh = json.loads(inv["vehicle_json"] or "{}")
    lines = invoice_lines(c, iid); fr = seller.get("co_franchise") == "1"
    if live:
        for l in lines:
            if l["kind"] == "piece" and not l.get("sup") and l["ref"]:
                r = c.execute("select sup from parts where ref=?", (l["ref"],)).fetchone(); l["sup"] = (r[0] if r else "") or ""
    orig = c.execute("select number, issue_date from invoices where id=?", (inv["credit_of"],)).fetchone() if inv["credit_of"] else None
    due = inv["due_date"]
    if live and inv["kind"] == "facture":
        days = inv["pay_days"] or cust.get("pay_days") or num(seller.get("pay_days"), 30)
        due = (date.today() + timedelta(days=days)).isoformat()
    return {"inv": dict(inv), "draft": live and inv["kind"] in ("facture", "avoir"), "seller": seller, "cust": cust, "veh": veh, "lines": lines, "tot": calc(lines, fr), "franchise": fr,
            "due": due, "category": op_category(lines) if lines else "", "orig": dict(orig) if orig else None}


def invoice_pdf(c, iid, force=False):
    """Génère le PDF. Facture/avoir émis : archivé dans factures_pdf\\<numéro>.pdf (jamais réécrit sauf force). Brouillon, devis, OR : fichier temporaire."""
    v = invoice_view(c, iid)
    if v["draft"] or v["inv"]["kind"] in ("devis", "or"):
        path = os.path.join(tempfile.gettempdir(), f"{v['inv']['number'] or 'brouillon'}_{iid}.pdf")
    else:
        os.makedirs(INVOICES, exist_ok=True); path = os.path.join(INVOICES, f"{v['inv']['number']}.pdf")
        if os.path.exists(path) and not force: return path
    build_pdf(v, path); return path


def build_pdf(v, path):
    try:
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.units import mm
        from reportlab.lib import colors
        from reportlab.lib.styles import ParagraphStyle
        from reportlab.lib.enums import TA_RIGHT
        from reportlab.lib.utils import ImageReader
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle, Spacer, Image
    except ImportError:
        raise ValueError("La bibliothèque reportlab est absente : lancez  py -m pip install reportlab")
    X = lambda s: str(s or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    BLUE, GREY, LINE = colors.HexColor("#2F6FED"), colors.HexColor("#667085"), colors.HexColor("#d9dee8")
    st = ParagraphStyle("b", fontName="Helvetica", fontSize=9, leading=12)
    sm = ParagraphStyle("s", parent=st, fontSize=7.5, leading=10, textColor=GREY)
    bd = ParagraphStyle("bd", parent=st, fontName="Helvetica-Bold")
    rt = ParagraphStyle("r", parent=st, alignment=TA_RIGHT)
    th = ParagraphStyle("th", parent=st, fontName="Helvetica-Bold", textColor=colors.white, fontSize=8.5)
    thr = ParagraphStyle("thr", parent=th, alignment=TA_RIGHT)
    P = lambda t, s=st: Paragraph(t, s)
    inv, s, cu, tot, avoir = v["inv"], v["seller"], v["cust"], v["tot"], v["inv"]["kind"] == "avoir"
    kind = inv["kind"]; title = {"facture": "FACTURE", "avoir": "AVOIR", "devis": "DEVIS", "or": "ORDRE DE RÉPARATION"}[kind]
    number = inv["number"] or "BROUILLON"
    isdate = fmt(inv["issue_date"]) if inv["issue_date"] else "(à l’émission)"
    legal = " ".join(x for x in [s.get("co_legal", ""), s.get("co_name", "")] if x)

    # --- en-tête : émetteur à gauche, titre à droite
    left = []
    logo = next(iter(logo_candidates("logo1", (".png",))), "")
    if os.path.exists(logo):
        try:
            w, h = ImageReader(logo).getSize(); hh = 16 * mm; left.append(Image(logo, width=hh * w / h, height=hh)); left.append(Spacer(1, 3 * mm))
        except Exception: pass
    sl = [f"<b>{X(legal)}</b>", X(s.get("co_address")), X(f"{s.get('co_zip', '')} {s.get('co_city', '')}".strip())]
    if s.get("co_phone") or s.get("co_email"): sl.append(X(" – ".join(x for x in [s.get("co_phone"), s.get("co_email")] if x)))
    sl.append("SIREN " + X(s.get("co_siren")) + (f" – SIRET {X(s.get('co_siret'))}" if s.get("co_siret") else ""))
    if s.get("co_vat"): sl.append("TVA intracommunautaire : " + X(s["co_vat"]))
    left.append(P("<br/>".join(sl)))
    ttl = ParagraphStyle("ttl", parent=rt, fontName="Helvetica-Bold", fontSize=17 if kind == "or" else 22, leading=28, textColor=BLUE)
    right = [P(title, ttl), P(f"<b>N° {X(number)}</b>", rt), P(f"Date d’émission : {isdate}", rt)]
    if kind == "devis": right[2] = P(f"Date du devis : {isdate}", rt); right.append(P(f"Valable jusqu’au : {fmt((date.fromisoformat(inv['issue_date']) + timedelta(days=30)).isoformat())} (30 jours)", rt))
    elif kind == "or": right[2] = P(f"Date de dépôt : {isdate}", rt)
    else: right.append(P("Date de la prestation / livraison : " + (fmt(inv["service_date"]) if inv["service_date"] else "date d’émission"), rt))
    if avoir and v["orig"]: right.append(P(f"Avoir sur la facture n° {X(v['orig']['number'])} du {fmt(v['orig']['issue_date'])}", rt))
    if kind == "facture" and v["due"]: right.append(P(f"Échéance : <b>{fmt(v['due'])}</b>", rt))
    if inv["po_number"]: right.append(P(f"N° de bon de commande : {X(inv['po_number'])}", rt))
    head = Table([[left, right]], colWidths=[100 * mm, 80 * mm]); head.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0)]))

    # --- client / livraison
    cl = [f"<b>{X(cu.get('name', ''))}</b>", X(cu.get("address")), X(f"{cu.get('zip', '')} {cu.get('city', '')}".strip())]
    if cu.get("country") and cu["country"].lower() != "france": cl.append(X(cu["country"]))
    if cu.get("siren"): cl.append("SIREN " + X(cu["siren"]))
    if cu.get("vat"): cl.append("TVA : " + X(cu["vat"]))
    delivery = cu.get("delivery", "").strip()
    boxes = [[P("<font color='#667085' size='8'>" + ("FACTURÉ À" if kind in ("facture", "avoir") else "CLIENT") + "</font>", st), P("<font color='#667085' size='8'>ADRESSE DE LIVRAISON</font>", st) if delivery else ""],
             [P("<br/>".join(cl)), P(X(delivery).replace("\n", "<br/>")) if delivery else ""]]
    bx = Table(boxes, colWidths=[90 * mm, 90 * mm]); bx.setStyle(TableStyle([("BOX", (0, 0), (0, -1), 0.6, LINE), ("LEFTPADDING", (0, 0), (-1, -1), 6), ("VALIGN", (0, 0), (-1, -1), "TOP")]
                                                                           + ([("BOX", (1, 0), (1, -1), 0.6, LINE)] if delivery else [])))
    story = [head, Spacer(1, 6 * mm), bx, Spacer(1, 4 * mm)]
    ve = v["veh"]
    if ve:
        vt = " ".join(x for x in [ve.get("brand"), ve.get("model"), ve.get("version")] if x)
        story += [P("<b>Véhicule :</b> " + X(" – ".join(x for x in [ve.get("plate", ""), ("N° de parc " + ve["park_no"]) if ve.get("park_no") else "", vt, ("N° série " + ve["vin"]) if ve.get("vin") else "", (f"{inv['km']:,} km".replace(",", " ")) if inv.get("km") else ""] if x))), Spacer(1, 2 * mm)]
    story += [P(f"Nature de l’opération : <b>{X(v['category'])}</b>"), Spacer(1, 3 * mm)]

    # --- lignes
    show_sup = s.get("pdf_supplier", "1") != "0"; sp = ParagraphStyle("sp", parent=st, fontSize=8, leading=10)
    rows = [[P("Désignation", th)] + ([P("Fournisseur", th)] if show_sup else []) + [P("Qté", thr), P("Unité", th), P("PU HT", thr), P("TVA", thr), P("Total HT", thr)]]
    spans = []
    for l, ht in zip(v["lines"], tot["lines"]):
        if l["kind"] == "texte":  # commentaire : une cellule sur toute la largeur du tableau
            spans.append(len(rows)); rows.append([P("<i>" + X(l["label"]).replace("\n", "<br/>") + "</i>")] + [""] * (len(rows[0]) - 1)); continue
        lab = (f"[{X(l['ref'])}] " if l["ref"] else "") + X(l["label"])
        rows.append([P(lab)] + ([P(X(l.get("sup") if l["kind"] == "piece" else ""), sp)] if show_sup else [])
                    + [P(qfmt(l["qty"]), rt), P(X(l["unit"])), P(eur(l["price_cents"]), rt), P(("0" if v["franchise"] else qfmt(l["vat"])) + " %", rt), P(eur(ht), rt)])
    tb = Table(rows, colWidths=[60 * mm, 26 * mm, 14 * mm, 14 * mm, 24 * mm, 13 * mm, 29 * mm] if show_sup else [78 * mm, 16 * mm, 18 * mm, 26 * mm, 14 * mm, 28 * mm], repeatRows=1)
    tb.setStyle(TableStyle([("SPAN", (0, r), (-1, r)) for r in spans] + [("BACKGROUND", (0, 0), (-1, 0), BLUE), ("VALIGN", (0, 0), (-1, -1), "TOP"), ("LINEBELOW", (0, 1), (-1, -1), 0.4, LINE),
                            ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4), ("LEFTPADDING", (0, 0), (-1, -1), 4), ("RIGHTPADDING", (0, 0), (-1, -1), 4)]))
    story += [tb, Spacer(1, 4 * mm)]

    # --- totaux
    trs = [[P("Total HT", rt), P(eur(tot["ht"]), rt)]]
    if v["franchise"]: trs.append([P("TVA non applicable", rt), P(eur(0), rt)])
    else:
        for r, base, vat in tot["groups"]: trs.append([P(f"TVA {qfmt(r)} % (sur {eur(base)})", rt), P(eur(vat), rt)])
    trs.append([P(f"<b>{'Total TTC à votre crédit' if avoir else 'Total TTC' if kind in ('devis', 'or') else 'Total TTC à payer'}</b>", rt), P(f"<b>{eur(tot['ttc'])}</b>", rt)])
    tt = Table(trs, colWidths=[72 * mm, 32 * mm], hAlign="RIGHT")
    tt.setStyle(TableStyle([("LINEABOVE", (0, -1), (-1, -1), 0.8, BLUE), ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#eaf1fe")), ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3)]))
    story += [tt, Spacer(1, 6 * mm)]

    # --- paiement et mentions légales
    m = []
    if kind == "facture":
        pay = f"Échéance de paiement : <b>{fmt(v['due'])}</b>."
        if inv["pay_method"]: pay += f" Mode de règlement : {X(inv['pay_method'])}."
        story.append(P(pay))
        if s.get("co_iban"): story.append(P("Coordonnées bancaires : IBAN <b>" + X(s["co_iban"]) + "</b>" + (f" – BIC <b>{X(s['co_bic'])}</b>" if s.get("co_bic") else "")))
        story.append(Spacer(1, 3 * mm))
        m.append(f"Pénalités de retard : {X(s.get('late_rate') or '3 fois le taux d’intérêt légal')}, exigibles à compter du lendemain de la date d’échéance, sans qu’un rappel soit nécessaire.")
        if cu.get("is_company", 1): m.append(f"Indemnité forfaitaire pour frais de recouvrement en cas de retard de paiement : {X(s.get('recovery_fee') or '40')} € (articles L.441-10 et D.441-5 du Code de commerce).")
        if s.get("discount_text"): m.append(X(s["discount_text"]))
    if v["franchise"]: m.append("TVA non applicable, article 293 B du CGI.")
    if s.get("co_vat_debits") == "1" and any(l["kind"] != "piece" for l in v["lines"]): m.append("Option pour le paiement de la taxe sur la valeur ajoutée d’après les débits.")
    if s.get("co_insurance"): m.append("Assurance professionnelle : " + X(s["co_insurance"]))
    if inv["notes"]: m.insert(0, X(inv["notes"]).replace("\n", "<br/>"))
    story += [P(t, sm) for t in m for _ in (0,)]
    if kind in ("devis", "or"):
        txt_ = ("Devis valable 30 jours. Bon pour accord, date et signature du client :" if kind == "devis"
                else "Le client autorise la réparation et reconnaît avoir pris connaissance du devis. Date et signature :")
        sig = Table([[P(txt_)], [""]], colWidths=[180 * mm], rowHeights=[9 * mm, 22 * mm]); sig.setStyle(TableStyle([("BOX", (0, 0), (-1, -1), 0.6, LINE), ("VALIGN", (0, 0), (-1, 0), "TOP")]))
        story += [Spacer(1, 4 * mm), sig]

    foot = " – ".join(x for x in [legal + (f" au capital de {s['co_capital']} €" if s.get("co_capital") else ""), f"{s.get('co_address', '')} {s.get('co_zip', '')} {s.get('co_city', '')}".strip(),
                                  "SIREN " + s.get("co_siren", ""), s.get("co_rcs", ""), ("TVA " + s["co_vat"]) if s.get("co_vat") else ""] if x.strip())

    def deco(cv, doc):
        cv.saveState(); cv.setFont("Helvetica", 7); cv.setFillColor(GREY); cv.drawCentredString(A4[0] / 2, 12 * mm, foot[:190])
        cv.drawCentredString(A4[0] / 2, 8 * mm, f"{title} {number} – page {doc.page}")
        if v["draft"]:
            cv.setFont("Helvetica-Bold", 70); cv.setFillColor(colors.Color(0.85, 0.2, 0.2, alpha=0.13)); cv.translate(A4[0] / 2, A4[1] / 2); cv.rotate(45); cv.drawCentredString(0, 0, "BROUILLON")
        cv.restoreState()
    doc = SimpleDocTemplate(path, pagesize=A4, leftMargin=15 * mm, rightMargin=15 * mm, topMargin=14 * mm, bottomMargin=20 * mm, title=f"{title} {number}", author=s.get("co_name", ""))
    doc.build(story, onFirstPage=deco, onLaterPages=deco)


# ---------- serveur local pour l'application Android ----------
ROUTES = {}
SERVER = {"httpd": None, "error": ""}


def route(path):
    def deco(fn): ROUTES[path] = fn; return fn
    return deco


@route("/api/part/create")
def _(c, d): part_create(c, d); return {"ok": True}


@route("/api/part/update")
def _(c, d): part_update(c, txt(d, "ref"), d); return {"ok": True}


@route("/api/stock/in")
def _(c, d): stock_in(c, txt(d, "ref"), d.get("qty"), d.get("bl", ""), d.get("date"), d.get("sup", "")); return {"ok": True}


@route("/api/stock/out")
def _(c, d): stock_out(c, txt(d, "ref"), d.get("qty"), d.get("plate", ""), d.get("note", ""), d.get("date")); return {"ok": True}


@route("/api/list/add")
def _(c, d): list_add(c, txt(d, "kind"), txt(d, "name")); return {"ok": True}


@route("/api/vehicle/create")
def _(c, d): vehicle_create(c, d); return {"ok": True}


@route("/api/vehicle/update")
def _(c, d): vehicle_update(c, to_int(d.get("id"), "Véhicule"), d); return {"ok": True}


@route("/api/task/done")
def _(c, d): task_done(c, to_int(d.get("id"), "Entretien")); return {"ok": True}


@route("/api/tool/save")
def _(c, d): return {"ok": True, "id": tool_save(c, num(d.get("id"), None) or None, d)}


@route("/api/tool/delete")
def _(c, d): tool_delete(c, to_int(d.get("id"), "Outil")); return {"ok": True}


@route("/api/doc/upload")
def _(c, d):
    try: data = base64.b64decode(d.get("data", ""), validate=False)
    except Exception: raise ValueError("Fichier illisible.")
    doc_add(c, to_int(d.get("tool_id"), "Outil"), d.get("filename", "document"), data, d.get("kind", "Autre")); return {"ok": True}


@route("/api/doc/delete")
def _(c, d): doc_delete(c, to_int(d.get("id"), "Document")); return {"ok": True}


class Api(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, *a): pass

    def out(self, code, body=b"", ctype="application/json; charset=utf-8", extra=None):
        self.send_response(code); self.send_header("Content-Type", ctype); self.send_header("Content-Length", str(len(body))); self.send_header("Cache-Control", "no-store")
        for k, v in (extra or {}).items(): self.send_header(k, v)
        self.end_headers()
        if self.command != "HEAD": self.wfile.write(body)

    def js(self, obj, code=200): self.out(code, json.dumps(obj, ensure_ascii=False).encode("utf-8"))

    def static(self, rel, ctype):
        try:
            with open(res(rel), "rb") as f: self.out(200, f.read(), ctype)
        except OSError: self.js({"error": "Fichier introuvable : " + rel}, 404)

    def authorized(self, c, qs):
        tok = self.headers.get("X-Token") or (qs.get("t") or [""])[0]
        ok = hmac.compare_digest(tok.encode("utf-8"), (get_setting(c, "token", "") or "").encode("utf-8"))
        if not ok: time.sleep(0.4)  # freine les essais de codes
        return ok

    def do_GET(self):
        u = urlparse(self.path); qs = parse_qs(u.query); p = u.path
        if p == "/": return self.out(302, extra={"Location": "/m/"})
        if p == "/m": return self.out(302, extra={"Location": "/m/"})
        if p in ("/m/", "/m/index.html"): return self.static("mobile/index.html", "text/html; charset=utf-8")
        if p == "/m/icon.png": return self.static("mobile/icon.png", "image/png")
        if p == "/m/icon512.png": return self.static("mobile/icon512.png", "image/png")
        if p == "/m/manifest.webmanifest": return self.static("mobile/manifest.webmanifest", "application/manifest+json")
        if not p.startswith("/api/"): return self.js({"error": "Page introuvable"}, 404)
        c = open_db()
        try:
            if not self.authorized(c, qs): return self.js({"error": "Code d’accès invalide"}, 401)
            if p == "/api/ping": return self.js({"ok": True, "app": TITLE, **summary(c)})
            if p == "/api/lists": return self.js(lists_all(c))
            if p == "/api/parts": return self.js([part_json(x) for x in c.execute("select * from parts order by ref collate nocase")])
            if p == "/api/moves": return self.js(moves_json(c, (qs.get("q") or [""])[0]))
            if p == "/api/vehicles": return self.js(vehicles_json(c))
            if p == "/api/tools": return self.js(tools_json(c))
            if p.startswith("/api/doc/"):
                r = c.execute("select * from tool_docs where id=?", (num(p.rsplit("/", 1)[1], 0),)).fetchone()
                if not r or not os.path.exists(doc_file(r)): return self.js({"error": "Document introuvable"}, 404)
                with open(doc_file(r), "rb") as f: data = f.read()
                asc = r["filename"].encode("ascii", "ignore").decode() or "document"
                return self.out(200, data, mimetypes.guess_type(r["filename"])[0] or "application/octet-stream",
                                {"Content-Disposition": f"{'attachment' if qs.get('dl') else 'inline'}; filename=\"{asc}\"; filename*=UTF-8''{quote(r['filename'])}"})
            self.js({"error": "Route inconnue"}, 404)
        except Exception as e:
            self.js({"error": str(e)}, 500)
        finally:
            c.close()

    def do_POST(self):
        u = urlparse(self.path); qs = parse_qs(u.query); fn = ROUTES.get(u.path)
        n = int(self.headers.get("Content-Length") or 0)
        raw = self.rfile.read(n) if 0 < n < 60_000_000 else b""
        if fn is None: return self.js({"error": "Route inconnue"}, 404)
        c = open_db()
        try:
            if not self.authorized(c, qs): return self.js({"error": "Code d’accès invalide"}, 401)
            try: d = json.loads(raw.decode("utf-8") or "{}")
            except ValueError: return self.js({"error": "Requête illisible"}, 400)
            self.js(fn(c, d))
        except ValueError as e:
            c.rollback(); self.js({"error": str(e)}, 400)
        except Exception as e:
            c.rollback(); self.js({"error": "Erreur : " + str(e)}, 500)
        finally:
            c.close()


class DualStackServer(ThreadingHTTPServer):
    """Écoute en IPv4 ET IPv6 (utile avec Tailscale, dont les noms peuvent se résoudre en IPv6)."""
    address_family = socket.AF_INET6

    def server_bind(self):
        try: self.socket.setsockopt(socket.IPPROTO_IPV6, socket.IPV6_V6ONLY, 0)
        except (OSError, AttributeError): pass
        super().server_bind()


def server_start(port):
    server_stop(); SERVER["error"] = ""
    try:
        try: h = DualStackServer(("::", port), Api)
        except OSError: h = ThreadingHTTPServer(("0.0.0.0", port), Api)  # IPv6 indisponible : IPv4 seul
    except OSError as e:
        SERVER["error"] = f"Impossible d’ouvrir le port {port} : {e}"; return SERVER["error"]
    threading.Thread(target=h.serve_forever, daemon=True).start(); SERVER["httpd"] = h; return None


def server_stop():
    h = SERVER["httpd"]
    if h:
        h.shutdown(); h.server_close(); SERVER["httpd"] = None


def local_ip():
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try: s.connect(("10.255.255.255", 1)); return s.getsockname()[0]  # aucun paquet envoyé : sert juste à trouver l'interface réseau
    except Exception: return "127.0.0.1"
    finally: s.close()


# ---------- démarrage avec Windows, ouverture de fichiers ----------
RUN_KEY = r"Software\Microsoft\Windows\CurrentVersion\Run"


def startup_command():
    if FROZEN: return f'"{sys.executable}" --startup'
    py = sys.executable; pyw = os.path.join(os.path.dirname(py), "pythonw.exe")
    return f'"{pyw if os.path.exists(pyw) else py}" "{os.path.abspath(__file__)}" --startup'


def startup_enabled():
    if sys.platform != "win32": return False
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY) as k: winreg.QueryValueEx(k, "AirvaultStockParc")
        return True
    except OSError:
        return False


def set_startup(on):
    import winreg
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY, 0, winreg.KEY_SET_VALUE) as k:
        if on: winreg.SetValueEx(k, "AirvaultStockParc", 0, winreg.REG_SZ, startup_command())
        else:
            try: winreg.DeleteValue(k, "AirvaultStockParc")
            except FileNotFoundError: pass


def set_data_dir(new, copy=True):
    """Choisit le dossier commun de stock.db (pour tous les logiciels Airvault de ce PC). Copie les données actuelles si la base n'existe pas encore là."""
    new = os.path.abspath(new)
    try:
        t = os.path.join(new, ".test_ecriture"); open(t, "w").close(); os.remove(t)
    except OSError:
        raise ValueError("Ce dossier n’est pas accessible en écriture.")
    target = os.path.join(new, "stock.db")
    if copy and not os.path.exists(target) and os.path.abspath(new) != os.path.abspath(BASE):
        dst = sqlite3.connect(target)
        try: sqlite3.Connection.backup(con, dst)
        finally: dst.close()
        for name in ("documents", "factures_pdf"):
            src = os.path.join(BASE, name)
            if os.path.isdir(src): shutil.copytree(src, os.path.join(new, name), dirs_exist_ok=True)
    os.makedirs(os.path.dirname(CONFIG), exist_ok=True)
    data = {}
    try:
        with open(CONFIG, encoding="utf-8") as f: data = json.load(f)
    except Exception:
        pass
    data["data_dir"] = new
    with open(CONFIG, "w", encoding="utf-8") as f: json.dump(data, f)
    return target


def valid_ip(t):
    import ipaddress
    try: return isinstance(ipaddress.ip_address(t), ipaddress.IPv4Address)
    except ValueError: return False


def all_ips():
    ips = set()
    try:
        for r in socket.getaddrinfo(socket.gethostname(), None, socket.AF_INET): ips.add(r[4][0])
        ips.update(socket.gethostbyname_ex(socket.gethostname())[2])
    except OSError:
        pass
    ips.add(local_ip()); ips.discard("127.0.0.1")
    return sorted(ips)


def tailscale_ip():
    """Adresse Tailscale de ce PC (plage 100.64.0.0/10), ou None si Tailscale n'est pas lancé."""
    import ipaddress
    net = ipaddress.ip_network("100.64.0.0/10")
    for ip in all_ips():
        try:
            if ipaddress.ip_address(ip) in net: return ip
        except ValueError:
            pass
    for exe in ("tailscale", r"C:\Program Files\Tailscale\tailscale.exe"):
        try:
            r = subprocess.run([exe, "ip", "-4"], capture_output=True, text=True, timeout=3, creationflags=0x08000000 if sys.platform == "win32" else 0)
            ip = (r.stdout.split() or [""])[0]
            if ip and ipaddress.ip_address(ip) in net: return ip
        except Exception:
            pass
    return None


def open_firewall(port):
    """Windows : règle de pare-feu ENTRANTE pour le serveur smartphone, valable sur tous les profils (Privé, Public, domaine) pour le réseau local ET Tailscale.
    Demande l'autorisation administrateur (UAC). Nécessaire car l'interface Tailscale est classée « réseau public » par Windows."""
    if sys.platform != "win32": raise ValueError("Disponible uniquement sous Windows.")
    import ctypes
    name = '"Airvault Garage smartphone"'
    cmd = (f'/c netsh advfirewall firewall delete rule name={name} & netsh advfirewall firewall add rule name={name} dir=in action=allow protocol=TCP '
           f'localport={int(port)} profile=any remoteip=localsubnet,100.64.0.0/10 & echo. & pause')
    if ctypes.windll.shell32.ShellExecuteW(None, "runas", "cmd.exe", cmd, None, 1) <= 32: raise ValueError("Opération annulée ou refusée (droits administrateur requis).")


def phone_status(c):
    """Texte à afficher : adresses à saisir dans l'application Android (Wi-Fi local, Tailscale), code, état du serveur, avertissements."""
    fixed = (get_setting(c, "fixed_ip", "") or "").strip(); port = get_setting(c, "port", "8765"); ts = tailscale_ip()
    t = f"Même Wi-Fi que le PC :  {fixed or local_ip()}:{port}\n"
    t += f"Hors Wi-Fi, via Tailscale :  {ts}:{port}\n" if ts else "Tailscale : non détecté sur ce PC (installez-le, lancez-le et connectez-vous).\n"
    t += f"Code d’accès :  {get_setting(c, 'token', '')}\n" + ("Serveur actif." if SERVER["httpd"] else (SERVER["error"] or "Serveur arrêté."))
    if fixed and fixed not in all_ips(): t += f"\n⚠ Ce PC n’a pas l’adresse {fixed} (adresses actuelles : {', '.join(all_ips()) or 'aucune'}). Fixez d’abord l’IP du PC (voir LISEZ-MOI)."
    if sys.platform == "win32": t += "\nSi le téléphone ne se connecte pas : Windows bloque peut-être le port (surtout avec Tailscale) → bouton / menu « Autoriser le pare-feu »."
    return t


def open_file(p):
    if sys.platform == "win32": os.startfile(p)
    elif sys.platform == "darwin": subprocess.Popen(["open", p])
    else: subprocess.Popen(["xdg-open", p])
def logo_candidates(base, exts):
    """Logos cherchés dans le dossier des données puis dans le dossier du programme."""
    return [os.path.join(d, base + e) for d in dict.fromkeys([BASE, APP_DIR]) for e in exts if os.path.exists(os.path.join(d, base + e))]


def logo_path(base):
    return next(iter(logo_candidates(base, (".png", ".gif", ".jpg", ".jpeg"))), None)


def add_logos(ws, last_col):
    """logo1 en haut à gauche, logo2 en haut à droite de la feuille (nécessite le module Pillow : py -m pip install pillow)."""
    try:
        from openpyxl.drawing.image import Image as XImage
        for base, col in (("logo1", "A"), ("logo2", get_column_letter(last_col))):
            p = logo_path(base)
            if p:
                im = XImage(p); w = im.width * 55 / im.height; im.height = 55; im.width = int(w)
                ws.add_image(im, col + "1")
    except Exception:
        pass


def save_xlsx(parent, name, sheets):
    if Workbook is None:
        return messagebox.showerror("Excel", "Le module openpyxl est absent.\nOuvrez une invite de commandes et tapez :\n\npy -m pip install openpyxl", parent=parent)
    path = filedialog.asksaveasfilename(parent=parent, defaultextension=".xlsx", initialfile=name, filetypes=[("Excel", "*.xlsx")])
    if not path: return
    fills = {"ko": "FDE7E5", "wa": "FFF0D6", "ok": "E3F5E9"}
    wb = Workbook(); wb.remove(wb.active)
    for title, rows in sheets:
        ws = wb.create_sheet(title)
        for r in rows: ws.append(r)
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="2F6FED"); c.alignment = Alignment(wrap_text=True, vertical="center")
        for i in range(1, ws.max_column + 1):
            w = max(len(str(c.value or "")) for c in ws[get_column_letter(i)])
            ws.column_dimensions[get_column_letter(i)].width = min(48, w + 2)
        for row in ws.iter_rows(min_row=2):
            for c in row:
                s = str(c.value or "")
                k = "ko" if s.startswith(("En retard", "Rupture")) else "wa" if s.startswith(("À prévoir", "Stock bas")) else "ok" if s.startswith("OK") else None
                if k: c.fill = PatternFill("solid", fgColor=fills[k])
        last = ws.max_column
        ws.insert_rows(1, 4)  # place pour les logos au-dessus du tableau
        add_logos(ws, last)
        ws["A4"] = f"Base de données gérée par Jimmy — export du {fmt(today())}"; ws["A4"].font = Font(italic=True, color="667085")
        ws.freeze_panes = "A5"; ws.auto_filter.ref = f"A5:{get_column_letter(last)}{ws.max_row}"
    try:
        wb.save(path); messagebox.showinfo("Excel", "Fichier enregistré :\n" + path, parent=parent)
    except Exception as e:
        messagebox.showerror("Excel", f"Impossible d’enregistrer (fichier ouvert dans Excel ?)\n{e}", parent=parent)




class ScrollFrame(ttk.Frame):
    """Zone à défilement vertical (barre de défilement + molette). Les widgets se placent dans self.body."""
    def __init__(self, parent):
        super().__init__(parent)
        self.canvas = tk.Canvas(self, highlightthickness=0, borderwidth=0, yscrollincrement=24)
        sb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview); self.canvas.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y"); self.canvas.pack(side="left", fill="both", expand=True)
        self.body = ttk.Frame(self.canvas); self.win = self.canvas.create_window((0, 0), window=self.body, anchor="nw")
        self.body.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure(self.win, width=e.width))  # le contenu suit la largeur de la fenêtre
        # La molette est routée par garage_views.install_wheel (y compris les enfants).

    def _wheel(self, e):
        """Molette : ne défile que si le pointeur est au-dessus de cette zone et que le contenu dépasse."""
        try:
            w = self.winfo_containing(e.x_root, e.y_root)
            while w is not None and w is not self: w = w.master
            if w is self and self.body.winfo_reqheight() > self.canvas.winfo_height(): self.canvas.yview_scroll(-1 if e.delta > 0 else 1, "units")
        except Exception:
            pass


# ---------- boîte de saisie générique ----------
class Form(tk.Toplevel):
    """Types de champ : texte (défaut), "check", "combo" (saisie libre + suggestions), "choice" (liste fermée),
    "list" (liste gérée dans l'onglet Listes, avec bouton + pour ajouter une valeur)."""
    def __init__(self, parent, title, fields, check=None, on_change=None, extra_actions=None):
        super().__init__(parent); self.title(title); self.transient(parent.winfo_toplevel()); self.result = None; self.check = check; self.vars = {}; self.textfields = {}; self.entity_fields={}; self.on_change = on_change
        sc = ScrollFrame(self); sc.pack(fill="both",expand=True)
        body = sc.body; body.columnconfigure(1,weight=1)
        self.previous_grab=self.grab_current()
        first = None
        for i, (key, label, default, *opt) in enumerate(fields):
            ttk.Label(body, text=label).grid(row=i, column=0, sticky="w", padx=10, pady=4)
            kind = opt[0] if opt else "text"
            namekind=("supplier" if key in ("supplier","sup") and kind in ("text","combo","choice","list") else
                      "driver" if key in ("driver","caller") and kind=="text" else
                      "plate" if key=="plate" and kind in ("combo","choice") else
                      "part" if key=="ref" and kind=="combo" and "stock" in label.lower() else
                      None)
            if kind=="entity":
                v=tk.StringVar(value=default); w=ttk.Frame(body)
                mapping,etype=opt[1:3]; ownerkey=opt[3] if len(opt)>3 else None
                cb=ttk.Combobox(w,textvariable=v,values=list(mapping),width=34,state="readonly");cb.pack(side="left")
                cb.bind("<<ComboboxSelected>>",lambda e,k=key:self.changed(k))
                self.entity_fields[key]=(mapping,etype,cb,ownerkey)
                ttk.Button(w,text="+",width=3,command=lambda k=key:self.add_entity(k)).pack(side="left",padx=3)
            elif namekind:
                v=tk.StringVar(value=default)
                w=NamedField(body,v,namekind,on_change=lambda k=key:self.changed(k),initial_values=opt[1] if kind in ("combo","choice") else None)
            elif kind in ("text","date") and is_date(key,label):
                v=tk.StringVar(value=str(default or ""));w=DateField(body,v,width=18)
            elif kind == "check": v = tk.BooleanVar(value=bool(default)); w = ttk.Checkbutton(body, variable=v)
            elif kind == "combo":
                v = tk.StringVar(value=default); w = ttk.Combobox(body, textvariable=v, values=opt[1], width=38)
                w.bind("<<ComboboxSelected>>", lambda e, k=key: self.changed(k)); w.bind("<FocusOut>", lambda e, k=key: self.changed(k))
            elif kind == "choice":
                v = tk.StringVar(value=default); w = ttk.Combobox(body, textvariable=v, values=opt[1], width=38, state="readonly")
                w.bind("<<ComboboxSelected>>", lambda e, k=key: self.changed(k))
            elif kind == "textarea":
                v = tk.StringVar(value=""); w = tk.Text(body,width=40,height=5,wrap="word"); w.insert("1.0",str(default or "")); self.textfields[key]=w
            elif kind == "password": v = tk.StringVar(value=default); w = ttk.Entry(body, textvariable=v, width=40, show="*")
            elif kind == "list":
                v = tk.StringVar(value=default); w = ttk.Frame(body)
                cb = ttk.Combobox(w, textvariable=v, values=[""] + lists_all(con)[opt[1]], width=34, state="readonly"); cb.pack(side="left")
                ttk.Button(w, text="+", width=3, command=lambda cb=cb, v=v, k=opt[1]: self.add_item(cb, v, k)).pack(side="left", padx=3)
            else: v = tk.StringVar(value=str(default)); w = ttk.Entry(body, textvariable=v, width=40)
            w.grid(row=i, column=1, padx=10, pady=4, sticky="w"); self.vars[key] = v; first = first or (w.entry if isinstance(w,DateField) else w.combo if isinstance(w,NamedField) else w)
        bar = ttk.Frame(self); bar.pack(side="bottom",fill="x",pady=8,padx=10,before=sc)
        for label, fn in (extra_actions or []): ttk.Button(bar,text=label,command=lambda fn=fn: fn(self.values(),self)).pack(side="left",padx=5)
        ttk.Button(bar, text="Annuler", command=self.destroy).pack(side="right", padx=5)
        ttk.Button(bar, text="Valider", style="Accent.TButton", command=self.ok).pack(side="right", padx=5)
        def enter(e):
            if isinstance(e.widget,ttk.Button):e.widget.invoke();return "break"
            if not isinstance(e.widget,(tk.Text,ttk.Combobox)):self.ok();return "break"
        self.bind("<Return>", enter); self.bind("<Escape>", lambda e: self.destroy())
        self.update_idletasks()
        w=max(body.winfo_reqwidth()+38,bar.winfo_reqwidth()+30,420)
        h=body.winfo_reqheight()+bar.winfo_reqheight()+30
        fit_window(self,w,h,520,280)
        if first: first.focus_set()
        self.grab_set()
        try:self.wait_window()
        finally:restore_grab(self.previous_grab)

    def changed(self, key):
        if self.on_change: self.on_change(key, self.vars)

    def add_entity(self,key):
        mapping,kind,cb,ownerkey=self.entity_fields[key]
        owner=None
        if ownerkey in self.entity_fields:
            owner=self.entity_fields[ownerkey][0].get(self.vars[ownerkey].get())
        ident=create_record(self,kind,owner_id=owner)
        if ident is None:return
        # Mettre à jour TOUTES les listes du formulaire, sans perdre les choix
        # précédents (y compris le client créé dans une fiche véhicule imbriquée).
        previous={k:m.get(self.vars[k].get()) for k,(m,_,_,_) in self.entity_fields.items()}
        for k,(m,etype,box,_) in self.entity_fields.items():
            current=previous[k]; fresh=entity_map(etype,current)
            m.update(fresh);box.configure(values=list(m))
            if current is not None:self.vars[k].set(value_label(m,current))
        self.vars[key].set(value_label(mapping,ident));self.changed(key)


    def add_item(self, cb, v, kind):
        s = simpledialog.askstring("Nouvelle valeur", f"Ajouter à la liste « {LISTS[kind]} » :", parent=self)
        self.grab_set()  # la petite fenêtre a libéré le « grab » de ce formulaire
        if s and s.strip():
            list_add(con, kind, s); cb["values"] = [""] + lists_all(con)[kind]; v.set(s.strip())

    def values(self):
        d = {k: (v.get() if isinstance(v,tk.BooleanVar) else v.get().strip()) for k,v in self.vars.items()}
        d.update({k:w.get("1.0","end-1c").strip() for k,w in self.textfields.items()}); return d

    def ok(self):
        d = self.values()
        err = self.check(d) if self.check else None
        if err: return messagebox.showerror("Erreur", err, parent=self)
        self.result = d; self.destroy()


def ask(parent, title, fields, check=None, on_change=None, extra_actions=None): return Form(parent,title,fields,check,on_change,extra_actions).result


def make_tree(parent, cols, height=None, on_sort=None):
    fr = ttk.Frame(parent)
    tv = ttk.Treeview(fr, columns=[c[0] for c in cols], show="headings", selectmode="browse")
    if height: tv.configure(height=height)
    for k, t, w in cols:
        tv.heading(k, text=t, command=(lambda k=k: on_sort(k)) if on_sort else "")
        tv.column(k, width=w, anchor="w")
    sb = ttk.Scrollbar(fr, orient="vertical",command=tv.yview); hs=ttk.Scrollbar(fr,orient="horizontal",command=tv.xview); tv.configure(yscrollcommand=sb.set,xscrollcommand=hs.set)
    tv.grid(row=0,column=0,sticky="nsew"); sb.grid(row=0,column=1,sticky="ns"); hs.grid(row=1,column=0,sticky="ew"); fr.columnconfigure(0,weight=1); fr.rowconfigure(0,weight=1)
    tv.tag_configure("ok", foreground="#157f3b"); tv.tag_configure("wa", background="#fff0d6"); tv.tag_configure("ko", background="#fde7e5")
    return fr, tv


def buttons(parent, items):
    for t, c in items: ttk.Button(parent, text=t, command=c).pack(side="left", padx=3)


def load_logo(base, max_h=56):
    """Charge logo1.png / logo2.png (placés à côté du script) en hauteur max 56 px. Retourne None s'il est absent."""
    for p in logo_candidates(base, (".png", ".gif", ".jpg", ".jpeg", ".webp")):
        try:
            try:
                from PIL import Image, ImageTk  # facultatif : meilleure qualité et formats jpg/webp
                im = Image.open(p); im.thumbnail((280, max_h)); return ImageTk.PhotoImage(im)
            except ImportError:
                img = tk.PhotoImage(file=p); f = -(-img.height() // max_h)
                return img.subsample(f) if f > 1 else img
        except Exception:
            continue
    return None




def part_label(p): return f"{p['ref']} — {p['name']} ({p['qty']})"


SORTS = {"Référence": "ref", "Désignation": "name", "Fournisseur": "sup", "Famille": "family", "Emplacement": "loc"}
SORT_NAMES = {v: k for k, v in SORTS.items()}
STOCK_COLS = [("ref", "Référence", 130), ("name", "Désignation", 260), ("family", "Famille", 120), ("loc", "Emplacement", 130), ("sup", "Fournisseur", 130),
              ("qty", "Qté", 60), ("unit", "Unité", 70), ("min", "Seuil", 60), ("etat", "État", 90)]
SORTABLE = {"ref", "name", "family", "loc", "sup", "qty", "unit", "min"}


# ---------- éditeur de facture (brouillon) ----------
class DocEditor(tk.Toplevel):
    """Éditeur de document en cours : devis, ordre de réparation, facture, avoir (lignes pièces / main d'œuvre T1-T3 / prestations)."""
    def __init__(self, app, iid=None, kind="facture", preset=None):
        super().__init__(app); self.app, self.iid, self.saved = app, iid, False
        inv = con.execute("select * from invoices where id=?", (iid,)).fetchone() if iid else None
        self.kind = inv["kind"] if inv else kind; preset = preset or {}
        self.title(f"{DOC_TITLE[self.kind]} – {'brouillon' if self.kind in ('facture', 'avoir') else 'en cours'}"); self.transient(app); fit_window(self,1060,690,760,420)
        self.co = company_get(con); self.fr = self.co.get("co_franchise") == "1"
        self.lines = [{k: l[k] for k in ("kind", "ref", "label", "sup", "qty", "unit", "price_cents", "vat")} for l in invoice_lines(con, iid)] if iid else []
        self.cmap, self.vmap = {}, {}
        top = ttk.Frame(self); top.pack(fill="x", padx=10, pady=8); top.columnconfigure(1,weight=1)
        ttk.Label(top, text="Client *").grid(row=0, column=0, sticky="w", pady=3)
        self.cv = tk.StringVar(); self.cb = ttk.Combobox(top, textvariable=self.cv, state="readonly", width=32); self.cb.grid(row=0, column=1, sticky="ew", padx=6)
        self.cb.bind("<<ComboboxSelected>>", lambda e: self.load_vehicles())
        ttk.Button(top, text="Nouveau client…", command=self.new_customer).grid(row=0, column=2, padx=4)
        ttk.Label(top, text="Véhicule").grid(row=1, column=0, sticky="w", pady=3)
        self.vv = tk.StringVar(); self.vb = ttk.Combobox(top, textvariable=self.vv, state="readonly", width=32); self.vb.grid(row=1, column=1, sticky="ew", padx=6)
        self.vb.bind("<<ComboboxSelected>>", lambda e: self.vehicle_picked())
        if hasattr(app, "vehicle_form"): ttk.Button(top, text="Nouveau véhicule…", command=self.new_vehicle).grid(row=1, column=2, padx=4)
        self.km = tk.StringVar(value=str(inv["km"] or "") if inv else ""); ttk.Label(top, text="Kilométrage").grid(row=1, column=3, sticky="e"); ttk.Entry(top, textvariable=self.km, width=10).grid(row=1, column=4, sticky="w", padx=6)
        self.sd = tk.StringVar(value=fmt(inv["service_date"]) if inv and inv["service_date"] else fmt(today()))
        self.pd_ = tk.StringVar(value=str(inv["pay_days"] or "") if inv else ""); self.pm = tk.StringVar(value=(inv["pay_method"] if inv else "") or PAY_METHODS[0])
        self.po = tk.StringVar(value=inv["po_number"] if inv else ""); self.nt = tk.StringVar(value=inv["notes"] if inv else "")
        if self.kind in ("facture", "avoir"):
            ttk.Label(top, text="Date de la prestation (JJ/MM/AAAA)").grid(row=2, column=0, sticky="w", pady=3); DateField(top,self.sd).grid(row=2, column=1, sticky="w", padx=6)
            ttk.Label(top, text="Délai de paiement (jours)").grid(row=2, column=2, sticky="e"); ttk.Entry(top, textvariable=self.pd_, width=6).grid(row=2, column=3, sticky="w", padx=6)
            ttk.Label(top, text="Mode de règlement").grid(row=3, column=0, sticky="w", pady=3); ttk.Combobox(top, textvariable=self.pm, values=PAY_METHODS, width=24).grid(row=3, column=1, sticky="w", padx=6)
        ttk.Label(top, text="N° de bon de commande").grid(row=3, column=2, sticky="e"); ttk.Entry(top, textvariable=self.po, width=18).grid(row=3, column=3, sticky="w", padx=6)
        ttk.Label(top, text="Remarques (imprimées)").grid(row=4, column=0, sticky="w", pady=3); ttk.Entry(top, textvariable=self.nt, width=36).grid(row=4, column=1, columnspan=4, sticky="ew", padx=6)
        self.load_customers(inv["customer_id"] if inv else preset.get("customer_id")); self.load_vehicles(inv["vehicle_id"] if inv else preset.get("vehicle_id"))
        if not inv and preset.get("km"): self.km.set(str(preset["km"]))
        bar = ttk.Frame(self); bar.pack(fill="x", padx=10)
        buttons(bar, [("Ajouter une ligne", self.add_line), ("Ajouter un forfait", self.add_package), ("Modifier la ligne", self.edit_line), ("Supprimer la ligne", self.del_line), ("▲ Monter", lambda: self.move_line(-1)), ("▼ Descendre", lambda: self.move_line(1))])
        fr, self.tv = make_tree(self, [("kind", "Type", 90), ("ref", "Réf.", 90), ("label", "Désignation", 330), ("qty", "Qté", 60), ("unit", "Unité", 70), ("pu", "PU HT", 90), ("vat", "TVA %", 60), ("ht", "Total HT", 100)])
        fr.pack(fill="both", expand=True, padx=10, pady=6); self.tv.bind("<Double-1>", lambda e: self.edit_line())
        self.tot = ttk.Label(self, font=("Segoe UI", 11, "bold")); self.tot.pack(anchor="e", padx=14)
        if self.fr: ttk.Label(self, text="Franchise en base : aucune TVA n’est facturée (mention art. 293 B du CGI).", foreground="#667085").pack(anchor="e", padx=14)
        end = ttk.Frame(self); end.pack(side="bottom",fill="x",pady=8,padx=10,before=top)
        ttk.Button(end, text="Annuler", command=self.destroy).pack(side="right", padx=6); ttk.Button(end,text="Enregistrer" if self.kind in ("devis","or") else "Enregistrer le brouillon",style="Accent.TButton",command=self.save).pack(side="right",padx=6)
        self.draw(); self.grab_set(); self.wait_window()

    def load_customers(self, select=None):
        self.cmap = {}
        for c in con.execute("select * from customers order by name collate nocase"):
            lab = f"{c['name']} — {c['city']}"
            if lab in self.cmap: lab += f" (#{c['id']})"
            self.cmap[lab] = c["id"]
        self.cb["values"] = list(self.cmap)
        for lab, i in self.cmap.items():
            if i == select: self.cv.set(lab)

    def load_vehicles(self, select=None):
        """Les véhicules proposés sont ceux du client choisi (tous si aucun client)."""
        cid = self.cmap.get(self.cv.get()); self.vmap = {"": None}
        q = "select * from cust_vehicles where active=1" + (" and owner_id=?" if cid else "") + " order by plate"
        for v in con.execute(q, (cid,) if cid else ()):
            self.vmap[f"{v['plate']}{' (parc ' + v['park_no'] + ')' if v['park_no'] else ''} — {v['brand']} {v['model']}".strip()] = v["id"]
        self.vb["values"] = list(self.vmap)
        self.vv.set(next((lab for lab, i in self.vmap.items() if i == select and i), ""))

    def vehicle_picked(self):
        vid = self.vmap.get(self.vv.get())
        if vid and not self.km.get().strip():
            self.km.set(str(con.execute("select km from cust_vehicles where id=?", (vid,)).fetchone()[0] or ""))

    def new_customer(self):
        cid = self.app.customer_form(None)
        if cid: self.load_customers(cid); self.load_vehicles()
        self.grab_set()

    def new_vehicle(self):
        vid = self.app.vehicle_form(None, self.cmap.get(self.cv.get()))
        if vid:
            v = con.execute("select owner_id from cust_vehicles where id=?", (vid,)).fetchone()
            if v and v["owner_id"] and self.cmap.get(self.cv.get())!=v["owner_id"]:self.load_customers(v["owner_id"])
            self.load_vehicles(vid); self.vehicle_picked()
        self.grab_set()

    KIND_LBL = {"piece": "Pièce", "mo": "M.O.", "prestation": "Prestation", "texte": "Texte"}

    def draw(self):
        self.tv.delete(*self.tv.get_children()); t = calc(self.lines, self.fr)
        for i, (l, ht) in enumerate(zip(self.lines, t["lines"])):
            if l["kind"] == "texte": self.tv.insert("", "end", iid=str(i), values=("Texte", "", l["label"], "", "", "", "", "")); continue
            self.tv.insert("", "end", iid=str(i), values=(self.KIND_LBL.get(l["kind"], "Prestation"), l["ref"], l["label"], qfmt(l["qty"]), l["unit"], eur(l["price_cents"]),
                                                          "0" if self.fr else qfmt(l["vat"]), eur(ht)))
        self.tot.config(text=f"Total HT {eur(t['ht'])}   •   TVA {eur(t['tva'])}   •   Total TTC {eur(t['ttc'])}")

    def line_form(self, l=None):
        parts = {r["ref"]: r for r in con.execute("select * from parts order by ref")}
        labor = entity_map("labor"); rates = rates_get(con)
        rate_lbl = {k: f"{k} – {v['label']} ({eur(v['cents'])}/h)" for k, v in rates.items()}
        units = list(dict.fromkeys(lists_all(con)["unit"] + ["h", "heure", "forfait", "jour"]))
        price_txt = lambda cents: f"{cents / 100:.2f}".replace(".", ",")

        def check(d):
            if d["kind"] == "Texte libre": return None if d["label"] else "Saisissez le texte à imprimer."
            if not d["label"] and d["ref"] not in parts: return "La désignation est obligatoire (ou choisissez une référence du stock)."
            try:
                if dec(d["qty"], "Quantité") == 0: return "La quantité ne peut pas être nulle."
                dec(d["price"], "Prix")
            except ValueError as e: return str(e)

        def fill(key, vs):
            """Pièce du stock, opération de main d'œuvre ou taux choisis : désignation, unité, quantité et prix sont remplis aussitôt."""
            if key == "ref":
                raw=vs["ref"].get().split(" — ")[0].strip()
                p=con.execute("select * from parts where ref=?",(raw,)).fetchone()
                if p:parts[p["ref"]]=p
                if p:
                    vs["ref"].set(p["ref"]); vs["label"].set(p["name"]); vs["kind"].set("Pièce"); vs["sup"].set(p["sup"] or "")
                    if p["unit"]: vs["unit"].set(p["unit"])
                    if p["sale_cents"]: vs["price"].set(price_txt(p["sale_cents"]))
            elif key == "mo":
                r = con.execute("select * from labor where id=?",(labor.get(vs["mo"].get()),)).fetchone()
                if r:
                    vs["label"].set(r["label"]); vs["kind"].set("Main d’œuvre"); vs["unit"].set("h"); vs["qty"].set(qfmt(r["hours"])); vs["rate"].set(rate_lbl[r["rate_code"]])
                    vs["price"].set(price_txt(labor_rate(con,r,rates)))
            elif key == "rate":
                code = vs["rate"].get()[:2]
                if code in rates: vs["kind"].set("Main d’œuvre"); vs["price"].set(price_txt(rates[code]["cents"]))
            elif key == "kind" and vs["kind"].get() == "Main d’œuvre":
                if not vs["price"].get().strip():
                    vs["price"].set(price_txt(rates[vs["rate"].get()[:2]]["cents"] if vs["rate"].get()[:2] in rates else rates["T1"]["cents"]))
                if not vs["unit"].get().strip(): vs["unit"].set("h")
        cur_kind = {"piece": "Pièce", "mo": "Main d’œuvre", "texte": "Texte libre"}.get(l["kind"], "Prestation") if l else "Pièce"
        cur_rate = rate_lbl[l["ref"]] if l and l["kind"] == "mo" and l["ref"] in rate_lbl else rate_lbl["T1"]
        d = ask(self, "Ligne du document", [
            ("kind", "Type", cur_kind, "choice", ["Pièce", "Main d’œuvre", "Prestation", "Texte libre"]),
            ("ref", "Réf. stock (pièces)", l["ref"] if l and l["kind"] == "piece" else "", "combo", [""] + [f"{r['ref']} — {r['name']}" for r in parts.values()]),
            ("mo", "Opération du catalogue (M.O.)", "", "entity", labor, "labor"), ("rate", "Taux horaire (M.O.)", cur_rate, "choice", list(rate_lbl.values())),
            ("label", "Désignation / texte *", l["label"] if l else ""), ("sup", "Fournisseur (pièces)", l.get("sup", "") if l else "", "list", "supplier"), ("qty", "Quantité *", qfmt(l["qty"]) if l else "1"), ("unit", "Unité", l["unit"] if l else "", "combo", units),
            ("price", "Prix unitaire HT (€) *", price_txt(l["price_cents"]) if l else ""),
            ("vat", "TVA (%)", qfmt(l["vat"]) if l else qfmt(self.co.get("default_vat") or "20"), "combo", [qfmt(v) for v in VAT_RATES])], check, on_change=fill)
        if not d: return None
        if d["kind"] == "Texte libre": return {"kind": "texte", "ref": "", "label": d["label"], "sup": "", "qty": "0", "unit": "", "price_cents": 0, "vat": "0"}
        kind = {"Pièce": "piece", "Main d’œuvre": "mo"}.get(d["kind"], "prestation"); label = d["label"] or (parts[d["ref"]]["name"] if d["ref"] in parts else "")
        ref = d["ref"] if kind == "piece" else d["rate"][:2] if kind == "mo" else ""
        return {"kind": kind, "ref": ref, "label": label, "sup": d["sup"] if kind == "piece" else "", "qty": format(dec(d["qty"]).normalize(), "f"), "unit": d["unit"],
                "price_cents": to_cents(dec(d["price"])), "vat": format(dec(d["vat"]).normalize(), "f")}

    def add_package(self):
        from atelier_data import package_lines
        options=entity_map("package")
        d=ask(self,"Ajouter un forfait",[("name","Forfait",next((k for k in options if k),""),"entity",options,"package")],lambda d:None if options.get(d["name"]) else "Choisissez ou créez un forfait.")
        if not d: return
        lines=package_lines(con,options[d["name"]])
        if not lines: return messagebox.showinfo("Forfait","Ce forfait ne contient aucune ligne.",parent=self)
        self.lines.extend(lines); self.draw()

    def package_form(self):
        from atelier_data import package_create_full
        prev=self.grab_current(); w=tk.Toplevel(self);w.title("Nouveau forfait");w.transient(self)
        name=tk.StringVar();desc=tk.StringVar();lines=[];result=[]
        head=ttk.Frame(w,padding=10);head.pack(fill="x")
        ttk.Label(head,text="Nom du forfait *").grid(row=0,column=0,sticky="w")
        ttk.Entry(head,textvariable=name,width=45).grid(row=0,column=1,sticky="ew",pady=4)
        ttk.Label(head,text="Description").grid(row=1,column=0,sticky="w")
        ttk.Entry(head,textvariable=desc,width=45).grid(row=1,column=1,sticky="ew",pady=4);head.columnconfigure(1,weight=1)
        footer=ttk.Frame(w,padding=10);footer.pack(side="bottom",fill="x")
        actions=ttk.Frame(w);actions.pack(fill="x",padx=10)
        f,tv=make_tree(w,[("type","Type",92),("label","Désignation",250),("qty","Qté / h",80),("price","PU HT",90)],height=6);f.pack(fill="both",expand=True,padx=10,pady=4)
        def draw():
            tv.delete(*tv.get_children())
            for i,l in enumerate(lines):tv.insert("","end",iid=str(i),values=(self.KIND_LBL[l["kind"]],l["label"],l["qty"],eur(l["price_cents"])))
        def line(edit=False):
            sel=tv.selection()
            if edit and not sel:return
            idx=int(sel[0]) if edit else None
            l=self.line_form(lines[idx] if edit else None)
            if l:
                if edit:lines[idx]=l
                else:lines.append(l)
                draw()
        def delete():
            if tv.selection():lines.pop(int(tv.selection()[0]));draw()
        def close():w.destroy();restore_grab(prev)
        def save():
            try:result.append(package_create_full(con,name.get(),desc.get(),lines))
            except (ValueError,sqlite3.Error) as e:return messagebox.showerror("Forfait",str(e),parent=w)
            close()
        for label,fn in [("Ajouter une ligne",line),("Modifier",lambda:line(True)),("Supprimer",delete)]:ttk.Button(actions,text=label,command=fn).pack(side="left",padx=3)
        ttk.Button(footer,text="Annuler",command=close).pack(side="right")
        ttk.Button(footer,text="Valider le forfait",style="Accent.TButton",command=save).pack(side="right",padx=5)
        w.protocol("WM_DELETE_WINDOW",close);fit_window(w,700,460);w.grab_set();w.wait_window()
        return result[0] if result else None

    def add_line(self):
        l = self.line_form()
        if l: self.lines.append(l); self.draw()

    def sel_i(self):
        s = self.tv.selection()
        if not s: messagebox.showinfo("Ligne", "Sélectionnez d’abord une ligne.", parent=self); return None
        return int(s[0])

    def edit_line(self):
        i = self.sel_i()
        if i is None: return
        l = self.line_form(self.lines[i])
        if l: self.lines[i] = l; self.draw()

    def move_line(self, delta):
        i = self.sel_i()
        if i is None or not 0 <= i + delta < len(self.lines): return
        self.lines[i], self.lines[i + delta] = self.lines[i + delta], self.lines[i]; self.draw(); self.tv.selection_set(str(i + delta))

    def del_line(self):
        i = self.sel_i()
        if i is not None: del self.lines[i]; self.draw()

    def save(self):
        d = dict(kind=self.kind, customer_id=self.cmap.get(self.cv.get()), vehicle_id=self.vmap.get(self.vv.get()), km=self.km.get() or 0, service_date=self.sd.get() if self.kind in ("facture", "avoir") else "",
                 pay_days=self.pd_.get() or 0, pay_method=self.pm.get() if self.kind in ("facture", "avoir") else "", po_number=self.po.get(), notes=self.nt.get())
        try: self.iid = invoice_save(con, self.iid, d, self.lines)
        except (ValueError, sqlite3.IntegrityError) as e: return messagebox.showerror(DOC_TITLE[self.kind], str(e), parent=self)
        self.saved = True; self.destroy()


InvoiceEditor = DocEditor  # compatibilité avec l'ancien onglet « Facturation »


# ---------- application ----------
class App(tk.Tk):
    def __init__(self, minimized=False):
        super().__init__(); self.base_title = f"{TITLE}  –  base : {DB}"; self.title(self.base_title + ftp_suffix()); self.geometry("1280x760")
        try: self.iconbitmap(default=res(ICON))  # icône de la fenêtre, de la barre des tâches et de toutes les boîtes de dialogue
        except Exception: pass
        head = ttk.Frame(self); head.pack(fill="x", padx=12, pady=8)
        self.logos = [load_logo("logo1"), load_logo("logo2")]  # garder une référence, sinon Tkinter les efface
        if self.logos[0]: ttk.Label(head, image=self.logos[0]).pack(side="left", padx=(0, 18))
        if self.logos[1]: ttk.Label(head, image=self.logos[1]).pack(side="right", padx=(18, 0))
        mid = ttk.Frame(head); mid.pack(side="left")
        ttk.Label(mid, text=TITLE, font=("Segoe UI", 16, "bold")).pack(anchor="w")
        self.kpi = ttk.Label(mid, font=("Segoe UI", 11)); self.kpi.pack(anchor="w")
        ttk.Label(mid, text="Base de données gérée par Jimmy", foreground="#667085").pack(anchor="w")
        self.nb = ttk.Notebook(self); self.nb.pack(fill="both", expand=True, padx=8, pady=4)
        self.sort_col = "ref"
        self.build_stock(); self.build_fleet(); self.build_tools(); self.build_billing(); self.build_hist(); self.build_lists(); self.build_settings()
        self.refresh()
        self.dv = con.execute("pragma data_version").fetchone()[0]
        self.after(2000, self.poll)
        self.protocol("WM_DELETE_WINDOW", self.quit_app)
        if FTP_STATE["msg"]: self.after(800, lambda: messagebox.showwarning("Serveur FTP", FTP_STATE["msg"], parent=self))
        if minimized: self.iconify()  # lancement automatique avec Windows : on démarre réduit

    def report_callback_exception(self, exc, val, tb):
        messagebox.showerror("Erreur", str(val) or exc.__name__, parent=self)

    def quit_app(self):
        server_stop(); self.destroy()

    def poll(self):
        """Rafraîchit l'écran quand le smartphone (ou un autre programme) a modifié la base."""
        try:
            dv = con.execute("pragma data_version").fetchone()[0]
            if (FTP_ON and ftp_poll(con)) or dv != self.dv: self.dv = con.execute("pragma data_version").fetchone()[0]; self.refresh()
            if FTP_ON: self.title(self.base_title + ftp_suffix())
        except Exception: pass
        self.after(2000, self.poll)

    def sel(self, tv):
        s = tv.selection(); return s[0] if s else None

    def run(self, fn, *a):
        """Appelle une règle métier et affiche l'erreur éventuelle."""
        try: fn(con, *a)
        except (ValueError, sqlite3.IntegrityError) as e:
            con.rollback(); messagebox.showerror("Erreur", str(e), parent=self); return False
        self.refresh(); return True

    def refresh(self):
        s = summary(con); unpaid = con.execute("select count(*) from invoices where kind='facture' and status='issued'").fetchone()[0]
        self.kpi.config(text=f"{s['refs']} références  •  {s['pieces']} pièces en stock  •  {s['low']} à réapprovisionner  •  "
                             f"{s['maint']} entretiens à prévoir  •  {s['tools']} contrôles d’outils à prévoir  •  {unpaid} facture(s) à encaisser")
        self.refresh_stock(); self.refresh_fleet(); self.refresh_tools(); self.refresh_billing(); self.refresh_hist(); self.refresh_lists()

    # ----- Stock -----
    def build_stock(self):
        f = ttk.Frame(self.nb); self.nb.add(f, text="  Stock  ")
        top = ttk.Frame(f); top.pack(fill="x", pady=(6, 2))
        self.q = tk.StringVar(); self.q.trace_add("write", lambda *a: self.refresh_stock())
        ttk.Label(top, text="Rechercher :").pack(side="left", padx=4); ttk.Entry(top, textvariable=self.q, width=28).pack(side="left", padx=4)
        ttk.Label(top, text="Trier par :").pack(side="left", padx=(18, 4))
        self.sort_lbl = tk.StringVar(value="Référence")
        cb = ttk.Combobox(top, textvariable=self.sort_lbl, values=list(SORTS), state="readonly", width=14); cb.pack(side="left")
        cb.bind("<<ComboboxSelected>>", lambda e: (setattr(self, "sort_col", SORTS[self.sort_lbl.get()]), self.refresh_stock()))
        self.sort_desc = tk.BooleanVar(value=False)
        ttk.Checkbutton(top, text="Ordre décroissant", variable=self.sort_desc, command=self.refresh_stock).pack(side="left", padx=10)
        ttk.Label(top, text="(un clic sur un titre de colonne trie aussi)", foreground="#667085").pack(side="left")
        bar = ttk.Frame(f); bar.pack(fill="x", pady=(0, 6))
        buttons(bar, [("Nouvelle référence", self.nouvelle_ref), ("Entrée de stock (BL)", self.entree), ("Sortie de stock", self.sortie),
                      ("Modifier la référence", self.edit_part), ("Supprimer la pièce", self.del_part),
                      ("Exporter en Excel", lambda: save_xlsx(self, f"stock_{today()}.xlsx", [("Stock", rows_stock())]))])
        fr, self.tv_stock = make_tree(f, STOCK_COLS, on_sort=self.header_sort)
        fr.pack(fill="both", expand=True)

    def header_sort(self, col):
        if col not in SORTABLE: return
        if col == self.sort_col: self.sort_desc.set(not self.sort_desc.get())
        else: self.sort_col = col; self.sort_desc.set(False)
        if col in SORT_NAMES: self.sort_lbl.set(SORT_NAMES[col])
        self.refresh_stock()

    def refresh_stock(self):
        sel = self.sel(self.tv_stock); tv = self.tv_stock; tv.delete(*tv.get_children()); q = self.q.get().lower()
        col, d = self.sort_col, "desc" if self.sort_desc.get() else "asc"
        for k, t, w in STOCK_COLS: tv.heading(k, text=t + ((" ▼" if d == "desc" else " ▲") if k == col else ""))
        order = f"{col} {d}, ref collate nocase" if col in ("qty", "min") else f"({col} is null or {col}=''), {col} collate nocase {d}, ref collate nocase"
        for p in con.execute(f"select * from parts order by {order}"):  # col vient d'une liste fixe : pas d'injection possible
            if q in f"{p['ref']} {p['name']} {p['family']} {p['loc']} {p['sup']} {p['unit']}".lower():
                tv.insert("", "end", iid=p["ref"], values=(p["ref"], p["name"], p["family"], p["loc"], p["sup"], p["qty"], p["unit"], p["min"], etat_stock(p)),
                          tags=("ko" if p["qty"] <= 0 else "wa" if p["qty"] <= p["min"] else "ok",))
        if sel and tv.exists(sel): tv.selection_set(sel)

    def nouvelle_ref(self):
        def check(d):
            if not d["ref"] or not d["name"]: return "La référence et la désignation sont obligatoires."
            if con.execute("select 1 from parts where ref=?", (d["ref"],)).fetchone(): return "Cette référence existe déjà."
            if num(d["qty"], None) is None or num(d["qty"]) < 0: return "Quantité invalide."
            if num(d["min"], None) is None: return "Seuil invalide."
            if not parse_date(d["date"]): return "Date invalide (JJ/MM/AAAA)."
        units = lists_all(con)["unit"]
        d = ask(self, "Nouvelle référence", [
            ("ref", "Référence *", ""), ("name", "Désignation *", ""), ("family", "Famille", "", "list", "family"), ("loc", "Emplacement", "", "list", "location"),
            ("unit", "Unité", "pièces" if "pièces" in units else "", "list", "unit"), ("sup", "Fournisseur", "", "list", "supplier"), ("min", "Seuil d’alerte", 0),
            ("qty", "Quantité reçue (0 = aucune)", 0), ("bl", "N° de BL (laisser vide = entrée sans BL)", ""), ("date", "Date de réception (JJ/MM/AAAA)", fmt(today()))], check)
        if d: self.run(part_create, {**d, "date": parse_date(d["date"])})

    def entree(self):
        parts = con.execute("select * from parts order by ref").fetchall()
        if not parts: return messagebox.showinfo("Entrée", "Aucune référence : créez-en une avec « Nouvelle référence ».", parent=self)
        s = self.sel(self.tv_stock); cur = next((part_label(p) for p in parts if p["ref"] == s), "")

        def check(d):
            if not con.execute("select 1 from parts where ref=?", (d["part"].split(" — ")[0],)).fetchone(): return "Choisissez une pièce dans la liste."
            if not (num(d["qty"], None) or 0) > 0: return "Quantité invalide."
            if not parse_date(d["date"]): return "Date invalide (JJ/MM/AAAA)."
        d = ask(self, "Entrée de stock", [
            ("part", "Pièce *", cur, "combo", [part_label(p) for p in parts]), ("qty", "Quantité reçue *", ""),
            ("bl", "N° de BL (laisser vide = sans BL)", ""), ("date", "Date (JJ/MM/AAAA)", fmt(today())), ("sup", "Fournisseur", "", "list", "supplier")], check)
        if d: self.run(stock_in, d["part"].split(" — ")[0], num(d["qty"]), d["bl"], parse_date(d["date"]), d["sup"])

    def sortie(self):
        parts = con.execute("select * from parts order by ref").fetchall()
        if not parts: return messagebox.showinfo("Sortie", "Aucune pièce en stock.", parent=self)
        s = self.sel(self.tv_stock); cur = next((part_label(p) for p in parts if p["ref"] == s), "")

        def check(d):
            p = con.execute("select * from parts where ref=?", (d["part"].split(" — ")[0],)).fetchone()
            if not p: return "Choisissez une pièce dans la liste."
            q = num(d["qty"], None)
            if not q or q <= 0: return "Quantité invalide."
            if q > p["qty"]: return f"Stock insuffisant : il reste {p['qty']} × {p['ref']}."
            if not d["plate"] and not d["note"]: return "Indiquez une immatriculation ou un motif."
            if not parse_date(d["date"]): return "Date invalide (JJ/MM/AAAA)."
        d = ask(self, "Sortie de stock", [
            ("part", "Pièce *", cur, "combo", [part_label(p) for p in parts]), ("qty", "Quantité sortie *", ""),
            ("plate", "Immatriculation", "", "combo", [r[0] for r in con.execute("select plate from cust_vehicles where active=1 order by plate")]),
            ("note", "Motif", ""), ("date", "Date (JJ/MM/AAAA)", fmt(today()))], check)
        if d: self.run(stock_out, d["part"].split(" — ")[0], num(d["qty"]), d["plate"], d["note"], parse_date(d["date"]))

    def edit_part(self):
        s = self.sel(self.tv_stock)
        if not s: return messagebox.showinfo("Stock", "Sélectionnez d’abord une pièce.", parent=self)
        p = con.execute("select * from parts where ref=?", (s,)).fetchone()
        d = ask(self, f"Référence {s}", [
            ("name", "Désignation *", p["name"]), ("family", "Famille", p["family"], "list", "family"), ("loc", "Emplacement", p["loc"], "list", "location"),
            ("unit", "Unité", p["unit"], "list", "unit"), ("sup", "Fournisseur", p["sup"], "list", "supplier"), ("min", "Seuil d’alerte", p["min"])],
            lambda d: "La désignation est obligatoire." if not d["name"] else "Seuil invalide." if num(d["min"], None) is None else None)
        if d: self.run(part_update, s, d)

    def del_part(self):
        s = self.sel(self.tv_stock)
        if s and messagebox.askyesno("Supprimer", f"Supprimer {s} du stock ?\nL’historique est conservé.", parent=self):
            con.execute("delete from parts where ref=?", (s,)); con.commit(); self.refresh()

    # ----- Parc -----
    def build_fleet(self):
        f = ttk.Frame(self.nb); self.nb.add(f, text="  Parc poids lourds  ")
        top = ttk.Frame(f); top.pack(fill="x", pady=6)
        buttons(top, [("Ajouter un véhicule", self.add_veh), ("Modifier le véhicule", self.edit_veh), ("Archiver le véhicule", self.del_veh)])
        ttk.Button(top, text="Exporter en Excel", command=lambda: save_xlsx(self,f"entretiens_{today()}.xlsx",list(zip(["Synthèse","Détail"],rows_fleet())))).pack(side="right",padx=3)
        top = ttk.Frame(f); top.pack(fill="x",pady=3)
        buttons(top, [("Ajouter un entretien", self.add_task), ("Modifier l’entretien", self.edit_task), ("Fait aujourd’hui", self.done_task),
                      ("Supprimer l’entretien", self.del_task)])
        pw = ttk.PanedWindow(f, orient="horizontal"); pw.pack(fill="both", expand=True)
        fl, self.tv_veh = make_tree(pw, [("plate", "Immat.", 100), ("model", "Modèle", 130), ("driver", "Chauffeur", 110), ("km", "Km", 80), ("al", "Alertes", 60)])
        fr, self.tv_task = make_tree(pw, [("label", "Entretien", 180), ("every", "Tous les…", 130), ("warn", "Préavis", 120), ("last", "Dernier", 150),
                                          ("next", "Prochain", 150), ("etat", "État", 190)])
        pw.add(fl, weight=2); pw.add(fr, weight=5)
        self.tv_veh.bind("<<TreeviewSelect>>", lambda e: self.refresh_tasks())
        ttk.Label(f, text="À prévoir (tous les véhicules)", font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(8, 2))
        fa, self.tv_al = make_tree(f, [("plate", "Immat.", 100), ("driver", "Chauffeur", 130), ("label", "Entretien", 240), ("due", "Échéance", 300)], height=6)
        fa.pack(fill="x")

    def refresh_fleet(self):
        sel = self.sel(self.tv_veh); tv = self.tv_veh; tv.delete(*tv.get_children()); self.tv_al.delete(*self.tv_al.get_children()); alerts = []
        for v, ts in fleet():
            lv = max([t[3] for t in ts], default=0); n = sum(1 for t in ts if t[3] > 0)
            tv.insert("", "end", iid=str(v["id"]), values=(v["plate"], v["model"], v["driver"], kfmt(v["km"]), n or ""), tags=(TAGS[lv],))
            alerts += [(t[3], v, t[0], t[1], t[2]) for t in ts if t[3] > 0]
        for lvl, v, t, kl, dd in sorted(alerts, key=lambda a: -a[0]):
            self.tv_al.insert("", "end", values=(v["plate"], v["driver"], t["label"], f"{ETAT[lvl]} : {due_text(kl, dd)}"), tags=(TAGS[lvl],))
        if sel and tv.exists(sel): tv.selection_set(sel)
        self.refresh_tasks()

    def refresh_tasks(self):
        sel = self.sel(self.tv_task); tv = self.tv_task; tv.delete(*tv.get_children()); vid = self.sel(self.tv_veh)
        if not vid: return
        v = con.execute("select * from cust_vehicles where id=?", (vid,)).fetchone()
        for t in con.execute("select * from tasks where vehicle_id=? order by id", (vid,)):
            kl, dd, lvl = chk(v, t)
            tv.insert("", "end", iid=str(t["id"]), tags=(TAGS[lvl],), values=(
                t["label"], " / ".join(x for x in [f"{kfmt(t['every_km'])} km" if t["every_km"] else "", f"{t['every_months']} mois" if t["every_months"] else ""] if x) or "—",
                f"{kfmt(t['warn_km'] + v['extra_km'])} km / {t['warn_days'] + v['extra_days']} j", f"{kfmt(t['last_km'])} km · {fmt(t['last_date'])}",
                next_text(t), f"{ETAT[lvl]} — {due_text(kl, dd)}" if due_text(kl, dd) else ETAT[lvl]))
        if sel and tv.exists(sel): tv.selection_set(sel)

    def veh(self):
        s = self.sel(self.tv_veh)
        if not s: messagebox.showinfo("Parc", "Sélectionnez d’abord un véhicule.", parent=self); return None
        return con.execute("select * from cust_vehicles where id=?", (s,)).fetchone()

    def add_veh(self):
        def check(d):
            if not d["plate"]: return "L’immatriculation est obligatoire."
            if con.execute("select 1 from vehicles where plate=?", (d["plate"].upper(),)).fetchone(): return "Cette immatriculation existe déjà."
            if num(d["km"], None) is None: return "Kilométrage invalide."
        d = ask(self, "Nouveau véhicule", [("plate", "Immatriculation *", ""), ("model", "Marque / modèle", ""), ("driver", "Chauffeur", ""), ("km", "Kilométrage actuel *", "")], check)
        if not d: return
        cur = con.execute("insert into vehicles(plate,model,driver,km) values(?,?,?,?)", (d["plate"].upper(), d["model"], d["driver"], num(d["km"])))
        for l, ek, em in DEF:
            con.execute("insert into tasks(vehicle_id,label,every_km,every_months,last_km,last_date) values(?,?,?,?,?,?)", (cur.lastrowid, l, ek, em, num(d["km"]), today()))
        con.commit(); self.refresh()

    def edit_veh(self):
        v = self.veh()
        if not v: return
        d = ask(self, f"Véhicule {v['plate']}", [("model", "Marque / modèle", v["model"]), ("driver", "Chauffeur", v["driver"]), ("km", "Kilométrage actuel", v["km"]),
                ("extra_km", "Préavis en plus (km)", v["extra_km"]), ("extra_days", "Préavis en plus (jours)", v["extra_days"])],
                lambda d: "Les valeurs numériques doivent être des nombres entiers." if None in (num(d["km"], None), num(d["extra_km"], None), num(d["extra_days"], None)) else None)
        if d:
            con.execute("update cust_vehicles set model=?, driver=?, km=?, extra_km=?, extra_days=? where id=?",
                        (d["model"], d["driver"], num(d["km"]), num(d["extra_km"]), num(d["extra_days"]), v["id"])); directory.sync_drivers(con); con.commit(); self.refresh()

    def del_veh(self):
        v = self.veh()
        if v and messagebox.askyesno("Supprimer", f"Supprimer {v['plate']} et tous ses entretiens ?", parent=self):
            con.execute("delete from vehicles where id=?", (v["id"],)); con.commit(); self.refresh()

    def task_fields(self, t=None, v=None):
        return [("label", "Entretien *", t["label"] if t else ""), ("every_km", "Tous les … km (0 = ignoré)", t["every_km"] if t else 0),
                ("every_months", "Tous les … mois (0 = ignoré)", t["every_months"] if t else 12), ("warn_km", "Prévenir … km avant", t["warn_km"] if t else 2000),
                ("warn_days", "Prévenir … jours avant", t["warn_days"] if t else 30), ("last_km", "Dernier entretien à (km)", t["last_km"] if t else v["km"]),
                ("last_date", "Dernier entretien le (JJ/MM/AAAA)", fmt(t["last_date"]) if t else fmt(today()))]

    @staticmethod
    def task_check(d):
        if not d["label"]: return "Le nom de l’entretien est obligatoire."
        if None in [num(d[k], None) for k in ("every_km", "every_months", "warn_km", "warn_days", "last_km")]: return "Les valeurs numériques doivent être des nombres entiers."
        if not num(d["every_km"]) and not num(d["every_months"]): return "Indiquez une périodicité en km et/ou en mois."
        if not parse_date(d["last_date"]): return "Date invalide (JJ/MM/AAAA)."

    def add_task(self):
        v = self.veh()
        if not v: return
        d = ask(self, "Nouvel entretien", self.task_fields(v=v) + [("all", "Ajouter à tous les véhicules", False, "check")], self.task_check)
        if not d: return
        targets = con.execute("select * from cust_vehicles where active=1").fetchall() if d["all"] else [v]
        for x in targets:
            if con.execute("select 1 from tasks where vehicle_id=? and label=?", (x["id"], d["label"])).fetchone(): continue
            lk = num(d["last_km"]) if x["id"] == v["id"] else x["km"]
            con.execute("insert into tasks(vehicle_id,label,every_km,every_months,warn_km,warn_days,last_km,last_date) values(?,?,?,?,?,?,?,?)",
                        (x["id"], d["label"], num(d["every_km"]), num(d["every_months"]), num(d["warn_km"]), num(d["warn_days"]), lk, parse_date(d["last_date"])))
        con.commit(); self.refresh()

    def task(self):
        s = self.sel(self.tv_task)
        if not s: messagebox.showinfo("Parc", "Sélectionnez d’abord un entretien.", parent=self); return None
        return con.execute("select * from tasks where id=?", (s,)).fetchone()

    def edit_task(self):
        t = self.task()
        if not t: return
        d = ask(self, "Modifier l’entretien", self.task_fields(t), self.task_check)
        if d:
            con.execute("update tasks set label=?, every_km=?, every_months=?, warn_km=?, warn_days=?, last_km=?, last_date=? where id=?",
                        (d["label"], num(d["every_km"]), num(d["every_months"]), num(d["warn_km"]), num(d["warn_days"]), num(d["last_km"]), parse_date(d["last_date"]), t["id"]))
            con.commit(); self.refresh()

    def done_task(self):
        t = self.task()
        if not t: return
        v = con.execute("select * from cust_vehicles where id=?", (t["vehicle_id"],)).fetchone()
        if messagebox.askyesno("Entretien fait", f"« {t['label']} » effectué aujourd’hui à {kfmt(v['km'])} km ?\n(Mettez d’abord le kilométrage du véhicule à jour.)", parent=self):
            con.execute("update tasks set last_km=?, last_date=? where id=?", (v["km"], today(), t["id"])); con.commit(); self.refresh()

    def del_task(self):
        t = self.task()
        if t and messagebox.askyesno("Supprimer", f"Supprimer l’entretien « {t['label']} » ?", parent=self):
            con.execute("delete from tasks where id=?", (t["id"],)); con.commit(); self.refresh()


    # ----- Facturation -----
    def build_billing(self):
        f = ttk.Frame(self.nb); self.nb.add(f, text="  Facturation  ")
        top = ttk.Frame(f); top.pack(fill="x", pady=(6, 2))
        buttons(top, [("Mon entreprise…", self.edit_company), ("Dossier des PDF", lambda: self.open_dir(INVOICES))])
        ttk.Label(top, text="  Les factures émises ne sont jamais modifiables ni supprimables : on les corrige par un avoir.", foreground="#667085").pack(side="left", padx=8)
        sub = ttk.Notebook(f); sub.pack(fill="both", expand=True, pady=4)
        fi = ttk.Frame(sub); sub.add(fi, text="  Factures et avoirs  "); fc = ttk.Frame(sub); sub.add(fc, text="  Clients  ")
        row = ttk.Frame(fi); row.pack(fill="x", pady=(6, 2))
        self.qi = tk.StringVar(); self.qi.trace_add("write", lambda *a: self.refresh_billing())
        ttk.Label(row, text="Rechercher :").pack(side="left", padx=4); ttk.Entry(row, textvariable=self.qi, width=22).pack(side="left", padx=4)
        ttk.Label(row, text="Afficher :").pack(side="left", padx=(14, 4))
        self.fi = tk.StringVar(value="Tout"); cb = ttk.Combobox(row, textvariable=self.fi, values=["Tout", "Brouillons", "À encaisser", "En retard", "Payées"], state="readonly", width=12); cb.pack(side="left")
        cb.bind("<<ComboboxSelected>>", lambda e: self.refresh_billing())
        bar = ttk.Frame(fi); bar.pack(fill="x", pady=(0, 6))
        buttons(bar, [("Nouvelle facture", self.new_invoice), ("Modifier le brouillon", self.edit_invoice), ("Émettre (numéroter)", self.issue_invoice), ("PDF", self.open_pdf),
                      ("Marquer payée", self.pay_invoice), ("Créer un avoir", self.new_credit), ("Supprimer le brouillon", self.del_invoice),
                      ("Exporter en Excel", lambda: save_xlsx(self, f"factures_{today()}.xlsx", [("Factures", rows_invoices())]))])
        fr, self.tv_inv = make_tree(fi, [("num", "Numéro", 110), ("date", "Date", 85), ("cust", "Client", 230), ("kind", "Type", 70), ("ht", "Total HT", 95), ("tva", "TVA", 85),
                                         ("ttc", "Total TTC", 100), ("due", "Échéance", 85), ("st", "Statut", 100)])
        fr.pack(fill="both", expand=True); self.tv_inv.bind("<Double-1>", lambda e: self.open_or_edit())
        row = ttk.Frame(fc); row.pack(fill="x", pady=6)
        self.qc = tk.StringVar(); self.qc.trace_add("write", lambda *a: self.refresh_billing())
        ttk.Label(row, text="Rechercher :").pack(side="left", padx=4); ttk.Entry(row, textvariable=self.qc, width=24).pack(side="left", padx=4)
        buttons(row, [("Nouveau client", lambda: self.customer_form(None)), ("Modifier", self.edit_customer), ("Supprimer", self.del_customer)])
        fr, self.tv_cust = make_tree(fc, [("name", "Nom", 240), ("type", "Type", 90), ("siren", "SIREN", 100), ("city", "Ville", 150), ("email", "E-mail", 200), ("phone", "Téléphone", 110)])
        fr.pack(fill="both", expand=True); self.tv_cust.bind("<Double-1>", lambda e: self.edit_customer())

    def open_dir(self, p):
        os.makedirs(p, exist_ok=True)
        try: open_file(p)
        except Exception as e: messagebox.showerror("Dossier", str(e), parent=self)

    def refresh_billing(self):
        tv = self.tv_inv; sel = self.sel(tv); tv.delete(*tv.get_children()); q = self.qi.get().lower(); flt = self.fi.get(); td = today()
        for i in con.execute("select * from invoices where kind in ('facture','avoir') order by case when number is null then 0 else 1 end, coalesce(issue_date, created) desc, id desc"):
            cu = json.loads(i["customer_json"]) if i["customer_json"] else (dict(con.execute("select * from customers where id=?", (i["customer_id"],)).fetchone() or {}))
            late = i["status"] == "issued" and i["kind"] == "facture" and i["due_date"] and i["due_date"] < td
            st = "En retard" if late else INV_STATUS[i["status"]]
            if flt == "Brouillons" and i["status"] != "draft" or flt == "À encaisser" and not (i["status"] == "issued" and i["kind"] == "facture") or flt == "En retard" and not late or flt == "Payées" and i["status"] != "paid": continue
            if q not in f"{i['number'] or ''} {cu.get('name', '')} {cu.get('siren', '')}".lower(): continue
            tag = "ko" if late else "wa" if i["status"] == "issued" and i["kind"] == "facture" and i["due_date"] and i["due_date"] <= (date.today() + timedelta(days=7)).isoformat() else "ok" if i["status"] == "paid" else ""
            tv.insert("", "end", iid=str(i["id"]), tags=(tag,) if tag else (), values=(i["number"] or "(brouillon)", fmt(i["issue_date"] or i["created"]), cu.get("name", "—"),
                      "Avoir" if i["kind"] == "avoir" else "Facture", eur(i["total_ht"]), eur(i["total_tva"]), eur(i["total_ttc"]), fmt(i["due_date"]), st))
        if sel and tv.exists(sel): tv.selection_set(sel)
        tv = self.tv_cust; sel = self.sel(tv); tv.delete(*tv.get_children()); q = self.qc.get().lower()
        for c in con.execute("select * from customers order by name collate nocase"):
            if q in f"{c['name']} {c['siren']} {c['city']} {c['email']}".lower():
                tv.insert("", "end", iid=str(c["id"]), values=(c["name"], "Entreprise" if c["is_company"] else "Particulier", c["siren"], c["city"], c["email"], c["phone"]))
        if sel and tv.exists(sel): tv.selection_set(sel)

    def edit_company(self):
        co = company_get(con)
        def chk(d):
            if d["co_siren"] and not re.fullmatch(r"\d{9}", re.sub(r"\s", "", d["co_siren"])): return "Le SIREN doit comporter 9 chiffres."
        d1 = ask(self, "Mon entreprise (1/2) – identité", [(k, l, co[k]) for k, l, _ in COMPANY_ID], chk)
        if not d1: return
        def chk2(d):
            try: to_int(d["pay_days"], "Délai de paiement"); dec(d["default_vat"], "TVA par défaut")
            except ValueError as e: return str(e)
        d2 = ask(self, "Mon entreprise (2/2) – paiement et mentions", [(k, l, (co[k] == "1") if r else co[k], *r) for k, l, _, *r in COMPANY_PAY], chk2)
        if not d2: return
        d1["co_siren"] = re.sub(r"\s", "", d1["co_siren"])
        for k in ("co_franchise", "co_vat_debits", "pdf_supplier"): d2[k] = "1" if d2[k] else "0"
        d2["default_vat"] = d2["default_vat"].replace(",", ".")
        self.run(set_settings, {**d1, **d2})

    # clients
    def customer_form(self, cid):
        c = con.execute("select * from customers where id=?", (cid,)).fetchone() if cid else None
        g = lambda k, d="": (c[k] if c and c[k] is not None else d)
        def chk(d):
            if not d["name"] or not d["address"] or not d["zip"] or not d["city"]: return "Nom, adresse, code postal et ville sont obligatoires."
            if d["siren"] and not re.fullmatch(r"\d{9}", re.sub(r"\s", "", d["siren"])): return "Le SIREN doit comporter 9 chiffres."
            if d["pay_days"] and num(d["pay_days"], None) is None: return "Délai de paiement : nombre entier attendu."
        d = ask(self, "Client", [("name", "Nom / raison sociale *", g("name")), ("is_company", "Type", "Entreprise" if not c or c["is_company"] else "Particulier", "choice", ["Entreprise", "Particulier"]),
                                 ("siren", "SIREN (obligatoire pour une entreprise)", g("siren")), ("vat", "N° TVA intracommunautaire", g("vat")), ("address", "Adresse *", g("address")),
                                 ("zip", "Code postal *", g("zip")), ("city", "Ville *", g("city")), ("country", "Pays", g("country", "France")),
                                 ("delivery", "Adresse de livraison (si différente)", g("delivery")), ("email", "E-mail", g("email")), ("phone", "Téléphone", g("phone")),
                                 ("pay_days", "Délai de paiement (jours, vide = défaut)", g("pay_days", "")), ("notes", "Notes internes", g("notes"))], chk)
        if not d: return None
        try: new = customer_save(con, cid, d)
        except (ValueError, sqlite3.IntegrityError) as e: messagebox.showerror("Client", str(e), parent=self); return None
        self.refresh(); return new

    def edit_customer(self):
        s = self.sel(self.tv_cust)
        if s: self.customer_form(int(s))
        else: messagebox.showinfo("Clients", "Sélectionnez d’abord un client.", parent=self)

    def del_customer(self):
        s = self.sel(self.tv_cust)
        if s and messagebox.askyesno("Supprimer", "Supprimer ce client ?", parent=self): self.run(customer_delete, int(s))

    # factures
    def cur_inv(self):
        s = self.sel(self.tv_inv)
        if not s: messagebox.showinfo("Facturation", "Sélectionnez d’abord une facture.", parent=self); return None
        return con.execute("select * from invoices where id=?", (int(s),)).fetchone()

    def new_invoice(self):
        if not con.execute("select 1 from customers").fetchone(): return messagebox.showinfo("Facturation", "Créez d’abord un client (onglet « Clients »).", parent=self)
        if company_missing(company_get(con)) and messagebox.askyesno("Mon entreprise", "Les informations de votre entreprise sont incomplètes (obligatoires sur la facture).\nLes saisir maintenant ?", parent=self): self.edit_company()
        InvoiceEditor(self, None); self.refresh()

    def edit_invoice(self):
        i = self.cur_inv()
        if not i: return
        if i["status"] != "draft": return messagebox.showinfo("Facturation", "Seul un brouillon est modifiable. Pour corriger une facture émise, créez un avoir.", parent=self)
        InvoiceEditor(self, i["id"]); self.refresh()

    def open_or_edit(self):
        i = self.cur_inv()
        if i: self.edit_invoice() if i["status"] == "draft" else self.open_pdf()

    def issue_invoice(self):
        i = self.cur_inv()
        if not i: return
        if i["status"] != "draft": return messagebox.showinfo("Facturation", "Cette facture est déjà émise.", parent=self)
        ls = invoice_lines(con, i["id"]); stock = i["kind"] == "facture" and any(l["ref"] and con.execute("select 1 from parts where ref=?", (l["ref"],)).fetchone() for l in ls)
        fields = [("date", "Date d’émission (JJ/MM/AAAA)", fmt(today()))] + ([("stock", "Sortir du stock les pièces liées à une référence", True, "check")] if stock else [])
        d = ask(self, "Émettre la facture", fields + [("ok", "Je confirme : numéro définitif, plus de modification possible", False, "check")],
                lambda d: "Date invalide (JJ/MM/AAAA)." if not parse_date(d["date"]) else None if d["ok"] else "Cochez la confirmation.")
        if not d: return
        try: number = invoice_issue(con, i["id"], parse_date(d["date"]), d.get("stock", False))
        except (ValueError, sqlite3.IntegrityError) as e: return messagebox.showerror("Émission impossible", str(e), parent=self)
        self.refresh()
        try: p = invoice_pdf(con, i["id"]); messagebox.showinfo("Facturation", f"{number} émise.\nPDF archivé :\n{p}", parent=self); open_file(p)
        except Exception as e: messagebox.showwarning("Facturation", f"{number} est émise, mais le PDF n’a pas pu être créé :\n{e}\nUtilisez le bouton « PDF » pour le recréer.", parent=self)

    def open_pdf(self):
        i = self.cur_inv()
        if not i: return
        try: open_file(invoice_pdf(con, i["id"]))
        except Exception as e: messagebox.showerror("PDF", str(e), parent=self)

    def pay_invoice(self):
        i = self.cur_inv()
        if not i: return
        d = ask(self, "Paiement reçu", [("date", "Date du paiement (JJ/MM/AAAA)", fmt(today()))], lambda d: None if parse_date(d["date"]) else "Date invalide.")
        if d: self.run(invoice_paid, i["id"], parse_date(d["date"]))

    def new_credit(self):
        i = self.cur_inv()
        if i and messagebox.askyesno("Avoir", f"Créer un brouillon d’avoir annulant la facture {i['number']} ?\nVous pourrez ajuster les lignes avant de l’émettre.", parent=self):
            try: new = credit_note_create(con, i["id"])
            except (ValueError, sqlite3.IntegrityError) as e: return messagebox.showerror("Avoir", str(e), parent=self)
            self.refresh(); InvoiceEditor(self, new); self.refresh()

    def del_invoice(self):
        i = self.cur_inv()
        if i and messagebox.askyesno("Supprimer", "Supprimer ce brouillon ?", parent=self): self.run(invoice_delete, i["id"])

    # ----- Atelier -----
    def build_tools(self):
        f = ttk.Frame(self.nb); self.nb.add(f, text="  Atelier  ")
        top = ttk.Frame(f); top.pack(fill="x", pady=6)
        self.qt = tk.StringVar(); self.qt.trace_add("write", lambda *a: self.refresh_tools())
        ttk.Label(top, text="Rechercher :").pack(side="left", padx=4); ttk.Entry(top, textvariable=self.qt, width=24).pack(side="left", padx=4)
        buttons(top, [("Ajouter un outil", self.add_tool), ("Modifier l’outil", self.edit_tool), ("Supprimer l’outil", self.del_tool),
                      ("Exporter en Excel", lambda: save_xlsx(self, f"atelier_{today()}.xlsx", [("Outils", rows_tools())]))])
        fr, self.tv_tool = make_tree(f, [("ref", "Référence", 110), ("name", "Outil", 230), ("brand", "Marque", 110), ("serial", "N° de série", 110), ("buy", "Achat", 85),
                                         ("ctrl", "Dernier contrôle", 110), ("next", "Prochain contrôle", 120), ("etat", "État", 150), ("docs", "Docs", 50)], height=10)
        fr.pack(fill="both", expand=True)
        self.tv_tool.bind("<<TreeviewSelect>>", lambda e: self.refresh_docs()); self.tv_tool.bind("<Double-1>", lambda e: self.edit_tool())
        sub = ttk.Frame(f); sub.pack(fill="x", pady=(10, 4))
        ttk.Label(sub, text="Documents de l’outil sélectionné (homologation, contrôle, facture, garantie…)", font=("Segoe UI", 10, "bold")).pack(side="left", padx=(0, 14))
        buttons(sub, [("Ajouter un document…", self.add_doc), ("Ouvrir", self.open_doc), ("Supprimer le document", self.del_doc)])
        fd, self.tv_doc = make_tree(f, [("kind", "Type", 120), ("file", "Fichier", 460), ("added", "Ajouté le", 100)], height=6)
        fd.pack(fill="x"); self.tv_doc.bind("<Double-1>", lambda e: self.open_doc())

    def refresh_tools(self):
        sel = self.sel(self.tv_tool); tv = self.tv_tool; tv.delete(*tv.get_children()); q = self.qt.get().lower()
        for t in con.execute("select t.*, (select count(*) from tool_docs d where d.tool_id=t.id) as nd from tools t order by t.name collate nocase"):
            if q in f"{t['ref']} {t['name']} {t['brand']} {t['serial']}".lower():
                lvl, due, nx = tool_state(t)
                tv.insert("", "end", iid=str(t["id"]), tags=(TAGS[lvl],), values=(t["ref"], t["name"], t["brand"], t["serial"], fmt(t["buy_date"]), fmt(t["ctrl_date"]),
                                                                                  fmt(nx), f"{ETAT[lvl]} — {due}" if nx else "—", t["nd"] or ""))
        if sel and tv.exists(sel): tv.selection_set(sel)
        self.refresh_docs()

    def refresh_docs(self):
        tv = self.tv_doc; tv.delete(*tv.get_children()); tid = self.sel(self.tv_tool)
        if not tid: return
        for d in con.execute("select * from tool_docs where tool_id=? order by id", (tid,)):
            tv.insert("", "end", iid=str(d["id"]), values=(d["kind"], d["filename"], fmt(d["added"])))

    def tool_fields(self, t=None):
        return [("ref", "Référence", t["ref"] if t else ""), ("name", "Désignation *", t["name"] if t else ""), ("brand", "Marque", t["brand"] if t else ""),
                ("serial", "N° de série", t["serial"] if t else ""), ("buy_date", "Date d’achat (JJ/MM/AAAA)", fmt(t["buy_date"]) if t else ""),
                ("ctrl_date", "Dernier contrôle le (JJ/MM/AAAA)", fmt(t["ctrl_date"]) if t else ""),
                ("ctrl_months", "Contrôle tous les … mois (0 = aucun)", t["ctrl_months"] if t else 0), ("note", "Remarques", t["note"] if t else "")]

    @staticmethod
    def tool_check(d):
        if not d["name"]: return "La désignation est obligatoire."
        if num(d["ctrl_months"], None) is None: return "La périodicité doit être un nombre entier de mois."
        for k in ("buy_date", "ctrl_date"):
            if d[k] and not parse_date(d[k]): return "Date invalide (JJ/MM/AAAA)."
        if num(d["ctrl_months"]) and not d["ctrl_date"]: return "Indiquez la date du dernier contrôle."

    def tool(self):
        s = self.sel(self.tv_tool)
        if not s: messagebox.showinfo("Atelier", "Sélectionnez d’abord un outil.", parent=self); return None
        return con.execute("select * from tools where id=?", (s,)).fetchone()

    def add_tool(self):
        d = ask(self, "Nouvel outil", self.tool_fields(), self.tool_check)
        if d: self.run(lambda c: tool_save(c, None, d))

    def edit_tool(self):
        t = self.tool()
        if not t: return
        d = ask(self, f"Outil {t['name']}", self.tool_fields(t), self.tool_check)
        if d: self.run(lambda c: tool_save(c, t["id"], d))

    def del_tool(self):
        t = self.tool()
        if t and messagebox.askyesno("Supprimer", f"Supprimer l’outil « {t['name']} » et tous ses documents ?", parent=self):
            self.run(tool_delete, t["id"])

    def add_doc(self):
        t = self.tool()
        if not t: return
        ps = filedialog.askopenfilenames(parent=self, title="Choisir un ou plusieurs documents (PDF de préférence)",
                                         filetypes=[("PDF et images", "*.pdf *.jpg *.jpeg *.png"), ("Tous les fichiers", "*.*")])
        if not ps: return
        d = ask(self, "Type de document", [("kind", "Type", "Contrôle", "choice", DOC_KINDS)])
        if not d: return
        try:
            for p in ps:
                with open(p, "rb") as f: doc_add(con, t["id"], os.path.basename(p), f.read(), d["kind"])
        except (OSError, ValueError) as e:
            messagebox.showerror("Document", f"Impossible d’ajouter le document :\n{e}", parent=self)
        self.refresh()

    def doc(self):
        s = self.sel(self.tv_doc)
        if not s: messagebox.showinfo("Atelier", "Sélectionnez d’abord un document.", parent=self); return None
        return con.execute("select * from tool_docs where id=?", (s,)).fetchone()

    def open_doc(self):
        d = self.doc()
        if not d: return
        p = doc_file(d)
        if not os.path.exists(p): return messagebox.showerror("Document", f"Fichier introuvable :\n{p}", parent=self)
        try: open_file(p)
        except Exception as e: messagebox.showerror("Document", f"Impossible d’ouvrir le fichier :\n{e}", parent=self)

    def del_doc(self):
        d = self.doc()
        if d and messagebox.askyesno("Supprimer", f"Supprimer le document « {d['filename']} » ?", parent=self):
            self.run(doc_delete, d["id"])

    # ----- Historique -----
    def build_hist(self):
        f = ttk.Frame(self.nb); self.nb.add(f, text="  Historique  ")
        top = ttk.Frame(f); top.pack(fill="x", pady=6)
        self.qh = tk.StringVar(); self.qh.trace_add("write", lambda *a: self.refresh_hist())
        ttk.Label(top, text="Rechercher (BL, référence, immat., fournisseur…) :").pack(side="left", padx=4)
        ttk.Entry(top, textvariable=self.qh, width=30).pack(side="left", padx=4)
        buttons(top, [("Supprimer la ligne", self.del_move),
                      ("Exporter en Excel", lambda: save_xlsx(self, f"mouvements_{today()}.xlsx", [("Mouvements", rows_moves())]))])
        fr, self.tv_hist = make_tree(f, [("date", "Date", 90), ("type", "Type", 70), ("ref", "Référence", 120), ("name", "Désignation", 230), ("qty", "Qté", 60),
                                         ("bl", "N° BL", 120), ("sup", "Fournisseur", 130), ("plate", "Immat.", 100), ("note", "Motif", 180)])
        fr.pack(fill="both", expand=True)

    def refresh_hist(self):
        tv = self.tv_hist; tv.delete(*tv.get_children()); q = self.qh.get().lower()
        for m in con.execute("select * from moves order by date desc, id desc"):
            if q in " ".join(str(m[k]) for k in ("ref", "name", "bl", "sup", "plate", "note")).lower():
                tv.insert("", "end", iid=str(m["id"]), values=(fmt(m["date"]), "Entrée" if m["type"] == "in" else "Sortie", m["ref"], m["name"],
                                             ("+" if m["type"] == "in" else "−") + str(m["qty"]), m["bl"] or ("sans BL" if m["type"] == "in" else ""), m["sup"], m["plate"], m["note"]))

    def del_move(self):
        s = self.sel(self.tv_hist)
        if not s: return messagebox.showinfo("Historique", "Sélectionnez d’abord une ligne.", parent=self)
        m = con.execute("select * from moves where id=?", (s,)).fetchone()
        if not m: return
        if con.execute("select 1 from purchase_receipts where move_id=?",(m["id"],)).fetchone() or con.execute("select 1 from direct_bl_lines where move_id=? or cancel_move_id=?",(m["id"],m["id"])).fetchone() or (m["note"] or "").startswith("Facture F-"):
            return messagebox.showwarning("Mouvement lié","Ce mouvement est lié à une réception fournisseur ou une facture : ne le supprimez pas depuis l’historique.",parent=self)
        p = con.execute("select * from parts where ref=?", (m["ref"],)).fetchone()
        delta = -m["qty"] if m["type"] == "in" else m["qty"]  # annuler une entrée retire du stock, annuler une sortie en remet
        kind = "entrée" if m["type"] == "in" else "sortie"
        if p and p["qty"] + delta < 0:
            return messagebox.showerror("Suppression impossible", f"Le stock actuel de {m['ref']} ({p['qty']}) est inférieur à la quantité de cette entrée ({m['qty']}) : "
                                        "des sorties ont déjà été faites.\nSupprimez ou corrigez d’abord ces sorties.", parent=self)
        txt = f"Supprimer cette {kind} de {m['qty']} × {m['ref']} du {fmt(m['date'])} ?\n\n"
        txt += f"Le stock de {m['ref']} sera corrigé : {p['qty']} → {p['qty'] + delta}." if p else "La pièce n’est plus au stock : seule la ligne sera supprimée."
        if not messagebox.askyesno("Supprimer la ligne", txt, parent=self): return
        if p: con.execute("update parts set qty=qty+? where ref=?", (delta, m["ref"]))
        con.execute("delete from moves where id=?", (m["id"],)); con.commit(); self.refresh()


    # ----- Listes (menus déroulants) -----
    def build_lists(self):
        f = ttk.Frame(self.nb, padding=8); self.nb.add(f, text="  Listes  ")
        ttk.Label(f, text="Ces listes alimentent les menus déroulants lors de la création d’une référence (bouton « + » dans les formulaires pour ajouter à la volée).",
                  foreground="#667085").grid(row=0, column=0, columnspan=len(LISTS), sticky="w", padx=6)
        self.lb = {}
        for i, (kind, title) in enumerate(LISTS.items()):
            box = ttk.LabelFrame(f, text=title, padding=6); box.grid(row=1, column=i, sticky="nsew", padx=6, pady=8)
            lb = tk.Listbox(box, exportselection=False, width=24, height=16); lb.pack(fill="both", expand=True); self.lb[kind] = lb
            bar = ttk.Frame(box); bar.pack(fill="x", pady=(6, 0))
            for txt_, cmd in (("Ajouter", self.list_new), ("Renommer", self.list_ren), ("Supprimer", self.list_del)):
                ttk.Button(bar, text=txt_, command=lambda k=kind, c=cmd: c(k)).pack(side="left", padx=2)
            f.columnconfigure(i, weight=1)
        f.rowconfigure(1, weight=1)

    def refresh_lists(self):
        data = lists_all(con)
        for kind, lb in self.lb.items():
            sel = lb.get(lb.curselection()[0]) if lb.curselection() else None
            lb.delete(0, "end")
            for n in data[kind]: lb.insert("end", n)
            if sel in data[kind]: lb.selection_set(data[kind].index(sel))

    def list_pick(self, kind):
        lb = self.lb[kind]
        if not lb.curselection(): messagebox.showinfo("Listes", "Sélectionnez d’abord une valeur dans la liste.", parent=self); return None
        return lb.get(lb.curselection()[0])

    def list_new(self, kind):
        s = simpledialog.askstring("Ajouter", f"Nouvelle valeur pour « {LISTS[kind]} » :", parent=self)
        if s and s.strip(): self.run(list_add, kind, s)

    def list_ren(self, kind):
        old = self.list_pick(kind)
        if not old: return
        s = simpledialog.askstring("Renommer", "Nouveau nom (les références concernées sont mises à jour) :", initialvalue=old, parent=self)
        if s and s.strip(): self.run(list_rename, kind, old, s)

    def list_del(self, kind):
        v = self.list_pick(kind)
        if v and messagebox.askyesno("Supprimer", f"Retirer « {v} » de la liste ?", parent=self): self.run(list_delete, kind, v)

    # ----- Paramètres, smartphone, sauvegardes -----
    def build_settings(self):
        sf = ScrollFrame(self.nb); self.nb.add(sf, text="  Paramètres  ")  # défilement : l'onglet est plus haut que la fenêtre
        f = ttk.Frame(sf.body, padding=16); f.pack(fill="both", expand=True)
        box = ttk.LabelFrame(f, text="Démarrage", padding=10); box.pack(fill="x", pady=(0, 10))
        self.v_start = tk.BooleanVar(value=startup_enabled())
        cb = ttk.Checkbutton(box, text="Lancer l’application au démarrage de Windows (elle démarre réduite dans la barre des tâches)", variable=self.v_start, command=self.toggle_startup)
        cb.pack(anchor="w")
        if sys.platform != "win32": cb.state(["disabled"])
        box = ttk.LabelFrame(f, text="Accès smartphone (application Android)", padding=10); box.pack(fill="x", pady=(0, 10))
        self.v_srv = tk.BooleanVar(value=get_setting(con, "server_on", "1") == "1")
        ttk.Checkbutton(box, text="Autoriser l’application Android à lire et modifier cette base (PC allumé, smartphone sur le même Wi-Fi)",
                        variable=self.v_srv, command=self.toggle_server).pack(anchor="w")
        self.lbl_srv = ttk.Label(box, justify="left", font=("Segoe UI", 10)); self.lbl_srv.pack(anchor="w", pady=8)
        row = ttk.Frame(box); row.pack(anchor="w")
        self.v_port = tk.StringVar(value=get_setting(con, "port", "8765"))
        self.v_ip = tk.StringVar(value=get_setting(con, "fixed_ip", ""))
        ttk.Label(row, text="Port :").pack(side="left"); ttk.Entry(row, textvariable=self.v_port, width=7).pack(side="left", padx=4)
        ttk.Label(row, text="IP fixe du PC (facultatif) :").pack(side="left", padx=(12, 0)); ttk.Entry(row, textvariable=self.v_ip, width=16).pack(side="left", padx=4)
        buttons(row, [("Appliquer", self.apply_port), ("Nouveau code d’accès", self.new_token), ("Autoriser le pare-feu", self.allow_firewall)])
        self.update_srv()
        box = ttk.LabelFrame(f, text="Sauvegarde automatique", padding=10); box.pack(fill="x", pady=(0, 10))
        ttk.Label(box, text=f"Avant TOUTE écriture dans la base (stock, factures, smartphone…), une copie complète est faite dans :\n{AUTOBAK}\n"
                            f"Les {KEEP_BACKUPS} dernières copies sont conservées. Si la copie échoue, l’écriture est annulée. Pour revenir en arrière : « Restaurer une sauvegarde » (fichier .db de ce dossier).",
                  justify="left").pack(anchor="w", pady=(0, 6))
        buttons(box, [("Ouvrir le dossier des copies", lambda: self.open_dir(AUTOBAK))])
        box = ttk.LabelFrame(f, text="Sauvegardes", padding=10); box.pack(fill="x")
        ttk.Label(box, text=f"Les données sont enregistrées dans :\n{DB}\nLes documents de l’atelier sont dans :\n{DOCS}\n\n"
                            "Copiez régulièrement une sauvegarde sur un autre support (dossier réseau, clé USB).", justify="left").pack(anchor="w", pady=(0, 10))
        for t, c in [("Sauvegarder les données (base + documents)…", self.backup), ("Restaurer une sauvegarde…", self.restore), ("Fusionner des sauvegardes…", self.merge_files),
                     ("Serveur FTP (base de données partagée)…", self.ftp_settings), ("Tester la connexion FTP enregistrée", self.test_saved_ftp), ("Exporter pour la version web / serveur (.json)…", self.export_json), ("Importer une sauvegarde de la version web (.json)…", self.import_json)]:
            ttk.Button(box, text=t, command=c).pack(anchor="w", pady=3)

    def toggle_startup(self):
        try: set_startup(self.v_start.get())
        except Exception as e:
            self.v_start.set(not self.v_start.get()); messagebox.showerror("Démarrage", f"Impossible de modifier le démarrage automatique :\n{e}", parent=self)

    def port(self):
        n = num(self.v_port.get(), None)
        return n if n and 1024 <= n <= 65535 else 8765

    def update_srv(self):
        on = SERVER["httpd"] is not None
        state = "Serveur actif." if on else (SERVER["error"] or "Serveur arrêté.")
        self.lbl_srv.config(text=phone_status(con))

    def toggle_server(self):
        set_setting(con, "server_on", "1" if self.v_srv.get() else "0")
        if self.v_srv.get(): server_start(self.port())
        else: server_stop()
        self.update_srv()

    def ftp_settings(self):
        """Réglages du serveur FTP. Une fois actif, la base de données (stock.db) est celle du serveur : le logiciel en garde une copie de travail et la synchronise."""
        c = dict(FTP)
        def chk(d):
            if d["on"] and (not d["host"] or not d["user"]): return "Le serveur et l’utilisateur sont obligatoires."
            n = num(d["port"], None)
            if not n or not 1 <= n <= 65535: return "Port invalide (1 à 65535)."
        def config_of(d):
            return {"enabled":bool(d["on"]),"host":d["host"],"port":int(num(d["port"])),"user":d["user"],"password":d["password"],"folder":d["folder"] or "/","tls":bool(d["tls"]),"passive":bool(d["passive"])}
        def test(d,parent):
            if not d["host"] or not d["user"] or not 1 <= (num(d["port"],0) or 0) <= 65535:
                return messagebox.showerror("Test FTP","Renseignez le serveur, l’utilisateur et un port valide.",parent=parent)
            try:
                has_db = ftp_test(config_of(d))
                messagebox.showinfo("Test FTP","Connexion réussie : écriture, lecture et suppression vérifiées.\n"+("Une base stock.db est présente." if has_db else "Aucune base stock.db détectée.")+"\nParamètres inchangés.",parent=parent)
            except Exception as e: messagebox.showerror("Test FTP",str(e),parent=parent)
        d = ask(self, "Serveur FTP – base de données partagée", [
            ("on", "Travailler avec la base de données sur le serveur FTP", c["enabled"], "check"), ("host", "Serveur (adresse ou nom)", c["host"]), ("port", "Port", c["port"]),
            ("user", "Utilisateur", c["user"]), ("password", "Mot de passe", c["password"], "password"), ("folder", "Dossier sur le serveur", c["folder"]),
            ("tls", "Connexion chiffrée FTPS (TLS explicite)", c["tls"], "check"), ("passive", "Mode passif (recommandé)", c["passive"], "check")], chk, extra_actions=[("Tester la connexion FTP",test)])
        if not d: return
        new = {"enabled": bool(d["on"]), "host": d["host"], "port": int(num(d["port"])), "user": d["user"], "password": d["password"], "folder": d["folder"] or "/", "tls": bool(d["tls"]), "passive": bool(d["passive"])}
        if new["enabled"]:
            try:
                has_db = ftp_test(new)
            except (ValueError, OSError, ftplib.Error) as e: return messagebox.showerror("Serveur FTP", f"Test impossible :\n{e}", parent=self)
            msg = ("Le serveur contient déjà une base : elle sera utilisée. Votre base locale actuelle reste intacte sur le disque." if has_db
                   else "Le serveur ne contient pas encore de base : la base actuelle y sera envoyée.")
            if not messagebox.askyesno("Serveur FTP", f"Connexion réussie.\n\n{msg}\n\nLe logiciel travaillera désormais sur ce fichier distant : chaque enregistrement prend 1 à 3 secondes, et il est refusé si le serveur est injoignable.\nContinuer ?", parent=self): return
        elif FTP_ON and os.path.exists(DB) and messagebox.askyesno("Serveur FTP", "Reprendre les données actuelles comme base locale (dans le dossier du logiciel) ?", parent=self):
            local = os.path.join(BASE, "stock.db")
            if os.path.exists(local): os.replace(local, os.path.join(BASE, f"stock_avant-ftp_{datetime.now():%Y%m%d-%H%M}.db"))
            shutil.copy2(DB, local)
        ftp_save(new); messagebox.showinfo("Serveur FTP", "Réglages enregistrés. Fermez puis relancez tous les logiciels Airvault.", parent=self)

    def test_saved_ftp(self):
        try:
            has_db=ftp_test(ftp_load())
            messagebox.showinfo("Test FTP","Connexion réussie : lecture/écriture/suppression OK.\n"+("Base stock.db détectée." if has_db else "Aucune base stock.db détectée."),parent=self)
        except Exception as e: messagebox.showerror("Test FTP",str(e),parent=self)

    def allow_firewall(self):
        if not messagebox.askyesno("Pare-feu Windows", "Windows va demander l’autorisation administrateur pour ouvrir le port du serveur smartphone (réseau local ET Tailscale).\nContinuer ?", parent=self): return
        try: open_firewall(self.port() if hasattr(self, "port") else num(get_setting(con, "port", "8765"), 8765))
        except ValueError as e: messagebox.showerror("Pare-feu Windows", str(e), parent=self)

    def apply_port(self):
        ip = self.v_ip.get().strip()
        if ip and not valid_ip(ip): return messagebox.showerror("IP fixe", "Adresse IP invalide (exemple : 192.168.1.50).", parent=self)
        set_settings(con, {"port": self.port(), "fixed_ip": ip}); self.v_port.set(str(self.port()))
        if self.v_srv.get(): server_start(self.port())
        self.update_srv()

    def new_token(self):
        if messagebox.askyesno("Code d’accès", "Générer un nouveau code ?\nL’application Android devra le ressaisir.", parent=self):
            set_setting(con, "token", f"{secrets.randbelow(10 ** 6):06d}"); self.update_srv()

    def merge_files(self):
        ps = filedialog.askopenfilenames(parent=self, title="Choisir une ou plusieurs sauvegardes à fusionner", filetypes=[("Sauvegardes", "*.db *.json")])
        if not ps: return
        try:
            cur, tot = dump_state(con), [0, 0, 0]
            for p in ps:
                if p.lower().endswith(".json"):
                    d = json.load(open(p, encoding="utf-8")); d.setdefault("vehicles", []); assert isinstance(d["parts"], list) and isinstance(d["moves"], list)
                else:
                    src = sqlite3.connect(p); src.row_factory = sqlite3.Row; d = dump_state(src); src.close()
                cur, a, b, c = merge_states(cur, d); tot = [tot[0] + a, tot[1] + b, tot[2] + c]
        except Exception:
            return messagebox.showerror("Fusion", "Un des fichiers n’est pas une sauvegarde valide.\nRien n’a été modifié.", parent=self)
        if not messagebox.askyesno("Fusion", f"La fusion va ajouter {tot[0]} mouvements, {tot[1]} références et {tot[2]} véhicules.\n"
                                   "Les quantités seront recalculées à partir des mouvements.\n\nUne copie de vos données actuelles est faite avant (à côté de stock.db).\nContinuer ?", parent=self): return
        dst = sqlite3.connect(os.path.join(os.path.dirname(DB), f"stock_avant-fusion_{datetime.now():%Y%m%d-%H%M}.db")); con.backup(dst); dst.close()
        try:
            state_to_db(cur)
        except Exception as e:
            return messagebox.showerror("Fusion", f"La fusion a échoué, vos données sont inchangées.\n{e}", parent=self)
        self.refresh(); messagebox.showinfo("Fusion", "Fusion terminée.", parent=self)

    def export_json(self):
        p = filedialog.asksaveasfilename(parent=self, defaultextension=".json", initialfile=f"sauvegarde-stock_{today()}.json", filetypes=[("Sauvegarde web (.json)", "*.json")])
        if p:
            with open(p, "w", encoding="utf-8") as f: json.dump(dump_state(con), f, ensure_ascii=False, indent=1)
            messagebox.showinfo("Export", "Fichier enregistré. Il peut être restauré ou fusionné dans la version web / serveur.", parent=self)

    def backup(self):
        p = filedialog.asksaveasfilename(parent=self, defaultextension=".zip", initialfile=f"sauvegarde-stock_{today()}.zip",
                                         filetypes=[("Sauvegarde complète (base + documents + factures PDF)", "*.zip"), ("Base seule", "*.db")])
        if not p: return
        try:
            if p.lower().endswith(".zip"):
                tmp = os.path.join(tempfile.mkdtemp(), "stock.db"); dst = sqlite3.connect(tmp); con.backup(dst); dst.close()
                with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as z:
                    z.write(tmp, "stock.db")
                    for folder, prefix in ((DOCS,"documents"),(INVOICES,"factures_pdf")):
                        for root, _, files in os.walk(folder):
                            for fn in files: z.write(os.path.join(root,fn),os.path.join(prefix,os.path.relpath(os.path.join(root,fn),folder)))
                shutil.rmtree(os.path.dirname(tmp), ignore_errors=True)
            else:
                dst = sqlite3.connect(p); con.backup(dst); dst.close()
        except Exception as e:
            return messagebox.showerror("Sauvegarde", f"La sauvegarde a échoué :\n{e}", parent=self)
        if FTP_ON: ftp_backup_async(p, force=True)
        messagebox.showinfo("Sauvegarde", "Sauvegarde enregistrée." + (" Une copie est envoyée sur le serveur FTP." if FTP_ON else ""), parent=self)

    def restore(self):
        if FTP_ON:
            return messagebox.showwarning("Restauration FTP","Désactivez d’abord le mode FTP et fermez les autres postes avant de restaurer une base locale. La restauration distante nécessite une procédure contrôlée.",parent=self)
        p = filedialog.askopenfilename(parent=self, filetypes=[("Sauvegarde", "*.zip *.db")])
        if not p: return
        tmp = tempfile.mkdtemp()
        try:
            if p.lower().endswith(".zip"):
                zipfile.ZipFile(p).extractall(tmp); dbp = os.path.join(tmp, "stock.db")
            else: dbp = p
            src = sqlite3.connect(dbp)
            if not {"parts", "moves", "vehicles", "tasks"} <= {r[0] for r in src.execute("select name from sqlite_master")}: raise ValueError
        except Exception:
            shutil.rmtree(tmp, ignore_errors=True)
            return messagebox.showerror("Restauration", "Ce fichier n’est pas une sauvegarde de cette application.", parent=self)
        if messagebox.askyesno("Restauration", "Cela remplace TOUTES les données actuelles. Continuer ?", parent=self):
            snapshot(con); src.backup(con); init_db()
            if os.path.isdir(os.path.join(tmp,"documents")): shutil.copytree(os.path.join(tmp,"documents"),DOCS,dirs_exist_ok=True)
            if os.path.isdir(os.path.join(tmp,"factures_pdf")): shutil.copytree(os.path.join(tmp,"factures_pdf"),INVOICES,dirs_exist_ok=True)
            self.refresh(); self.update_srv(); messagebox.showinfo("Restauration", "Données restaurées.", parent=self)
        src.close(); shutil.rmtree(tmp, ignore_errors=True)

    def import_json(self):
        p = filedialog.askopenfilename(parent=self, filetypes=[("Sauvegarde web", "*.json")])
        if not p: return
        try:
            d = json.load(open(p, encoding="utf-8")); assert isinstance(d["parts"], list) and isinstance(d["moves"], list)
        except Exception:
            return messagebox.showerror("Import", "Fichier invalide : ce n’est pas une sauvegarde de la version web.", parent=self)
        if not messagebox.askyesno("Import", "Cela remplace le stock et les mouvements. Les véhicules et leurs entretiens sont ajoutés ou complétés, sans effacer les fiches Garage. Continuer ?", parent=self): return
        try:
            state_to_db(d)
        except Exception as e:
            return messagebox.showerror("Import", f"L’import a échoué, vos données sont inchangées.\n{e}", parent=self)
        self.refresh(); messagebox.showinfo("Import", "Données importées.", parent=self)


def run_stock_app(minimized=False, serve=True):
    """Lance l'interface Stock / Parc / Atelier (ancienne interface)."""
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_ID)  # l'icône de l'application s'affiche aussi dans la barre des tâches
    except Exception:
        pass
    if os.path.getsize(DB) > 0: snapshot(con)  # copie avant toute migration du schéma
    init_db(); ftp_push_now(con)
    if serve and get_setting(con, "server_on", "1") == "1": server_start(num(get_setting(con, "port", "8765"), 8765) or 8765)
    App(minimized=minimized).mainloop()


if __name__ == "__main__":
    run_stock_app(minimized="--startup" in sys.argv)
