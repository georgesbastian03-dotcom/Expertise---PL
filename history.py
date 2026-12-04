"""Historique local des missions générées, pour retrouver un dossier lors du
renouvellement du permis de location (obligatoire tous les 5 ans) à partir de
son numéro de dossier — saisi manuellement, aucune colonne dédiée n'existant
dans les fichiers Excel de mission.

Stocké à part du dossier du programme (comme config.py) : ni les mises à
jour automatiques ni un remplacement du dossier de l'application n'affectent
cet historique.
"""
import json
import os
import re
from datetime import datetime

import config as config_module


def _history_path():
    return os.path.join(str(config_module._config_dir()), "historique.json")


def load_history():
    path = _history_path()
    if not os.path.exists(path):
        return []
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, list):
            return data
    except Exception:
        pass
    return []


def save_history(entries):
    path = _history_path()
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path, "w", encoding="utf-8") as f:
            json.dump(entries, f, ensure_ascii=False, indent=2)
    except Exception:
        pass  # l'historique n'est jamais bloquant pour la génération


_NUM_RE = re.compile(r"(20\d\d)[.\-_ ](\d{4})")
# Fichiers produits par le programme : « 2026.1039 PL <adresse> GB.docx » et
# « 2026.1039 Attestation PL <adresse> GB.docx ».
_GEN_RE = re.compile(r"^(20\d\d\.\d{4}) (Attestation PL|PL) (.+?) ([A-Z]{2,3})(?: v\d+)?\.docx$")


def normalize(dossier):
    """« 1039 », « 2026-1039 », « 2026.1039 GB »… → « 2026.1039 » (ou « 1039 »
    si l'année n'est pas donnée)."""
    d = (dossier or "").strip()
    mm = _NUM_RE.search(d)
    if mm:
        return f"{mm.group(1)}.{mm.group(2)}"
    mm = re.fullmatch(r"\D*(\d{4})\D*", d)
    if mm:
        return mm.group(1)
    return d


def _same_number(query, entry_number):
    q, e = normalize(query), normalize(entry_number)
    if not q or not e:
        return False
    if "." in q:
        return q == e
    return e.endswith(q)


def add_entry(dossier, annexe, fmt, excel_path, output_folder, adresses, date=None):
    """Enregistre une mission générée (n° normalisé). Rien sans numéro."""
    dossier = normalize(dossier)
    if not dossier:
        return
    entries = load_history()
    entries.append(
        {
            "dossier": dossier,
            "date_generation": date or datetime.now().isoformat(timespec="seconds"),
            "annexe": annexe,
            "format": fmt,
            "excel_path": excel_path,
            "output_folder": output_folder,
            "adresses": adresses,
        }
    )
    save_history(entries)


def find(query):
    """Recherche par n° (« 1039 » ou « 2026.1039 ») ou par un mot de
    l'adresse (« Ladeuze »). Vide : toutes les missions. Les plus récentes
    en premier ; une seule ligne par dossier de rapports."""
    q = (query or "").strip()
    entries = load_history()
    if q:
        if normalize(q) and re.search(r"\d{4}", q):
            entries = [e for e in entries if _same_number(q, e.get("dossier", ""))]
        else:
            low = q.lower()
            entries = [e for e in entries
                       if low in " ".join(e.get("adresses") or []).lower()
                       or low in str(e.get("excel_path", "")).lower()]
    entries.sort(key=lambda e: e.get("date_generation", ""), reverse=True)
    seen, out = set(), []
    for e in entries:
        key = (normalize(e.get("dossier", "")), os.path.normcase(str(e.get("output_folder", ""))))
        if key not in seen:
            seen.add(key)
            out.append(e)
    return out


def find_by_dossier(dossier):
    return find(dossier) if (dossier or "").strip() else []


def scan_folder(root, max_depth=4):
    """Retrouve les rapports PL déjà générés sous « root » (noms produits par
    le programme) et les ajoute à l'historique. Renvoie le nombre de
    missions ajoutées."""
    found = {}
    root = os.path.abspath(root)
    base_depth = root.rstrip("\\/").count(os.sep)
    for cur, dirs, files in os.walk(root):
        if cur.count(os.sep) - base_depth >= max_depth:
            dirs[:] = []
        for f in files:
            mm = _GEN_RE.match(f)
            if not mm:
                continue
            key = (mm.group(1), cur)
            rec = found.setdefault(key, {"adresses": set(), "mtime": 0, "attest_only": True})
            rec["adresses"].add(mm.group(3))
            if mm.group(2) == "PL":
                rec["attest_only"] = False
            try:
                rec["mtime"] = max(rec["mtime"], os.path.getmtime(os.path.join(cur, f)))
            except OSError:
                pass
    known = {os.path.normcase(str(e.get("output_folder", ""))) for e in load_history()}
    added = 0
    for (num, folder), rec in sorted(found.items()):
        if os.path.normcase(folder) in known:
            continue
        excel = ""
        for d in (folder, os.path.dirname(folder)):
            try:
                xs = [x for x in os.listdir(d) if x.lower().endswith((".xlsx", ".xlsm")) and not x.startswith("~$")]
            except OSError:
                xs = []
            if xs:
                excel = os.path.join(d, sorted(xs)[0])
                break
        date = datetime.fromtimestamp(rec["mtime"]).isoformat(timespec="seconds") if rec["mtime"] else None
        add_entry(num, "2A" if rec["attest_only"] else "", "", excel, folder, sorted(rec["adresses"]), date=date)
        known.add(os.path.normcase(folder))
        added += 1
    return added


def dossier_folder_candidates(number, hint_paths):
    """Dossiers « 2026.NNNN … » à explorer pour un n° donné, trouvés sans
    parcourir toute la Dropbox : on remonte depuis les chemins connus
    jusqu'au dossier qui contient les tranches « 2026.1000 à 2026.1099 »."""
    num = normalize(number)
    if not re.fullmatch(r"20\d\d\.\d{4}", num):
        return []
    out = []
    roots = set()
    for p in hint_paths:
        p = os.path.abspath(p) if p else ""
        while p and os.path.dirname(p) != p:
            try:
                if any(re.search(r"\d{4}\s+[àa]\s+20\d\d", x) for x in os.listdir(p)):
                    roots.add(p)
                    break
            except OSError:
                pass
            p = os.path.dirname(p)
    for r in roots:
        try:
            for tranche in os.listdir(r):
                tp = os.path.join(r, tranche)
                if not os.path.isdir(tp):
                    continue
                if tranche.startswith(num):
                    out.append(tp)
                    continue
                if re.search(r"\d{4}\s+[àa]\s+20\d\d", tranche):
                    for d in os.listdir(tp):
                        if d.startswith(num) and os.path.isdir(os.path.join(tp, d)):
                            out.append(os.path.join(tp, d))
        except OSError:
            continue
    return out
