"""Retrouver le dossier d'un n° (« 3729 », « 2026.3729 ») dans la Dropbox,
sans parcourir toute l'arborescence : <racine DEF>\\<tranche>\\<n° …>.

Racine DEF = dossier qui contient les tranches « 2026.3700 à 2026.3799 ».
Elle est mémorisée (cfg « dossiers_def_root ») ou retrouvée en remontant
depuis les derniers dossiers utilisés, sinon dans les emplacements habituels
(Dropbox du domicile, R:\\ au bureau)."""
import os
import re
from datetime import datetime

_TRANCHE_RE = re.compile(r"(20\d\d)\.(\d{4})\s+[àa]\s+(20\d\d)\.(\d{4})")
_NUM_RE = re.compile(r"(20\d\d)[.\-_ ](\d{3,4})")


def normalize(text, year=None):
    """« 3729 » → « 2026.3729 » (année en cours par défaut) ; « 2026-3729 » →
    « 2026.3729 ». Chaîne vide si aucun n° reconnu."""
    t = (text or "").strip()
    m = _NUM_RE.search(t)
    if m:
        return f"{m.group(1)}.{int(m.group(2)):04d}"
    m = re.fullmatch(r"\D*(\d{3,4})\D*", t)
    if m:
        return f"{year or datetime.now().year}.{int(m.group(1)):04d}"
    return ""


def _is_def_root(path):
    try:
        return any(_TRANCHE_RE.search(x) for x in os.listdir(path))
    except OSError:
        return False


def _root_from(path):
    p = os.path.abspath(path) if path else ""
    while p and os.path.dirname(p) != p:
        if _is_def_root(p):
            return p
        p = os.path.dirname(p)
    return ""


def default_roots(year):
    home = os.path.expanduser("~")
    return [
        os.path.join(home, "ExpertsNicolai Dropbox", "Experts Nicolai", str(year), f"{year} Dossiers DEF"),
        os.path.join("R:\\", str(year), f"{year} Dossiers DEF"),
    ]


def def_roots(cfg, year, hints=()):
    roots = []
    for cand in [cfg.get("dossiers_def_root", "")] + list(hints) + [
            cfg.get(k, "") for k in ("last_entree_parent", "last_sortie_parent", "last_excel_dir")]:
        r = _root_from(cand) if cand else ""
        if r and r not in roots:
            roots.append(r)
    # Racine d'une autre année : même structure, année remplacée.
    for r in list(roots):
        alt = r.replace(re.search(r"20\d\d", r).group(0), str(year)) if re.search(r"20\d\d", r) else r
        if alt not in roots and _is_def_root(alt):
            roots.insert(0, alt)
    for r in default_roots(year):
        if r not in roots and _is_def_root(r):
            roots.append(r)
    # Les racines de la bonne année d'abord.
    roots.sort(key=lambda r: str(year) not in r)
    return roots


def find_dossier(text, cfg, hints=()):
    """Liste des dossiers « AAAA.NNNN … » trouvés pour ce n° (souvent un
    seul). Lève ValueError si le n° n'est pas reconnu."""
    num = normalize(text)
    if not num:
        raise ValueError("N° de dossier non reconnu (ex. : 3729 ou 2026.3729).")
    year, n = num.split(".")
    found = []
    for root in def_roots(cfg, year, hints):
        try:
            tranches = os.listdir(root)
        except OSError:
            continue
        for t in tranches:
            m = _TRANCHE_RE.search(t)
            tp = os.path.join(root, t)
            if m and int(m.group(2)) <= int(n) <= int(m.group(4)) and os.path.isdir(tp):
                try:
                    for d in os.listdir(tp):
                        if (d == num or d.startswith(num + " ")) and os.path.isdir(os.path.join(tp, d)):
                            found.append(os.path.join(tp, d))
                except OSError:
                    pass
            elif (t == num or t.startswith(num + " ")) and os.path.isdir(tp):
                found.append(tp)
        if found:
            cfg["dossiers_def_root"] = root
            break
    return found
