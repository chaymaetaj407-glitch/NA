#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
app.py — Annuaire Dynamique v6 (serveur)
Ajoute au projet existant (index.html + data.json + generer.py) :
  - un vrai serveur Flask (au lieu de python -m http.server)
  - /api/insee      : proxy serveur vers l'API gouv (plus de dépendance au navigateur)
  - /api/edits      : persistance PARTAGEE des corrections (remplace le localStorage solo)
  - /api/verifier-tous : vérification INSEE de tous les clients en tâche de fond serveur
  - /api/nettoyer   : fusionne les corrections dans data.json + nettoie les formats pour de bon
"""
import os, sys, json, re, time, threading, shutil, datetime
from urllib.request import urlopen, Request
from urllib.parse import quote, urlencode
from urllib.error import URLError, HTTPError

try:
    from flask import Flask, jsonify, request, send_from_directory
except ImportError:
    os.system(f'"{sys.executable}" -m pip install flask -q')
    from flask import Flask, jsonify, request, send_from_directory

SCRIPT_DIR  = os.path.dirname(os.path.abspath(__file__))
DATA_FILE   = os.path.join(SCRIPT_DIR, "data.json")
EDITS_FILE  = os.path.join(SCRIPT_DIR, "edits.json")
LOCK        = threading.Lock()

app = Flask(__name__, static_folder=None)

# ─────────────────────────────────────────────────────────
# Fichiers : lecture/écriture protégées
# ─────────────────────────────────────────────────────────
def load_json(path, default):
    if not os.path.exists(path):
        return default
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)

def save_json(path, obj):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, separators=(",", ":"))
    os.replace(tmp, path)

def load_edits():
    with LOCK:
        return load_json(EDITS_FILE, {})

def save_edits(edits):
    with LOCK:
        save_json(EDITS_FILE, edits)

# ─────────────────────────────────────────────────────────
# API gouv (recherche-entreprises.api.gouv.fr) — côté serveur
# ─────────────────────────────────────────────────────────
def insee_request(q):
    url = "https://recherche-entreprises.api.gouv.fr/search?" + urlencode(
        {"q": q, "page": 1, "per_page": 1}
    )
    req = Request(url, headers={"User-Agent": "FranceRoutage-AnnuaireApp/1.0"})
    try:
        with urlopen(req, timeout=8) as r:
            data = json.loads(r.read().decode("utf-8"))
    except (URLError, HTTPError, TimeoutError):
        return None
    results = data.get("results") or []
    return results[0] if results else None

def parse_insee(ent):
    siege = ent.get("siege") or {}
    return {
        "siren":   ent.get("siren", "") or "",
        "siret":   siege.get("siret", "") or "",
        "nom":     ent.get("nom_complet") or ent.get("nom_raison_sociale") or "",
        "adresse": siege.get("adresse") or siege.get("libelle_voie") or "",
        "cp":      siege.get("code_postal", "") or "",
        "ville":   siege.get("libelle_commune", "") or "",
        "naf":     ent.get("activite_principale", "") or "",
        "statut":  "Actif" if ent.get("etat_administratif") == "A" else "Fermé",
    }

def fetch_by_siren(siren):
    ent = insee_request(siren)
    if not ent:
        return None
    result = parse_insee(ent)
    if result.get("siret", "").replace(" ", "") in SIRET_GENERIQUES_BLOQUES:
        return None
    return result

# SIRET génériques connus (entités "fourre-tout" de l'État, jamais le bon identifiant
# d'une administration précise) — découverts en croisant les correspondances trouvées
# par nom avec des clients clairement différents qui se retrouvaient avec le même SIRET.
SIRET_GENERIQUES_BLOQUES = {
    "11000201100044",  # "Services de l'État pour la facturation électronique" (Chorus Pro)
}

def fetch_by_nom(nom, ville=""):
    q = nom + (" " + ville if ville else "")
    ent = insee_request(q)
    if not ent:
        return None
    nom_insee = (ent.get("nom_complet") or ent.get("nom_raison_sociale") or "").upper()
    nom_search = re.sub(r"[^A-Z0-9\s]", "", nom.upper())
    mots = [m for m in nom_search.split() if len(m) > 3]
    match = not mots or any(m in nom_insee for m in mots)
    if not match:
        return None
    result = parse_insee(ent)
    if result.get("siret", "").replace(" ", "") in SIRET_GENERIQUES_BLOQUES:
        return None
    return result

def calc_tva(siren):
    try:
        key = (12 + 3 * (int(siren) % 97)) % 97
        return f"FR{key:02d}{siren}"
    except (ValueError, TypeError):
        return ""

def grouper_par_nom(clients):
    """Propage SIRET/SIREN/TVA/adresse entre lignes qui partagent le même nom_client
    (ex: toutes les lignes 'BAYARD' avec des CT_Num différents par titre).
    Ne touche PAS au téléphone/email (peuvent légitimement différer par titre)."""
    groupes = {}
    for c in clients:
        nom = (c.get("nom_client") or "").strip().upper()
        if not nom or nom.isdigit() or len(nom) < 3:
            continue
        groupes.setdefault(nom, []).append(c)

    nb_propages = 0
    nb_groupes_completes = 0
    champs_legaux = ["siret", "siren", "tva", "adresse", "code_postal", "ville", "pays"]
    for nom, grp in groupes.items():
        if len(grp) < 2:
            continue
        ref = {}
        for champ in champs_legaux:
            for c in grp:
                if c.get(champ):
                    ref[champ] = c[champ]
                    break
        if not ref:
            continue
        groupe_modifie = False
        for c in grp:
            for champ, val in ref.items():
                if not c.get(champ):
                    c[champ] = val
                    nb_propages += 1
                    groupe_modifie = True
        if groupe_modifie:
            nb_groupes_completes += 1
    return nb_propages, nb_groupes_completes

# ─────────────────────────────────────────────────────────
# Nettoyage de formats (repris de generer.py)
# ─────────────────────────────────────────────────────────
PAYS_CONNUS = {
    "FRANCE":"FRANCE",
    "BELGIQUE":"BELGIQUE","ITALIE":"ITALIE","ITALY":"ITALIE","ALLEMAGNE":"ALLEMAGNE",
    "ESPAGNE":"ESPAGNE","PAYS BAS":"PAYS BAS","PAYS-BAS":"PAYS BAS","LUXEMBOURG":"LUXEMBOURG",
    "PORTUGAL":"PORTUGAL","AUTRICHE":"AUTRICHE","IRLANDE":"IRLANDE","DANEMARK":"DANEMARK",
    "SUEDE":"SUEDE","FINLANDE":"FINLANDE","POLOGNE":"POLOGNE","GRECE":"GRECE",
    "HONGRIE":"HONGRIE","ROUMANIE":"ROUMANIE","BULGARIE":"BULGARIE","CROATIE":"CROATIE",
    "SLOVENIE":"SLOVENIE","SLOVAQUIE":"SLOVAQUIE","REPUBLIQUE TCHEQUE":"REPUBLIQUE TCHEQUE",
    "LITUANIE":"LITUANIE","LETTONIE":"LETTONIE","ESTONIE":"ESTONIE","CHYPRE":"CHYPRE","MALTE":"MALTE",
    "SUISSE":"SUISSE","ANGLETERRE":"ANGLETERRE","ROYAUME-UNI":"ROYAUME-UNI","ROYAUME UNI":"ROYAUME-UNI",
    "UK":"ROYAUME-UNI","MAROC":"MAROC","ALGERIE":"ALGERIE","TUNISIE":"TUNISIE","EGYPTE":"EGYPTE",
    "CANADA":"CANADA","USA":"USA","ETATS-UNIS":"USA","CHINE":"CHINE","JAPON":"JAPON",
    "BOSNIE-HERZEGOVINE":"BOSNIE-HERZEGOVINE",
}

def nettoyer_pays(pays_raw, cp_str):
    """Liste BLANCHE de pays connus : la colonne Pays source contient souvent des
    erreurs de saisie (dates, références dossier, noms de ville/personne)."""
    pays_raw = pays_raw or ""
    is_fr_cp = len(cp_str) == 5 and cp_str.isdigit()
    cle = pays_raw.strip().upper()
    if cle in PAYS_CONNUS:
        return PAYS_CONNUS[cle]
    if is_fr_cp:
        return "FRANCE"
    return ""

def nettoyer_email(email_raw):
    if not email_raw:
        return ""
    valides = [e.strip().lower() for e in email_raw.replace(";", ",").split(",")
               if "@" in e.strip() and "." in e.strip()]
    vues, out = set(), []
    for e in valides:
        if e not in vues:
            vues.add(e); out.append(e)
    return ", ".join(out)

def nettoyer_telephone(tel):
    if not tel:
        return ""
    return re.sub(r"[^\d+]", "", tel)

def nettoyer_siret(siret):
    if not siret:
        return ""
    return re.sub(r"\D", "", siret)

def nettoyer_client_champs(c):
    """Applique le nettoyage de formats sur un dict client (en place). Retourne nb de champs modifiés."""
    nb = 0
    cp = re.sub(r"\D", "", c.get("code_postal", "") or "")
    if cp != c.get("code_postal", ""):
        c["code_postal"] = cp; nb += 1

    pays = nettoyer_pays(c.get("pays", ""), cp)
    if pays != c.get("pays", ""):
        c["pays"] = pays; nb += 1

    email = nettoyer_email(c.get("email", ""))
    if email != c.get("email", ""):
        c["email"] = email; nb += 1

    tel = nettoyer_telephone(c.get("telephone", ""))
    if tel != c.get("telephone", ""):
        c["telephone"] = tel; nb += 1

    siret = nettoyer_siret(c.get("siret", ""))
    if siret != c.get("siret", ""):
        c["siret"] = siret; nb += 1

    # Pattern fréquent : un SIREN (9 chiffres) saisi dans la case SIRET (qui doit en faire 14).
    # On le déplace vers SIREN et on vide le SIRET (invalide tel quel) pour qu'il soit
    # re-recherché correctement au prochain "Vérifier tous" (14 chiffres réels).
    if siret and len(siret) == 9:
        if not c.get("siren"):
            c["siren"] = siret
        c["siret"] = ""
        nb += 1
    elif siret and len(siret) >= 9 and not c.get("siren"):
        c["siren"] = siret[:9]; nb += 1

    if c.get("siren") and not c.get("tva"):
        tva = calc_tva(c["siren"])
        if tva:
            c["tva"] = tva; nb += 1

    nom = (c.get("nom_client") or "").strip()
    if nom and nom != nom.upper() and not nom.isdigit():
        c["nom_client"] = nom.upper(); nb += 1

    return nb

# ─────────────────────────────────────────────────────────
# Vérification batch en tâche de fond
# ─────────────────────────────────────────────────────────
BATCH_STATUS = {"running": False, "done": 0, "total": 0, "completes": 0, "errors": 0}

def champ(client, edits_c, nom):
    return (edits_c.get(nom) or client.get(nom) or "")

def verifier_tous_worker():
    data = load_json(DATA_FILE, {"clients": []})
    clients = data.get("clients", [])
    edits = load_edits()

    BATCH_STATUS.update(running=True, done=0, total=len(clients), completes=0, errors=0)

    for i, c in enumerate(clients):
        num = c["num_CT"]
        e = edits.get(num, {})
        siret_actuel = champ(c, e, "siret")
        siren_actuel = champ(c, e, "siren")
        tva_actuelle = champ(c, e, "tva")
        adr_actuelle = champ(c, e, "adresse")
        tel_actuel   = champ(c, e, "telephone")
        nom = champ(c, e, "nom_client")

        siret_digits = re.sub(r"\D", "", siret_actuel)
        siret_invalide = bool(siret_actuel) and len(siret_digits) != 14
        manquant = not (siret_actuel and tva_actuelle and adr_actuelle and tel_actuel) or siret_invalide
        if not manquant:
            BATCH_STATUS["done"] += 1
            continue

        try:
            insee = None
            if siret_actuel:
                s = re.sub(r"[\s.]", "", siret_actuel)
                if len(s) >= 9:
                    insee = fetch_by_siren(s[:9])
            if not insee and nom and len(nom) >= 2 and not nom.isdigit() and nom != num:
                insee = fetch_by_nom(nom, c.get("ville", ""))

            if insee:
                ee = edits.setdefault(num, {})
                changed = False
                siret_i = insee.get("siret", "")
                siren_i = insee.get("siren") or (siret_i[:9] if siret_i else "")
                if siret_i and siret_i.replace(" ", "") != siret_actuel.replace(" ", ""):
                    ee["siret"] = siret_i; changed = True
                if siren_i and not siren_actuel:
                    ee["siren"] = siren_i; changed = True
                if siren_i and not tva_actuelle:
                    ee["tva"] = calc_tva(siren_i); changed = True
                if insee.get("adresse") and not adr_actuelle:
                    ee["adresse"] = insee["adresse"]; changed = True
                if insee.get("cp") and not champ(c, e, "code_postal"):
                    ee["code_postal"] = insee["cp"]; changed = True
                if insee.get("ville") and not c.get("ville"):
                    ee["ville"] = insee["ville"]; changed = True
                ee["statut_insee"] = insee.get("statut", "")
                ee["naf"] = insee.get("naf", "")
                if changed:
                    hist = ee.setdefault("_history", [])
                    hist.append({"date": datetime.datetime.now().isoformat()[:16], "by": "Auto INSEE (serveur)"})
                    BATCH_STATUS["completes"] += 1
        except Exception:
            BATCH_STATUS["errors"] += 1

        BATCH_STATUS["done"] += 1
        if BATCH_STATUS["done"] % 20 == 0:
            save_edits(edits)
        time.sleep(0.35)  # throttle ~3 req/s, respectueux de l'API gouv

    save_edits(edits)
    BATCH_STATUS["running"] = False

# ─────────────────────────────────────────────────────────
# Routes statiques
# ─────────────────────────────────────────────────────────
@app.route("/")
def index():
    return send_from_directory(SCRIPT_DIR, "index.html")

@app.route("/data.json")
def data_json():
    return send_from_directory(SCRIPT_DIR, "data.json")

@app.route("/<path:filename>")
def static_files(filename):
    full = os.path.join(SCRIPT_DIR, filename)
    if os.path.isfile(full):
        return send_from_directory(SCRIPT_DIR, filename)
    return jsonify({"error": "not found"}), 404

# ─────────────────────────────────────────────────────────
# API
# ─────────────────────────────────────────────────────────
@app.route("/api/insee")
def api_insee():
    siren = request.args.get("siren", "").strip()
    nom = request.args.get("nom", "").strip()
    ville = request.args.get("ville", "").strip()
    try:
        if siren:
            d = fetch_by_siren(siren)
        elif nom:
            d = fetch_by_nom(nom, ville)
        else:
            return jsonify({"ok": False, "error": "siren ou nom requis"}), 400
        return jsonify({"ok": True, "data": d})
    except Exception as ex:
        return jsonify({"ok": False, "error": str(ex)}), 502

@app.route("/api/edits", methods=["GET", "POST"])
def api_edits():
    if request.method == "GET":
        return jsonify(load_edits())
    body = request.get_json(force=True, silent=True) or {}
    save_edits(body)
    return jsonify({"ok": True})

@app.route("/api/verifier-tous", methods=["POST"])
def api_verifier_tous():
    if BATCH_STATUS["running"]:
        return jsonify({"ok": False, "error": "deja en cours"}), 409
    t = threading.Thread(target=verifier_tous_worker, daemon=True)
    t.start()
    return jsonify({"ok": True})

@app.route("/api/verifier-tous/status")
def api_verifier_tous_status():
    return jsonify(BATCH_STATUS)

@app.route("/api/nettoyer", methods=["POST"])
def api_nettoyer():
    with LOCK:
        data = load_json(DATA_FILE, {"clients": [], "stats": {}})
        edits = load_json(EDITS_FILE, {})
        clients = data.get("clients", [])

        nb_propages_nom, nb_groupes = grouper_par_nom(clients)

        clients_modifies = 0
        champs_corriges = 0

        for c in clients:
            num = c["num_CT"]
            e = edits.get(num, {})
            modifie_par_edit = False
            for k, v in e.items():
                if k.startswith("_"):
                    continue
                if v and c.get(k) != v:
                    c[k] = v
                    champs_corriges += 1
                    modifie_par_edit = True

            nb_format = nettoyer_client_champs(c)
            champs_corriges += nb_format
            if modifie_par_edit or nb_format > 0:
                clients_modifies += 1

        data["stats"]["date_generation"] = datetime.datetime.now().strftime("%d/%m/%Y à %H:%M")
        save_json(DATA_FILE, data)

        # archive les corrections fusionnées, repart propre
        if edits:
            backup = os.path.join(SCRIPT_DIR, f"edits_backup_{int(time.time())}.json")
            shutil.copy(EDITS_FILE, backup) if os.path.exists(EDITS_FILE) else None
            save_json(EDITS_FILE, {})

    return jsonify({"ok": True, "clients_modifies": clients_modifies, "champs_corriges": champs_corriges,
                     "groupes_noms_completes": nb_groupes, "champs_propages_par_nom": nb_propages_nom})

if __name__ == "__main__":
    print("=" * 55)
    print("  Annuaire Dynamique v6 — Serveur Flask")
    print("=" * 55)
    print(f"  data.json  : {'OK' if os.path.exists(DATA_FILE) else 'MANQUANT (lance generer.py)'}")
    print(f"  edits.json : {'OK' if os.path.exists(EDITS_FILE) else 'sera créé au premier usage'}")
    print("  -> http://localhost:7000/")
    print("  🔍 Vérification INSEE automatique démarrée en arrière-plan (pas besoin de cliquer)")
    threading.Thread(target=verifier_tous_worker, daemon=True).start()
    app.run(host="0.0.0.0", port=7000, debug=False, threaded=True)
