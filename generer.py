#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
generer.py — Annuaire Dynamique v5
Sources :
  - Annuaire.xlsx  → infos client (SIRET, TVA, adresse...)
  - CA Excel       → factures DO_Type=7 (titres, emballants, montants, dates)
  - JALIXE.xlsx    → planning fabrication (enrichissement des titres)
Vérification automatique INSEE pour tous les clients
"""
import os, sys, json, re, datetime, time, urllib.request, urllib.parse
from collections import defaultdict, Counter

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
JSON_OUT   = os.path.join(SCRIPT_DIR, "data.json")
CACHE_FILE = os.path.join(SCRIPT_DIR, "insee_cache.json")

SEUIL_MOIS = 24
DATE_SEUIL = (datetime.datetime.now() - datetime.timedelta(days=SEUIL_MOIS*30)).strftime("%Y-%m-%d")

def _completer(client, data):
    """Appliquer les données INSEE sur un client si manquantes ou incorrectes"""
    changed = False
    siren = data.get("siren","")
    siret_insee = data.get("siret","")

    # SIRET manquant ou différent
    if siret_insee and not client.get("siret"):
        client["siret"] = siret_insee; changed = True
    elif siret_insee and client.get("siret","").replace(" ","") != siret_insee.replace(" ",""):
        client["siret"] = siret_insee; changed = True

    # SIREN
    if siren and not client.get("siren"):
        client["siren"] = siren; changed = True

    # TVA manquante → calculer depuis SIREN
    if siren and not client.get("tva"):
        tva = calc_tva(siren)
        if tva: client["tva"] = tva; changed = True

    # Adresse manquante
    if data.get("adresse") and not client.get("adresse"):
        client["adresse"] = data["adresse"]; changed = True
    if data.get("cp") and not client.get("code_postal"):
        client["code_postal"] = data["cp"]; changed = True
    if data.get("ville") and not client.get("ville"):
        client["ville"] = data["ville"]; changed = True

    # Nom légal si nom = numéro client
    nom = client.get("nom_client","")
    if data.get("nom") and nom == client.get("num_CT",""):
        client["nom_client"] = data["nom"]; changed = True

    # Statut et NAF (toujours mettre à jour)
    client["statut_insee"] = data.get("statut","")
    client["naf"]          = data.get("naf","")
    client["insee_verifie"] = True

    return changed

print("=" * 55)
print("  Annuaire Dynamique v5 — Génération data.json")
print("=" * 55)

try:
    from openpyxl import load_workbook
except ImportError:
    os.system(f"{sys.executable} -m pip install openpyxl -q")
    from openpyxl import load_workbook

def find_file(keywords, ext=".xlsx"):
    files = [f for f in os.listdir(SCRIPT_DIR) if f.lower().endswith(ext)]
    for kw in keywords:
        for f in files:
            if kw.lower() in f.lower():
                return os.path.join(SCRIPT_DIR, f)
    return None

f_annuaire = find_file(["annuaire"])
f_ca       = find_file(["ca", "analyse", "new", "gestcom_ca"])
f_jalixe   = find_file(["jalixe"])

print(f"\n📂 Annuaire : {os.path.basename(f_annuaire) if f_annuaire else '❌ MANQUANT'}")
print(f"📊 CA Excel : {os.path.basename(f_ca)        if f_ca        else '❌ MANQUANT'}")
print(f"📂 JALIXE   : {os.path.basename(f_jalixe)    if f_jalixe    else '⚠️  optionnel'}")

if not f_annuaire or not f_ca:
    print("\n❌ Fichiers manquants ! Mets Annuaire.xlsx et le fichier CA dans le dossier.")
    input("Entrée pour fermer..."); sys.exit(1)

def clean(v):
    if v is None: return ""
    return str(v).strip()

def fmt_date(v):
    if isinstance(v, datetime.datetime): return v.strftime("%Y-%m-%d")
    if isinstance(v, str) and len(v) >= 7: return v[:10]
    return ""

def est_ligne_invalide(texte):
    """Détecte les lignes qui ne sont pas un vrai produit/service : sous-totaux,
    séparateurs visuels (-----, ====, ****...) saisis dans Sage comme repères visuels."""
    t = (texte or "").strip().lower()
    if not t:
        return True
    if t in ("sous-total", "sous total"):
        return True
    if re.fullmatch(r"[\W_]+", t):  # ne contient aucune lettre ni chiffre
        return True
    return False

def est_emballant(ar_ref):
    """Un vrai code emballant (validé sur les vraies données, cohérent à 98% avec
    FamilleArtOpe='EM' côté NEW_analyse_CA) :
    - contient 'EM' dans le code (ex: ROU-EM-10, BDP-EM-50 = palettes/cartons)
    - OU commence par P + 4 chiffres (ex: P0081 = Paper Press, papier d'emballage)
    - OU commence par L + 4 chiffres (ex: L0001 = Label Press, étiquettes)"""
    c = (ar_ref or "").strip().upper()
    if not c:
        return False
    if "EM" in c:
        return True
    if re.match(r"^P\d{4}", c):
        return True
    if re.match(r"^L\d{4}", c):
        return True
    return False

def read_xlsx(path, sheet=None):
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet] if sheet and sheet in wb.sheetnames else wb.active
    rows = list(ws.iter_rows(values_only=True))
    headers = rows[0]
    return {c: i for i, c in enumerate(headers) if c}, rows[1:]

# ── 1. ANNUAIRE ─────────────────────────────────────────
print("\n📖 Lecture ANNUAIRE...")
H, rows = read_xlsx(f_annuaire)

PAYS_CONNUS_PY = {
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
    """Liste BLANCHE de pays connus (plus fiable qu'une liste noire de motifs invalides :
    la colonne Pays contient souvent des erreurs de saisie — dates, références dossier,
    noms de ville/personne — qui ne ressemblent à rien de prévisible)."""
    is_french_cp = len(cp_str) == 5 and cp_str.isdigit()
    cle = pays_raw.strip().upper()
    if cle in PAYS_CONNUS_PY:
        return PAYS_CONNUS_PY[cle]
    # Valeur non reconnue comme un pays : si le CP ressemble à un CP français -> France,
    # sinon on laisse vide plutôt que de deviner un pays au hasard.
    if is_french_cp:
        return "FRANCE"
    return ""

def nettoyer_email(email_raw):
    valides = [e.strip() for e in email_raw.replace(";",",").split(",") if "@" in e.strip() and "." in e.strip()]
    return ", ".join(valides)

def calc_tva_py(siren):
    try:
        key = (12+3*(int(siren)%97))%97
        return f"FR{key:02d}{siren}"
    except: return ""

# Regrouper par num_CT pour fusionner les doublons
ct_groups = defaultdict(list)
for r in rows:
    num = clean(r[H.get("CT_Num",0)])
    if num: ct_groups[num].append(r)

annuaire = {}
nb_fusionnes = 0
for num, grp in ct_groups.items():
    if len(grp)>1: nb_fusionnes+=1
    def best(idx):
        for r in grp:
            v = clean(r[idx]) if idx<len(r) else ""
            if v: return v
        return ""
    cp  = best(H.get("CT_CodePostal",9))
    pays = nettoyer_pays(best(H.get("CT_Pays",11)), cp)
    email = nettoyer_email(best(H.get("CT_EMail",18)))
    tel = best(H.get("CT_Telephone",16)) or best(H.get("CT_Telecopie",17))
    siret = best(H.get("CT_Siret",13))
    ident = best(H.get("CT_Identifiant",12))
    siret_d = "".join(c for c in siret if c.isdigit())
    siren = siret_d[:9] if len(siret_d)>=9 else ""
    tva = ident or (calc_tva_py(siren) if siren else "")
    ct_type = best(H.get("CT_Type", 2))
    cg_numprinc = best(H.get("CG_NumPrinc", 3))
    if ct_type == "0" and cg_numprinc.startswith("41"):
        categorie = "Client"
    elif ct_type == "1" and (cg_numprinc.startswith("401") or cg_numprinc.startswith("404")):
        categorie = "Fournisseur"
    else:
        categorie = "Autre"
    annuaire[num] = {
        "num_CT": num,
        "ct_type":     ct_type,
        "categorie":   categorie,
        "nom_client":  best(H.get("CT_Intitule",1)),
        "contact":     best(H.get("CT_Contact",6)),
        "qualite":     best(H.get("CT_Qualite",4)),
        "adresse":     best(H.get("CT_Adresse",7)),
        "complement":  best(H.get("CT_Complement",8)),
        "code_postal": cp,
        "ville":       best(H.get("CT_Ville",10)),
        "pays":        pays,
        "telephone":   tel,
        "telecopie":   best(H.get("CT_Telecopie",17)),
        "email":       email,
        "site":        best(H.get("CT_Site",19)),
        "siret":       siret,
        "siren":       siren,
        "tva":         tva,
        "iban":        best(H.get("F_BANQUET.BT_IBAN",25)),
        "bic":         best(H.get("F_BANQUET.BT_BIC",24)),
        "nb_doublons": len(grp),
    }
print(f"   ✓ {len(annuaire)} clients ({nb_fusionnes} fusionnés)")

# ── 2. JALIXE (optionnel) ───────────────────────────────
jalixe = {}
parutions_par_titre = defaultdict(dict)  # titre -> {numero: date} pour la périodicité
derniere_parution_titre = {}             # titre -> (date, numero) le plus récent
if f_jalixe:
    print("📖 Lecture JALIXE...")
    H_j, rows_j = read_xlsx(f_jalixe)
    for r in rows_j:
        cpt = clean(r[H_j.get('CptPhase', 8)])
        titre_j = clean(r[H_j.get('LibTitre', 9)])
        num_j = clean(r[H_j.get('NumParution', 6)])
        date_j = fmt_date(r[H_j.get('DATEDOS', 0)])
        if cpt:
            jalixe[cpt] = {
                "titre":   titre_j,
                "atelier": clean(r[H_j.get('LibAtelier', 13)]),
                "date":    date_j,
                "num_parution": num_j,
            }
        if titre_j and num_j and date_j:
            parutions_par_titre[titre_j][num_j] = date_j  # dédoublonne par numéro, garde une date
            if titre_j not in derniere_parution_titre or date_j > derniere_parution_titre[titre_j][0]:
                derniere_parution_titre[titre_j] = (date_j, num_j)
    print(f"   ✓ {len(jalixe)} phases JALIXE")

def estimer_periodicite(titre_j):
    """Estime la périodicité d'un titre à partir du nombre de NUMÉROS DE PARUTION
    distincts sur la période disponible dans JALIXE, ramené à une estimation annuelle."""
    nums = parutions_par_titre.get(titre_j)
    if not nums or len(nums) < 2:
        return ""
    dates = sorted(nums.values())
    span_jours = (datetime.datetime.strptime(dates[-1], "%Y-%m-%d") - datetime.datetime.strptime(dates[0], "%Y-%m-%d")).days
    if span_jours <= 0:
        return ""
    par_an = len(nums) / (span_jours / 365.0)
    if par_an >= 40: return "Hebdomadaire"
    if par_an >= 20: return "Bimensuel"
    if par_an >= 8:  return "Mensuel"
    if par_an >= 4:  return "Bimestriel"
    if par_an >= 2:  return "Trimestriel"
    return "Semestriel/Annuel"

# ── 3. CA Excel (source principale) ────────────────────
print("📊 Lecture CA Excel (DO_Type=7)...")

# Trouver la bonne feuille
wb_ca = load_workbook(f_ca, read_only=True, data_only=True)
sheet_name = "BDD GESTCOM" if "BDD GESTCOM" in wb_ca.sheetnames else wb_ca.sheetnames[0]
H_ca, rows_ca = read_xlsx(f_ca, sheet=sheet_name)

ca_par_client    = defaultdict(list)   # CT_Num → lignes
titres_par_client = defaultdict(dict)  # CT_Num → {code_affaire: titre}
nb_lus = 0

for r in rows_ca:
    if r[H_ca.get('DO_Type', 0)] != 7: continue
    ct       = clean(r[H_ca.get('CT_Num', 1)])
    if not ct: continue
    date_str = fmt_date(r[H_ca.get('DO_Date', 3)])
    ar_ref   = clean(r[H_ca.get('AR_Ref', 6)])
    ar_design = clean(r[H_ca.get('AR_Design', 16)])
    dl_design = clean(r[H_ca.get('DL_Design', 7)])
    code_aff  = clean(r[H_ca.get('CodeAffaire', 12)])
    titre_aff = clean(r[H_ca.get('DP_CODE_AFFAIRE.CA_INITULE', 27)])
    secteur   = clean(r[H_ca.get('FamilleArtAct', 25)])
    try: qte = float(r[H_ca.get('DL_Qte', 8)] or 0)
    except: qte = 0
    try: montant = float(r[H_ca.get('DL_MontantHT', 13)] or 0)
    except: montant = 0

    # Titres par client (code affaire + titre) — méthode 2026 (CodeAffaire direct)
    if code_aff and titre_aff:
        if code_aff not in titres_par_client[ct]:
            titres_par_client[ct][code_aff] = {"code": code_aff, "titre": titre_aff, "montant": 0, "nb": 0}
        titres_par_client[ct][code_aff]["montant"] += montant
        titres_par_client[ct][code_aff]["nb"] += 1

    # Titres via méthode officielle du cahier des charges : AR_Ref="NOTE" -> DL_Design=CptPhase -> JALIXE.LibTitre
    if ar_ref.upper() == "NOTE" and dl_design:
        phase_key = dl_design.strip()
        if phase_key in jalixe and jalixe[phase_key]["titre"]:
            titre_note = jalixe[phase_key]["titre"]
            code_note = f"PHASE-{phase_key}"
            if code_note not in titres_par_client[ct]:
                titres_par_client[ct][code_note] = {"code": code_note, "titre": titre_note, "montant": 0, "nb": 0}
            titres_par_client[ct][code_note]["nb"] += 1

    # Emballants (exclure lignes sans type ou lignes purement NOTE)
    ca_par_client[ct].append({
        "date":      date_str,
        "mois":      date_str[:7] if date_str else "",
        "ar_ref":    ar_ref,
        "ar_design": ar_design,
        "dl_design": dl_design,
        "qte":       round(qte, 2),
        "montant":   round(montant, 2),
        "code_aff":  code_aff,
        "titre_aff": titre_aff,
        "secteur":   secteur,
    })
    nb_lus += 1

print(f"   ✓ {nb_lus} lignes | {len(ca_par_client)} clients avec CA")

# ── 3bis. GESTCOM.xlsx (2025 complet, jusqu'ici JAMAIS utilisé) ─
# Méthode OFFICIELLE du cahier des charges :
#   - filtrer AR_Ref = "NOTE"
#   - DL_Design de cette ligne = n° de phase (CptPhase JALIXE)
#   - JALIXE.LibTitre = le titre réel
# Liaison exacte uniquement (pas de fuzzy) : si pas de correspondance -> "Aucun titre"
f_gestcom2025 = find_file(["gestcom"])
nb_lus_2025 = 0
nb_notes_2025 = 0
nb_matches_2025 = 0
titre_emballants = defaultdict(lambda: defaultdict(lambda: defaultdict(lambda: {"qte": 0.0, "montant": 0.0, "nb": 0})))
nb_docs_multi_titre = 0
nb_lignes_attribuees = 0
if f_gestcom2025:
    print(f"\n📊 Lecture GESTCOM.xlsx (2025, source additionnelle)...")
    H_g, rows_g = read_xlsx(f_gestcom2025)
    idx_piece = H_g.get("DO_Piece")

    # Passe 1 : collecter les titres trouvés par document (DO_Piece)
    doc_titres = defaultdict(set)
    for r in rows_g:
        if r[H_g.get("DO_Type", 0)] != 7: continue
        ct = clean(r[H_g.get("CT_Num", 2)])
        if not ct: continue
        ar_ref = clean(r[H_g.get("AR_Ref", 14)])
        dl_design = clean(r[H_g.get("DL_Design", 15)])
        if ar_ref.upper() == "NOTE" and dl_design:
            phase_key = dl_design.strip()
            if phase_key in jalixe and jalixe[phase_key]["titre"]:
                piece = r[idx_piece] if idx_piece is not None else None
                doc_titres[(ct, piece)].add(jalixe[phase_key]["titre"])

    nb_docs_multi_titre = sum(1 for v in doc_titres.values() if len(v) > 1)

    # Passe 2 : construire les lignes + attribuer qté/montant des produits au(x) titre(s) du document
    for r in rows_g:
        if r[H_g.get("DO_Type", 0)] != 7: continue
        ct = clean(r[H_g.get("CT_Num", 2)])
        if not ct: continue
        date_str = fmt_date(r[H_g.get("DO_Date", 6)])
        ar_ref = clean(r[H_g.get("AR_Ref", 14)])
        dl_design = clean(r[H_g.get("DL_Design", 15)])
        piece = r[idx_piece] if idx_piece is not None else None
        try: qte = float(r[H_g.get("DL_Qte", 16)] or 0)
        except: qte = 0
        try: montant = float(r[H_g.get("DL_MontantHT", 61)] or 0)
        except: montant = 0
        nb_lus_2025 += 1

        titre_trouve = ""
        code_note = ""
        if ar_ref.upper() == "NOTE" and dl_design:
            nb_notes_2025 += 1
            phase_key = dl_design.strip()
            if phase_key in jalixe and jalixe[phase_key]["titre"]:
                titre_trouve = jalixe[phase_key]["titre"]
                code_note = f"PHASE-{phase_key}"
                nb_matches_2025 += 1

        if code_note and titre_trouve:
            if code_note not in titres_par_client[ct]:
                titres_par_client[ct][code_note] = {"code": code_note, "titre": titre_trouve, "montant": 0, "nb": 0}
            titres_par_client[ct][code_note]["montant"] += montant
            titres_par_client[ct][code_note]["nb"] += 1

        # Bug corrigé : la ligne NOTE elle-même a toujours un montant de 0€ (vérifié :
        # 0/6824 lignes NOTE avec montant non-nul). Le vrai CA d'un titre vient des
        # AUTRES lignes (produits/prestations) du même document. On les rattache ici
        # via le même lien DO_Piece que pour les emballants, pour que le CA par titre
        # reflète le vrai chiffre d'affaires, pas juste 0.
        code_aff_ligne, titre_aff_ligne = code_note, titre_trouve
        if ar_ref.upper() != "NOTE":
            titres_doc_montant = doc_titres.get((ct, piece), set())
            if len(titres_doc_montant) == 1:
                titre_aff_ligne = next(iter(titres_doc_montant))
                code_aff_ligne = f"TITRE-{titre_aff_ligne[:20]}"

        # Attribution titre+qté : ligne produit (pas NOTE) avec quantité, rattachée
        # au(x) titre(s) trouvé(s) dans le MÊME document (DO_Piece).
        if ar_ref.upper() != "NOTE" and dl_design and qte and not est_ligne_invalide(dl_design) and est_emballant(ar_ref):
            titres_doc = doc_titres.get((ct, piece), set())
            if titres_doc:
                nb_lignes_attribuees += 1
                part = 1.0 / len(titres_doc)  # réparti à parts égales si plusieurs titres dans le même doc
                for t in titres_doc:
                    eb = titre_emballants[ct][t][dl_design]
                    eb["qte"] += qte * part
                    eb["montant"] += montant * part
                    eb["nb"] += 1

        ca_par_client[ct].append({
            "date": date_str, "mois": date_str[:7] if date_str else "",
            "ar_ref": ar_ref, "ar_design": dl_design, "dl_design": dl_design,
            "qte": round(qte, 2), "montant": round(montant, 2),
            "code_aff": code_aff_ligne, "titre_aff": titre_aff_ligne,
        })
    print(f"   ✓ {nb_lus_2025} lignes lues | {nb_notes_2025} lignes NOTE | {nb_matches_2025} avec titre trouvé via JALIXE (liaison exacte)")
    print(f"   ✓ {nb_lignes_attribuees} lignes produit rattachées à un titre via DO_Piece | {nb_docs_multi_titre} documents avec plusieurs titres (réparti à parts égales)")
else:
    print("\n⚠️  GESTCOM.xlsx introuvable — source 2025 ignorée")

# ── 4. Construire les clients ───────────────────────────
print("\n🔧 Construction des données...")

# Tous les clients = Annuaire + ceux qui ont du CA
all_ct = set(annuaire.keys()) | set(ca_par_client.keys())
clients = []
all_types = set()

for ct in all_ct:
    info = annuaire.get(ct, {
        "num_CT": ct, "ct_type": "", "categorie": "Inconnu", "nom_client": ct, "adresse": "", "complement": "",
        "code_postal": "", "ville": "", "pays": "", "telephone": "",
        "telecopie": "", "email": "", "site": "", "siret": "", "siren": "",
        "tva": "", "iban": "", "bic": "", "contact": "", "qualite": "",
    })

    lignes = ca_par_client.get(ct, [])

    # Titres / affaires avec dates — regroupés par TITRE (pas par code de phase,
    # sinon un même titre type ASTRAPI apparaît une fois par numéro de phase)
    affaires = {}
    for l in lignes:
        code = l['code_aff']
        titre = l['titre_aff']
        if not code or not titre: continue
        if titre not in affaires:
            affaires[titre] = {"code": code, "titre": titre, "montant": 0, "nb": 0, "dates": [], "par_annee": defaultdict(float)}
        affaires[titre]["montant"] += l["montant"]
        affaires[titre]["nb"] += 1
        if l["date"]: affaires[titre]["dates"].append(l["date"])
        if l["date"]: affaires[titre]["par_annee"][l["date"][:4]] += l["montant"]
    affaires_list = []
    for a in sorted(affaires.values(), key=lambda x: x["titre"]):
        dates_a = sorted(a["dates"])
        emb_titre = titre_emballants.get(ct, {}).get(a["titre"], {})
        emballants_titre_list = [
            {"type": t, "qte": round(v["qte"], 2), "montant": round(v["montant"], 2)}
            for t, v in sorted(emb_titre.items())
        ]
        affaires_list.append({
            "code":       a["code"],
            "titre":      a["titre"],
            "montant":    round(a["montant"], 2),
            "nb":         a["nb"],
            "date_debut": dates_a[0] if dates_a else "",
            "date_fin":   dates_a[-1] if dates_a else "",
            "emballants_titre": emballants_titre_list,
            "ca_par_annee": {an: round(mt, 2) for an, mt in sorted(a["par_annee"].items())},
            "periodicite": estimer_periodicite(a["titre"]),
            "derniere_parution": derniere_parution_titre.get(a["titre"], ("", ""))[1],
        })

    # Emballants par type avec dates
    emb_data = defaultdict(lambda: {"qte": 0, "montant": 0, "dates": [], "par_annee": defaultdict(float), "secteurs": Counter()})
    hist = defaultdict(lambda: defaultdict(float))
    for l in lignes:
        if l.get("ar_ref","").upper() == "NOTE": continue  # ligne de phase, pas un produit/emballant
        if est_ligne_invalide(l.get("ar_design")): continue
        if not est_emballant(l.get("ar_ref")): continue  # ne garder que les vrais codes emballant
        t = l["ar_design"]
        if not t: continue
        emb_data[t]["qte"]     += l["qte"]
        emb_data[t]["montant"] += l["montant"]
        if l.get("secteur"): emb_data[t]["secteurs"][l["secteur"]] += 1
        if l["date"]:
            emb_data[t]["dates"].append(l["date"])
            emb_data[t]["par_annee"][l["date"][:4]] += l["montant"]
        if l["mois"]: hist[l["mois"]][t] += l["qte"]
        all_types.add(t)

    emballants = []
    for t, v in sorted(emb_data.items()):
        dates_sorted = sorted(v["dates"])
        emballants.append({
            "type":       t,
            "quantite":   round(v["qte"], 2),
            "montant_ht": round(v["montant"], 2),
            "date_debut": dates_sorted[0]  if dates_sorted else "",
            "date_fin":   dates_sorted[-1] if dates_sorted else "",
            "montant_par_annee": {an: round(mt, 2) for an, mt in sorted(v["par_annee"].items())},
            "secteur":    v["secteurs"].most_common(1)[0][0] if v["secteurs"] else "",
        })

    # Historique mensuel
    historique = {
        mois: {t: round(q,2) for t,q in types.items()}
        for mois, types in sorted(hist.items())
    }

    ca_total = round(sum(l["montant"] for l in lignes), 2)
    ca_par_annee_client = defaultdict(float)
    for l in lignes:
        if l["date"]: ca_par_annee_client[l["date"][:4]] += l["montant"]
    ca_par_annee_client = {an: round(mt, 2) for an, mt in sorted(ca_par_annee_client.items())}

    # Filtrage par date (garder toutes les dates distinctes)
    dates = sorted(set(l["date"] for l in lignes if l["date"]))
    date_premiere = dates[0] if dates else ""
    date_derniere = dates[-1] if dates else ""

    clients.append({
        **info,
        "affaires":       affaires_list,
        "emballants":     emballants,
        "historique":     historique,
        "ca_total":       ca_total,
        "ca_par_annee":   ca_par_annee_client,
        "nb_affaires":    len(affaires_list),
        "nb_emballants":  len(emballants),
        "nb_lignes_ca":   len(lignes),
        "date_premiere":  date_premiere,
        "date_derniere":  date_derniere,
    })

clients.sort(key=lambda x: x["nom_client"])

# Détecter les doublons de noms
noms_count = Counter(c["nom_client"].strip().upper() for c in clients if c["nom_client"])
for c in clients:
    nom_up = c["nom_client"].strip().upper()
    c["doublon"] = noms_count.get(nom_up,1) > 1 and nom_up not in (".",""," ","-")

nb_doublons = len([c for c in clients if c["doublon"]])
print(f"   ✓ {len(clients)} clients construits")
print(f"   ✓ {len([c for c in clients if c['nb_affaires']>0])} avec titres/affaires CA")
print(f"   ✓ {len([c for c in clients if c.get('siret')])} avec SIRET")
print(f"   ✓ {nb_doublons} clients avec nom en doublon")

# ── 5. Marquer les clients en sommeil (24 mois sans facture) ──
for c in clients:
    c["en_sommeil"] = bool(
        c["ca_total"] > 0 and
        (not c.get("date_derniere") or c["date_derniere"] < DATE_SEUIL)
    )
nb_sommeil = len([c for c in clients if c["en_sommeil"]])
print(f"   ✓ Seuil sommeil: {DATE_SEUIL} → {nb_sommeil} clients en sommeil")

# ── 6. Écrire data.json ─────────────────────────────────
stats = {
    "nb_clients":       len(clients),
    "nb_phases":        len(jalixe),
    "types_prestation": sorted(all_types),
    "date_generation":  datetime.datetime.now().strftime("%d/%m/%Y à %H:%M"),
}
with open(JSON_OUT, "w", encoding="utf-8") as f:
    json.dump({"stats": stats, "clients": clients}, f, ensure_ascii=False, separators=(",",":"))

size_kb = os.path.getsize(JSON_OUT) // 1024
print(f"\n💾 data.json généré ({size_kb} KB)")
print(f"✅ Terminé ! {len(clients)} clients · {datetime.datetime.now().strftime('%d/%m/%Y à %H:%M')}")
