#!/usr/bin/env python3
"""Transforme un export Excel « statistiques / caisse » de Planity en fichier
d'écritures comptables au format FEC (18 colonnes, tabulations) à importer dans
Bleez avec le modèle « 01 - FEC (18 colonnes) à utiliser par défaut ».

Une écriture par jour : ventes HT (prestations / produits / divers, par taux de
TVA) et TVA collectée au crédit, règlements par mode de paiement au débit.
Les mouvements d'espèces (remise en banque, dépôt, retrait) font l'objet
d'écritures séparées.

Usage :
    python planity_vers_bleez.py export.xlsx -o Planity_2026-09_FEC.txt [--config comptes.json]

Dépendance : openpyxl
"""
import argparse
import csv
import datetime as dt
import json
import re
import sys
import unicodedata
from collections import OrderedDict, defaultdict
from decimal import Decimal, ROUND_HALF_UP

try:
    import openpyxl
except ImportError:  # pragma: no cover
    sys.exit("Le module openpyxl est requis : pip install openpyxl")

CENT = Decimal("0.01")
ZERO = Decimal("0")

CONFIG_DEFAUT = {
    "journal": "CAI",
    "journal_libelle": "Caisse Planity",
    "intitules": {},       # intitulé imposé pour un compte : {"706": "Prestations coiffure"}
    "ventes": {            # une valeur simple, ou un objet par taux : {"defaut": "706", "5.5": "70601"}
        "prestations": "706",
        "produits": "707",
        "divers": "708",
    },
    "tva": {"defaut": "44571"},   # par taux possible : {"defaut": "44571", "20": "445712", "5.5": "445711"}
    "reglements": {
        "Espèces": "53",
        "CB": "5115",
        "CB Tap to Pay Stripe": "5115",
        "Amex": "5115",
        "Paiement en ligne": "5116",
        "Paiement en plusieurs fois": "5116",
        "Chèque": "5112",
        "Virement": "511",
        "Carte cadeau à l'usage": "4191",
        "Cure": "4191",
        "Carte cadeau à la vente": "471",
        "Autres": "471",
    },
    "pourboires": "467",
    "virements_internes": "580",
    "attente": "471",
}
# Modes de paiement dont le traitement comptable dépend du dossier : à signaler s'ils sont utilisés.
# Intitulé de compte par défaut selon le mode de paiement (clés normalisées).
ROLES_MODES = {
    "especes": "Caisse",
    "cb": "Cartes bancaires a encaisser",
    "cb tap to pay stripe": "Cartes bancaires a encaisser",
    "amex": "Cartes bancaires a encaisser",
    "paiement en ligne": "Paiements en ligne a encaisser",
    "paiement en plusieurs fois": "Paiements en ligne a encaisser",
    "cheque": "Cheques a encaisser",
    "virement": "Valeurs a l'encaissement",
    "carte cadeau a l'usage": "Clients - Avances et acomptes recus",
    "cure": "Clients - Avances et acomptes recus",
}
MODES_A_VERIFIER = {"carte cadeau a l'usage", "carte cadeau a la vente", "cure", "autres", "virement"}


# ---------------------------------------------------------------- utilitaires
def norm(s):
    """Clé de comparaison : minuscules, sans accent, espaces et apostrophes normalisés."""
    if s is None:
        return ""
    s = str(s).replace("\u2019", "'").replace("\xa0", " ")
    s = unicodedata.normalize("NFKD", s)
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", s).strip().lower()


def sans_accents(s):
    s = unicodedata.normalize("NFKD", str(s).replace("\u2019", "'"))
    return "".join(c for c in s if not unicodedata.combining(c))


def dec(v):
    if v is None or v == "":
        return ZERO
    if isinstance(v, (int, float, Decimal)):
        return Decimal(str(v)).quantize(CENT, rounding=ROUND_HALF_UP)
    s = str(v).replace("\xa0", "").replace(" ", "").replace("€", "").replace(",", ".")
    try:
        return Decimal(s).quantize(CENT, rounding=ROUND_HALF_UP)
    except Exception:
        return ZERO


def parse_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, str):
        s = v.strip()
        for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y"):
            try:
                return dt.datetime.strptime(s, fmt).date()
            except ValueError:
                pass
    return None


def cle_taux(texte):
    """'TVA 5,50%' -> '5.5' ; 'Total HT 20,00%' -> '20'."""
    m = re.search(r"(\d+(?:[.,]\d+)?)\s*%", str(texte))
    if not m:
        return None
    d = Decimal(m.group(1).replace(",", ".")).normalize()
    return format(d, "f")


def lib_taux(t):
    return t.replace(".", ",") + "%"


def fusion(base, extra):
    out = dict(base)
    for k, v in (extra or {}).items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = fusion(out[k], v)
        else:
            out[k] = v
    return out


def compte_par_taux(valeur, taux, defaut):
    if isinstance(valeur, dict):
        return str(valeur.get(taux) or valeur.get("defaut") or valeur.get("default") or defaut)
    return str(valeur or defaut)


# ---------------------------------------------------------------- lecture
def feuilles(wb):
    return {norm(ws.title): ws for ws in wb.worksheets}


def lignes(ws):
    rows = list(ws.iter_rows(values_only=True))
    # première ligne non vide = en-têtes
    while rows and not any(c not in (None, "") for c in rows[0]):
        rows.pop(0)
    if not rows:
        return [], []
    return list(rows[0]), rows[1:]


def noms_colonne_a(ws):
    if ws is None:
        return set()
    _, rows = lignes(ws)
    return {norm(r[0]) for r in rows if r and r[0] not in (None, "") and norm(r[0]) != "total"}


def lire(path):
    try:
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    except Exception as e:
        sys.exit(f"Impossible d'ouvrir « {path} » comme classeur Excel (.xlsx) : {e}. "
                 "Planity doit fournir l'export au format Excel ; un .xls ou un .csv est à réenregistrer en .xlsx.")
    f = feuilles(wb)
    alertes = []

    ws_synth = f.get("synthese")
    ws_tick = f.get("tickets")
    if ws_synth is None or ws_tick is None:
        sys.exit("Ce fichier ne ressemble pas à l'export Planity attendu : onglets « Synthèse » et "
                 "« Tickets » introuvables. Onglets trouvés : " + ", ".join(ws.title for ws in wb.worksheets))

    # --- catalogues pour distinguer prestations / produits / cartes cadeaux
    produits_vendus = noms_colonne_a(f.get("stats produits"))
    prestas_vendues = noms_colonne_a(f.get("stats prestas"))
    produits_cat = produits_vendus | noms_colonne_a(f.get("nbre de produits par collab")) \
        | noms_colonne_a(f.get("ca produits par collab"))
    prestas_cat = prestas_vendues | noms_colonne_a(f.get("nbre de prestas par collab")) \
        | noms_colonne_a(f.get("ca prestations par collab"))
    cartes = noms_colonne_a(f.get("stats cartes cadeaux"))
    cures = noms_colonne_a(f.get("stats cures"))

    def categorie(lib):
        k = norm(lib)
        if k in produits_vendus and k not in prestas_vendues:
            return "produits"
        if k in prestas_vendues and k not in produits_vendus:
            return "prestations"
        if k in cartes:
            return "cartes_cadeaux"
        if k in cures:
            return "cures"
        if k in produits_cat and k not in prestas_cat:
            return "produits"
        if k in prestas_cat and k not in produits_cat:
            return "prestations"
        if k in produits_cat and k in prestas_cat:
            return "ambigu"
        return "divers"

    # --- Tickets : ventes par jour / catégorie / taux
    entetes, rows = lignes(ws_tick)
    h = [norm(x) for x in entetes]

    def col(*noms):
        for n in noms:
            if n in h:
                return h.index(n)
        return None

    c_date, c_lib = col("date"), col("libelle")
    c_deb, c_cred = col("debit ttc"), col("credit ttc")
    if None in (c_date, c_lib, c_cred):
        sys.exit("Onglet « Tickets » : colonnes Date / Libellé / Crédit TTC introuvables.")
    c_tva, c_ht = {}, {}
    for i, name in enumerate(h):
        t = cle_taux(name)
        if t is None:
            continue
        if name.startswith("tva"):
            c_tva[t] = i
        elif "ht" in name:
            c_ht[t] = i
    taux = sorted(set(c_tva) | set(c_ht), key=Decimal)

    ventes = defaultdict(lambda: defaultdict(lambda: ZERO))   # jour -> (cat, taux) -> HT
    tva = defaultdict(lambda: defaultdict(lambda: ZERO))      # jour -> taux -> TVA
    ttc_cat = defaultdict(lambda: defaultdict(lambda: ZERO))  # jour -> cat -> TTC
    hors_ca = defaultdict(lambda: defaultdict(lambda: ZERO))  # jour -> cat (cartes/cures) -> TTC
    nb_lignes, incoherentes, ambigus, divers = 0, 0, set(), set()
    for r in rows:
        d = parse_date(r[c_date]) if len(r) > c_date else None
        if d is None:
            continue
        nb_lignes += 1
        net = dec(r[c_cred]) - (dec(r[c_deb]) if c_deb is not None else ZERO)
        signe = -1 if net < 0 else 1
        cat = categorie(r[c_lib])
        if cat == "ambigu":
            ambigus.add(str(r[c_lib]).strip())
            cat = "prestations"
        if cat == "divers":
            divers.add(str(r[c_lib]).strip())
        somme = ZERO
        for t in taux:
            ht = signe * abs(dec(r[c_ht[t]])) if t in c_ht else ZERO
            tv = signe * abs(dec(r[c_tva[t]])) if t in c_tva else ZERO
            somme += ht + tv
            if cat in ("cartes_cadeaux", "cures"):
                continue
            if ht:
                ventes[d][(cat, t)] += ht
            if tv:
                tva[d][t] += tv
        if cat in ("cartes_cadeaux", "cures"):
            hors_ca[d][cat] += net
            continue
        if somme != net:
            if somme == ZERO and net != ZERO:
                # ligne sans ventilation de TVA : vente non soumise
                ventes[d][(cat, "0")] += net
            else:
                incoherentes += 1
        ttc_cat[d][cat] += net

    if ambigus:
        alertes.append("Libellés présents à la fois dans les prestations et les produits, classés en "
                       "prestations : " + " ; ".join(sorted(ambigus)[:10]))
    if divers:
        alertes.append("Lignes ni prestation ni produit connu, classées en « divers » : "
                       + " ; ".join(sorted(divers)[:10]))
    if incoherentes:
        alertes.append(f"{incoherentes} ligne(s) de l'onglet Tickets dont HT + TVA ne retombe pas sur le TTC.")
    if not produits_cat and not prestas_cat:
        alertes.append("Onglets « Stats prestas » / « Stats produits » absents : impossible de distinguer "
                       "prestations et produits, tout est classé en « divers ».")

    # --- Synthèse : règlements, pourboires, mouvements d'espèces, contrôles
    entetes, rows = lignes(ws_synth)
    hs = [norm(x) for x in entetes]
    modes = OrderedDict()
    for i, name in enumerate(entetes):
        m = re.match(r"^reglements?\s+(.+)$", hs[i])
        if m:
            modes[i] = re.sub(r"(?i)^r[èe]glements?\s+", "", str(name).replace("\u2019", "'")).strip()

    def cs(n):
        return hs.index(n) if n in hs else None

    c_pb, c_dep, c_rem, c_ret = cs("pourboires"), cs("depot especes en caisse"), \
        cs("remise especes en banque"), cs("retrait especes exceptionnel")
    c_tot, c_prest, c_prod, c_div = cs("total ttc"), cs("ca prestations ttc"), cs("ca produits ttc"), cs("ca divers ttc")
    synth = OrderedDict()
    for r in rows:
        d = parse_date(r[0])
        if d is None:
            continue
        g = lambda c: dec(r[c]) if c is not None and c < len(r) else ZERO
        synth[d] = {
            "reglements": OrderedDict((nom, dec(r[i])) for i, nom in modes.items() if dec(r[i])),
            "pourboires": g(c_pb), "depot": abs(g(c_dep)), "remise": abs(g(c_rem)), "retrait": abs(g(c_ret)),
            "total_ttc": g(c_tot), "prestations": g(c_prest), "produits": g(c_prod), "divers": g(c_div),
        }
    return {"ventes": ventes, "tva": tva, "ttc_cat": ttc_cat, "hors_ca": hors_ca, "synth": synth,
            "taux": taux, "nb_lignes": nb_lignes, "alertes": alertes}


# ---------------------------------------------------------------- écritures
def construire(data, cfg, avec_operations=True):
    alertes = list(data["alertes"])
    regl_cfg = {norm(k): str(v) for k, v in cfg["reglements"].items()}
    caisse = regl_cfg.get("especes", "53")
    lignes_out, ecarts_cat, modes_vus, modes_inconnus = [], [], set(), set()
    jours = sorted(set(data["ventes"]) | set(data["synth"]) | set(data["hors_ca"]))
    nb_ecritures = 0

    intitules = {str(k): str(v) for k, v in (cfg.get("intitules") or {}).items()}

    def ajoute(piece, d, compte, lib, montant, sens, role="Compte d'attente"):
        """sens = 'D' ou 'C' pour un montant positif ; un montant négatif passe de l'autre côté."""
        if not montant:
            return
        intitules.setdefault(str(compte), role)
        if montant < 0:
            montant, sens = -montant, ("C" if sens == "D" else "D")
        lignes_out.append({"journal": cfg["journal"], "date": d, "piece": piece, "compte": str(compte),
                           "compte_lib": intitules[str(compte)], "libelle": lib, "debit": montant if sens == "D" else ZERO,
                           "credit": montant if sens == "C" else ZERO})

    for d in jours:
        s = data["synth"].get(d)
        jj = d.strftime("%d/%m/%Y")
        piece = "Z" + d.strftime("%Y%m%d")
        debut = len(lignes_out)
        total_ventes = ZERO
        # règlements (débit)
        total_regl = ZERO
        if s:
            for mode, montant in s["reglements"].items():
                k = norm(mode)
                modes_vus.add(k)
                compte = regl_cfg.get(k)
                role = ROLES_MODES.get(k, "Encaissements " + mode)
                if compte is None:
                    compte, role = cfg["attente"], "Compte d'attente"
                    modes_inconnus.add(mode)
                elif compte == str(cfg["attente"]):
                    role = "Compte d'attente"
                ajoute(piece, d, compte, f"Caisse Planity {jj} - {mode}", montant, "D", role)
                total_regl += montant
        # ventes HT (crédit)
        for (cat, t), ht in sorted(data["ventes"].get(d, {}).items(), key=lambda x: (x[0][0], Decimal(x[0][1]))):
            compte = compte_par_taux(cfg["ventes"].get(cat), t, cfg["attente"])
            nom = {"prestations": "Prestations", "produits": "Ventes de produits", "divers": "Ventes diverses"}[cat]
            role = {"prestations": "Prestations de services", "produits": "Ventes de marchandises",
                    "divers": "Produits des activites annexes"}[cat]
            suffixe = f"HT {lib_taux(t)}" if t != "0" else "sans TVA"
            ajoute(piece, d, compte, f"Caisse Planity {jj} - {nom} {suffixe}", ht, "C", role)
            total_ventes += ht
        # TVA collectée (crédit)
        for t, tv in sorted(data["tva"].get(d, {}).items(), key=lambda x: Decimal(x[0])):
            ajoute(piece, d, compte_par_taux(cfg["tva"], t, "44571"),
                   f"Caisse Planity {jj} - TVA collectee {lib_taux(t)}", tv, "C", "TVA collectee")
            total_ventes += tv
        # cartes cadeaux / cures vendues : avances clients, pas du chiffre d'affaires
        for cat, montant in data["hors_ca"].get(d, {}).items():
            nom = "Cartes cadeaux vendues" if cat == "cartes_cadeaux" else "Cures vendues"
            compte = regl_cfg.get("carte cadeau a l'usage" if cat == "cartes_cadeaux" else "cure", cfg["attente"])
            ajoute(piece, d, compte, f"Caisse Planity {jj} - {nom}", montant, "C", ROLES_MODES["cure"])
            total_ventes += montant
        # écart règlements / ventes : pourboires ou compte d'attente
        if s:
            ecart = total_regl - total_ventes
            pb = s["pourboires"]
            if pb and ecart == pb:
                ajoute(piece, d, cfg["pourboires"], f"Caisse Planity {jj} - Pourboires", pb, "C", "Pourboires a reverser")
                ecart = ZERO
            elif pb:
                alertes.append(f"{jj} : {pb} € de pourboires indiqués par Planity, non comptabilisés "
                               "(ils ne correspondent pas à l'écart entre règlements et ventes).")
            if ecart:
                ajoute(piece, d, cfg["attente"], f"Caisse Planity {jj} - Ecart reglements / ventes", ecart, "C")
                alertes.append(f"{jj} : écart de {ecart} € entre les règlements ({total_regl} €) et les ventes "
                               f"({total_ventes} €), porté au compte d'attente {cfg['attente']} "
                               "(carte cadeau ou cure vendue, acompte, règlement différé ?).")
            for cat in ("prestations", "produits", "divers"):
                calc = data["ttc_cat"].get(d, {}).get(cat, ZERO)
                if s[cat] != calc:
                    ecarts_cat.append(f"{jj} {cat} : Synthèse {s[cat]} € / calculé {calc} €")
        elif total_ventes:
            ajoute(piece, d, cfg["attente"], f"Caisse Planity {jj} - Reglements non trouves", total_ventes, "D")
            alertes.append(f"{jj} : ventes présentes dans Tickets mais jour absent de la Synthèse, "
                           f"contrepartie portée au compte d'attente {cfg['attente']}.")
        if len(lignes_out) > debut:
            nb_ecritures += 1
        # mouvements d'espèces
        if s and avec_operations:
            op = "OP" + d.strftime("%Y%m%d")
            avant = len(lignes_out)
            if s["remise"]:
                ajoute(op, d, cfg["virements_internes"], f"Remise especes en banque {jj}", s["remise"], "D", "Virements internes")
                ajoute(op, d, caisse, f"Remise especes en banque {jj}", s["remise"], "C", "Caisse")
            if s["depot"]:
                ajoute(op, d, caisse, f"Depot especes en caisse {jj}", s["depot"], "D", "Caisse")
                ajoute(op, d, cfg["virements_internes"], f"Depot especes en caisse {jj}", s["depot"], "C", "Virements internes")
            if s["retrait"]:
                ajoute(op, d, cfg["attente"], f"Retrait especes exceptionnel {jj}", s["retrait"], "D")
                ajoute(op, d, caisse, f"Retrait especes exceptionnel {jj}", s["retrait"], "C", "Caisse")
                alertes.append(f"{jj} : retrait d'espèces exceptionnel de {s['retrait']} €, porté au compte "
                               f"d'attente {cfg['attente']} : à reclasser selon son motif.")
            if len(lignes_out) > avant:
                nb_ecritures += 1

    if modes_inconnus:
        alertes.append("Modes de paiement sans compte paramétré, portés au compte d'attente "
                       f"{cfg['attente']} : " + ", ".join(sorted(modes_inconnus)))
    a_verifier = sorted(m for m in modes_vus if m in MODES_A_VERIFIER)
    if a_verifier:
        alertes.append("Modes de paiement utilisés dont le compte par défaut est à valider avec le "
                       "comptable : " + ", ".join(a_verifier))
    if ecarts_cat:
        alertes.append("Répartition prestations / produits différente de la Synthèse Planity sur "
                       f"{len(ecarts_cat)} ligne(s) : " + " | ".join(ecarts_cat[:8]))
    return lignes_out, alertes, nb_ecritures


# ---------------------------------------------------------------- sortie
ENTETE_FEC = ["JournalCode", "JournalLib", "EcritureNum", "EcritureDate", "CompteNum", "CompteLib",
              "CompAuxNum", "CompAuxLib", "PieceRef", "PieceDate", "EcritureLib", "Debit", "Credit",
              "EcritureLet", "DateLet", "ValidDate", "Montantdevise", "Idevise"]


def fmt(m):
    return format(m or ZERO, ".2f").replace(".", ",")


def propre(texte, garder_accents):
    t = str(texte) if garder_accents else sans_accents(texte)
    return re.sub(r"[\t\r\n|]+", " ", t).strip()


def ecrire(lignes_out, path, cfg, encodage, garder_accents):
    """FEC : 18 colonnes, tabulation, 1 ligne d'en-tête, dates yyyyMMdd, virgule décimale.
    EcritureNum change à chaque écriture : Bleez contrôle l'équilibre par numéro d'écriture."""
    numeros = {}
    with open(path, "w", newline="", encoding=encodage, errors="replace") as fh:
        fh.write("\t".join(ENTETE_FEC) + "\r\n")
        for l in lignes_out:
            num = numeros.setdefault(l["piece"], len(numeros) + 1)
            jour = l["date"].strftime("%Y%m%d")
            champs = [l["journal"], propre(cfg.get("journal_libelle") or l["journal"], garder_accents),
                      str(num), jour, l["compte"], propre(l["compte_lib"], garder_accents), "", "",
                      l["piece"], jour, propre(l["libelle"], garder_accents),
                      fmt(l["debit"]), fmt(l["credit"]), "", "", "", "", ""]
            fh.write("\t".join(champs) + "\r\n")


def rapport(lignes_out, alertes, data, nb_ecritures, sortie):
    td = sum((l["debit"] for l in lignes_out), ZERO)
    tc = sum((l["credit"] for l in lignes_out), ZERO)
    par_piece = defaultdict(lambda: ZERO)
    par_compte = defaultdict(lambda: [ZERO, ZERO])
    for l in lignes_out:
        par_piece[l["piece"]] += l["debit"] - l["credit"]
        par_compte[l["compte"]][0] += l["debit"]
        par_compte[l["compte"]][1] += l["credit"]
    desequilibre = [p for p, v in par_piece.items() if v != ZERO]
    dates = [l["date"] for l in lignes_out]
    total_synth = sum((s["total_ttc"] for s in data["synth"].values()), ZERO)
    total_calc = sum((v for d in data["ttc_cat"].values() for v in d.values()), ZERO)
    out = []
    out.append(f"Fichier créé : {sortie}")
    if dates:
        out.append(f"Période : du {min(dates):%d/%m/%Y} au {max(dates):%d/%m/%Y}")
    out.append(f"{nb_ecritures} écriture(s), {len(lignes_out)} ligne(s), à partir de {data['nb_lignes']} ligne(s) de tickets")
    out.append(f"Total débit : {td} €  |  Total crédit : {tc} €  |  "
               + ("ÉQUILIBRÉ" if td == tc and not desequilibre else "DÉSÉQUILIBRÉ : " + ", ".join(desequilibre[:10])))
    out.append(f"Total TTC des ventes : {total_calc} € (Synthèse Planity : {total_synth} €) "
               + ("OK" if total_calc == total_synth else "ÉCART"))
    out.append("Totaux par compte (débit / crédit) :")
    for c in sorted(par_compte):
        out.append(f"  {c:<10} {par_compte[c][0]:>12} {par_compte[c][1]:>12}")
    if alertes:
        out.append("Points d'attention :")
        out.extend("  - " + a for a in alertes)
    else:
        out.append("Aucun point d'attention.")
    return "\n".join(out), (td == tc and not desequilibre)


def main():
    p = argparse.ArgumentParser(description="Export Excel Planity -> écritures au format FEC pour Bleez")
    p.add_argument("export", help="fichier .xlsx exporté de Planity")
    p.add_argument("-o", "--sortie", help="fichier FEC à créer (défaut : <export>_FEC.txt)")
    p.add_argument("--config", help="fichier JSON des comptes et du journal (voir assets/comptes_exemple.json)")
    p.add_argument("--encodage", default="utf-8")
    p.add_argument("--garder-accents", action="store_true", help="conserver les accents dans les libellés")
    p.add_argument("--sans-operations", action="store_true",
                   help="ne pas générer les remises / dépôts / retraits d'espèces")
    a = p.parse_args()

    cfg = CONFIG_DEFAUT
    if a.config:
        with open(a.config, encoding="utf-8") as fh:
            cfg = fusion(CONFIG_DEFAUT, json.load(fh))
    sortie = a.sortie or re.sub(r"\.xlsx?$", "", a.export, flags=re.I) + "_FEC.txt"

    data = lire(a.export)
    lignes_out, alertes, nb = construire(data, cfg, not a.sans_operations)
    if not lignes_out:
        sys.exit("Aucune écriture à générer : l'export ne contient ni vente ni règlement.")
    ecrire(lignes_out, sortie, cfg, a.encodage, a.garder_accents)
    texte, ok = rapport(lignes_out, alertes, data, nb, sortie)
    print(texte)
    sys.exit(0 if ok else 2)


if __name__ == "__main__":
    main()
