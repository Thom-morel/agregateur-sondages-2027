"""
lecture_sondages.py
───────────────────
Lecture du tableur « toutes hypothèses » (sondages_2027_toutes_hypotheses.xlsx) :
une ligne par hypothèse testée, une colonne par candidat.

Ce module ne calcule rien : il choisit, pour chaque sondage, l'hypothèse qui
entre dans la moyenne, et la renvoie au format attendu par agregateur.py :
  {'institut', 'date', 'n', 'scores': {bloc: score}}

Règle disponible pour l'instant :
  'reference_actuelle' : l'hypothèse marquée « oui » dans la colonne
  « Ligne T1 actuelle », c'est-à-dire la ligne qu'occupait le sondage dans
  l'ancienne feuille T1 de sondages_2027.xlsx. Reproduit exactement l'ancien
  calcul (étape 2a de la migration).
"""

from datetime import datetime

import openpyxl

FEUILLE = 'T1 — toutes hypothèses'

# Bloc (colonne de l'ancien tableur) -> candidats, par ordre de priorité.
# Le premier candidat présent dans l'hypothèse donne le score du bloc.
CANDIDATS_PAR_BLOC = {
    'LFI':        ['Mélenchon'],
    'PS-PP':      ['Glucksmann', 'Faure', 'Hollande', 'Royal', 'Guedj', 'Bouamrane'],
    'EELV':       ['Tondelier'],
    'Centre':     ['Philippe'],
    'LR':         ['Retailleau'],
    'Lisnard':    ['Lisnard'],
    'RN':         ['Le Pen', 'Bardella'],
    'Reconquête': ['Zemmour', 'Knafo'],   # Knafo testée à la place de Zemmour (Odoxa 26/03)
}


def lire_lignes(fichier):
    """Toutes les hypothèses du tableur, sous forme de dictionnaires
    (en-tête de colonne -> valeur)."""
    wb = openpyxl.load_workbook(fichier, data_only=True, read_only=True)
    rows = wb[FEUILLE].iter_rows(values_only=True)
    entete = next(rows)
    return [dict(zip(entete, r)) for r in rows if r[1]]


def _score(v):
    # Un 0 ou une cellule vide = candidat non testé
    return v if isinstance(v, (int, float)) and v > 0 else None


def blocs_depuis_ligne(ligne, date_bascule_lisnard):
    """Scores par bloc d'une hypothèse, selon la convention de l'ancien
    tableur : Centre = Philippe, LR = Retailleau, Lisnard suivi à part
    seulement à partir de la date de bascule."""
    scores = {}
    for bloc, candidats in CANDIDATS_PAR_BLOC.items():
        if bloc == 'Lisnard' and ligne['Fin terrain'] < date_bascule_lisnard:
            continue
        for c in candidats:
            v = _score(ligne.get(c))
            if v:
                scores[bloc] = v
                break
    return scores


# ──────────────────────────────────────────────────────────────
# Règle « offre » (étape 2b, en préparation : pas encore utilisée par
# agregateur.py). Pour chaque sondage, on retient l'hypothèse la plus proche
# de l'offre de référence À LA DATE DU SONDAGE (onglet « Candidats »).
#
# 1. Offre à la date d : candidats dont la période « Dans l'offre à partir
#    du / Jusqu'au » contient d.
# 2. Candidats EXIGÉS : ceux de l'offre qui pèsent (moyenne ≥ SEUIL_EXIGE
#    points dans les hypothèses des FENETRE_JOURS précédents) ET que la
#    plupart des instituts testent (présents dans au moins TAUX_TEST_MIN des
#    sondages de la fenêtre). On n'exige pas un candidat que presque personne
#    ne teste : cela exclurait la plupart des sondages.
# 3. Hypothèses éligibles : celles qui contiennent tous les candidats exigés.
# 4. Parmi elles : le moins de candidats HORS offre pesant au moins
#    SEUIL_EXIGE points (ex. Hollande, Le Maire, Bardella après fin mai),
#    puis le plus de candidats de l'offre, puis la ligne T1 actuelle.
# 5. Aucune hypothèse éligible : le sondage est écarté (et signalé).
# Ne sont jamais retenues : les lignes exclues (colonne « Exclu (motif) »)
# et les lignes construites à la main, qu'aucun institut n'a publiées.
# ──────────────────────────────────────────────────────────────

SEUIL_EXIGE   = 3.0    # points
TAUX_TEST_MIN = 0.5    # part des sondages de la fenêtre
FENETRE_JOURS = 30

NON_CANDIDATS = {'ID notice', 'Institut', 'Commanditaire', 'Début terrain', 'Fin terrain',
                 'Échantillon (tableur actuel)', 'Échantillon (source)', 'Hypothèse',
                 'Ligne T1 actuelle', 'Statut', 'Exclu (motif)', 'Total', 'Notes', 'Source'}


# Variante « par camp » : le score d'un candidat est pris dans une hypothèse
# qui contient tous les candidats exigés de SON camp (les autres camps
# peuvent différer). Un sondage qui n'a pas testé, par exemple, Philippe et
# Attal ensemble compte alors pour Le Pen ou Mélenchon, mais pas pour
# Philippe ni Attal. Les candidats « Hors bloc » sont traités strictement
# (tous les candidats exigés).
CAMPS = {'LFI': 'gauche', 'PS-PP': 'gauche', 'EELV': 'gauche',
         'Centre': 'centre-droite', 'Droite': 'centre-droite',
         'RN': 'droite nationale', 'Reconquête': 'droite nationale'}


def lire_blocs(fichier):
    wb = openpyxl.load_workbook(fichier, data_only=True, read_only=True)
    rows = wb['Candidats'].iter_rows(values_only=True)
    entete = next(rows)
    return {d['Colonne']: d['Bloc'] for d in (dict(zip(entete, r)) for r in rows)}


def lire_offre(fichier):
    """Onglet « Candidats » : colonne -> (début, fin) dans l'offre de référence."""
    wb = openpyxl.load_workbook(fichier, data_only=True, read_only=True)
    rows = wb['Candidats'].iter_rows(values_only=True)
    entete = next(rows)
    offre = {}
    for r in rows:
        d = dict(zip(entete, r))
        debut = d.get("Dans l'offre à partir du")
        if isinstance(debut, datetime):
            fin = d.get("Jusqu'au")
            offre[d['Colonne']] = (debut, fin if isinstance(fin, datetime) else None)
    return offre


def _candidats(ligne):
    return {k: v for k, v in ligne.items() if k not in NON_CANDIDATS and _score(v)}


def exiges_a_la_date(sondages, cle, offre, dans_offre, seuil, taux_test, fenetre):
    d = cle[1]
    fen = [(k, h) for k, h in sondages.items() if 0 <= (d - k[1]).days <= fenetre]
    exiges = []
    for c in offre:
        if not dans_offre(c, d):
            continue
        testes = [k for k, h in fen if any(_score(x.get(c)) for x in h)]
        valeurs = [_score(x.get(c)) for _, h in fen for x in h if _score(x.get(c))]
        if (valeurs and sum(valeurs) / len(valeurs) >= seuil
                and len(testes) / len(fen) >= taux_test):
            exiges.append(c)
    return exiges


def selection_par_camp(fichier, seuil=SEUIL_EXIGE, taux_test=TAUX_TEST_MIN, fenetre=FENETRE_JOURS,
                       exclure=()):
    """Pour chaque sondage et chaque candidat de l'offre, le score retenu.
    Retourne (points, journal) ; points = [{institut, date, n, scores}]."""
    offre = lire_offre(fichier)
    blocs = lire_blocs(fichier)
    camp = lambda c: CAMPS.get(blocs.get(c))
    lignes = [l for l in lire_lignes(fichier)
              if not l.get('Exclu (motif)') and 'construite' not in (l.get('Statut') or '')
              and str(l.get('ID notice') or '') not in exclure]
    sondages = {}
    for l in lignes:
        sondages.setdefault((l['Institut'], l['Fin terrain'], l.get('ID notice') or ''), []).append(l)

    def dans_offre(c, d):
        if c not in offre:
            return False
        debut, fin = offre[c]
        return debut <= d and (fin is None or d <= fin)

    points, journal = [], []
    for cle, hyps in sorted(sondages.items(), key=lambda x: x[0][1]):
        d = cle[1]
        exiges = exiges_a_la_date(sondages, cle, offre, dans_offre, seuil, taux_test, fenetre)
        scores, sources = {}, {}
        candidats = {c for h in hyps for c in _candidats(h) if dans_offre(c, d)}
        for c in sorted(candidats):
            requis = [x for x in exiges if camp(c) is None or camp(x) == camp(c)] + [c]
            elig = [h for h in hyps if all(_score(h.get(x)) for x in requis)]
            if not elig:
                continue

            def cout(h):
                cands = _candidats(h)
                meme_camp = lambda x: camp(c) is None or camp(x) == camp(c)
                hors = [x for x, v in cands.items() if not dans_offre(x, d) and v >= seuil and meme_camp(x)]
                return (len(hors), -sum(1 for x in cands if dans_offre(x, d)),
                        h.get('Ligne T1 actuelle') != 'oui')
            elig.sort(key=cout)
            scores[c] = _score(elig[0][c])
            sources[c] = elig[0]['Hypothèse']
        if scores:
            # Échantillon : celui de l'hypothèse qui fournit le plus de scores
            princ = max(hyps, key=lambda h: sum(1 for x in sources.values() if x == h['Hypothèse']))
            n = princ.get('Échantillon (tableur actuel)') or princ.get('Échantillon (source)')
            points.append({'institut': cle[0], 'date': d, 'n': n, 'scores': scores})
        journal.append({'sondage': cle, 'exiges': exiges, 'scores': scores, 'sources': sources,
                        'ignores': sorted(candidats - set(scores))})
    return points, journal


def selection_offre(fichier, seuil=SEUIL_EXIGE, taux_test=TAUX_TEST_MIN, fenetre=FENETRE_JOURS,
                    exclure=()):
    """Retourne (retenues, journal) : la liste des hypothèses retenues (une
    par sondage) et, pour chaque sondage, le détail du choix."""
    offre = lire_offre(fichier)
    lignes = [l for l in lire_lignes(fichier)
              if not l.get('Exclu (motif)') and 'construite' not in (l.get('Statut') or '')
              and str(l.get('ID notice') or '') not in exclure]
    sondages = {}
    for l in lignes:
        cle = (l['Institut'], l['Fin terrain'], l.get('ID notice') or '')
        sondages.setdefault(cle, []).append(l)

    def dans_offre(c, d):
        if c not in offre:
            return False
        debut, fin = offre[c]
        return debut <= d and (fin is None or d <= fin)

    retenues, journal = [], []
    for cle, hyps in sorted(sondages.items(), key=lambda x: x[0][1]):
        d = cle[1]
        exiges = exiges_a_la_date(sondages, cle, offre, dans_offre, seuil, taux_test, fenetre)
        eligibles = [h for h in hyps if all(_score(h.get(c)) for c in exiges)]
        if not eligibles:
            journal.append({'sondage': cle, 'exiges': exiges, 'retenue': None,
                            'motif': 'aucune hypothèse ne contient tous les candidats exigés'})
            continue

        def cout(h):
            cands = _candidats(h)
            hors = [c for c, v in cands.items() if not dans_offre(c, d) and v >= seuil]
            return (len(hors), -sum(1 for c in cands if dans_offre(c, d)),
                    h.get('Ligne T1 actuelle') != 'oui')
        eligibles.sort(key=cout)
        choix = eligibles[0]
        ex_aequo = [h['Hypothèse'] for h in eligibles[1:] if cout(h) == cout(choix)]
        retenues.append(choix)
        journal.append({'sondage': cle, 'exiges': exiges, 'retenue': choix,
                        'hors_offre': [c for c, v in _candidats(choix).items()
                                       if not dans_offre(c, d) and v >= seuil],
                        'ex_aequo': ex_aequo, 'motif': ''})
    return retenues, journal, dans_offre


def lire_sondages(fichier, regle='reference_actuelle',
                  date_bascule_lisnard=datetime(2026, 10, 15), exclure=()):
    """Un sondage par entrée, au format d'agregateur.py."""
    if regle == 'offre_par_camp':
        return selection_par_camp(fichier, exclure=exclure)[0]
    if regle == 'offre':
        # Scores par CANDIDAT (et non par bloc), limités à l'offre de la date
        retenues, _, dans_offre = selection_offre(fichier, exclure=exclure)
        out = []
        for l in retenues:
            n = l.get('Échantillon (tableur actuel)') or l.get('Échantillon (source)')
            scores = {c: v for c, v in _candidats(l).items() if dans_offre(c, l['Fin terrain'])}
            out.append({'institut': l['Institut'], 'date': l['Fin terrain'], 'n': n, 'scores': scores})
        return sorted(out, key=lambda s: s['date'])
    if regle != 'reference_actuelle':
        raise ValueError(f'Règle inconnue : {regle}')
    sondages = []
    for l in lire_lignes(fichier):
        if l.get('Ligne T1 actuelle') != 'oui':
            continue
        n = l.get('Échantillon (tableur actuel)') or l.get('Échantillon (source)')
        scores = blocs_depuis_ligne(l, date_bascule_lisnard)
        if not n or not scores:
            continue
        sondages.append({'institut': l['Institut'], 'date': l['Fin terrain'],
                         'n': n, 'scores': scores})
    sondages.sort(key=lambda s: s['date'])
    return sondages
