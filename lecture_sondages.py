"""
lecture_sondages.py
───────────────────
Lecture du tableur « toutes hypothèses » (sondages_2027_toutes_hypotheses.xlsx) :
une ligne par hypothèse testée, une colonne par candidat.

Ce module ne calcule rien : il choisit, pour chaque sondage, l'hypothèse qui
entre dans la moyenne, et la renvoie au format attendu par agregateur.py :
  {'institut', 'date', 'n', 'scores': {bloc: score}}

Règles :
  'offre_par_camp' (en service depuis le 02/12/2026) : voir plus bas.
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
# Règle « offre de référence » (étape 2b). L'offre à la date d'un sondage =
# les candidats dont la période « Dans l'offre à partir du / Jusqu'au » de
# l'onglet « Candidats » contient cette date.
#
# Candidats EXIGÉS à la date d : ceux de l'offre qui pèsent (moyenne ≥
# SEUIL_EXIGE points dans les hypothèses des FENETRE_JOURS précédents) ET
# que la plupart des instituts testent (dans au moins TAUX_TEST_MIN des
# sondages de la fenêtre). On n'exige pas un candidat que presque personne
# ne teste : cela exclurait la plupart des sondages.
#
# Variante retenue, « par camp » ('offre_par_camp') : pour chaque sondage et
# chaque candidat de l'offre, le score est pris dans une hypothèse qui
#   1. contient tous les candidats exigés de SON camp (gauche, centre-droite,
#      RN-Reconquête ; pour un candidat « Hors bloc » : tous les exigés) ;
#   2. représente, dans les AUTRES camps, chaque bloc où l'offre compte un
#      candidat exigé, par au moins un candidat de ce bloc. Un Attal absent
#      est toléré (Philippe représente le Centre) ; une hypothèse « candidat
#      unique de la droite et du centre » ne l'est pas (un bloc entier manque).
#      (Une première version, seuil de 5 points d'absents, écartait aussi les
#      sondages du printemps où Attal, alors à 8-14 %, manquait : abandonnée
#      le 02/12/2026.) ;
#   3. a un total de 97 à 103 (une hypothèse avec vote blanc compté parmi
#      les réponses, ou incomplète, n'est pas comparable) ;
# puis, entre plusieurs hypothèses possibles : le moins de candidats hors
# offre dans son camp, puis le plus de candidats de l'offre, puis la ligne
# « Ligne T1 actuelle ». Aucune hypothèse possible : le sondage ne compte pas
# pour ce candidat (il compte pour les autres).
# Variante stricte ('offre', gardée pour comparaison) : une seule hypothèse
# par sondage, qui doit contenir tous les exigés ; sinon le sondage est écarté.
# Jamais retenues : lignes exclues (colonne « Exclu (motif) ») et lignes
# construites à la main, qu'aucun institut n'a publiées.
# ──────────────────────────────────────────────────────────────

SEUIL_EXIGE       = 3.0    # points
TAUX_TEST_MIN     = 0.5    # part des sondages de la fenêtre
FENETRE_JOURS     = 30
TOTAL_MIN, TOTAL_MAX = 97, 103

NON_CANDIDATS = {'ID notice', 'Institut', 'Commanditaire', 'Début terrain', 'Fin terrain',
                 'Échantillon (tableur actuel)', 'Échantillon (source)', 'Hypothèse',
                 'Ligne T1 actuelle', 'Statut', 'Exclu (motif)', 'Total', 'Notes', 'Source'}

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


def fonction_offre(offre):
    """dans_offre(candidat, date) -> bool."""
    def dans_offre(c, d):
        if c not in offre:
            return False
        debut, fin = offre[c]
        return debut <= d and (fin is None or d <= fin)
    return dans_offre


def _candidats(ligne):
    return {k: v for k, v in ligne.items() if k not in NON_CANDIDATS and _score(v)}


def _sondages(fichier, exclure=()):
    """Hypothèses sélectionnables, regroupées par sondage (institut, fin, notice)."""
    sondages = {}
    for l in lire_lignes(fichier):
        if (l.get('Exclu (motif)') or 'construite' in (l.get('Statut') or '')
                or str(l.get('ID notice') or '') in exclure):
            continue
        sondages.setdefault((l['Institut'], l['Fin terrain'], l.get('ID notice') or ''), []).append(l)
    return sondages


def exiges_a_la_date(sondages, cle, offre, dans_offre, seuil, taux_test, fenetre):
    """(candidats exigés, moyenne récente de chaque candidat de l'offre)."""
    d = cle[1]
    fen = [(k, h) for k, h in sondages.items() if 0 <= (d - k[1]).days <= fenetre]
    exiges, moyennes = [], {}
    for c in offre:
        if not dans_offre(c, d):
            continue
        testes = [k for k, h in fen if any(_score(x.get(c)) for x in h)]
        valeurs = [_score(x.get(c)) for _, h in fen for x in h if _score(x.get(c))]
        if valeurs:
            moyennes[c] = sum(valeurs) / len(valeurs)
            if moyennes[c] >= seuil and len(testes) / len(fen) >= taux_test:
                exiges.append(c)
    return exiges, moyennes


def selection_par_camp(fichier, seuil=SEUIL_EXIGE, taux_test=TAUX_TEST_MIN, fenetre=FENETRE_JOURS,
                       exclure=()):
    """Pour chaque sondage et chaque candidat de l'offre, le score retenu.
    Retourne (points, journal). points = [{institut, date, n, scores,
    incomplets}] ; incomplets = {candidat: points d'exigés absents des autres
    camps dans l'hypothèse retenue} (0 = offre complète)."""
    offre = lire_offre(fichier)
    blocs = lire_blocs(fichier)
    camp = lambda c: CAMPS.get(blocs.get(c))
    dans_offre = fonction_offre(offre)
    sondages = _sondages(fichier, exclure)

    points, journal = [], []
    for cle, hyps in sorted(sondages.items(), key=lambda x: x[0][1]):
        d = cle[1]
        exiges, moyennes = exiges_a_la_date(sondages, cle, offre, dans_offre, seuil, taux_test, fenetre)
        scores, sources, incomplets = {}, {}, {}
        candidats = {c for h in hyps for c in _candidats(h) if dans_offre(c, d)}
        for c in sorted(candidats):
            meme_camp = lambda x: camp(c) is None or camp(x) == camp(c)
            requis = [x for x in exiges if meme_camp(x)] + [c]
            absents_ailleurs = lambda h: sum(moyennes.get(x, 0) for x in exiges
                                             if not meme_camp(x) and not _score(h.get(x)))
            blocs_ailleurs = {blocs.get(x) for x in exiges if not meme_camp(x)}
            represente = lambda h: all(any(blocs.get(y) == b for y in _candidats(h))
                                       for b in blocs_ailleurs)
            elig = [h for h in hyps
                    if all(_score(h.get(x)) for x in requis)
                    and represente(h)
                    and TOTAL_MIN <= sum(_candidats(h).values()) <= TOTAL_MAX]
            if not elig:
                continue

            def cout(h):
                cands = _candidats(h)
                hors = [x for x, v in cands.items() if not dans_offre(x, d) and v >= seuil and meme_camp(x)]
                return (len(hors), absents_ailleurs(h), -sum(1 for x in cands if dans_offre(x, d)),
                        h.get('Ligne T1 actuelle') != 'oui')
            elig.sort(key=cout)
            scores[c] = _score(elig[0][c])
            sources[c] = elig[0]['Hypothèse']
            incomplets[c] = round(absents_ailleurs(elig[0]), 2)
        principale = None
        if scores:
            # Hypothèse principale (échantillon, ligne « référence » des
            # exports) : celle qui fournit le plus de scores
            principale = max(hyps, key=lambda h: sum(1 for x in sources.values() if x == h['Hypothèse']))
            n = principale.get('Échantillon (tableur actuel)') or principale.get('Échantillon (source)')
            points.append({'institut': cle[0], 'date': d, 'n': n, 'scores': scores,
                           'incomplets': incomplets})
        journal.append({'sondage': cle, 'exiges': exiges, 'scores': scores, 'sources': sources,
                        'incomplets': incomplets, 'principale': principale,
                        'ignores': sorted(candidats - set(scores))})
    return points, journal


def selection_offre(fichier, seuil=SEUIL_EXIGE, taux_test=TAUX_TEST_MIN, fenetre=FENETRE_JOURS,
                    exclure=()):
    """Variante stricte. Retourne (retenues, journal, dans_offre)."""
    offre = lire_offre(fichier)
    dans_offre = fonction_offre(offre)
    sondages = _sondages(fichier, exclure)
    retenues, journal = [], []
    for cle, hyps in sorted(sondages.items(), key=lambda x: x[0][1]):
        d = cle[1]
        exiges, _ = exiges_a_la_date(sondages, cle, offre, dans_offre, seuil, taux_test, fenetre)
        eligibles = [h for h in hyps if all(_score(h.get(c)) for c in exiges)
                     and TOTAL_MIN <= sum(_candidats(h).values()) <= TOTAL_MAX]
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


def hypotheses_principales(fichier, regle):
    """Ensemble des hypothèses « de référence », une par sondage, pour les
    exports : (institut, fin de terrain, notice, intitulé)."""
    cle = lambda l: (l['Institut'], l['Fin terrain'], l.get('ID notice') or '', l['Hypothèse'])
    if regle == 'reference_actuelle':
        return {cle(l) for l in lire_lignes(fichier) if l.get('Ligne T1 actuelle') == 'oui'}
    if regle == 'offre_par_camp':
        return {cle(j['principale']) for j in selection_par_camp(fichier)[1] if j['principale']}
    raise ValueError(f'Règle inconnue : {regle}')


def lire_sondages(fichier, regle='reference_actuelle',
                  date_bascule_lisnard=datetime(2026, 10, 15), exclure=()):
    """Un sondage par entrée, au format d'agregateur.py :
    {institut, date, n, scores}. Scores par BLOC pour 'reference_actuelle'
    (ancienne convention), par CANDIDAT pour les règles « offre »."""
    if regle == 'offre_par_camp':
        return selection_par_camp(fichier, exclure=exclure)[0]
    if regle == 'offre':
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
