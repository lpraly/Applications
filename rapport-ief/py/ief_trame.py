"""
LA TRAME DU RAPPORT DE CONTROLE D'INSTRUCTION EN FAMILLE.

Ce module lit un .docx de trame et en tire la LISTE DES CHAMPS a
remplir : les cases a cocher, les champs de texte, la grille de
positionnement, les textes longs. Il sait ensuite ecrire des valeurs
dans une copie de la trame et rendre le document.

LA STRUCTURE EST LUE DANS LA TRAME, PAS ECRITE ICI. Un rapport de
contrôle IEF porte une cinquantaine de cases et soixante-dix items de
grille ; les recopier dans du code, c'est s'engager a les reprendre a
chaque fois que la trame change — et c'est surtout ne pas s'apercevoir
qu'elle a change. Chaque champ garde donc son libelle, et le libelle
est VERIFIE avant toute ecriture : si la trame a bouge, le module le
dit au lieu d'ecrire la bonne valeur au mauvais endroit.

POURQUOI lxml ET NON python-docx. Les deux conviendraient, mais lxml
rend le XML a l'octet pres et il est fourni avec Anaconda : une
dependance de moins a installer. La bibliotheque standard ne convient
pas — xml.etree reecrit les declarations d'espaces de noms, et Word
propose alors de reparer le fichier.

LES CASES A COCHER SONT DE VRAIS CONTROLES WORD (w:sdt / w14:checkbox).
On change leur etat ET le caractere affiche : changer l'un sans
l'autre donne un document qui se contredit selon qu'on le lit ou qu'on
clique dedans.
"""
import re
import zipfile
from io import BytesIO

try:
    from lxml import etree
    DISPONIBLE = True
    MANQUE = ""
except ImportError as _e:                                    # pragma: no cover
    etree = None
    DISPONIBLE = False
    MANQUE = str(_e)

COMMANDE = "-m pip install lxml"
EXPLICATION = ("La bibliothèque lxml est nécessaire pour lire et remplir "
               "la trame. Elle est normalement fournie avec Anaconda ; "
               "sinon, lancez Verifier_python.bat, qui donne la commande "
               "exacte pour ce Python-ci.")

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
W14 = "{http://schemas.microsoft.com/office/word/2010/wordml}"

DOC = "word/document.xml"

# Les deux caracteres que Word affiche pour une case. Ils viennent de
# la trame elle-meme (checkedState 2612, uncheckedState 2610).
COCHE = "☒"          # ☒
VIDE = "☐"           # ☐

# Les quatre positionnements de la grille, dans l'ordre des colonnes.
DEGRES = ["NA", "PA", "A", "NE"]
LIB_DEGRES = {"NA": "Non atteint", "PA": "Partiellement atteint",
              "A": "Atteint", "NE": "Non évalué"}
MARQUE_GRILLE = "x"

# Une ligne d'en-tete de la grille se reconnait a cela.
_ENTETE_GRILLE = re.compile(r"positionnement au regard", re.IGNORECASE)


def _t(v):
    return " ".join((v or "").split())


# ====================================================================
#  CE QUE LA TRAME NE DIT PAS, ET QU'IL FAUT POURTANT SAISIR
# ====================================================================
#
#  Tout le reste de ce module est lu dans la trame. Les trois
#  declarations ci-dessous sont les seules exceptions, et elles sont
#  ici pour qu'on puisse les reprendre en un seul endroit.
# ====================================================================

# 1. LA CELLULE DE CONCLUSION SE COUPE EN DEUX. Dans la trame, le
#    paragraphe de conclusion et la liste des preconisations vivent
#    dans la meme cellule : on les saisissait donc dans une seule
#    zone de texte, ou la liste se melait a la conclusion. La coupure
#    se fait a la phrase qui les separe, et qui appartient a la
#    conclusion parce qu'elle l'annonce.
GROUPE_CONCLUSION = "Préconisations et conclusion"
MARQUE_PRECONISATIONS = "préconisations et conseils suivants"

#    Le texte propose pour la conclusion d'un controle neuf. Il porte
#    ses mentions a choisir : c'est voulu, on les enleve en relisant.
CONCLUSION_DEFAUT = (
    "Ce jour, le dispositif pédagogique proposé pour l’enfant "
    "                    est considéré insuffisant ou globalement "
    "satisfaisant (enlever la mention inutile)\n"
    "Le niveau d’instruction atteint est conforme ou en-deçà (enlever "
    "la mention inutile) aux attendus de début ou milieu ou fin de "
    "cycle 4 (enlever les mentions inutiles).\n"
    "L’ouverture vers l’extérieur est (caractériser)\n"
    "Pour progresser vers l’acquisition des attendus du socle commun, "
    "il est recommandé de suivre les préconisations et conseils "
    "suivants :")

# 2. LES PRECONISATIONS COURANTES, proposees d'un clic. « X » y est
#    remplace par le nom de l'enfant au moment ou l'on ajoute la
#    ligne.
SUGGESTIONS = [
    "Renforcer l’enseignement des sciences (Physique-Chimie, Sciences de "
    "la vie et de la terre, Technologie) en lien avec le domaine 4 et "
    "mettre en place des activités d’expérimentation",
    "Augmenter les activités avec des interactions sociales plus variées "
    "et nombreuses",
    "Mettre systématiquement en évidence les erreurs et les corrections "
    "apportées à un travail réalisé (une note sans correction étant peu "
    "utile)",
    "Aider X à travailler par étape, prendre du recul, réfléchir à un "
    "plan d’action (avec ou sans brouillon)",
    "Développer et certifier ses compétences numériques à l’aide de PIX",
    "Travailler obligatoirement les LV à l’écrit et à l’oral en "
    "interaction ; consulter des documents authentiques en LV…",
    "Commencer à travailler le projet d’orientation ; prendre rendez-vous "
    "dans un CIO le plus proche du domicile ; faire un stage "
    "d’observation en entreprise ; participer à un forum des métiers",
    "Procéder à la lecture d’œuvres littéraires (voir les ressources "
    "disponibles sur le site EDUSCOL)",
    "Profiter des sorties pour donner du sens aux apprentissages "
    "(sciences, histoire-géographie, arts…)",
    "Organiser très régulièrement des situations de communication et "
    "d’argumentation",
    "Travailler les écrits synthétiques structurés (type développement "
    "construit en vue des dissertations)",
    "Réviser les tables de multiplication",
    "Multiplier les occasions d’ouverture culturelle (musée, théâtre, "
    "médiathèque, club, association)",
    "Accompagner (adulte instructeur) X dans ses apprentissages pour "
    "l’aider à identifier les fragilités et lacunes, les verbaliser et "
    "proposer des stratégies et solutions",
]

# 3. LES CHAMPS QUI MANQUENT A LA TRAME. Ils s'ajoutent au formulaire
#    et s'ecrivent dans le document juste apres leur ancre — un
#    paragraphe de plus, de la meme forme que son voisin.
#
#    SI LA TRAME FINIT PAR PORTER LE CHAMP ELLE-MEME, l'ajout
#    s'efface : sans cela le document aurait deux fois « Projet
#    d'orientation », celui de la trame et le notre.
AJOUTS = [
    {"cle": "+orientation", "libelle": "Projet d’orientation",
     "genre": "long", "apres": "Examen, attestation, certification"},
]
SEP_AJOUT = "+"


# ====================================================================
#  PARCOURS DU DOCUMENT
# ====================================================================

def _paragraphes(element):
    """Les <w:p> enfants directs, sans descendre dans les tableaux."""
    return [e for e in element if e.tag == W + "p"]


def _texte_para(p):
    """
    Le texte d'un paragraphe, cases à cocher comprises.

    LES CARACTERES DE CASE SONT ECARTES : ils vivent dans un <w:t> au
    même titre que les mots, et les laisser mettrait « ☒ Masculin »
    dans le libellé d'un champ.
    """
    bouts = []
    for n in p.iter(W + "t"):
        x = n.text or ""
        bouts.append(x.replace(COCHE, "").replace(VIDE, ""))
    return "".join(bouts)


def _avant_premiere_case(p):
    """
    Le texte du paragraphe AVANT sa première case.

    IL EST PRIS DANS LA STRUCTURE, pas en découpant le texte autour du
    libellé de la case. Le découpage par recherche de texte échouait
    dès que les espaces différaient — « oui : CNED » dans le document,
    « oui : CNED » une fois les espaces normalisés — et le champ
    prenait alors pour libellé la ligne entière, réponses comprises.
    """
    bouts = []
    for el in p:
        if el.tag == W + "sdt" and el.find(f".//{W14}checkbox") is not None:
            break
        if el.tag == W + "r":
            bouts.append("".join(n.text or "" for n in el.iter(W + "t")))
    return _t("".join(bouts))


def _cases_du_para(p):
    """[(élément sdt, identifiant, cochée ?, libellé qui suit)]."""
    out = []
    enfants = list(p)
    for i, el in enumerate(enfants):
        if el.tag != W + "sdt":
            continue
        cb = el.find(f".//{W14}checkbox")
        if cb is None:
            continue
        ch = cb.find(f"{W14}checked")
        coche = (ch is not None and ch.get(W14 + "val") in ("1", "true"))
        nid = el.find(f".//{W}id")
        ident = nid.get(W + "val") if nid is not None else ""
        suite, porteurs = [], []
        for el2 in enfants[i + 1:]:
            if el2.tag == W + "sdt":
                break
            if el2.tag == W + "r":
                suite.append("".join(n.text or "" for n in el2.iter(W + "t")))
                porteurs.append(el2)
            elif el2.tag == W + "hyperlink":
                for r in el2:
                    if r.tag == W + "r":
                        suite.append("".join(n.text or ""
                                             for n in r.iter(W + "t")))
                        porteurs.append(r)
        out.append((el, ident, coche, _t("".join(suite)), porteurs))
    return out


def _runs_texte(p):
    """Les <w:r> du paragraphe qui portent du texte, hors cases."""
    return [r for r in p if r.tag == W + "r" and r.find(W + "t") is not None]


# ====================================================================
#  LIRE LA TRAME
# ====================================================================

def _ouvrir(octets):
    if not DISPONIBLE:
        raise RuntimeError(EXPLICATION)
    with zipfile.ZipFile(BytesIO(octets)) as z:
        if DOC not in z.namelist():
            raise ValueError("ce fichier n'est pas un document Word")
        return etree.fromstring(z.read(DOC))


def _corps(racine):
    b = racine.find(W + "body")
    if b is None:
        raise ValueError("document sans corps")
    return b


def _cellules(tr):
    return [e for e in tr if e.tag == W + "tc"]


def _lignes(tbl):
    return [e for e in tbl if e.tag == W + "tr"]


# LES PARAGRAPHES DU CORPS QUI SONT DES CHAMPS. Tous les autres sont
# du texte de la trame : references reglementaires, legende des
# abreviations, intitules de partie. Hors des tableaux, un « : » ne
# signale pas un champ — « Legende des abreviations pour le
# positionnement : » en porte un et n'est rien d'autre qu'un titre.
CORPS_CHAMPS = ["Examen, attestation, certification"]

# Les intitules qui annoncent la partie suivante sans rien demander.
TITRES = ["Références", "Légende des abréviations", "NA", "DNB",
          "Préconisations et conclusion", "Contexte et organisation",
          "Vérification des connaissances"]


# Le titre qui annonce, dans le corps, la liste des preconisations
# courantes. Ce qui suit n'est pas a remplir : c'est l'aide-memoire,
# et le module s'en sert pour alimenter les suggestions.
TITRE_EXEMPLES = "Exemples de préconisations"


def champs_du_corps(corps):
    """
    [(champ, [paragraphes])] pour les paragraphes hors tableaux.

    UN SEUL PARCOURS, POUR LIRE COMME POUR ECRIRE. Il y en avait deux
    — un dans `lire`, un dans `_indexer` — et ils ont diverge des le
    premier champ sur deux lignes. C'est la faute que ce projet a
    deja payee onze fois ; elle ne se repaiera pas ici.

    UNE PARTIE DU CORPS PEUT ETRE UNE SECTION A REMPLIR. Dans la
    trame en service, « Préconisations et conclusion » n'est pas un
    tableau : c'est un titre suivi de paragraphes libres. Sans la
    reconnaitre, la rubrique n'apparaissait pas du tout dans le
    formulaire — il n'y avait nulle part ou saisir la conclusion.
    """
    sortie, dernier = [], None
    section, tampon = "", []
    ip = -1

    def fermer():
        """Transforme les paragraphes d'une section libre en champs."""
        nonlocal tampon
        if section and tampon:
            sortie.extend(_section_libre(section, tampon))
        tampon = []

    for el in corps:
        if el.tag == W + "tbl":
            # UN TABLEAU FERME LA SECTION. Sans cela, le texte
            # d'apres le tableau s'y rattachait : les exemples de
            # preconisations, places plus bas dans la trame, se
            # seraient retrouves dans la conclusion.
            fermer()
            section, dernier = "", None
            continue
        if el.tag != W + "p":
            continue
        ip += 1
        texte = _t(_texte_para(el))
        titre = texte.rstrip(":").strip()

        if _est_section_libre(titre):
            fermer()
            section, dernier = titre, None
            continue
        if texte and (_est_titre(titre) or titre.startswith(TITRE_EXEMPLES)):
            fermer()
            section, dernier = "", None
            continue
        if section:
            if texte or tampon:
                tampon.append((el, texte, _a_puce(el), ip))
            continue

        for c in _champs_du_para(el, f"p{ip}", f"p{ip}", ""):
            if c["genre"] == "suite":
                if dernier is not None and _t(c["valeur"]):
                    champ, elements = sortie[dernier]
                    champ["valeur"] = "\n".join(
                        x for x in (champ.get("valeur"), c["valeur"]) if x)
                    champ["genre"] = "long"
                    champ["n_paras"] = champ.get("n_paras", 1) + 1
                    elements.append(el)
                continue
            dernier = None
            if c["genre"] == "texte" and not _corps_est_champ(c["libelle"]):
                continue
            a = _ajout_de(c["libelle"])
            if a is not None:
                c["cle"] = a["cle"]
                c["ajout"] = True
                c["groupe"] = sortie[-1][0]["groupe"] if sortie else ""
            else:
                c["groupe"] = c["libelle"]
            c["i_para"] = ip
            sortie.append((c, [el]))
            dernier = len(sortie) - 1
    fermer()
    return sortie


def _est_section_libre(titre):
    return _t(titre) == GROUPE_CONCLUSION


def _section_libre(section, tampon):
    """
    Les champs d'une section de corps : conclusion, préconisations,
    et ce qui suit.

    LA COUPURE SE FAIT A LA PHRASE D'ANNONCE, comme dans la version
    en tableau — même règle, un seul endroit où la lire. Les
    préconisations sont les paragraphes à puce qui suivent ; ce qui
    vient après elles reste un champ à part, pour qu'on puisse le
    reprendre sans le perdre.
    """
    coupe = -1
    for i, (_el, texte, _puce, _ip) in enumerate(tampon):
        if MARQUE_PRECONISATIONS in texte.lower():
            coupe = i
            break
    if coupe < 0:
        haut, bas = tampon, []
    else:
        haut, bas = tampon[:coupe + 1], tampon[coupe + 1:]

    puces = [x for x in bas if x[2]]
    apres = [x for x in bas if not x[2]]
    cle = f"s{section[:12].replace(' ', '')}"
    # LE RANG DU PREMIER PARAGRAPHE. Sans lui, `lire` ne savait pas
    # ou poser ces champs dans l'ordre du document et les laissait
    # de cote : la rubrique « Préconisations et conclusion » etait
    # bien construite, et jamais affichee.
    rang0 = tampon[0][3] if tampon else 0

    def texte_de(lot):
        """Les lignes du lot, sans les vides de tête et de queue."""
        lignes = [x[1] for x in lot]
        while lignes and not lignes[0]:
            lignes.pop(0)
        while lignes and not lignes[-1]:
            lignes.pop()
        return "\n".join(lignes)

    out = [({"cle": cle + SEP_AJOUT + "conclusion", "genre": "long",
             "libelle": "Conclusion", "groupe": section,
             "valeur": texte_de(haut),
             "ou": cle, "part": "conclusion", "base": cle,
             "i_para": rang0, "defaut": CONCLUSION_DEFAUT,
             "n_paras": len(haut)},
            [x[0] for x in haut])]
    if puces or coupe >= 0:
        out.append(({"cle": cle + SEP_AJOUT + "preconisations",
                     "genre": "liste", "libelle": "Préconisations",
                     "groupe": section,
                     "valeur": "\n".join(x[1] for x in puces if x[1]
                                         and x[1] != "…"),
                     "ou": cle, "part": "preconisations", "base": cle,
                     "i_para": rang0,
                     "n_paras": len(puces)},
                    [x[0] for x in puces]))
    if apres and any(x[1] for x in apres):
        out.append(({"cle": cle + SEP_AJOUT + "apres", "genre": "long",
                     "libelle": "Pour finir", "groupe": section,
                     "valeur": texte_de(apres),
                     "ou": cle, "part": "apres", "base": cle,
                     "i_para": rang0,
                     "n_paras": len(apres)},
                    [x[0] for x in apres]))
    return out


def suggestions_de(corps):
    """
    Les préconisations courantes lues dans la trame, sous le titre
    « Exemples de préconisations ».

    ON LES PREND DANS LA TRAME PLUTOT QUE DANS CE FICHIER. Elles y
    sont déjà, en bas du document : les recopier ici, c'était deux
    listes libres de diverger — celle qu'il corrige dans sa trame et
    celle que le formulaire propose. Sans ce titre, la liste
    déclarée plus haut sert de secours.
    """
    out, dedans = [], False
    for el in corps:
        if el.tag == W + "tbl":
            if dedans:
                break
            continue
        if el.tag != W + "p":
            continue
        texte = _t(_texte_para(el))
        if not dedans:
            if texte.rstrip(":").strip().startswith(TITRE_EXEMPLES):
                dedans = True
            continue
        if not texte:
            continue
        if _est_titre(texte.rstrip(":").strip()):
            break
        out.append(texte)
    return out or list(SUGGESTIONS)


def lire(octets):
    """
    La structure du formulaire : {"champs": [...], "grille": [...]}.

    champs : dans l'ordre du document, chacun
        {cle, genre, libelle, groupe, ou, rang, valeur|options}
      genre : "texte" (une ligne), "long" (plusieurs), "cases",
              "liste" (les préconisations)
    grille : lignes de la grille, chacune
        {genre: "titre"|"entete"|"item", texte, cle?, valeur?}
    """
    racine = _ouvrir(octets)
    corps = _corps(racine)
    champs, grille = [], []
    rang_grille, it = 0, 0
    dernier_titre = ""
    # Les champs hors tableaux, lus une fois ; on les pose quand on
    # rencontre leur premier paragraphe, pour garder l'ordre du
    # document.
    #
    # ON LES REPERE PAR LEUR RANG, PAS PAR id(). lxml ne rend pas
    # toujours le meme objet Python pour un meme noeud : l'ancien
    # objet libere, l'adresse se reutilise, et deux paragraphes
    # differents se retrouvent sous la meme cle. Le champ « Examen »
    # apparaissait alors deux fois dans la structure, et la relecture
    # d'un rapport y versait la valeur du champ voisin — un appel sur
    # deux, selon le ramasse-miettes. Une faute qu'aucune relecture du
    # code ne montre.
    # PLUSIEURS CHAMPS PEUVENT PARTAGER UN RANG. Une section libre du
    # corps en donne trois — conclusion, préconisations, et ce qui
    # suit — et tous commencent au même paragraphe. Un dictionnaire
    # simple n'en gardait qu'un : le dernier, celui qui porte la
    # phrase finale, et le découpage le resplittait ensuite en une
    # conclusion qui ne contenait pas la conclusion.
    par_rang = {}
    for c, _e in champs_du_corps(corps):
        if "i_para" in c:
            par_rang.setdefault(c["i_para"], []).append(c)
    i_para = 0
    for el in corps:
        if el.tag == W + "p":
            texte = _t(_texte_para(el))
            if texte:
                dernier_titre = texte.rstrip(":").strip() or dernier_titre
            champs.extend(par_rang.get(i_para) or [])
            i_para += 1
        elif el.tag == W + "tbl":
            if _est_grille(el):
                grille = _lire_grille(el, it)
                rang_grille = len(champs)
            else:
                champs.extend(c for c, _o
                              in _champs_du_tableau(el, it, dernier_titre))
            it += 1
    champs = _couper_conclusion(champs)
    champs = _poser_ajouts(champs)
    # Les preconisations courantes sont celles de la trame.
    propositions = suggestions_de(corps)
    for c in champs:
        if c["genre"] == "liste":
            c["suggestions"] = propositions
    for n, c in enumerate(champs):
        c["rang"] = n
    return {"champs": champs, "grille": grille,
            "rang_grille": rang_grille}


def _couper_conclusion(champs):
    """
    Coupe la cellule de conclusion en deux champs : le paragraphe, et
    la liste des préconisations.

    LA COUPURE SE FAIT A LA PHRASE QUI LES ANNONCE, et celle-ci reste
    du côté de la conclusion. Si la phrase n'est pas là — trame
    différente, conclusion raccourcie — on ne coupe pas : tout reste
    dans le premier champ, et la liste s'ouvre vide. Couper au jugé
    aurait verse la fin de la conclusion dans les préconisations.
    """
    sortie = []
    for c in champs:
        # UN CHAMP DEJA COUPE NE SE RECOUPE PAS. Les sections libres
        # du corps sont découpées à la lecture ; les repasser ici
        # faisait d'un morceau deux morceaux de morceau.
        if (c["genre"] != "long" or c.get("part")
                or _t(c.get("groupe")) != GROUPE_CONCLUSION):
            sortie.append(c)
            continue
        lignes = [x for x in (c.get("valeur") or "").split("\n")]
        coupe = -1
        for i, ligne in enumerate(lignes):
            if MARQUE_PRECONISATIONS in ligne.lower():
                coupe = i
                break
        if coupe < 0:
            haut, bas = lignes, []
        else:
            haut, bas = lignes[:coupe + 1], lignes[coupe + 1:]
        base = c["cle"]
        sortie.append(dict(c, cle=base + SEP_AJOUT + "conclusion",
                           libelle="Conclusion",
                           valeur="\n".join(x for x in haut),
                           defaut=CONCLUSION_DEFAUT, part="conclusion",
                           base=base))
        sortie.append(dict(c, cle=base + SEP_AJOUT + "preconisations",
                           genre="liste", libelle="Préconisations",
                           valeur="\n".join(x for x in bas if _t(x)),
                           suggestions=SUGGESTIONS, part="preconisations",
                           base=base))
    return sortie


def adapter(valeurs, structure):
    """
    Les valeurs enregistrées, remises dans les champs d'aujourd'hui.

    LA CELLULE DE CONCLUSION A ETE COUPEE EN DEUX. Les contrôles
    saisis avant cette coupure portent la valeur entiere sous
    l'ancienne cle : affichee telle quelle, elle n'allait nulle part,
    le champ s'ouvrait sur le texte type et la liste restait vide.
    Le travail etait toujours dans le fichier, mais invisible — et il
    aurait disparu au premier enregistrement.

    On ne touche pas aux valeurs du magasin : on rend une copie
    adaptee. La conversion se refait a chaque ouverture, tant que
    l'ancienne cle est la, et disparait d'elle-meme au premier
    enregistrement.
    """
    v = dict(valeurs or {})
    for c in structure.get("champs") or []:
        base = c.get("base")
        if not base or c["cle"] in v or base not in v:
            continue
        morceaux = _couper_conclusion([{
            "genre": "long", "groupe": GROUPE_CONCLUSION, "cle": base,
            "libelle": c["libelle"], "valeur": str(v.get(base) or "")}])
        for m in morceaux:
            if m.get("part") == c.get("part"):
                v[c["cle"]] = m["valeur"]
    return v


def _poser_ajouts(champs):
    """Insère les champs déclarés après leur ancre."""
    presents = {_t(c["libelle"]).lower() for c in champs}
    sortie = []
    for c in champs:
        sortie.append(c)
        for a in AJOUTS:
            if _t(a["libelle"]).lower() in presents:
                continue                    # la trame le porte déjà
            if not _t(c["libelle"]).startswith(a["apres"]):
                continue
            sortie.append({"cle": a["cle"], "genre": a["genre"],
                           "libelle": a["libelle"], "ou": a["cle"],
                           "groupe": c.get("groupe") or "",
                           "valeur": "", "ajout": True,
                           "apres": c["cle"]})
    return sortie


def _corps_est_champ(libelle):
    """
    Ce paragraphe du corps est-il un champ ?

    LES CHAMPS AJOUTES EN FONT PARTIE. Quand on relit un rapport que
    ce module a produit, « Projet d'orientation : ... » est un
    paragraphe du corps comme un autre : sans cette reconnaissance,
    sa valeur etait perdue a la relecture d'un controle precedent, et
    l'ecriture en ajoutait un SECOND, le document finissant avec deux
    lignes « Projet d'orientation ».
    """
    t = _t(libelle)
    if any(t.startswith(x) for x in CORPS_CHAMPS):
        return True
    return any(t.startswith(_t(a["libelle"])) for a in AJOUTS)


def _est_grille(tbl):
    """La grille est le tableau qui porte les colonnes NA / PA / A / NE."""
    for tr in _lignes(tbl)[:6]:
        cells = _cellules(tr)
        if len(cells) >= 5:
            textes = [_t("".join(_texte_para(p)
                                 for p in _paragraphes(c)))
                      for c in cells]
            if _ENTETE_GRILLE.search(textes[0] or ""):
                return True
    return False


def _cellule_de_libelle(tc):
    """
    Cette cellule n'est-elle qu'un intitulé pour sa voisine ?

    C'EST LA FORME DE LA SECONDE TABLE : à gauche « Lieu où se
    déroulent les enseignements », à droite les quatre cases. Sans
    cette règle, chaque case devenait une question à elle seule, sans
    libellé — sept questions « Raisons du choix » au lieu d'une à sept
    réponses. La règle se lit dans le document et ne suppose rien :
    une cellule sans case et sans « : » n'attend pas de réponse, elle
    en annonce une.
    """
    textes = [_t(_texte_para(p)) for p in _paragraphes(tc)]
    plein = " ".join(x for x in textes if x)
    if not plein or ":" in plein:
        return ""
    for p in _paragraphes(tc):
        if _cases_du_para(p):
            return ""
    return plein


def _champs_du_tableau(tbl, it, titre_avant=""):
    """
    [(champ, objet)] pour un tableau — objet = ce sur quoi écrire.

    UN SEUL PARCOURS, POUR LIRE COMME POUR ECRIRE, comme pour le
    corps. Il y en avait deux, et ils ont diverge des la premiere
    cellule vide : la lecture lui donnait un champ, l'ecriture
    l'ignorait, et les preconisations saisies dans une trame vierge
    n'allaient nulle part. Douzieme fois que ce projet paie ce
    defaut ; la onzieme etait de moi, et celle-ci aussi.
    """
    out = []
    for ir, tr in enumerate(_lignes(tbl)):
        cells = _cellules(tr)
        groupe = ""
        depart = 0
        if len(cells) == 2:
            lib = _cellule_de_libelle(cells[0])
            if lib:
                groupe, depart = lib, 1
        if len(cells) == 1 and not groupe:
            # UN TABLEAU D'UNE SEULE CELLULE S'ANNONCE LUI-MEME quand
            # son premier paragraphe est un intitule sans valeur :
            # « AVIS DE L'INSPECTEUR - INSPECTRICE : ». Sinon on garde
            # le dernier titre rencontre dans le corps.
            groupe = _intitule_de_cellule(cells[0]) or titre_avant
        for ic, tc in enumerate(cells[depart:], start=depart):
            racine_cle = f"t{it}.{ir}.{ic}"
            trouves = _champs_de_cellule(tc, racine_cle, groupe)
            # UNE CELLULE VIDE SOUS UN INTITULE EST UNE CELLULE A
            # REMPLIR, pas une cellule a ignorer. Dans une trame
            # vierge, la cellule des preconisations ne contient rien :
            # elle ne produisait aucun champ, et la rubrique
            # « Préconisations et conclusion » n'apparaissait pas du
            # tout dans le formulaire. Il n'y avait alors nulle part
            # ou les saisir.
            paras = _paragraphes(tc)
            if not trouves and groupe and len(cells) - depart == 1:
                trouves = [{"cle": racine_cle, "genre": "long",
                            "libelle": groupe, "groupe": groupe,
                            "valeur": "", "ou": racine_cle,
                            "n_paras": max(1, len(paras))}]
            for c in trouves:
                out.append((c, _objet_du_champ(c, racine_cle, paras)))
    return out


# Au-dela, « Label : » n'est plus un intitule mais une phrase qui se
# termine par deux points.
LIBELLE_MAX = 45

# UNE OPTION DONT LE TEXTE SE MODIFIE. Trois signes, lus dans la
# trame : elle invite a preciser, elle se termine par deux points, ou
# son texte est deja long — c'est alors une phrase, pas une etiquette.
OPTION_LONGUE = 55
_A_PRECISER = ("préciser", ":")


def _est_libre(libelle):
    t = (libelle or "").strip()
    return (len(t) > OPTION_LONGUE
            or t.endswith(":")
            or "préciser" in t.lower())


def _est_texte_libre(lignes):
    """
    Cette cellule est-elle de la prose, ou une suite de champs ?

    LA CELLULE DU RESPONSABLE LEGAL A TROIS LIGNES — « Responsable
    légal 1 : », « Téléphone : », « Courriel : » — et la regle « plus
    de deux lignes, donc du texte libre » les avait fondues en un seul
    bloc de prose, effacant trois champs. On compte donc les lignes
    qui s'annoncent par un intitule court : au-dela d'une, ce sont des
    champs.
    """
    courts = 0
    for ligne in lignes:
        libelle, sep, _v = ligne.partition(":")
        if sep and 0 < len(_t(libelle)) <= LIBELLE_MAX:
            courts += 1
    return courts <= 1


def _intitule_de_cellule(tc):
    """
    L'intitulé que porte le premier paragraphe d'une cellule, ou "".

    IL RESTE UN INTITULE UNE FOIS LA CELLULE REMPLIE. On exigeait
    qu'aucune valeur ne le suive : « Constats et observations: » etait
    donc un intitule dans la trame vierge et plus du tout une fois
    renseigne. La rubrique changeait alors de nom entre la trame et
    le rapport, et relire un controle precedent n'y retrouvait rien.
    Une structure qui depend de ce qu'on a saisi n'est pas une
    structure.
    """
    for p in _paragraphes(tc):
        txt = _t(_texte_para(p))
        if not txt:
            continue
        if _cases_du_para(p):
            return ""
        libelle, sep, _valeur = txt.partition(":")
        if sep and 0 < len(_t(libelle)) <= LIBELLE_MAX:
            return _t(libelle)
        return ""
    return ""


def _champs_de_cellule(tc, racine_cle, groupe):
    """
    Les champs d'une cellule. Quatre regroupements, tous lus dans la
    forme du document :

    1. UNE CELLULE SANS CASE ET A PLUSIEURS PARAGRAPHES est un seul
       texte long. C'est la forme des préconisations : des phrases
       libres, dont l'une contient « : » sans pour autant annoncer un
       champ.

    2. DES CASES QUI SE SUIVENT, SEULES DANS LEUR PARAGRAPHE, sont les
       réponses de la question ouverte juste avant. « Activités
       culturelles : musée… / bibliothèque… / association… » est une
       question à trois réponses, pas trois questions.

    3. UNE CASE SANS RIEN APRES ELLE prend pour libellé la phrase qui
       la précède. C'est la forme de l'avis de l'inspecteur.

    4. UNE QUESTION SANS LIBELLE prend celui du paragraphe d'avant,
       quand celui-ci n'attend rien lui-même (« Adulte(s) présent(s)
       le jour du contrôle : » puis les cases).
    """
    paras = _paragraphes(tc)
    textuels = [p for p in paras if _t(_texte_para(p))]
    if textuels and not any(_cases_du_para(p) for p in paras):
        lignes = [_t(_texte_para(p)) for p in textuels]
        if len(lignes) > 2 and _est_texte_libre(lignes):
            return [{"cle": racine_cle, "genre": "long",
                     "libelle": groupe or "Texte", "groupe": groupe,
                     "valeur": "\n".join(lignes), "ou": racine_cle,
                     "n_paras": len(paras)}]

    # 3. APPARIEMENT « PHRASE PUIS CASE », FAIT EN PREMIER. Une case
    # seule et muette prend pour libellé la phrase qui la précède, et
    # cette phrase cesse d'être un champ. Le faire en cours de route,
    # après les autres regroupements, laissait la phrase déjà avalée
    # par le champ d'avant — et la case repartait sans libellé.
    portes = {}
    precedent = None
    for ip, p in enumerate(paras):
        cases = _cases_du_para(p)
        if (len(cases) == 1 and not cases[0][3]
                and not _avant_premiere_case(p) and precedent is not None):
            portes[ip] = _t(_texte_para(paras[precedent]))
            portes[precedent] = None
            precedent = None
            continue
        if _t(_texte_para(p)) and not cases:
            precedent = ip
        else:
            precedent = None

    champs, en_cours, avant = [], None, None
    for ip, p in enumerate(paras):
        if portes.get(ip, "") is None:
            continue                        # phrase devenue libellé
        cle = f"{racine_cle}.{ip}"
        bruts = _champs_du_para(p, cle, cle, groupe)
        if not bruts:
            continue
        c = bruts[0]

        if c["genre"] == "cases":
            seule = len(c["options"]) == 1
            if seule and portes.get(ip):
                # LE LIBELLE VIENT DU PARAGRAPHE D'AVANT, donc aucun
                # run ne le porte apres la case : il n'est pas
                # modifiable ici. Le marquer « libre » afficherait une
                # zone de saisie dont la valeur ne serait jamais
                # ecrite — un champ qui ment.
                c["options"][0]["libelle"] = portes[ip]
                c["options"][0]["libre"] = False
            # 2. elle rejoint la question precedente
            if seule and not c["libelle"] and en_cours is not None:
                en_cours["options"].extend(c["options"])
                avant = None
                continue
            # 4. elle prend le libelle du paragraphe d'avant
            if not c["libelle"] and avant is not None \
                    and avant.get("genre") == "texte" \
                    and not avant.get("valeur"):
                c["libelle"] = avant["libelle"]
                if champs and champs[-1] is avant:
                    champs.pop()
            en_cours = c
            champs.append(c)
            avant = None
            continue

        # Une ligne sans libelle prolonge la valeur du champ d'avant,
        # ou devient une remarque libre si elle n'a rien a prolonger.
        #
        # AUCUNE LIGNE DE TEXTE N'EST ABANDONNEE. « Jaiden est
        # autonome et la maman intervient en etayage. » suivait une
        # question a cocher : faute de champ ou la ranger, elle etait
        # ecartee — et se retrouvait telle quelle dans le rapport de
        # l'enfant suivant. Une phrase sur un enfant qu'on ne peut pas
        # reecrire est une phrase qu'on ne peut pas retirer.
        if c["genre"] == "suite":
            # UNE SUITE SE RECOLLE AUSSI A UNE SUITE. Deux lignes
            # libres qui se suivent sont une remarque en deux lignes,
            # pas deux remarques : sans cela, relire un rapport
            # produit par ce module n'en rendait que la premiere
            # ligne, et la seconde devenait un champ orphelin.
            if champs and champs[-1]["genre"] in ("texte", "long", "suite"):
                champs[-1]["valeur"] = "\n".join(
                    x for x in (champs[-1].get("valeur"), c["valeur"]) if x)
                champs[-1]["genre"] = "long"
                # COMBIEN DE PARAGRAPHES CE CHAMP OCCUPE. Sans ce
                # compte, l'ecriture ne touchait que le premier : les
                # lignes suivantes de l'exemple restaient en place —
                # « Il est passionne par la culture japonaise » dans
                # le rapport d'un autre enfant.
                champs[-1]["n_paras"] = champs[-1].get("n_paras", 1) + 1
                avant = None
                en_cours = None
                continue
            avant = c
            en_cours = None
            champs.append(c)
            continue

        en_cours = None
        avant = c
        champs.append(c)

    # TOUT CHAMP LIBRE SANS INTITULE S'APPELLE « Remarque », qu'il
    # soit reste une suite ou qu'il ait absorbe la ligne suivante.
    # Ne nommer que les premiers donnait deux intitules differents
    # pour le meme champ selon qu'il tenait sur une ligne ou deux —
    # et le rapprochement avec un rapport precedent echouait
    # precisement sur les champs a plusieurs lignes.
    sortie = []
    for c in champs:
        if c["genre"] == "suite":
            c["genre"] = "long"
        if c["genre"] == "long" and not c["libelle"]:
            c["libelle"] = "Remarque"
        sortie.append(c)
    return sortie


def _champs_du_para(p, cle, ou, groupe=""):
    """
    Les champs portés par un paragraphe. Il peut n'y en avoir aucun.

    TROIS CAS :
      - le paragraphe porte des cases → un champ « cases », dont le
        libellé est ce qui précède la première case ;
      - il contient « : » → un champ de texte, le libellé devant, la
        valeur derrière ;
      - sinon → « suite » : du texte sans libellé. Dans une cellule
        de texte libre, ces suites se recollent en un champ long ;
        ailleurs, c'est du texte de la trame et on les écarte.
    """
    texte = _texte_para(p)
    cases = _cases_du_para(p)
    if cases:
        libelle = _avant_premiere_case(p).rstrip(":").strip().lstrip("•").strip()
        return [{"cle": cle, "genre": "cases", "libelle": libelle,
                 "ou": ou, "groupe": groupe,
                 "options": [{"cle": i or f"{cle}_{n}", "libelle": lib,
                              "coche": c, "libre": _est_libre(lib)}
                             for n, (_el, i, c, lib, _p)
                             in enumerate(cases)]}]
    brut = _t(texte)
    if not brut:
        return []
    if ":" in brut:
        libelle, _, valeur = brut.partition(":")
        libelle = _t(libelle).lstrip("•").strip()
        if libelle and not _est_titre(libelle):
            return [{"cle": cle, "genre": "texte", "libelle": libelle,
                     "valeur": _t(valeur), "ou": ou, "groupe": groupe}]
    return [{"cle": cle, "genre": "suite", "libelle": "", "valeur": brut,
             "ou": ou, "groupe": groupe}]


def _ajout_de(libelle):
    """L'ajout que ce paragraphe porte deja, ou None."""
    t = _t(libelle)
    for a in AJOUTS:
        if t.startswith(_t(a["libelle"])):
            return a
    return None


def _est_titre(libelle):
    return any(libelle.startswith(x) for x in TITRES)


def _lire_grille(tbl, it):
    """Les lignes de la grille, dans l'ordre."""
    out = []
    for ir, tr in enumerate(_lignes(tbl)):
        cells = _cellules(tr)
        textes = [_t("".join(_texte_para(p) for p in _paragraphes(c)))
                  for c in cells]
        t0 = textes[0] if textes else ""
        if len(cells) < 5:
            out.append({"genre": "titre", "texte": t0, "ou": f"g{it}.{ir}"})
            continue
        if _ENTETE_GRILLE.search(t0):
            out.append({"genre": "entete", "texte": t0,
                        "ou": f"g{it}.{ir}"})
            continue
        valeur = ""
        for n, d in enumerate(DEGRES, start=1):
            if n < len(textes) and textes[n].lower() == MARQUE_GRILLE:
                valeur = d
                break
        out.append({"genre": "item", "texte": t0, "valeur": valeur,
                    "cle": f"g{it}.{ir}", "ou": f"g{it}.{ir}"})
    return out


# ====================================================================
#  ECRIRE DANS UNE COPIE DE LA TRAME
# ====================================================================
#
#  LES VALEURS SONT POSEES AUX ADRESSES RELUES DANS LA TRAME, et le
#  libelle de chaque champ est VERIFIE avant d'ecrire. Une adresse
#  figee dans un fichier de donnees et une trame qui a bouge entre
#  temps, c'est la valeur d'un champ ecrite dans un autre — un numero
#  de telephone a la place d'une date de naissance, et personne pour
#  s'en apercevoir. Quand le libelle ne correspond plus, on n'ecrit
#  pas : on le signale.
# ====================================================================

def ecrire(octets_trame, valeurs, grille=None):
    """
    (octets du document rempli, rapport).

    valeurs : {cle du champ: valeur}
        - champ « texte »  : une chaine
        - champ « long »   : une chaine, les lignes separees par \\n
        - champ « cases »  : la liste des cles d'options cochees
    grille  : {cle de l'item: "NA"|"PA"|"A"|"NE"|""}

    rapport : {"ecrits": n, "ignores": [(cle, motif)]}
    """
    if not DISPONIBLE:
        raise RuntimeError(EXPLICATION)
    racine = _ouvrir(octets_trame)
    corps = _corps(racine)
    index, index_grille = _indexer(corps)
    rapport = {"ecrits": 0, "ignores": []}

    valeurs, ajouts = _recoller(valeurs or {}, index)
    for cle, valeur in valeurs.items():
        cible = index.get(cle)
        if cible is None:
            rapport["ignores"].append((cle, "champ absent de la trame"))
            continue
        champ, objet = cible
        if champ["genre"] == "cases":
            # LA VALEUR D'UN CHAMP DE CASES EST SOIT LA LISTE DES
            # OPTIONS COCHEES, soit {"coches": [...], "textes":
            # {option: texte}} quand le libelle d'une option se
            # modifie. Les deux formes sont acceptees : la premiere
            # suffit presque partout, la seconde sert aux options qui
            # portent une precision ou un recit.
            connues = {o["cle"] for o in champ["options"]}
            if isinstance(valeur, dict):
                voulues = set(valeur.get("coches") or [])
            else:
                voulues = set(valeur or [])
            inconnues = voulues - connues
            if inconnues:
                rapport["ignores"].append(
                    (cle, f"option(s) absente(s) : {sorted(inconnues)}"))
            textes = valeur.get("textes", {}) if isinstance(valeur, dict) \
                else {}
            for o, (sdt, porteurs) in objet:
                _poser_case(sdt, o["cle"] in voulues)
                if o["cle"] in textes:
                    _poser_libelle_option(porteurs, textes[o["cle"]])
            rapport["ecrits"] += 1
        else:
            # LA CELLULE DE CONCLUSION ARRIVE EN DEUX MORCEAUX, dans
            # un dictionnaire ; les autres champs, en texte. Convertir
            # sans regarder, c'est ecrire « {'haut': [...]} » dans le
            # rapport — et cela se voit seulement en ouvrant le
            # document produit.
            _poser_texte(objet, champ,
                         valeur if isinstance(valeur, dict)
                         else str(valeur or ""))
            rapport["ecrits"] += 1

    for a in AJOUTS:
        texte = ajouts.get(a["cle"])
        if not _t(texte or ""):
            continue
        # LE PARAGRAPHE EXISTE DEJA ? On ecrit dedans. Sans ce test,
        # remplir deux fois le meme document y laissait deux lignes
        # « Projet d'orientation ».
        deja = index.get(a["cle"])
        if deja is not None:
            _poser_texte(deja[1], deja[0], _t(texte))
            rapport["ecrits"] += 1
        elif _poser_ajout(index, a, texte):
            rapport["ecrits"] += 1
        else:
            rapport["ignores"].append(
                (a["cle"], f"ancre « {a['apres']} » introuvable"))

    for cle, degre in (grille or {}).items():
        tr = index_grille.get(cle)
        if tr is None:
            rapport["ignores"].append((cle, "ligne absente de la grille"))
            continue
        _poser_degre(tr, degre)
        rapport["ecrits"] += 1

    return _rezipper(octets_trame, racine), rapport


def _recoller(valeurs, index):
    """
    (valeurs pour la trame, valeurs des champs ajoutés).

    LA CONCLUSION EST SAISIE EN MORCEAUX, et la trame les range de
    deux facons selon la version :

      - en TABLEAU, une seule cellule porte la conclusion et les
        preconisations : les morceaux doivent se recoller avant
        d'etre ecrits ;
      - en TEXTE DE CORPS, chaque morceau a ses propres paragraphes :
        il s'ecrit a sa place, et les recoller les mettrait tous
        dans le premier.

    ON REGARDE DONC L'INDEX plutot que de supposer : si le morceau a
    une place a lui, il y va ; sinon on recolle. Supposer l'une des
    deux formes, c'etait marcher sur la trame d'essai et ne rien
    ecrire sur celle en service — exactement ce qui s'est passe.
    """
    sorties, parts, ajouts = {}, {}, {}
    for cle, v in valeurs.items():
        if cle.startswith(SEP_AJOUT):
            ajouts[cle] = v
            continue
        if SEP_AJOUT in cle and cle not in index:
            base, _s, part = cle.partition(SEP_AJOUT)
            parts.setdefault(base, {})[part] = v
            continue
        sorties[cle] = v
    for base, p in parts.items():
        lignes = [x for x in str(p.get("conclusion") or "").split("\n")]
        preco = [x for x in str(p.get("preconisations") or "").split("\n")
                 if _t(x)]
        # LES DEUX MOITIES RESTENT DISTINCTES jusqu'a l'ecriture. La
        # cellule alterne des paragraphes ordinaires et des
        # paragraphes a puce : en recollant tout en une seule chaine,
        # les lignes tombaient une sur deux au mauvais endroit, et la
        # premiere preconisation sortait sans puce quand la suivante
        # en avait une. On passe donc le haut et le bas separement.
        sorties[base] = {"haut": lignes, "bas": preco}
    return sorties, ajouts


def _poser_ajout(index, ajout, texte):
    """
    Ecrit un champ absent de la trame, dans un paragraphe neuf place
    juste apres son ancre.

    LE PARAGRAPHE EST UNE COPIE DE L'ANCRE : il en reprend la police,
    la taille et les retraits. Un paragraphe cree de rien serait au
    style par defaut du document, et se verrait.
    """
    for cle, (champ, objet) in index.items():
        if champ["genre"] == "cases":
            continue
        if not _t(champ["libelle"]).startswith(ajout["apres"]):
            continue
        paras = [p for p in objet if p is not None]
        if not paras:
            return False
        copie = _copier_para(paras[-1])
        paras[-1].addnext(copie)
        # ON POSE L'INTITULE, PUIS ON LAISSE _poser_texte ECRIRE :
        # un projet d'orientation tient parfois en deux phrases, et
        # recoller les lignes en une seule ligne, c'est perdre la
        # mise en page sans le dire. _poser_texte sait ajouter les
        # paragraphes qui manquent.
        _remplacer_para(copie, f"{ajout['libelle']} :")
        _poser_texte([copie], dict(ajout, genre="long"), texte)
        return True
    return False


def _indexer(corps):
    """
    {cle: (champ, objet)} et {cle: ligne de grille}.

    L'index est construit par le MEME parcours que `lire` : les cles
    sont donc les memes, et il n'y a pas deux facons de nommer un
    champ.
    """
    index, index_grille = {}, {}
    it = 0
    dernier_titre = ""
    # LE CORPS EST PARCOURU PAR LA MEME FONCTION QU'A LA LECTURE :
    # memes champs, memes paragraphes, meme recollement des lignes de
    # continuation. Deux parcours separes avaient deja diverge.
    for c, elements in champs_du_corps(corps):
        index[c["cle"]] = (c, elements)
    for el in corps:
        if el.tag == W + "p":
            texte = _t(_texte_para(el))
            if texte:
                dernier_titre = texte.rstrip(":").strip() or dernier_titre
        elif el.tag == W + "tbl":
            if _est_grille(el):
                for ir, tr in enumerate(_lignes(el)):
                    index_grille[f"g{it}.{ir}"] = tr
            else:
                for c, objet in _champs_du_tableau(el, it, dernier_titre):
                    index[c["cle"]] = (c, objet)
            it += 1
    return index, index_grille


def _objet_du_champ(champ, racine_cle, paras):
    """
    Ce sur quoi il faudra ecrire : les paragraphes d'un champ de
    texte, ou les couples (option, élément sdt) d'un champ de cases.
    """
    if champ["genre"] == "cases":
        par_id = {}
        for p in paras:
            for el, ident, _c, _lib, porteurs in _cases_du_para(p):
                par_id[ident] = (el, porteurs)
        return [(o, par_id[o["cle"]]) for o in champ["options"]
                if o["cle"] in par_id]
    if champ["cle"] == racine_cle:          # champ long : toute la cellule
        return list(paras)
    try:
        n = int(champ["cle"].rsplit(".", 1)[1])
    except (IndexError, ValueError):
        return list(paras[:1])
    return paras[n:n + max(1, int(champ.get("n_paras", 1)))]


# ====================================================================
#  POSER UNE VALEUR
# ====================================================================

def _poser_case(sdt, coche):
    """
    Coche ou decoche une case.

    ON CHANGE L'ETAT *ET* LE CARACTERE AFFICHE. Word garde les deux :
    `w14:checked` dit l'etat, et un `w:t` porte le signe que l'on
    voit. Ne changer que l'un donne un document qui se contredit —
    coche a l'ecran, vide quand on clique dedans, ou l'inverse.
    """
    cb = sdt.find(f".//{W14}checkbox")
    if cb is not None:
        ch = cb.find(f"{W14}checked")
        if ch is None:
            ch = etree.SubElement(cb, W14 + "checked")
        ch.set(W14 + "val", "1" if coche else "0")
    contenu = sdt.find(W + "sdtContent")
    if contenu is None:
        return
    signe = COCHE if coche else VIDE
    noeuds = list(contenu.iter(W + "t"))
    for i, n in enumerate(noeuds):
        n.text = signe if i == 0 else ""


def _runs_du_para(p):
    """
    Les runs du paragraphe, dans l'ordre, LIENS HYPERTEXTES COMPRIS.

    Un courriel saisi dans Word devient un <w:hyperlink> qui contient
    ses propres runs : ils ne sont pas enfants directs du paragraphe.
    Les ignorer laissait l'ancienne adresse collée derrière la
    nouvelle valeur — « ESSAI Courriel marielledina@yahoo.fr ».
    """
    out = []
    for el in p:
        if el.tag == W + "r":
            out.append(el)
        elif el.tag == W + "hyperlink":
            out.extend(r for r in el if r.tag == W + "r")
    return out


def _texte_du_run(r):
    return "".join(n.text or "" for n in r.iter(W + "t"))


def _vider_run(r):
    noeuds = list(r.iter(W + "t"))
    for n in noeuds:
        n.text = ""
    return noeuds


def _poser_dans_run(r, texte):
    """Met `texte` dans le premier <w:t> du run et vide les autres."""
    noeuds = list(r.iter(W + "t"))
    if not noeuds:
        n = etree.SubElement(r, W + "t")
        noeuds = [n]
    for i, n in enumerate(noeuds):
        n.text = texte if i == 0 else ""
        if i == 0:
            n.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def _poser_apres_libelle(p, valeur):
    """
    Remplace ce qui suit le premier « : » du paragraphe.

    LE LIBELLE EST A CHEVAL SUR PLUSIEURS RUNS. « NOM », « et prenom
    de l'enfant », « : », « DINA Jaiden » sont quatre runs dans la
    trame : Word scinde un texte au fil des corrections. On recolle
    donc pour trouver les deux points, puis on ecrit dans le run qui
    les porte et l'on vide les suivants. C'est la meme operation que
    pour les diaporamas, et pour la meme raison.
    """
    runs = _runs_du_para(p)
    entier = "".join(_texte_du_run(r) for r in runs)
    i = entier.find(":")
    if i < 0:
        return False
    pos, ecrit = 0, False
    for r in runs:
        texte = _texte_du_run(r)
        d, f = pos, pos + len(texte)
        pos = f
        if f <= i:
            continue                        # entierement dans le libelle
        if d <= i < f:                      # le run porte les deux points
            _poser_dans_run(r, texte[:i - d + 1] + " " + valeur)
            ecrit = True
        else:
            _vider_run(r)
    if not ecrit and runs:                  # les deux points finissent un run
        _poser_dans_run(runs[-1], _texte_du_run(runs[-1]) + " " + valeur)
    return True


def _poser_libelle_option(porteurs, texte):
    """
    Reecrit le texte qui suit une case a cocher.

    IL N'EST PAS TOUJOURS UN SIMPLE LIBELLE. Dans cette trame, la
    septieme raison du choix de l'instruction porte, a la suite de son
    intitule, un recit de plusieurs lignes sur l'enfant. Ne pas
    pouvoir le reecrire, c'est produire le rapport d'un enfant avec
    l'histoire d'un autre — et la relecture ne l'attrape pas, parce
    que le texte est a sa place et bien forme.
    """
    if not porteurs:
        return
    # L'ESPACE DEVANT EST CELUI DE LA TRAME : sans lui, le texte se
    # colle au carre de la case.
    _poser_dans_run(porteurs[0], " " + texte.lstrip())
    for r in porteurs[1:]:
        _vider_run(r)


def _a_puce(p):
    """Ce paragraphe porte-t-il une numérotation (une puce) ?"""
    return p.find(f"{W}pPr/{W}numPr") is not None


def _poser_conclusion(paras, haut, bas):
    """
    Écrit la conclusion puis les préconisations dans leur cellule.

    CHAQUE PRECONISATION VA SUR UN PARAGRAPHE A PUCE, pris pour
    modèle sur celui de la trame ; la conclusion garde les
    paragraphes ordinaires. Sans cela, les lignes se posaient dans
    l'ordre des paragraphes existants, qui alternent puce et pas
    puce — et la liste sortait à moitié à puces.
    """
    if not paras:
        return
    ordinaires = [p for p in paras if not _a_puce(p)]
    puces = [p for p in paras if _a_puce(p)]
    modele = puces[0] if puces else paras[-1]

    for n, p in enumerate(ordinaires):
        _remplacer_para(p, haut[n] if n < len(haut) else "")
    reste = haut[len(ordinaires):]
    dernier = ordinaires[-1] if ordinaires else paras[0]
    for ligne in reste:
        copie = _copier_para(dernier)
        dernier.addnext(copie)
        dernier = copie
        _remplacer_para(copie, ligne)

    for n, p in enumerate(puces):
        _remplacer_para(p, bas[n] if n < len(bas) else "")
        if n >= len(bas):
            _retirer_puce(p)
    if len(bas) > len(puces):
        dernier = puces[-1] if puces else modele
        for ligne in bas[len(puces):]:
            copie = _copier_para(modele)
            dernier.addnext(copie)
            dernier = copie
            _remplacer_para(copie, ligne)


def _retirer_puce(p):
    """
    Enlève la puce d'un paragraphe vidé.

    UNE PUCE SANS TEXTE SE VOIT A L'IMPRESSION : un point isolé sous
    la dernière préconisation. Le paragraphe reste, sa puce part.
    """
    pr = p.find(W + "pPr")
    if pr is None:
        return
    num = pr.find(W + "numPr")
    if num is not None:
        pr.remove(num)


def _poser_texte(paras, champ, valeur):
    """
    Pose la valeur d'un champ de texte ou d'un champ long.

    UN CHAMP LONG OCCUPE PLUSIEURS PARAGRAPHES. On reutilise ceux qui
    sont la, on en ajoute si les lignes sont plus nombreuses, et l'on
    vide ceux qui restent. Tout ecrire dans un seul paragraphe
    donnerait un pave : les preconisations se lisent ligne par ligne.
    """
    if isinstance(valeur, dict):            # la cellule de conclusion
        _poser_conclusion(paras, valeur.get("haut") or [],
                          valeur.get("bas") or [])
        return
    lignes = [x for x in (valeur or "").split("\n")]
    # UNE LISTE S'ECRIT COMME UN TEXTE LONG : une ligne par
    # paragraphe. Traitee comme un champ d'une ligne, elle passait
    # par la pose « après les deux points » — et les preconisations
    # ne s'ecrivaient nulle part, les paragraphes a puce de la trame
    # gardant leurs « … ».
    if champ["genre"] not in ("long", "liste"):
        if paras:
            _poser_apres_libelle(paras[0], " ".join(
                x.strip() for x in lignes if x.strip()))
        return
    utiles = [p for p in paras]
    if not utiles:
        return
    # Le premier paragraphe porte-t-il un libelle a conserver ?
    premier = _texte_du_run_entier(utiles[0])
    garde = (champ["genre"] != "liste" and ":" in premier
             and len(_t(premier.split(":")[0])) <= LIBELLE_MAX)
    depart = 0
    if garde:
        _poser_apres_libelle(utiles[0], lignes[0] if lignes else "")
        lignes = lignes[1:]
        depart = 1
    for n, p in enumerate(utiles[depart:]):
        _remplacer_para(p, lignes[n] if n < len(lignes) else "")
    reste = lignes[len(utiles) - depart:]
    if reste and utiles:
        modele = utiles[-1]
        for ligne in reste:
            copie = _copier_para(modele)
            modele.addnext(copie)
            modele = copie
            _remplacer_para(copie, ligne)


def _texte_du_run_entier(p):
    return "".join(_texte_du_run(r) for r in _runs_du_para(p))


def _remplacer_para(p, texte):
    """Met `texte` dans le paragraphe, en gardant la mise en forme."""
    runs = _runs_du_para(p)
    if not runs:
        if texte:
            r = etree.SubElement(p, W + "r")
            _poser_dans_run(r, texte)
        return
    _poser_dans_run(runs[0], texte)
    for r in runs[1:]:
        _vider_run(r)


def _copier_para(p):
    import copy
    return copy.deepcopy(p)


def _poser_degre(tr, degre):
    """Marque la colonne du positionnement et vide les trois autres."""
    cells = _cellules(tr)
    if len(cells) < 5:
        return
    for n, d in enumerate(DEGRES, start=1):
        if n >= len(cells):
            break
        paras = _paragraphes(cells[n])
        if not paras:
            continue
        _remplacer_para(paras[0], MARQUE_GRILLE if d == degre else "")
        for p in paras[1:]:
            _remplacer_para(p, "")


def _rezipper(octets, racine):
    """
    Le .docx d'origine, avec son word/document.xml remplace.

    ON RECOPIE TOUTES LES AUTRES ENTREES TELLES QUELLES : styles,
    polices, numerotations, images. Reconstruire un .docx a partir du
    seul document.xml, c'est perdre la mise en forme de la trame.
    """
    sortie = BytesIO()
    doc = etree.tostring(racine, xml_declaration=False, encoding="UTF-8")
    tete = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    with zipfile.ZipFile(BytesIO(octets)) as src:
        with zipfile.ZipFile(sortie, "w", zipfile.ZIP_DEFLATED) as z:
            for info in src.infolist():
                contenu = src.read(info.filename)
                if info.filename == DOC:
                    contenu = tete + doc
                z.writestr(info, contenu)
    return sortie.getvalue()


# ====================================================================
#  RELIRE UN RAPPORT DEJA REDIGE
# ====================================================================
#
#  Un second controle s'appuie sur le precedent, et le precedent
#  n'est pas forcement dans l'application : c'est souvent un .docx
#  redige avant, voire ailleurs. On le relit donc pour en extraire
#  les reponses.
#
#  LES CLES NE SE CORRESPONDENT PAS D'UN FICHIER A L'AUTRE. Une cle
#  dit « troisieme paragraphe de la deuxieme cellule » ; or un champ
#  long occupe autant de paragraphes qu'il a de lignes, et un rapport
#  rempli n'en a pas le meme nombre que la trame. Entre la trame
#  fournie et un rapport rempli a partir d'elle, cinq cles sur
#  quarante-et-une different deja. Rapprocher par la cle, c'est
#  recopier la reponse d'un champ dans un autre — et la relecture ne
#  l'attrape pas, parce que chaque champ contient bien quelque chose.
#
#  ON RAPPROCHE DONC PAR CE QUI NE BOUGE PAS :
#    - les cases, par l'identifiant que Word donne a chaque controle
#      de contenu : 54 sur 54 se retrouvent ;
#    - les champs de texte, par leur groupe et leur intitule, dans
#      l'ordre quand plusieurs se ressemblent ;
#    - les items de grille, par leur libelle.
#
#  ET L'ON REND LE COMPTE DE CE QUI N'A PAS ETE RETROUVE, au lieu de
#  laisser croire que tout est la.
# ====================================================================

def importer(octets_rapport, structure):
    """
    (valeurs, grille, rapport) lus dans un rapport deja redige.

    structure : la lecture de la TRAME en vigueur. Les cles rendues
    sont les siennes : c'est elle qui commande le formulaire.

    rapport : {"champs": n, "items": n, "sans_suite": [intitulés],
               "inconnus": [intitulés du rapport sans équivalent]}
    """
    if not DISPONIBLE:
        raise RuntimeError(EXPLICATION)
    lu = lire(octets_rapport)
    valeurs, grille = {}, {}
    compte = {"champs": 0, "items": 0, "sans_suite": [], "inconnus": []}

    # --- les cases, par identifiant ------------------------------
    etats = {}
    for c in lu["champs"]:
        if c["genre"] != "cases":
            continue
        for o in c["options"]:
            etats[o["cle"]] = (o["coche"], o["libelle"])

    # --- les textes, par (groupe, intitule), dans l'ordre ---------
    textes = {}
    for c in lu["champs"]:
        if c["genre"] == "cases":
            continue
        textes.setdefault(_signature(c), []).append(c.get("valeur") or "")
    restants = {k: list(v) for k, v in textes.items()}

    for c in structure["champs"]:
        if c["genre"] == "cases":
            coches, precisions, vus = [], {}, 0
            for o in c["options"]:
                etat = etats.get(o["cle"])
                if etat is None:
                    continue
                vus += 1
                coche, libelle = etat
                if coche:
                    coches.append(o["cle"])
                if o["libre"] and libelle:
                    precisions[o["cle"]] = libelle
            if not vus:
                compte["sans_suite"].append(c["libelle"] or c.get("groupe"))
                continue
            valeurs[c["cle"]] = {"coches": coches, "textes": precisions}
            compte["champs"] += 1
            continue

        sig = _signature(c)
        file_ = restants.get(sig)
        if file_:
            valeurs[c["cle"]] = file_.pop(0)
            compte["champs"] += 1
            continue
        # REPLI SUR LE GROUPE SEUL. Un champ long porte l'intitule de
        # son groupe dans la trame et celui de « Remarque » une fois
        # rempli, parce que le decoupage en paragraphes a change. Le
        # rapprochement par intitule le manquait : les preconisations
        # du controle precedent n'etaient pas rappelees. On reprend
        # donc, dans l'ordre, ce qui reste du meme groupe.
        repli = _tirer_du_groupe(restants, _t(c.get("groupe")))
        if repli is not None:
            valeurs[c["cle"]] = repli
            compte["champs"] += 1
            continue
        compte["sans_suite"].append(
            f"{c.get('groupe') or ''} — {c['libelle']}".strip(" —"))

    for sig, reste in restants.items():
        for v in reste:
            if _t(v):
                compte["inconnus"].append(f"{sig[0]} — {sig[1]}".strip(" —"))

    # --- la grille, par libelle d'item ---------------------------
    par_texte = {}
    for g in lu["grille"]:
        if g["genre"] == "item":
            par_texte.setdefault(_t(g["texte"]).lower(), []).append(
                g.get("valeur") or "")
    for g in structure["grille"]:
        if g["genre"] != "item":
            continue
        file_ = par_texte.get(_t(g["texte"]).lower())
        if not file_:
            continue
        grille[g["cle"]] = file_.pop(0)
        compte["items"] += 1

    return valeurs, grille, compte


def _tirer_du_groupe(restants, groupe):
    """
    La prochaine valeur non reprise du meme groupe, lignes recollees.

    Rend None si le groupe est vide ou si rien n'y reste. Un groupe
    vide ne rapproche rien : sans cela, tous les champs sans groupe
    se seraient rapproches les uns des autres.
    """
    if not groupe:
        return None
    # UNE SEULE VALEUR, LA PROCHAINE DU GROUPE. Les reprendre toutes
    # d'un coup, c'etait verser « Langue(s) vivante(s) etudiee(s) »
    # dans la remarque qui la precedait, et laisser le champ des
    # langues vide — deux champs faux pour un seul rapprochement
    # manque. L'ordre des signatures est celui du document.
    for sig in restants:
        if sig[0] != groupe:
            continue
        while restants[sig]:
            v = restants[sig].pop(0)
            if _t(v):
                return v
    return None


def _signature(champ):
    """Ce qui identifie un champ de texte d'un fichier à l'autre."""
    return (_t(champ.get("groupe")), _t(champ.get("libelle")))
