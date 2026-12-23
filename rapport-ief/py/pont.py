"""
LE PONT ENTRE LA PAGE ET LES DEUX MODULES DE L'APPLICATION.

CE FICHIER EST LE SEUL ECRIT POUR LE WEB. ief_trame.py et vue_ief.py
sont des copies octet pour octet de l'application de bureau : c'est
ce qui garantit qu'une correction faite d'un cote vaut de l'autre.
Tout ce que la page a besoin d'ajouter est ici.

RIEN N'EST ENREGISTRE, ET CE N'EST PAS UNE PROMESSE.

  - GitHub Pages ne sert que des fichiers statiques : il n'execute
    aucun code, et aucune requete ne lui porte jamais de donnee ;
  - tout tourne dans le navigateur, par Pyodide ;
  - l'etat vit dans la variable ETAT ci-dessous, c'est-a-dire dans la
    memoire de l'onglet. Fermez l'onglet, il n'en reste rien ;
  - on n'ecrit NI dans localStorage, NI dans sessionStorage, NI dans
    IndexedDB, NI dans un cookie. Le controle du site le verifie.

Le nom d'un enfant, sa date de naissance, son adresse et les
coordonnees de ses responsables ne quittent donc jamais la machine de
celui qui saisit. C'est une propriete de l'architecture, pas une
politique de confidentialite.


CE QUI EST QUAND MEME TELECHARGE : le code. Au premier chargement, le
navigateur va chercher Pyodide et lxml. Ce sont des programmes, pas
des donnees, et ils partent du meme hebergement que la page. Aucune
requete ne monte : rien de ce que vous tapez n'est envoye nulle part.
"""
import base64

import ief_trame as T
import vue_ief as V

# L'ETAT, EN MEMOIRE SEULEMENT.
#
# C'est deliberement une simple variable de module : elle vit dans
# l'onglet et meurt avec lui. Un magasin — meme local — demanderait
# qu'on decide quand l'effacer, et ce qui n'est pas efface finit par
# rester.
ETAT = {
    "trame": None,        # les octets de la trame choisie
    "structure": None,    # ce que T.lire en a tire
    "controle": {"enfant": "", "date": "", "valeurs": {}, "grille": {},
                 "document": "", "rappel": ""},
    "rappel": None,       # les reponses d'un rapport precedent charge
    "nom_trame": "",
}


# --------------------------------------------------------------------
#  LA TRAME
# --------------------------------------------------------------------

def charger_trame(octets_b64, nom=""):
    """
    Lit une trame et prepare le formulaire.

    LES OCTETS ARRIVENT EN BASE64 parce que c'est le seul format que
    JavaScript et Python se passent sans ambiguite a travers Pyodide :
    une chaine d'octets bruts se fait reinterpreter en texte en
    chemin, et un .docx abime d'un octet n'est plus lisible par Word.
    """
    octets = base64.b64decode(octets_b64)
    structure = T.lire(octets)
    ETAT["trame"] = octets
    ETAT["structure"] = structure
    ETAT["nom_trame"] = nom
    # ON REPART A VIDE : changer de trame change les champs, et garder
    # les reponses d'une autre trame les poserait dans des cases qui
    # ne leur correspondent plus.
    ETAT["controle"] = {"enfant": "", "date": "", "valeurs": {},
                        "grille": {}, "document": "", "rappel": ""}
    ETAT["rappel"] = None
    return {"champs": len(structure["champs"]),
            "grille": len(structure["grille"]),
            "rang_grille": structure.get("rang_grille", 0)}


def diagnostic():
    """Ce que le module a lu dans la trame — le meme que l'application."""
    if not ETAT["structure"]:
        return ""
    return V._bloc_lecture(ETAT["structure"])


# --------------------------------------------------------------------
#  LE FORMULAIRE
# --------------------------------------------------------------------

# CE QUE LA PAGE WEB N'A PAS. vue_ief.py est ecrit pour l'application
# de bureau : il pose un lien de retour vers /outils/ief/ et poste sur
# « ? ». Plutot que de retoucher la copie — ce qui ouvrirait deux
# versions — on neutralise ces deux points APRES coup, et on le dit.
REMPLACEMENTS = [
    ('<a class="bt sec" href="/outils/ief/">Retour à la liste</a>', ""),
    ('href="/outils/ief/"', 'href="#" onclick="return false"'),
]


def html(message="", classe="ok"):
    """La page du formulaire, telle que l'application la rend."""
    if not ETAT["structure"]:
        return "<p>Aucune trame chargée.</p>"
    page = V.page_controle(ETAT["controle"], ETAT["structure"],
                           ETAT["rappel"], message, classe)
    for vieux, neuf in REMPLACEMENTS:
        page = page.replace(vieux, neuf)
    # On ne garde que le corps : la page web a deja son en-tete.
    d = page.find("<body")
    if d >= 0:
        d = page.find(">", d) + 1
        f = page.rfind("</body>")
        page = page[d:f if f > d else len(page)]
    return page


class _Poste:
    """
    Ce que vue_ief.depouiller attend : un objet qui imite request.POST.

    FormData donne, cote JavaScript, une liste de couples ; les champs
    a valeurs multiples — les listes de preconisations — y reviennent
    plusieurs fois sous le meme nom. On les garde donc TOUS, et
    getlist les rend dans l'ordre.
    """

    def __init__(self, couples):
        self.d = {}
        for cle, val in couples:
            self.d.setdefault(cle, []).append(val)

    def get(self, cle, defaut=""):
        v = self.d.get(cle)
        return v[0] if v else defaut

    def getlist(self, cle):
        return list(self.d.get(cle) or [])


def poser(couples):
    """
    Range ce que le formulaire a envoye. N'ECRIT RIEN SUR LE DISQUE.

    LE DEPOUILLEMENT N'EST PAS ECRIT ICI. vue_ief.depouiller est la
    fonction de l'application, celle qui connait les prefixes des
    noms de champs — « val: », « case: », « txt: », « liste: »,
    « g: ». Je l'avais reecrite dans ce fichier, et je m'etais trompe
    du premier coup : « g_ » au lieu de « g: », de sorte que les cent
    treize items de grille partaient a la poubelle sans rien
    signaler.

    UNE CASE DECOCHEE N'EST PAS ENVOYEE par le navigateur : c'est
    pourquoi depouiller part de la structure de la trame et non de ce
    qui arrive. Le reecrire, c'etait aussi perdre cela.
    """
    poste = _Poste(couples)
    c = ETAT["controle"]
    c["enfant"] = poste.get("enfant").strip()
    c["date"] = poste.get("jour").strip()
    valeurs, grille = V.depouiller(poste, ETAT["structure"])
    c["valeurs"] = valeurs
    c["grille"] = grille
    return {"champs": sum(1 for v in valeurs.values() if v),
            "grille": sum(1 for v in grille.values() if v)}


# --------------------------------------------------------------------
#  LE RAPPORT PRECEDENT
# --------------------------------------------------------------------

def charger_precedent(octets_b64, nom=""):
    """
    Relit un rapport deja produit et en tire les reponses.

    ON NE REMPLIT PAS LES CHAMPS D'OFFICE : les valeurs lues
    deviennent un RAPPEL, affiche a cote de chaque champ, et c'est
    vous qui reprenez ou non. C'est la regle posee des l'origine pour
    le second controle — « les champs seront toujours a remplir, soit
    en reportant la meme information, soit une nouvelle ».
    """
    if not ETAT["structure"]:
        return {"erreur": "chargez d'abord une trame"}
    octets = base64.b64decode(octets_b64)
    try:
        valeurs, grille, rapport = T.importer(octets, ETAT["structure"])
    except Exception as e:                                # noqa: BLE001
        # ON DIT POURQUOI. Un fichier qui n'est pas un .docx, ou un
        # rapport bati sur une autre trame, doit se signaler autrement
        # que par un formulaire qui reste vide.
        return {"erreur": f"lecture impossible : {e}"}
    # T.importer REND UN RAPPORT DETAILLE, et non un nombre :
    # {"champs", "items", "sans_suite", "inconnus"}. Le traiter comme
    # un entier aurait rendu « 0 reponse » toujours faux, puisqu'un
    # dictionnaire non vide est toujours vrai.
    n = rapport.get("champs", 0) + rapport.get("items", 0)
    if not n:
        return {"erreur": "aucune réponse reconnue — ce rapport "
                          "vient-il bien de cette trame ?"}
    ETAT["rappel"] = {"origine": nom, "valeurs": valeurs,
                      "grille": grille}
    ETAT["controle"]["rappel"] = nom
    # LES INTITULES SANS EQUIVALENT SONT DITS : un rapport bati sur
    # une trame plus ancienne se charge quand meme, et c'est a vous de
    # savoir ce qui n'a pas pu etre repris.
    return {"compte": n, "champs": rapport.get("champs", 0),
            "items": rapport.get("items", 0),
            "inconnus": len(rapport.get("inconnus") or []),
            "origine": nom}


def oublier_precedent():
    ETAT["rappel"] = None
    ETAT["controle"]["rappel"] = ""
    return True


# --------------------------------------------------------------------
#  LE RAPPORT PRODUIT
# --------------------------------------------------------------------

def produire():
    """
    Ecrit le rapport et le rend en base64, pour que le navigateur le
    propose au telechargement.

    IL N'Y A PAS DE FICHIER INTERMEDIAIRE. T.ecrire travaille sur des
    octets en memoire ; rien n'est pose sur un disque, pas meme
    temporairement.
    """
    if not ETAT["structure"] or not ETAT["trame"]:
        return {"erreur": "aucune trame chargée"}
    c = ETAT["controle"]
    if not (c.get("valeurs") or c.get("grille")):
        return {"erreur": "rien n'a été saisi"}
    # T.ecrire REND UN COUPLE (octets, rapport), et non des octets.
    # Le rapport dit ce qui a ete ecrit et ce qui ne l'a pas ete : on
    # le remonte, plutot que de le jeter.
    octets, rapport = T.ecrire(ETAT["trame"], c.get("valeurs") or {},
                               c.get("grille") or {})
    return {"fichier": nom_fichier(), "taille": len(octets),
            "ecrits": rapport.get("ecrits", 0) if isinstance(rapport, dict)
                      else 0,
            "b64": base64.b64encode(octets).decode("ascii")}


def nom_fichier():
    """
    « Rapport IEF - NOM Prenom - 2026-03-04.docx », comme
    l'application. Sans nom d'enfant, un nom neutre : on ne met pas
    « sans_nom » dans un fichier qui partira par courriel.
    """
    c = ETAT["controle"]
    enfant = (c.get("enfant") or "").strip()
    jour = (c.get("date") or "").strip()
    bouts = ["Rapport IEF"]
    if enfant:
        bouts.append(enfant)
    if jour:
        bouts.append(jour)
    nom = " - ".join(bouts)
    for mauvais in '\\/:*?"<>|':
        nom = nom.replace(mauvais, "-")
    return nom + ".docx"


def etat_resume():
    """De quoi afficher l'etat en haut de page."""
    s = ETAT["structure"]
    return {
        "trame": ETAT["nom_trame"],
        "champs": len(s["champs"]) if s else 0,
        "rappel": (ETAT["rappel"] or {}).get("origine", ""),
        "enfant": ETAT["controle"].get("enfant", ""),
        "saisis": sum(1 for v in (ETAT["controle"].get("valeurs")
                                  or {}).values() if v),
    }
