"""
LA BARRE DE NAVIGATION DE L'APPLICATION, NEUTRALISEE.

vue_ief.py importe navbar.liens_html pour poser la barre de
l'application de bureau. La page web n'a pas d'application autour
d'elle : elle rend une chaine vide.

POURQUOI UN MODULE BOUCHON PLUTOT QU'UNE RETOUCHE DE vue_ief.py.
Les deux fichiers Python de ce site sont des COPIES OCTET POUR OCTET
de ceux de l'application : c'est ce qui garantit qu'une correction
faite d'un cote vaut de l'autre. Retoucher la copie, ne serait-ce que
d'une ligne, ouvrirait la porte a deux versions qui divergent — la
faute que ce projet a deja payee quatorze fois. On fournit donc ce
qui manque autour de la copie, jamais dedans.
"""


def liens_html(courant=""):
    return ""


def injecter(html, courant=""):
    return html
