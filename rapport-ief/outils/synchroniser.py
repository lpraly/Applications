"""
RECOPIE LES DEUX MODULES DEPUIS L'APPLICATION, ET VERIFIE.

Lance :  python outils/synchroniser.py <chemin de rdvc_app>
Verifie seulement : python outils/synchroniser.py <chemin> --verifier

POURQUOI CE SCRIPT EXISTE.

py/ief_trame.py et py/vue_ief.py sont des COPIES OCTET POUR OCTET des
modules de l'application de bureau. C'est ce qui garantit qu'une
correction faite d'un cote vaut de l'autre — et c'est une garantie
qui ne tient que si quelqu'un la maintient.

Ce projet a paye quatorze fois le meme defaut : la meme chose ecrite
a deux endroits, qu'on laisse diverger. Ici, la divergence serait
pire qu'ailleurs, parce qu'elle ne se verrait pas : la page
continuerait a marcher, simplement avec la version d'avant la
correction.

LANCEZ --verifier AVANT CHAQUE PUBLICATION. Il ne modifie rien et
dit, en une ligne, si les copies sont a jour.
"""
import hashlib
import shutil
import sys
from pathlib import Path

MODULES = ("ief_trame.py", "vue_ief.py")
ICI = Path(__file__).resolve().parent.parent


def sha(p):
    return hashlib.sha256(Path(p).read_bytes()).hexdigest()


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return 2
    app = Path(sys.argv[1])
    src = app / "traitement"
    if not src.is_dir():
        print(f"Dossier introuvable : {src}")
        return 2
    verifier = "--verifier" in sys.argv
    ecarts = 0
    for m in MODULES:
        a, b = src / m, ICI / "py" / m
        if not a.exists():
            print(f"  ABSENT de l'application : {m}")
            ecarts += 1
            continue
        meme = b.exists() and sha(a) == sha(b)
        if meme:
            print(f"  a jour     {m}  ({sha(a)[:12]})")
            continue
        ecarts += 1
        if verifier:
            print(f"  DIVERGENT  {m}  "
                  f"(application {sha(a)[:12]}, site "
                  f"{sha(b)[:12] if b.exists() else 'absent'})")
        else:
            shutil.copy2(a, b)
            print(f"  recopie    {m}  ({sha(a)[:12]})")
    if verifier and ecarts:
        print(f"\n{ecarts} module(s) a resynchroniser : relancez sans "
              f"--verifier.")
        return 1
    if not ecarts:
        print("\nLes copies du site sont celles de l'application.")
    return 0


sys.exit(main())
