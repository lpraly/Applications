# Rapport IEF — rédaction en ligne

Une page web qui charge une trame de rapport d'instruction en famille,
affiche le formulaire, permet de relire un contrôle précédent, et
produit le rapport en `.docx`.

**Rien n'est enregistré.** Ce n'est pas une promesse : c'est une
propriété de l'architecture.

---

## Pourquoi rien ne peut être enregistré

GitHub Pages est un hébergement **statique** : il sert des fichiers et
n'exécute aucun code. Il n'y a donc pas de serveur capable de recevoir
une saisie, ni d'y écrire quoi que ce soit.

Tout tourne dans le navigateur, par [Pyodide](https://pyodide.org) —
un interpréteur Python compilé en WebAssembly. La trame est lue, le
formulaire construit et le rapport écrit **sur la machine de celui qui
saisit**.

Le nom de l'enfant, sa date de naissance, son adresse et les
coordonnées de ses responsables ne sont envoyés nulle part.

La page n'écrit ni dans `localStorage`, ni dans `sessionStorage`, ni
dans `IndexedDB`, ni dans un cookie. **Fermez l'onglet, il n'en reste
rien** — la page prévient d'ailleurs avant la fermeture si une saisie
est en cours.

Les seules requêtes sortantes vont chercher **le code de l'outil** et
**les trames vierges**. Aucune ne porte de donnée.

---

## L'interpréteur : la seule chose à vérifier

La page a besoin de Pyodide. `sources.json` liste les endroits où le
chercher, **essayés dans l'ordre** :

```json
"sources": [
  "pyodide/",
  "https://cdn.jsdelivr.net/pyodide/v0.29.4/full/",
  ...
]
```

**C'est le seul point de ce site qui n'a pas pu être vérifié.** Mon
environnement n'atteint aucun registre de paquets, et la numérotation
de Pyodide a changé en cours d'année (une ligne `0.29.x`, puis une
ligne `314.x` calée sur Python 3.14). Si la page affiche « Aucune
source n'a répondu », elle nomme chaque adresse essayée : corrigez
`sources.json` avec la version courante, et rien d'autre.

### Mieux : mettre Pyodide dans le dépôt

La page essaie `pyodide/` **en premier**. S'il s'y trouve, elle ne
contacte plus aucun hôte extérieur — et elle le dit à l'écran.

Avec Node :

```bash
npm pack pyodide
tar xzf pyodide-*.tgz
mkdir -p pyodide && cp package/* pyodide/
```

Sans Node, prenez l'archive `pyodide-<version>.tar.bz2` de la page des
publications du dépôt `pyodide/pyodide` sur GitHub, et déposez son
contenu dans `pyodide/`.

**Attention à la taille.** La distribution complète pèse plusieurs
centaines de méga-octets : elle contient une roue par paquet. La page
n'en charge que deux — l'interpréteur et `lxml` — donc vous pouvez
supprimer les autres `.whl`. Gardez `pyodide-lock.json` intact : c'est
lui qui dit où trouver `lxml`. Vérifiez ensuite que la page démarre
avant de pousser.

### Ce qui est téléchargé, et ce qui ne l'est pas

Dans tous les cas, ce qui descend est **du programme**. Rien ne monte :
les trois requêtes de la page vont chercher son propre code et les
trames vierges, et aucune ne porte de corps. Votre saisie n'est
envoyée nulle part.

---

## Les trames

`trames/manifeste.json` déclare celles qui s'offrent au choix :

```json
[
 {"titre": "Cycle 4 — 2026-2027", "fichier": "2026-2027_cycle_4.docx"},
 {"titre": "Trame d'exemple",     "fichier": "trame_exemple.docx"}
]
```

Déposez un `.docx` dans `trames/`, ajoutez sa ligne, c'est tout. Une
trame qui n'est pas dans le dépôt reste ouvrable depuis la machine :
elle n'est pas téléversée, seulement lue.

**Ces trames deviennent publiques** si le dépôt l'est — ce sont des
documents vierges, mais c'est une décision à prendre sciemment.

---

## Le code, et pourquoi il n'est pas écrit en JavaScript

`py/ief_trame.py` (1 700 lignes) et `py/vue_ief.py` sont des **copies
octet pour octet** des modules de l'application de bureau. Les
réécrire en JavaScript aurait donné une seconde implémentation qui
aurait divergé de la première à la première correction.

Seuls `py/pont.py` et `py/navbar.py` sont écrits pour le web, et
`app.js` ne sait rien des rapports IEF : il lit un fichier, passe des
octets à Python, propose un téléchargement.

**Avant chaque publication :**

```bash
python outils/synchroniser.py /chemin/vers/rdvc_app --verifier
```

Il dit en une ligne si les copies sont à jour, et sans `--verifier` il
les remet à jour.

---

## Déposer et publier

Depuis le dossier décompressé :

```bash
git init
git add .
git commit -m "Rapport IEF - rédaction en ligne"
gh repo create rapport-ief --public --source=. --push
```

Sans la commande `gh` : créez le dépôt sur github.com, puis

```bash
git remote add origin https://github.com/<compte>/rapport-ief.git
git branch -M main
git push -u origin main
```

Puis **Settings → Pages → Build and deployment → Deploy from a
branch**, branche `main`, dossier `/ (root)`. L'adresse est
`https://<compte>.github.io/rapport-ief/`, disponible après une ou
deux minutes.

Aucune construction, aucune action, aucun secret.

### `.nojekyll`

Le fichier `.nojekyll` est présent et doit le rester. Sans lui,
GitHub Pages fait passer le dépôt par Jekyll, qui **ignore les
fichiers et dossiers commençant par un tiret bas** — ce qui, le jour
où un fichier de Pyodide en porte un, donnerait une page qui ne
démarre plus pour une raison introuvable.

### Le dépôt sera public

C'est la condition de GitHub Pages sur un compte gratuit. La page ne
contient **aucune donnée**, mais **les trames vierges y seront
publiées**. Ce sont des documents vierges ; c'est néanmoins à décider
sciemment. Un dépôt privé avec Pages demande GitHub Enterprise.
