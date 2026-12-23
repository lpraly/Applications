"""
LES PAGES DU MODULE « RAPPORT IEF ».

Deux pages : la liste des contrôles, et la saisie d'un contrôle au fil
de l'entretien.

LES CHAMPS NE SONT JAMAIS PREREMPLIS PAR LE CONTROLE PRECEDENT. Pour
un second contrôle, l'ancienne réponse s'affiche EN RAPPEL, en gris,
sous le champ vide — avec un bouton pour la reprendre telle quelle.
C'est ce qu'il a demandé : « Les champs seront toujours à remplir,
soit en reportant la même information, soit une nouvelle. » Un
formulaire prérempli se relit distraitement ; un formulaire vide à
côté de l'ancienne réponse se répond.

LA PAGE NE SORT RIEN DU POSTE. Les données sont nominatives et
portent sur un mineur : aucun appel, aucune ressource distante, pas
de police ni de script chargés d'ailleurs.
"""
import html
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from navbar import liens_html as _liens                      # noqa: E402
import ief_trame as T                                        # noqa: E402


def _h(v):
    return html.escape(str(v or ""), quote=True)


def _t(v):
    return " ".join(str(v or "").split())


CSS = """
*{box-sizing:border-box}
body{margin:0;background:#f6f8fb;color:#1a2431;
  font-family:ui-sans-serif,system-ui,sans-serif;line-height:1.5}
.wrap{max-width:1000px;margin:0 auto;padding:22px 22px 90px}
h1{font-size:21px;margin:0 0 4px;font-weight:650}
.sous{color:#66788c;font-size:13px;margin-bottom:14px;max-width:740px}
.sous a{color:#2f5d8a}
.bloc{background:#fff;border:1px solid #e2e7ee;border-radius:11px;
  padding:14px 16px;margin-bottom:13px}
.bloc h2{font:650 12.5px sans-serif;text-transform:uppercase;
  letter-spacing:.04em;color:#5b6b7d;margin:0 0 9px}
.barre{position:sticky;top:0;z-index:6;display:flex;align-items:center;
  gap:11px;flex-wrap:wrap;background:#f6f8fbee;backdrop-filter:blur(4px);
  padding:11px 0;margin-bottom:11px;border-bottom:1px solid #e6ebf1}
button,.bt{font:600 13px sans-serif;padding:8px 15px;border-radius:8px;
  border:1px solid #2f5d8a;background:#2f5d8a;color:#fff;cursor:pointer;
  text-decoration:none;display:inline-block}
button.sec,.bt.sec{background:#fff;color:#2f5d8a}
button.sup{background:#fff;color:#a33a2b;border-color:#e4d4d4}
button:hover{filter:brightness(.97)}
input[type=text],input[type=date],textarea,select{
  font:13.5px ui-sans-serif,system-ui,sans-serif;padding:7px 9px;
  border:1px solid #cfd8e3;border-radius:7px;background:#fff;width:100%;
  box-sizing:border-box}
textarea{resize:vertical;min-height:62px;line-height:1.45}
.sect{background:#fff;border:1px solid #e2e7ee;border-left:4px solid #2f5d8a;
  border-radius:10px;margin-bottom:11px;overflow:hidden}
.sect>summary{display:flex;align-items:center;gap:9px;cursor:pointer;
  padding:11px 14px;font:650 12.5px sans-serif;text-transform:uppercase;
  letter-spacing:.04em;color:#2f5d8a;list-style:none;user-select:none}
.sect>summary::-webkit-details-marker{display:none}
.sect>summary::before{content:"\\25b6";font-size:9px;opacity:.6;
  transition:transform .15s}
.sect[open]>summary::before{transform:rotate(90deg)}
.compte{margin-left:auto;font:600 11px sans-serif;text-transform:none;
  letter-spacing:0;color:#8595a6}
.corps{padding:4px 14px 13px;border-top:1px solid #eef2f7}
.champ{padding:9px 0;border-bottom:1px solid #f4f6f8}
.champ:last-child{border-bottom:0}
.lib{font-weight:600;font-size:13.5px;margin-bottom:5px}
.opts{display:flex;flex-direction:column;gap:5px}
.opt{display:flex;gap:8px;align-items:flex-start;font-size:13.5px}
.opt input{flex:none;margin-top:4px;width:auto}
.opt .txt{flex:1}
.rappel{margin-top:6px;font-size:12.5px;color:#7c6a3f;background:#fdf9ef;
  border:1px solid #e8dcc0;border-radius:7px;padding:7px 10px}
.rappel b{color:#6b5a2f}
.rappel button{font:600 11.5px sans-serif;padding:3px 9px;margin-left:8px;
  background:#fff;color:#7c6a3f;border-color:#e0cfa8}
.grille{width:100%;border-collapse:collapse;font-size:13px}
.grille th{font:650 10.5px sans-serif;text-transform:uppercase;
  letter-spacing:.05em;color:#8595a6;padding:0 6px 6px;text-align:center}
.grille th.g{text-align:left}
.grille td{padding:5px 6px;border-top:1px solid #eef2f7;vertical-align:top}
.grille td.d{text-align:center;width:52px}
.grille td.d input{width:auto;margin:0}
.grille tr.dom td{background:#eef3f9;font-weight:650;color:#2f5d8a;
  text-transform:uppercase;font-size:11.5px;letter-spacing:.04em}
.grille tr.obj td{background:#f7f9fc;font-weight:600}
.grille tr.ent td{color:#8595a6;font-size:11.5px}
.grille .anc{font-size:11px;color:#8a7a4f}
.ok{background:#f1f9f4;border:1px solid #b9ddc6;color:#2c6e42;
  border-radius:9px;padding:11px 14px;margin-bottom:13px;font-size:13px}
.ko{background:#fdeeee;border:1px solid #e4c4c4;color:#a33a2b;
  border-radius:9px;padding:11px 14px;margin-bottom:13px;font-size:13px}
.alerte{background:#fdf0e8;border:1px solid #e8c4a8;color:#8a4a16;
  border-radius:9px;padding:12px 14px;margin-bottom:13px;font-size:13px}
.prudence{background:#f3f6fa;border:1px solid #dde5ee;color:#5b6b7d;
  border-radius:9px;padding:10px 13px;margin-bottom:13px;font-size:12.5px}
table.liste{width:100%;border-collapse:collapse}
table.liste th{font:650 10.5px sans-serif;text-transform:uppercase;
  letter-spacing:.05em;color:#8595a6;text-align:left;padding:0 8px 6px}
table.liste td{padding:8px;border-top:1px solid #eef2f7;font-size:13.5px}
table.liste a{color:#2f5d8a;font-weight:600;text-decoration:none}
.n{white-space:nowrap;color:#66788c;font-size:12.5px}
.ligne{display:flex;gap:11px;flex-wrap:wrap;align-items:flex-end}
.ch{display:flex;flex-direction:column;gap:3px}
.ch label{font:600 11px sans-serif;text-transform:uppercase;
  letter-spacing:.04em;color:#8595a6}
.ch input,.ch select{width:auto;min-width:190px}
.vide{color:#8595a6;font-style:italic;font-size:13px}
.lrow{display:flex;gap:7px;align-items:center;margin-bottom:5px}
.lrow input{flex:1}
.lsup{flex:none;width:30px;padding:6px 0;background:#fff;color:#a33a2b;
  border-color:#e4d4d4;font-size:12px;border-radius:7px}
.lplus{margin-top:3px;padding:6px 12px;font-size:12.5px}
details.suggs{margin-top:10px;border:1px solid #e2e7ee;border-radius:9px;
  background:#fbfcfe}
details.suggs>summary{cursor:pointer;list-style:none;padding:8px 11px;
  font:600 11.5px sans-serif;text-transform:uppercase;letter-spacing:.04em;
  color:#5b6b7d;display:flex;gap:8px;align-items:center;user-select:none}
details.suggs>summary::-webkit-details-marker{display:none}
details.suggs>summary::before{content:"\\25b6";font-size:8px;opacity:.6}
details.suggs[open]>summary::before{content:"\\25bc"}
.sgrid{display:flex;flex-direction:column;gap:5px;padding:2px 11px 11px}
.sugg{text-align:left;font:400 12.5px ui-sans-serif,system-ui,sans-serif;
  background:#fff;color:#2f5d8a;border:1px solid #dde5ee;border-radius:7px;
  padding:6px 10px;line-height:1.4;cursor:pointer}
.sugg:hover{background:#eef3f9}
.sugg::before{content:"+ ";font-weight:700}
.chemin{font:12px ui-monospace,Consolas,monospace;color:#66788c;
  overflow-wrap:anywhere}
"""

PRUDENCE = """<div class="prudence">
  Ce module conserve des données nominatives concernant un mineur —
  nom, date de naissance, adresse, coordonnées des responsables
  légaux. Elles restent sur ce poste, dans le dossier de données, et
  ne sont ni envoyées ni partagées par l'application.</div>"""


# ====================================================================
#  LA LISTE
# ====================================================================

def _bloc_lecture(structure):
    """
    Ce que le module a lu dans la trame déposée, rubrique par
    rubrique.

    IL FAUT POUVOIR LE VOIR. Le formulaire est tiré de la trame : si
    une rubrique y manque, c'est que le module ne l'a pas reconnue,
    et rien à l'écran ne le disait — on cherchait du côté du
    formulaire une cause qui était dans la lecture du document. Ce
    tableau se lit en dix secondes et dit lequel des deux est en
    cause.
    """
    if not structure:
        return ""
    rubriques, vu = [], object()
    for c in structure["champs"]:
        g = c.get("groupe") or ""
        if g != vu:
            vu = g
            rubriques.append([g, 0, 0])
        rubriques[-1][1] += 1
        if c["genre"] == "cases":
            rubriques[-1][2] += len(c["options"])
    items = sum(1 for g in structure["grille"] if g["genre"] == "item")

    lignes = "".join(
        f'<tr><td>{_h(nom or "L\u2019enfant, la famille, le contrôle")}'
        f'</td><td class="n">{n} champ(s)</td>'
        f'<td class="n">{c or ""}{" case(s)" if c else ""}</td></tr>'
        for nom, n, c in rubriques)
    lignes += (f'<tr><td>Vérification des connaissances et des '
               f'compétences</td><td class="n">{items} item(s)</td>'
               f'<td class="n"></td></tr>')

    manquantes = [x for x in ("Préconisations et conclusion", "AVIS")
                  if not any(x.lower() in (r[0] or "").lower()
                             for r in rubriques)]
    avis = ("" if not manquantes else f"""<div class="ko"
  style="margin:9px 0 0">Ces parties n'ont pas été reconnues dans
  votre trame : <b>{_h(", ".join(manquantes))}</b>. Elles
  n'apparaîtront pas dans le formulaire. Signalez-le, en précisant si
  la partie est un tableau ou du texte dans le corps du
  document.</div>""")

    return f"""<details class="bloc" style="padding:0">
  <summary style="cursor:pointer;padding:14px 16px;list-style:none;
    font:650 12.5px sans-serif;text-transform:uppercase;
    letter-spacing:.04em;color:#5b6b7d">
    Ce que le module a lu dans votre trame
    <span class="n" style="text-transform:none;letter-spacing:0">
      — {len(structure["champs"])} champs, {len(rubriques)} rubriques,
      {items} items de grille</span></summary>
  <div style="padding:0 16px 14px">
    <table class="liste"><thead><tr><th>Rubrique</th><th>Champs</th>
      <th>Cases</th></tr></thead><tbody>{lignes}</tbody></table>
    {avis}
  </div></details>"""


def page_liste(controles, trame_la, message="", classe="ok", rangs=None,
               structure=None):
    """
    rangs : {identifiant: « 1er contrôle » | « 2nd contrôle »}, calculé
    par la vue, qui seule sait lire la trame.

    UN RANG MANQUANT S'AFFICHE « — », ET NON « 1er contrôle ». Un
    défaut qui ressemble à une vraie valeur se lit comme une vraie
    valeur : mieux vaut un tiret visible qu'un rang faux.
    """
    avis = f'<div class="{classe}">{_h(message)}</div>' if message else ""

    if not T.DISPONIBLE:
        return _page("Rapports IEF", avis + f"""<div class="alerte">
  {_h(T.EXPLICATION)}</div>""")

    depot = f"""<div class="bloc">
  <h2>Trame de référence</h2>
  <div class="sous">{'Une trame est enregistrée. La remplacer ne touche '
                     'à aucun contrôle déjà saisi.'
                     if trame_la else
                     'Déposez le modèle de rapport de contrôle (.docx). '
                     'Les champs du formulaire en sont tirés : cases à '
                     'cocher, rubriques, grille de positionnement.'}</div>
  <form method="post" action="/outils/ief/trame/"
        enctype="multipart/form-data" class="ligne">
    <div class="ch"><label>Trame (.docx)</label>
      <input type="file" name="fichier" accept=".docx" required></div>
    <button class="{'sec' if trame_la else ''}">
      {'Remplacer la trame' if trame_la else 'Déposer la trame'}</button>
  </form>
</div>"""

    if not trame_la:
        return _page("Rapports IEF", avis + PRUDENCE + depot)

    lignes = []
    for c in controles:
        etat = ("document produit" if c.get("document")
                else "saisie en cours")
        lignes.append(f"""<tr>
  <td><a href="/outils/ief/{_h(c['id'])}/">{_h(c.get('enfant'))}</a></td>
  <td class="n">{_h(c.get('date'))}</td>
  <td class="n">{_h((rangs or {}).get(c['id']) or '—')}</td>
  <td class="n">{etat}</td>
  <td class="n">{_h((c.get('modifie_le') or c.get('cree_le') or '')[:16]
                    .replace('T', ' à '))}</td>
</tr>""")
    table = ("".join(lignes) or
             '<tr><td colspan="5" class="vide">Aucun contrôle enregistré.'
             '</td></tr>')

    nouveau = f"""<div class="bloc">
  <h2>Ouvrir un contrôle</h2>
  <form method="post" action="/outils/ief/nouveau/" class="ligne"
        enctype="multipart/form-data">
    <div class="ch"><label>Nom et prénom de l'enfant</label>
      <input type="text" name="enfant" placeholder="DUPONT Léa" required
             style="min-width:260px"></div>
    <div class="ch"><label>Date du contrôle</label>
      <input type="date" name="jour"></div>
    <div class="ch"><label>Rapport précédent (facultatif, .docx)</label>
      <input type="file" name="rapport" accept=".docx"></div>
    <button>Ouvrir</button>
  </form>
  <div class="sous" style="margin:9px 0 0">S'il existe déjà un contrôle
    pour cet enfant dans l'application, le nouveau s'ouvrira en second
    contrôle. Sinon — et c'est le cas de tous ceux rédigés avant ce
    module — déposez le rapport Word du contrôle précédent : ses
    réponses en seront extraites. Dans les deux cas les champs
    resteront vides, et chaque réponse précédente sera rappelée en
    face.</div>
</div>"""

    return _page("Rapports IEF", f"""{avis}{PRUDENCE}
{_bloc_lecture(structure)}{nouveau}
<div class="bloc">
  <h2>Contrôles enregistrés</h2>
  <table class="liste"><thead><tr><th>Enfant</th><th>Date</th>
    <th>Rang</th><th>État</th><th>Modifié</th></tr></thead>
    <tbody>{table}</tbody></table>
</div>
{depot}""")


# ====================================================================
#  LA SAISIE
# ====================================================================

def _rappel(ancien, libelle="Contrôle précédent"):
    """Le rappel d'une réponse antérieure, et le bouton qui la reprend."""
    if not ancien:
        return ""
    return (f'<div class="rappel"><b>{_h(libelle)} :</b> '
            f'<span class="va">{_h(ancien)}</span>'
            f'<button type="button" class="reprendre">Reprendre</button>'
            f'</div>')


def _champ(c, valeur, ancien, sans_libelle=False):
    cle = _h(c["cle"])
    lib = "" if sans_libelle else (c["libelle"] or c.get("groupe") or "")
    tete = f'<div class="lib">{_h(lib)}</div>' if lib else ""

    if c["genre"] == "cases":
        coches = set((valeur or {}).get("coches") or [])
        textes = (valeur or {}).get("textes") or {}
        anc_coches = set((ancien or {}).get("coches") or [])
        anc_textes = (ancien or {}).get("textes") or {}
        multiple = len(c["options"]) > 1
        opts = []
        for o in c["options"]:
            ident = f"{cle}|{_h(o['cle'])}"
            marque = " checked" if o["cle"] in coches else ""
            if o["libre"]:
                corps = (f'<textarea name="txt:{ident}" rows="2" '
                         f'placeholder="{_h(o["libelle"])[:90]}">'
                         f'{_h(textes.get(o["cle"], ""))}</textarea>')
            else:
                corps = _h(o["libelle"])
            opts.append(f'<label class="opt">'
                        f'<input type="checkbox" name="case:{ident}"'
                        f' value="1"{marque}>'
                        f'<span class="txt">{corps}</span></label>')

        # UN SEUL RAPPEL POUR LA QUESTION, pas un par option. Un
        # « cochée / non cochée » sous chacune des sept raisons du
        # choix de l'instruction faisait quatorze lignes pour une
        # question : le rappel noyait ce qu'il devait rappeler.
        anc = ""
        if ancien is not None:
            dits = []
            for o in c["options"]:
                if o["cle"] in anc_coches:
                    etiquette = (anc_textes.get(o["cle"])
                                 or o["libelle"] or "coché")
                    dits.append(etiquette[:90])
            anc = _rappel(" · ".join(dits) or "aucune case cochée")
        marques = " ".join(f"{cle}|{_h(o['cle'])}" for o in c["options"]
                           if o["cle"] in anc_coches)
        reprise = (f' data-coches="{marques}"' if ancien is not None else "")
        return (f'<div class="champ" data-cle="{cle}"{reprise}>{tete}'
                f'<div class="opts">{"".join(opts)}</div>{anc}</div>')

    if c["genre"] == "liste":
        return _liste(c, cle, tete, valeur, ancien)

    if c["genre"] == "long":
        # LE TEXTE PAR DEFAUT N'EST PAS UN RAPPEL. C'est la phrase
        # type de la trame, avec ses mentions a choisir : on la
        # termine en relisant. Elle ne s'affiche que sur un champ
        # encore vide — une fois enregistree, meme vide, c'est la
        # saisie qui commande.
        texte = valeur
        if texte is None and c.get("defaut"):
            texte = c["defaut"]
        return (f'<div class="champ" data-cle="{cle}">{tete}'
                f'<textarea name="val:{cle}" rows="{6 if c.get("defaut") else 4}">'
                f'{_h(texte or "")}</textarea>'
                f'{_rappel(ancien)}</div>')

    return (f'<div class="champ" data-cle="{cle}">{tete}'
            f'<input type="text" name="val:{cle}" value="{_h(valeur or "")}">'
            f'{_rappel(ancien)}</div>')


def _liste(c, cle, tete, valeur, ancien):
    """
    Une liste de lignes : les préconisations.

    LES SUGGESTIONS SONT RANGEES DERRIERE UN VOLET. Quatorze phrases
    longues posees sous le champ en feraient le plus gros de la
    rubrique, et l'on ne verrait plus ce qui a été saisi.

    « X » Y EST REMPLACE PAR LE NOM DE L'ENFANT au moment où la ligne
    est ajoutée : une préconisation remise telle quelle, avec son
    « X », se retrouve dans le document — et personne ne relit une
    phrase qu'il vient de choisir.
    """
    lignes = [x for x in (valeur or "").split("\n") if x.strip()]
    rangs = "".join(
        f'<div class="lrow"><input type="text" name="liste:{cle}" '
        f'value="{_h(x)}"><button type="button" class="lsup" '
        f'title="Retirer">&#x2715;</button></div>' for x in lignes)
    puces = "".join(
        f'<button type="button" class="sugg">{_h(s)}</button>'
        for s in (c.get("suggestions") or []))
    volet = ("" if not puces else f"""<details class="suggs">
  <summary>Préconisations courantes
    <span class="compte">{len(c.get("suggestions") or [])}</span></summary>
  <div class="sgrid">{puces}</div></details>""")
    anc = ""
    if ancien is not None:
        vieux = [x for x in str(ancien or "").split("\n") if x.strip()]
        anc = _rappel(" · ".join(vieux) if vieux else "aucune")
    return (f'<div class="champ liste" data-cle="{cle}">{tete}'
            f'<div class="lrows">{rangs}</div>'
            f'<button type="button" class="lplus sec">+ Ajouter une '
            f'ligne</button>{volet}{anc}</div>')


def _grille(lignes, valeurs, anciennes):
    rangs, n = [], 0
    for g in lignes:
        if g["genre"] == "titre":
            classe = "dom" if g["texte"].lower().startswith("domaine") \
                else "obj"
            rangs.append(f'<tr class="{classe}"><td colspan="5">'
                         f'{_h(g["texte"])}</td></tr>')
            continue
        if g["genre"] == "entete":
            rangs.append('<tr class="ent"><td>Positionnement au regard des '
                         'attendus</td>'
                         + "".join(f'<td class="d">{d}</td>'
                                   for d in T.DEGRES) + "</tr>")
            continue
        n += 1
        cle = _h(g["cle"])
        v = valeurs.get(g["cle"], "")
        a = anciennes.get(g["cle"], "") if anciennes is not None else None
        anc = (f'<div class="anc">précédent : '
               f'{_h(a or "non renseigné")}</div>') if a is not None else ""
        cases = "".join(
            f'<td class="d"><input type="radio" name="g:{cle}" value="{d}"'
            f'{" checked" if v == d else ""} title="{_h(T.LIB_DEGRES[d])}">'
            f'</td>' for d in T.DEGRES)
        rangs.append(f'<tr><td>{_h(g["texte"])}{anc}</td>{cases}</tr>')
    return "".join(rangs), n


def page_controle(c, structure, rappel=None, message="", classe="ok"):
    """
    c         : le contrôle en cours
    structure : la lecture de la trame
    rappel    : {"origine", "valeurs", "grille"} — les réponses d'un
                contrôle précédent, qu'il vienne du magasin ou d'un
                rapport .docx chargé. None s'il n'y en a pas.
    """
    avis = f'<div class="{classe}">{_h(message)}</div>' if message else ""
    # Les saisies d'avant le decoupage de la conclusion sont remises
    # dans les champs d'aujourd'hui.
    valeurs = T.adapter(c.get("valeurs") or {}, structure)
    anciennes = (T.adapter(rappel.get("valeurs") or {}, structure)
                 if rappel else None)

    sections, courant, dedans = [], object(), []
    for ch in structure["champs"]:
        g = ch.get("groupe") or ""
        if g != courant:
            if dedans:
                sections.append((dedans[0].get("rang", 0), courant, dedans))
            courant, dedans = g, []
        dedans.append(ch)
    if dedans:
        sections.append((dedans[0].get("rang", 0), courant, dedans))

    rangs, n_items = _grille(structure["grille"], c.get("grille") or {},
                             (rappel.get("grille") or {}) if rappel else None)
    bloc_grille = f"""<details class="sect">
  <summary>Vérification des connaissances et des compétences
    <span class="compte">{n_items} item(s)</span></summary>
  <div class="corps"><table class="grille"><tbody>{rangs}</tbody></table>
  </div></details>"""

    # LA GRILLE SE PLACE A SON RANG DANS LA TRAME, entre l'examen et
    # les préconisations — et non en fin de formulaire. On renseigne
    # la grille avant de conclure.
    blocs, pose = [], False
    rang_grille = structure.get("rang_grille", len(structure["champs"]))
    for rang, titre, champs in sections:
        if not pose and rang >= rang_grille:
            blocs.append(bloc_grille)
            pose = True
        # UN CHAMP NE REPETE PAS LE NOM DE SA RUBRIQUE. « Examen,
        # attestation, certification » est le titre de sa rubrique et
        # l'intitule de son champ : l'afficher deux fois de suite
        # n'apprend rien et separe le champ de son titre.
        nom = titre or "L'enfant, la famille, le contrôle"
        corps = "".join(
            _champ(ch, valeurs.get(ch["cle"]),
                   None if anciennes is None else anciennes.get(ch["cle"]),
                   sans_libelle=(_t(ch["libelle"]) == _t(nom)))
            for ch in champs)
        # LES RUBRIQUES SONT REPLIEES. Une page de cent dix champs
        # deroulee d'un bloc ne se parcourt pas : repliee, elle donne
        # le plan de l'entretien en douze lignes.
        blocs.append(f"""<details class="sect">
  <summary>{_h(nom)}
    <span class="compte">{len(champs)} champ(s)</span></summary>
  <div class="corps">{corps}</div></details>""")
    if not pose:
        blocs.append(bloc_grille)

    rappel_tete = _bloc_rappel(c, rappel)

    doc = ("" if not c.get("document") else
           f'<div class="sous">Dernier document produit : '
           f'<span class="chemin">{_h(c["document"])}</span></div>')

    return _page(f"Contrôle — {c.get('enfant')}", f"""{avis}
{rappel_tete}
<form method="post" action="?" id="f">
  <div class="barre">
    <button name="action" value="enregistrer">Enregistrer</button>
    <button class="sec" name="action" value="produire">Enregistrer et
      produire le document</button>
    <a class="bt sec" href="/outils/ief/">Retour à la liste</a>
    <span class="compte" id="etat"></span>
  </div>
  <div class="bloc">
    <h2>Le contrôle</h2>
    <div class="ligne">
      <div class="ch"><label>Nom et prénom de l'enfant</label>
        <input type="text" name="enfant" value="{_h(c.get('enfant'))}"
               style="min-width:260px"></div>
      <div class="ch"><label>Date du contrôle</label>
        <input type="date" name="jour" value="{_h(c.get('date'))}"></div>
    </div>
    {doc}
  </div>
  {''.join(blocs)}
</form>
<script>
(function(){{
  // REPRENDRE UNE REPONSE PRECEDENTE : le bouton recopie le rappel
  // dans le champ. C'est le report explicite qu'il a demande — le
  // champ reste vide tant qu'on ne l'a pas voulu.
  document.addEventListener('click', function(ev){{
    var b = ev.target.closest ? ev.target.closest('.reprendre') : null;
    if(!b) return;
    ev.preventDefault();
    var r = b.closest('.rappel');
    var va = r.querySelector('.va');
    var texte = va ? va.textContent : '';
    var champ = b.closest('.champ');
    if(champ && !champ.hasAttribute('data-coches')){{
      var cible = champ.querySelector('textarea, input[type=text]');
      if(cible){{ cible.value = texte;
                 cible.dispatchEvent(new Event('input')); }}
    }}
    // Pour une question a cocher, on recoche exactement ce qui
    // l'etait la fois precedente : la liste est portee par le champ.
    if(champ && champ.hasAttribute('data-coches')){{
      var voulues = (champ.getAttribute('data-coches') || '').split(' ')
                      .filter(function(x){{ return x; }});
      champ.querySelectorAll('input[type=checkbox]').forEach(function(cb){{
        var nom = cb.getAttribute('name').replace(/^case:/, '');
        cb.checked = voulues.indexOf(nom) !== -1;
      }});
    }}
    marquer();
  }});
  // LA LISTE DE PRECONISATIONS : ajouter, retirer, suggerer.
  function nouvelleLigne(champ, texte){{
    var rows = champ.querySelector('.lrows');
    var cle = champ.getAttribute('data-cle');
    var d = document.createElement('div');
    d.className = 'lrow';
    var i = document.createElement('input');
    i.type = 'text'; i.name = 'liste:' + cle; i.value = texte || '';
    var b = document.createElement('button');
    b.type = 'button'; b.className = 'lsup'; b.title = 'Retirer';
    b.innerHTML = '&#x2715;';
    d.appendChild(i); d.appendChild(b); rows.appendChild(d);
    return i;
  }}
  function nomEnfant(){{
    var e = document.querySelector('input[name=enfant]');
    return e && e.value.trim() ? e.value.trim() : 'X';
  }}
  document.addEventListener('click', function(ev){{
    var t = ev.target;
    if(t.closest && t.closest('.lplus')){{
      ev.preventDefault();
      nouvelleLigne(t.closest('.champ'), '').focus();
      marquer(); return;
    }}
    if(t.closest && t.closest('.lsup')){{
      ev.preventDefault();
      var r = t.closest('.lrow');
      if(r) r.remove();
      marquer(); return;
    }}
    var s = t.closest ? t.closest('.sugg') : null;
    if(s){{
      ev.preventDefault();
      // « X » devient le nom de l'enfant tel qu'il est saisi en haut
      // de la page ; sans nom saisi, le X reste et se voit.
      var txt = s.textContent.replace(/\\bX\\b/g, nomEnfant());
      nouvelleLigne(s.closest('.champ'), txt);
      marquer(); return;
    }}
  }});

  var sale = false;
  function marquer(){{
    sale = true;
    document.getElementById('etat').textContent =
      'modifications non enregistrées';
  }}
  document.getElementById('f').addEventListener('input', marquer);
  document.getElementById('f').addEventListener('change', marquer);
  document.getElementById('f').addEventListener('submit', function(){{
    sale = false;
  }});
  window.addEventListener('beforeunload', function(e){{
    if(sale){{ e.preventDefault(); e.returnValue = ''; }}
  }});
}})();
</script>""")


def _bloc_rappel(c, rappel):
    """
    L'en-tête qui dit d'où vient le rappel, et comment en charger un.

    LE CHARGEMENT EST OFFERT MEME QUAND UN RAPPEL EST DEJA LA : le
    contrôle précédent peut exister dans l'application ET sur le
    disque sous une forme plus complète — c'est le cas de tous ceux
    qui ont été rédigés avant ce module.
    """
    charger = f"""<form method="post" action="?"
      enctype="multipart/form-data" class="ligne"
      style="margin-top:9px">
    <div class="ch"><label>Rapport du contrôle précédent (.docx)</label>
      <input type="file" name="rapport" accept=".docx" required></div>
    <button class="sec" name="action" value="charger">Charger ses réponses</button>
  </form>"""

    if not rappel:
        return f"""<div class="bloc">
  <h2>Contrôle précédent</h2>
  <div class="sous" style="margin-bottom:0">Aucun contrôle précédent
    n'est rattaché. Si vous en avez un sous forme de rapport Word,
    chargez-le : ses réponses s'afficheront en rappel sous chaque
    champ, sans rien préremplir.</div>
  {charger}</div>"""

    oublier = ("" if not c.get("rappel") else
               '<form method="post" action="?" style="display:inline">'
               '<button class="sup" name="action" value="oublier">'
               'Retirer ce rappel</button></form>')
    return f"""<div class="bloc">
  <h2>Contrôle précédent</h2>
  <div class="rappel" style="margin:0">
    <b>{_h(rappel.get("origine") or "Contrôle précédent")}.</b>
    Ses réponses sont rappelées sous chaque champ. Les champs sont
    volontairement vides : reportez la même information ou
    saisissez-en une nouvelle.
    {oublier}</div>
  {charger}</div>"""


def _page(titre, corps):
    return f"""<!doctype html><html lang="fr"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{_h(titre)}</title><style>{CSS}</style></head><body>
{_liens('/outils/')}
<div class="wrap">
  <h1>{_h(titre)}</h1>
  {corps}
</div></body></html>"""


def depouiller(poste, s):
    """
    Ce que le formulaire renvoie, remis dans la forme du magasin.

    ELLE VIT ICI, A COTE DE page_controle QUI ECRIT CE FORMULAIRE.
    Elle etait dans suivi/views.py : lire et ecrire le meme formulaire
    depuis deux fichiers, c'est se donner deux listes de noms de
    champs a tenir d'accord. La page web l'appelle elle aussi, avec un
    objet qui imite request.POST.

    poste : n'importe quel objet offrant .get(cle) et .getlist(cle) —
    un QueryDict de Django, ou le petit adaptateur de la page web.

    UNE CASE DECOCHEE N'EST PAS ENVOYEE par le navigateur : on part
    donc de la structure de la trame et non de ce qui arrive, sans
    quoi une case cochée par erreur ne pourrait plus etre decochee.
    """
    valeurs, grille = {}, {}
    for champ in s["champs"]:
        cle = champ["cle"]
        if champ["genre"] == "cases":
            coches, textes = [], {}
            for o in champ["options"]:
                marque = f"{cle}|{o['cle']}"
                if poste.get("case:" + marque):
                    coches.append(o["cle"])
                if o["libre"]:
                    t = (poste.get("txt:" + marque) or "").strip()
                    if t:
                        textes[o["cle"]] = t
            valeurs[cle] = {"coches": coches, "textes": textes}
        elif champ["genre"] == "liste":
            # Les lignes arrivent comme autant de champs de meme nom.
            lignes = [x.strip() for x in poste.getlist("liste:" + cle)]
            valeurs[cle] = "\n".join(x for x in lignes if x)
        else:
            valeurs[cle] = (poste.get("val:" + cle) or "").replace(
                "\r\n", "\n").strip()
    for g in s["grille"]:
        if g["genre"] != "item":
            continue
        grille[g["cle"]] = (poste.get("g:" + g["cle"]) or "").strip()
    return valeurs, grille
