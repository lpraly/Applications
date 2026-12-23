/*
  LE PONT ENTRE LA PAGE ET PYTHON.

  CE FICHIER NE SAIT RIEN DES RAPPORTS IEF. Il ne connait ni les
  champs, ni la trame, ni la facon d'ecrire un .docx : tout cela vit
  dans ief_trame.py et vue_ief.py, qui sont les COPIES OCTET POUR
  OCTET des modules de l'application de bureau. Ce fichier ne fait que
  trois choses : lire un fichier choisi, passer des octets a Python, et
  proposer un telechargement.

  C'EST DELIBERE. Reecrire la lecture des .docx en JavaScript aurait
  donne une seconde implementation de 1700 lignes, qui aurait diverge
  de la premiere a la premiere correction. Ce projet a paye quatorze
  fois ce defaut-la.

  RIEN N'EST ECRIT NULLE PART. Pas de localStorage, pas de
  sessionStorage, pas d'IndexedDB, pas de cookie. L'etat vit dans la
  memoire de Python, c'est-a-dire dans l'onglet.
*/
(function () {
  "use strict";

  var py = null;
  var pont = null;
  var SOURCE = "";

  function $(id) { return document.getElementById(id); }

  function dire(ou, texte, classe) {
    var m = $(ou);
    m.className = "msg " + (classe || "");
    m.textContent = texte || "";
  }

  // LES OCTETS PASSENT EN BASE64.
  //
  // C'est le seul format que JavaScript et Python se passent sans
  // ambiguite a travers Pyodide : une chaine d'octets bruts se fait
  // reinterpreter en texte en chemin, et un .docx abime d'un seul
  // octet n'est plus lisible par Word.
  function enB64(tampon) {
    var o = new Uint8Array(tampon), s = "", pas = 0x8000;
    for (var i = 0; i < o.length; i += pas) {
      s += String.fromCharCode.apply(null, o.subarray(i, i + pas));
    }
    return btoa(s);
  }

  function deB64(s) {
    var brut = atob(s), o = new Uint8Array(brut.length);
    for (var i = 0; i < brut.length; i++) { o[i] = brut.charCodeAt(i); }
    return o;
  }

  function lireFichier(f) {
    return new Promise(function (ok, ko) {
      var r = new FileReader();
      r.onload = function () { ok(enB64(r.result)); };
      r.onerror = function () { ko(new Error("lecture impossible")); };
      r.readAsArrayBuffer(f);
    });
  }

  // ------------------------------------------------------------------
  //  LE DEMARRAGE
  // ------------------------------------------------------------------
  // L'INTERPRETEUR : PLUSIEURS SOURCES, ESSAYEES DANS L'ORDRE.
  //
  // J'avais ecrit une adresse avec un numero de version en dur. Un
  // numero qui n'existe pas — et la numerotation de Pyodide a change
  // depuis — donne une page qui ne demarre JAMAIS, avec pour seule
  // trace un 404 dans la console que personne n'ouvre.
  //
  // On essaie donc la copie locale d'abord, puis les adresses
  // publiques, et ON DIT LAQUELLE A REPONDU. En cas d'echec total, on
  // dit quoi corriger et ou.
  function charger(src) {
    return new Promise(function (ok, ko) {
      var b = document.createElement("script");
      b.src = src + "pyodide.js";
      b.onload = function () { ok(src); };
      b.onerror = function () { ko(new Error(src)); };
      document.head.appendChild(b);
    });
  }

  async function interpreteur(ch) {
    var conf = await (await fetch("sources.json")).json();
    var essayees = [];
    for (var i = 0; i < conf.sources.length; i++) {
      var src = conf.sources[i];
      ch.textContent = "Chargement de l'interpréteur… (" + src + ")";
      try {
        await charger(src);
        // LA BALISE PEUT SE CHARGER SANS QUE loadPyodide EXISTE : une
        // page d'erreur servie en 200 passerait le onload.
        if (typeof loadPyodide !== "function") {
          throw new Error("répond mais ne fournit pas Pyodide");
        }
        return { py: await loadPyodide({ indexURL: src }), source: src };
      } catch (e) {
        essayees.push(src + " — " + (e && e.message || "injoignable"));
      }
    }
    throw new Error("Aucune source n'a répondu.\n\n"
      + essayees.join("\n")
      + "\n\nCorrigez sources.json : il attend la version courante "
      + "de Pyodide, ou une copie locale dans pyodide/.");
  }

  async function demarrer() {
    var ch = $("chargement");
    var r = await interpreteur(ch);
    py = r.py;
    SOURCE = r.source;
    ch.textContent = "Chargement de lxml…";
    await py.loadPackage("lxml");
    ch.textContent = "Chargement des modules…";
    // LES TROIS MODULES SONT CHARGES PAR UNE REQUETE CHACUN, et poses
    // dans le systeme de fichiers virtuel de Pyodide — qui vit en
    // memoire, pas sur votre disque.
    var noms = ["navbar.py", "ief_trame.py", "vue_ief.py", "pont.py"];
    for (var i = 0; i < noms.length; i++) {
      var t = await (await fetch("py/" + noms[i])).text();
      py.FS.writeFile("/home/pyodide/" + noms[i], t);
    }
    pont = py.pyimport("pont");
    ch.hidden = true;
    $("appli").hidden = false;
    // ON DIT D'OU VIENT L'INTERPRETEUR : c'est la seule chose que la
    // page va chercher dehors, et vous devez pouvoir le constater.
    var o = document.getElementById("origine");
    if (o) {
      o.textContent = SOURCE.indexOf("http") === 0
        ? "Interpréteur chargé depuis " + SOURCE
        : "Interpréteur chargé depuis le dépôt lui-même — aucun hôte "
          + "extérieur n'a été contacté.";
    }
    await listerTrames();
  }

  // ------------------------------------------------------------------
  //  1. LA TRAME
  // ------------------------------------------------------------------
  async function listerTrames() {
    var man;
    try {
      man = await (await fetch("trames/manifeste.json")).json();
    } catch (e) {
      dire("m1", "Aucune trame fournie avec la page : ouvrez-en une "
        + "depuis votre machine.", "att");
      return;
    }
    var z = $("trames");
    man.forEach(function (t) {
      var b = document.createElement("button");
      b.type = "button";
      b.textContent = t.titre;
      b.title = t.fichier;
      b.addEventListener("click", function () {
        prendreTrame(t.fichier, t.titre);
      });
      z.appendChild(b);
    });
  }

  async function prendreTrame(chemin, titre) {
    dire("m1", "Lecture de la trame…", "att");
    try {
      var r = await fetch("trames/" + chemin);
      if (!r.ok) { throw new Error("fichier introuvable (" + r.status + ")"); }
      await poserTrame(enB64(await r.arrayBuffer()), titre);
    } catch (e) {
      dire("m1", "Trame illisible : " + e.message, "ko");
    }
  }

  async function poserTrame(b64, titre) {
    var d;
    try {
      d = pont.charger_trame(b64, titre).toJs({ dict_converter: Object.fromEntries });
    } catch (e) {
      dire("m1", "Cette trame n'a pas pu être lue : " + e.message, "ko");
      return;
    }
    dire("m1", titre + " — " + d.champs + " champs, " + d.grille
      + " items de grille.", "ok");
    $("e1").classList.add("faite");
    $("b-diag").disabled = false;
    $("b-produire").disabled = false;
    $("b-oublier").hidden = true;
    dire("m2", "");
    peindre();
  }

  // ------------------------------------------------------------------
  //  2. LE RAPPORT PRECEDENT
  // ------------------------------------------------------------------
  async function prendrePrecedent(f) {
    dire("m2", "Lecture du rapport précédent…", "att");
    var d = pont.charger_precedent(await lireFichier(f), f.name)
      .toJs({ dict_converter: Object.fromEntries });
    if (d.erreur) { dire("m2", d.erreur, "ko"); return; }
    dire("m2", d.compte + " réponse(s) reprise(s) de « " + d.origine
      + " ». Elles s'affichent en rappel, sans remplir les champs.", "ok");
    $("e2").classList.add("faite");
    $("b-oublier").hidden = false;
    peindre();
  }

  // ------------------------------------------------------------------
  //  3. LA SAISIE
  // ------------------------------------------------------------------
  function peindre(message, classe) {
    $("forme").innerHTML = pont.html(message || "", classe || "ok");
    brancherFormulaire();
  }

  function brancherFormulaire() {
    var f = $("f");
    if (!f) { return; }
    // LE FORMULAIRE DE L'APPLICATION POSTE SUR « ? ». Ici, un envoi
    // rechargerait la page et perdrait toute la saisie — il n'y a
    // aucun serveur pour la recevoir. On l'intercepte.
    f.addEventListener("submit", function (ev) { ev.preventDefault(); });
    f.querySelectorAll("button").forEach(function (b) {
      b.addEventListener("click", function (ev) {
        ev.preventDefault();
        ramasser();
        peindre("Saisie prise en compte — rien n'a été enregistré sur "
          + "un disque.", "ok");
      });
    });
    // ON RAMASSE AUSSI A CHAQUE FRAPPE, sans repeindre : sans cela,
    // produire le rapport sans avoir clique sur un bouton du
    // formulaire rendrait un document vide.
    f.addEventListener("input", ramasser);
    f.addEventListener("change", ramasser);
  }

  function ramasser() {
    var f = $("f");
    if (!f) { return; }
    var fd = new FormData(f), d = {};
    fd.forEach(function (v, k) {
      // LES CHAMPS A VALEURS MULTIPLES (les listes de preconisations)
      // sont joints par un retour a la ligne, comme l'application les
      // attend.
      d[k] = (k in d) ? (d[k] + "\n" + v) : v;
    });
    pont.poser(py.toPy(d));
  }

  // ------------------------------------------------------------------
  //  4. LE RAPPORT
  // ------------------------------------------------------------------
  function produire() {
    ramasser();
    var d = pont.produire().toJs({ dict_converter: Object.fromEntries });
    if (d.erreur) { dire("m4", d.erreur, "ko"); return; }
    var blob = new Blob([deB64(d.b64)], {
      type: "application/vnd.openxmlformats-officedocument."
        + "wordprocessingml.document"
    });
    var url = URL.createObjectURL(blob);
    var a = document.createElement("a");
    a.href = url;
    a.download = d.fichier;
    document.body.appendChild(a);
    a.click();
    a.remove();
    // L'URL EST RELACHEE : un objet Blob garde sinon le document en
    // memoire pour toute la vie de l'onglet, ce qui est exactement ce
    // qu'on ne veut pas d'un rapport nominatif.
    setTimeout(function () { URL.revokeObjectURL(url); }, 2000);
    dire("m4", "« " + d.fichier + " » produit ("
      + Math.round(d.taille / 1024) + " ko). Il est dans vos "
      + "téléchargements, et nulle part ailleurs.", "ok");
    $("e4").classList.add("faite");
  }

  // ------------------------------------------------------------------
  //  LES BRANCHEMENTS
  // ------------------------------------------------------------------
  document.addEventListener("DOMContentLoaded", function () {
    $("f-trame").addEventListener("change", async function (e) {
      var f = e.target.files[0];
      if (f) { await poserTrame(await lireFichier(f), f.name); }
      e.target.value = "";
    });
    $("f-prec").addEventListener("change", async function (e) {
      var f = e.target.files[0];
      if (f) { await prendrePrecedent(f); }
      e.target.value = "";
    });
    $("b-oublier").addEventListener("click", function () {
      pont.oublier_precedent();
      $("b-oublier").hidden = true;
      $("e2").classList.remove("faite");
      dire("m2", "Rappel oublié.", "ok");
      peindre();
    });
    $("b-diag").addEventListener("click", function () {
      var z = $("diag");
      if (!z.innerHTML) { z.innerHTML = pont.diagnostic(); }
      z.hidden = !z.hidden;
    });
    $("b-produire").addEventListener("click", produire);

    // ON PREVIENT AVANT DE FERMER L'ONGLET. Rien n'etant enregistre,
    // une fermeture par megarde perd tout : c'est le prix de la
    // garantie, et il doit etre rappele au bon moment.
    window.addEventListener("beforeunload", function (ev) {
      if (!pont) { return; }
      var e = pont.etat_resume().toJs({ dict_converter: Object.fromEntries });
      if (e.saisis > 0) { ev.preventDefault(); ev.returnValue = ""; }
    });

    demarrer().catch(function (e) {
      $("chargement").innerHTML =
        "<b>L'outil n'a pas pu démarrer.</b><pre style=\"white-space:"
        + "pre-wrap;text-align:left;max-width:40em;margin:12px auto;"
        + "font:12px ui-monospace,monospace;color:#a33\">"
        + String(e && e.message || e).replace(/</g, "&lt;") + "</pre>";
    });
  });
})();
