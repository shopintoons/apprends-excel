/* Modules 4 à 6 */
{
const T = Excel.table;
const VENTES = `Date|Produit|Zone|Quantité|Montant
04/01/2027|Vis|A|200|40
05/01/2027|Carter|C|4|168
05/01/2027|Joint|C|12|42
06/01/2027|Vis|B|500|100
07/01/2027|Boulon|A|80|40
08/01/2027|Carter|A|2|84`;
const plus = (t, o) => { const x = T(t); for (const k in o) { const [c, l] = Excel.adr(k); Excel.pose(x, c, l, o[k]); } return x; };

COURS.push({ titre: "Textes et dates", but: "Découper, nettoyer, assembler, calculer des jours", lecons: [
{ titre: "Découper un texte", min: 15,
  blocs: [
    ["p", "Souvent, plusieurs infos sont collées dans une cellule, comme [[ATK-41-B]]. On prend juste le morceau utile."],
    ["liste", ["[[GAUCHE(A2;3)]] : les 3 premiers caractères", "[[DROITE(A2;1)]] : le dernier", "[[STXT(A2;5;2)]] : 2 caractères à partir du 5e", "[[NBCAR(A2)]] : combien de caractères"]],
    ["feuille", T(`Emplacement|Morceau\nATK-41-B|\nATC-20-A|`), "B2:B3", "=GAUCHE(A2;3)"],
    ["p", "Si la longueur change, utilise un séparateur : [[TEXTE.AVANT]] et [[TEXTE.APRES]] (Excel 2024 et Microsoft 365). Sinon, [[CHERCHE]] donne la position du séparateur : [[=GAUCHE(A2;CHERCHE(\"-\";A2)-1)]]."],
    ["astuce", "Pour une seule fois, sans formule : tape le résultat à la main sur la première ligne, puis **Ctrl + E**. Excel devine la suite."]],
  exos: [
    { q: "En B2 : garde les **4 premiers** caractères (l'année).", t: T(`Code|Année\n2027-0154|\n2026-0988|\n2025-0007|`), cible: "B2:B4", sol: "=GAUCHE(A2;4)", indice: "GAUCHE(texte ; combien)" },
    { q: "En B2 : garde les 2 chiffres du milieu (positions 5 et 6).", t: T(`Emplacement|Allée\nATK-41-B|\nATC-20-A|\nATT-07-C|`), cible: "B2:B4", sol: "=STXT(A2;5;2)", indice: "STXT(texte ; début ; combien)" },
    { q: "En B2 : garde ce qui est **avant le tiret**, même si la longueur change.", t: T(`Référence|Famille\nV-101|\nBOU-7|\nCA-3055|`), cible: "B2:B4", sol: `=GAUCHE(A2;CHERCHE("-";A2)-1)`, indice: "TEXTE.AVANT(A2;\"-\") ou GAUCHE avec CHERCHE(\"-\";A2)-1." }],
  memo: [["=GAUCHE(A2;3)", "Les 3 premiers caractères"], ["=STXT(A2;5;2)", "2 caractères à partir du 5e"], [`=GAUCHE(A2;CHERCHE("-";A2)-1)`, "Tout avant le tiret"]] },
{ titre: "Nettoyer des données", min: 15,
  blocs: [
    ["p", "Les exports ont souvent des espaces en trop ou des nombres écrits comme du **texte**. C'est la cause n° 1 des #N/A."],
    ["liste", ["[[SUPPRESPACE]] : enlève les espaces en trop", "[[SUBSTITUE(A2;\".\";\",\")]] : remplace un texte par un autre", "[[CNUM]] : transforme un texte en vrai nombre", "[[MAJUSCULE]], [[MINUSCULE]], [[NOMPROPRE]]"]],
    ["feuille", [["Export", "Nombre"], ["'12.5", ""], ["'7.25", ""]], "B2:B3", `=CNUM(SUBSTITUE(A2;".";","))`],
    ["astuce", "Un nombre collé **à gauche** de sa cellule est souvent un texte. Une somme de textes donne 0."]],
  exos: [
    { q: "En B2 : enlève les espaces en trop autour du nom.", t: [["Nom", "Propre"], ["'·Carter··", ""], ["'Joint·", ""], ["'··Vis··M8", ""]], cible: "B2:B4", sol: "=SUPPRESPACE(A2)", strict: true, indice: "SUPPRESPACE(A2)", fixe: "*", var: { A2: ["'··Boulon·", "'Écrou"] } },
    { q: "En B2 : enlève les tirets de la référence ([[V-10-1]] devient [[V101]]).", t: T(`Référence|Sans tiret\nV-10-1|\nC-30-22|\nB-7|`), cible: "B2:B4", sol: `=SUBSTITUE(A2;"-";"")`, indice: "Remplace \"-\" par rien : \"\"." },
    { q: "En B2 : transforme [[1500 kg]] en vrai nombre 1500.", t: T(`Poids|Nombre\n1500 kg|\n12 kg|\n340 kg|`), cible: "B2:B4", sol: `=CNUM(SUBSTITUE(A2;" kg";""))`, indice: "Enlève \" kg\" avec SUBSTITUE, puis CNUM autour." }],
  memo: [["=SUPPRESPACE(A2)", "Enlever les espaces en trop"], [`=CNUM(SUBSTITUE(A2;".";","))`, "Texte 12.5 → nombre 12,5"]] },
{ titre: "Assembler des textes", min: 15,
  blocs: [
    ["p", "[[&]] colle des morceaux. Pense à ajouter les espaces entre guillemets : [[\" \"]]."],
    ["feuille", T(`Pièce|Stock|Phrase\nCarter|6|\nJoint|15|`), "C2:C3", `="Il reste "&B2&" "&A2`],
    ["p", "Une date collée devient un nombre bizarre comme 46391 : c'est normal, Excel compte les jours. [[TEXTE]] lui donne la bonne forme."],
    ["feuille", T(`Date|Phrase\n04/01/2027|\n14/07/2027|`), "B2:B3", `="Livraison le "&TEXTE(A2;"jjjj j mmmm")`],
    ["p", "[[JOINDRE.TEXTE]] colle toute une liste avec un séparateur : [[=JOINDRE.TEXTE(\", \";VRAI;A2:A9)]]. Le VRAI saute les cases vides."]],
  exos: [
    { q: "En C2 : assemble prénom et nom avec un espace.", t: T(`Prénom|Nom|Complet\nAnna|Morel|\nKarim|Benali|\nLéo|Petit|`), cible: "C2:C4", sol: `=A2&" "&B2`, indice: "A2&\" \"&B2" },
    { q: "En B2 : affiche seulement le **jour en lettres** ([[lundi]]).", t: T(`Date|Jour\n04/01/2027|\n09/01/2027|\n14/07/2027|`), cible: "B2:B4", sol: `=TEXTE(A2;"jjjj")`, indice: "Le format, c'est \"jjjj\"." },
    { q: "En D2 : toutes les références de la colonne A, séparées par un point-virgule et un espace.", t: T(`Référence|||Liste\nV-101|||\nC-301|||\n|||\nJ-401|||`), cible: "D2", sol: `=JOINDRE.TEXTE("; ";VRAI;A2:A5)`, var: { A4: ["B-2", ""] }, indice: "JOINDRE.TEXTE(\"; \" ; VRAI ; plage)" }],
  memo: [[`=A2&" "&B2`, "Coller deux textes"], [`=TEXTE(A2;"jjjj j mmmm")`, "Date en lettres"], [`=JOINDRE.TEXTE("; ";VRAI;A2:A9)`, "Coller toute une liste"]] },
{ titre: "Calculer avec des dates", min: 15,
  blocs: [
    ["p", "Pour Excel, une date est un **nombre de jours**. On peut donc ajouter ou soustraire."],
    ["feuille", T(`Commande|Délai|Livraison\n04/01/2027|10|\n25/01/2027|21|`), "C2:C3", "=A2+B2", "d"],
    ["liste", ["[[AUJOURDHUI()]] : la date du jour, toujours à jour", "[[ANNEE]], [[MOIS]], [[JOUR]] : un morceau de la date", "[[FIN.MOIS(A2;0)]] : le dernier jour du mois", "[[MOIS.DECALER(A2;3)]] : trois mois plus tard"]],
    ["astuce", "Si le résultat s'affiche comme 46400, change le format de la cellule en Date (onglet Accueil > Nombre > Date courte)."]],
  exos: [
    { q: "En C2 : combien de **jours** entre le début et la fin ?", t: T(`Début|Fin|Jours\n04/01/2027|15/01/2027|\n01/02/2027|01/03/2027|\n10/05/2027|12/05/2027|`), cible: "C2:C4", sol: "=B2-A2", indice: "La fin moins le début, tout simplement.", fixe: "*", var: { B2: ["20/01/2027", "04/02/2027"] } },
    { q: "En B2 : date de la **fin du mois** de la facture.", t: T(`Facture|Fin du mois\n04/01/2027|\n15/02/2027|\n30/04/2027|`), cible: "B2:B4", sol: "=FIN.MOIS(A2;0)", fmt: "d", indice: "FIN.MOIS(date ; 0) : 0 = le même mois." },
    { q: "En C2 : affiche [[En retard]] si la date prévue est avant aujourd'hui **et** que le statut n'est pas [[Fait]], sinon rien.", t: T(`Prévu|Statut|Alerte\n04/01/2025|En cours|\n04/01/2025|Fait|\n01/01/2090|En cours|`), cible: "C2:C4", sol: `=SI(ET(A2<AUJOURDHUI();B2<>"Fait");"En retard";"")`, must: ["AUJOURDHUI"], var: { B2: ["Fait", "À faire"], A2: ["01/02/2089", "05/06/2024"] }, indice: "SI(ET(A2<AUJOURDHUI();B2<>\"Fait\");…)" }],
  memo: [["=B2-A2", "Nombre de jours entre deux dates"], ["=FIN.MOIS(A2;0)", "Dernier jour du mois"], [`=SI(ET(A2<AUJOURDHUI();B2<>"Fait");"En retard";"")`, "Repérer les retards"]] },
{ titre: "Jours ouvrés et semaines", min: 15,
  blocs: [
    ["p", "Au travail, on compte souvent **sans les week-ends** ni les jours fériés."],
    ["feuille", T(`Début|Jours|Fin||Fériés\n04/01/2027|5|||01/01/2027\n24/03/2027|5|||29/03/2027`), "C2:C3", "=SERIE.JOUR.OUVRE(A2;B2;$E$2:$E$3)", "d"],
    ["liste", ["[[SERIE.JOUR.OUVRE]] : la date après X jours ouvrés", "[[NB.JOURS.OUVRES]] : combien de jours ouvrés entre deux dates (les deux comprises)", "[[NO.SEMAINE.ISO]] : le numéro de semaine utilisé en France", "[[JOURSEM(A2;2)]] : 1 = lundi, 7 = dimanche"]],
    ["astuce", "Évite [[NO.SEMAINE]] tout court : elle suit le calendrier américain et peut être décalée d'une semaine."]],
  exos: [
    { q: "En B2 : numéro de semaine (France).", t: T(`Date|Semaine\n04/01/2027|\n01/01/2027|\n14/07/2027|`), cible: "B2:B4", sol: "=NO.SEMAINE.ISO(A2)", indice: "NO.SEMAINE.ISO(A2)" },
    { q: "En C2 : nombre de jours ouvrés entre les deux dates, sans les fériés de la colonne E.", t: T(`Début|Fin|Jours||Fériés\n03/05/2027|14/05/2027|||14/07/2027\n12/07/2027|16/07/2027|||06/05/2027`), cible: "C2:C3", sol: "=NB.JOURS.OUVRES(A2;B2;$E$2:$E$3)", fixe: "*", var: { B2: ["21/05/2027", "07/05/2027"], E2: ["15/07/2027", "13/07/2027"] }, indice: "NB.JOURS.OUVRES(début ; fin ; fériés bloqués)" },
    { q: "En B2 : affiche [[Week-end]] si la date tombe un samedi ou un dimanche, sinon [[Semaine]].", t: T(`Date|Type\n08/01/2027|\n09/01/2027|\n10/01/2027|\n11/01/2027|`), cible: "B2:B5", sol: `=SI(JOURSEM(A2;2)>5;"Week-end";"Semaine")`, indice: "Avec JOURSEM(A2;2), samedi = 6 et dimanche = 7." }],
  memo: [["=NO.SEMAINE.ISO(A2)", "Numéro de semaine en France"], ["=NB.JOURS.OUVRES(A2;B2;$E$2:$E$9)", "Jours ouvrés sans les fériés"], ["=SERIE.JOUR.OUVRE(A2;5;$E$2:$E$9)", "Date dans 5 jours ouvrés"]] }],
examen: { quiz: [
    { q: "Une RECHERCHEV donne #N/A alors que la référence existe. La cause la plus courante ?", c: ["Excel est cassé", "Un espace en trop ou un nombre en texte", "Le tableau est trop grand"], a: 1, pourquoi: "SUPPRESPACE ou CNUM règle souvent le problème." },
    { q: "Pour Excel, une date c'est…", c: ["un texte", "un nombre de jours", "une image"], a: 1, pourquoi: "C'est pour ça qu'on peut faire B2-A2." },
    { q: "[[STXT(\"ATK41\";4;2)]] donne…", c: ["ATK4", "K4", "41"], a: 2, pourquoi: "2 caractères à partir du 4e." },
    { q: "Quel raccourci devine la suite d'après un exemple ?", c: ["Ctrl + E", "Ctrl + D", "F4"], a: 0, pourquoi: "C'est le remplissage instantané." }],
  exos: [
    { q: "En B2 : garde ce qui est **après** le tiret, en vrai nombre.", t: T(`Référence|Numéro\nV-101|\nV-20|\nV-3055|`), cible: "B2:B4", sol: `=CNUM(STXT(A2;CHERCHE("-";A2)+1;10))` },
    { q: "En C2 : crée le texte [[Carter : 6 pièces]].", t: T(`Pièce|Stock|Texte\nCarter|6|\nJoint|15|\nVis|40|`), cible: "C2:C4", sol: `=A2&" : "&B2&" pièces"` },
    { q: "En C2 : date de livraison = commande + délai en **jours ouvrés** (sans fériés ici).", t: T(`Commande|Délai|Livraison\n08/01/2027|3|\n04/01/2027|5|\n14/01/2027|2|`), cible: "C2:C4", sol: "=SERIE.JOUR.OUVRE(A2;B2)", fmt: "d" }] } });

COURS.push({ titre: "Les formules modernes", but: "FILTRE, TRIER, UNIQUE, LET et TCD", lecons: [
{ titre: "FILTRE", min: 15,
  blocs: [
    ["p", "**Une seule formule**, et Excel remplit plusieurs lignes tout seul. Si les données changent, la liste aussi. (Excel 2021, 2024 et Microsoft 365.)"],
    ["p", "[[=FILTRE(tableau ; condition ; si rien)]]"],
    ["feuille", T(VENTES), "G2", `=FILTRE(A2:E7;C2:C7="C";"Rien")`],
    ["astuce", "Laisse de la place autour : si une cellule gêne, Excel affiche [[#EPARS!]] (écrit aussi [[#PROPAGATION!]] selon la version)."]],
  exos: [
    { q: "En G2 : toutes les lignes du produit **Carter** (tableau A2:E7).", t: T(VENTES), cible: "G2", sol: `=FILTRE(A2:E7;B2:B7="Carter")`, must: ["FILTRE"], indice: "FILTRE(A2:E7 ; B2:B7=\"Carter\")" },
    { q: "En H2 : les lignes de la zone écrite en G2, ou [[Aucune]] s'il n'y en a pas.", t: plus(VENTES, { G1: "Zone", G2: "A" }), cible: "H2", sol: `=FILTRE(A2:E7;C2:C7=G2;"Aucune")`, var: { G2: ["C", "Z", "B"] }, indice: "Le 3e élément est le texte si rien n'est trouvé." },
    { q: "En G2 : seulement les **produits** (colonne B) dont le montant est d'au moins 100.", t: T(VENTES), cible: "G2", sol: "=FILTRE(B2:B7;E2:E7>=100)", var: { E2: ["100", "500"], E4: ["99", "101"] }, indice: "Le tableau à renvoyer, c'est juste B2:B7." }],
  memo: [[`=FILTRE(A2:E9;C2:C9="C";"Rien")`, "Les lignes qui répondent à la condition"]] },
{ titre: "TRIER et UNIQUE", min: 15,
  blocs: [
    ["p", "[[UNIQUE]] enlève les doublons. [[TRIER]] met dans l'ordre. On peut les mettre l'une dans l'autre."],
    ["feuille", T(VENTES), "G2", "=TRIER(UNIQUE(B2:B7))"],
    ["liste", ["[[TRIER(A2:E7;5;1)]] : selon la 5e colonne, du plus petit au plus grand", "[[TRIER(A2:E7;5;-1)]] : du plus grand au plus petit", "[[NBVAL(UNIQUE(B2:B7))]] : combien de produits différents"]],
    ["astuce", "Dans Excel, écris [[G2#]] pour parler de **toute** la liste créée en G2, quelle que soit sa taille. Pratique pour une liste déroulante."]],
  exos: [
    { q: "En G2 : tout le tableau trié par **montant**, du plus grand au plus petit.", t: T(VENTES), cible: "G2", sol: "=TRIER(A2:E7;5;-1)", fixe: "*", var: { E2: ["41", "999"], E6: ["39", "38"], E7: ["85"] }, indice: "Le montant est la 5e colonne. Du plus grand au plus petit : -1." },
    { q: "En G2 : combien de **zones différentes** ?", t: T(VENTES), cible: "G2", sol: "=NBVAL(UNIQUE(C2:C7))", var: { C2: ["D", "B"], C5: ["A", "E"] }, indice: "Compte (NBVAL) le résultat de UNIQUE." },
    { q: "En H2 : total du montant de chaque produit de la colonne G. Recopié vers le bas.", t: plus(VENTES, { G1: "Produit", H1: "Total", G2: "Vis", G3: "Carter", G4: "Joint" }), cible: "H2:H4", sol: "=SOMME.SI.ENS($E$2:$E$7;$B$2:$B$7;G2)", var: { G2: ["Boulon", "Joint"], E2: ["77"], E7: ["55"] }, indice: "UNIQUE pour la liste, SOMME.SI.ENS pour les totaux : tu as un mini TCD toujours à jour." }],
  memo: [["=TRIER(UNIQUE(B2:B9))", "Liste sans doublons, triée"], ["=TRIER(A2:E9;5;-1)", "Trier par la 5e colonne, décroissant"], ["=NBVAL(UNIQUE(B2:B9))", "Combien de valeurs différentes"]] },
{ titre: "Filtrer avec plusieurs conditions", min: 20,
  blocs: [
    ["p", "Dans FILTRE, [[ET]] et [[OU]] ne marchent pas ligne par ligne. On utilise des signes :"],
    ["liste", ["**ET** : on multiplie les conditions avec [[*]]", "**OU** : on les additionne avec [[+]]", "Chaque condition est entre **parenthèses**"]],
    ["feuille", T(VENTES), "G2", `=FILTRE(A2:E7;(C2:C7="A")*(E2:E7>=50))`],
    ["p", "On peut trier le résultat : [[=TRIER(FILTRE(…);5;-1)]]."]],
  exos: [
    { q: "En G2 : les lignes de zone **C** avec une quantité **supérieure à 5**.", t: T(VENTES), cible: "G2", sol: `=FILTRE(A2:E7;(C2:C7="C")*(D2:D7>5);"Rien")`, fixe: "*", var: { D3: ["5", "9"], D4: ["6", "7"] }, indice: "(condition1)*(condition2)" },
    { q: "En G2 : les lignes du produit **Vis** ou **Boulon**.", t: T(VENTES), cible: "G2", sol: `=FILTRE(A2:E7;(B2:B7="Vis")+(B2:B7="Boulon"))`, indice: "OU = le signe +." },
    { q: "En G2 : les lignes de zone A, triées par montant du plus grand au plus petit.", t: T(VENTES), cible: "G2", sol: `=TRIER(FILTRE(A2:E7;C2:C7="A");5;-1)`, fixe: "*", var: { E2: ["41", "90"], E6: ["39", "38"] }, indice: "TRIER( FILTRE( … ) ; 5 ; -1 )" }],
  memo: [[`=FILTRE(A2:E9;(C2:C9="A")*(E2:E9>=50))`, "Condition ET : *"], [`=FILTRE(A2:E9;(B2:B9="Vis")+(B2:B9="Boulon"))`, "Condition OU : +"], [`=TRIER(FILTRE(…);5;-1)`, "Filtrer puis trier"]] },
{ titre: "LET : des formules lisibles", min: 15,
  blocs: [
    ["p", "Quand un même calcul revient plusieurs fois, [[LET]] lui donne un **nom**. La formule est plus courte, plus rapide et plus facile à relire."],
    ["p", "[[=LET(nom ; valeur ; calcul)]]"],
    ["feuille", T(`Pièce|Quantité|Prix|À payer\nVis|1000|0,2|\nCarter|5|42|`), "D2:D3", "=LET(total;B2*C2;SI(total>200;total*0,9;total))"],
    ["p", "Ici, [[total]] est calculé une fois et utilisé trois fois : si le total dépasse 200, on enlève 10 %."],
    ["astuce", "Dans la barre de formule d'Excel, **Alt + Entrée** va à la ligne. Mets un nom par ligne : c'est beaucoup plus clair."]],
  exos: [
    { q: "En C2, avec LET : calcule l'écart (B - A). S'il est négatif, affiche [[Manque]], sinon affiche l'écart.", t: T(`Prévu|Reçu|Écart\n100|90|\n50|50|\n30|42|`), cible: "C2:C4", sol: `=LET(ecart;B2-A2;SI(ecart<0;"Manque";ecart))`, must: ["LET"], fixe: "*", var: { B2: ["100", "99", "130"] }, indice: "LET(ecart ; B2-A2 ; SI(ecart<0 ; … ; ecart))" },
    { q: "En D2, avec LET : total = quantité × prix. S'il atteint 500 ou plus, remise de 10 %, sinon pas de remise.", t: T(`Client|Quantité|Prix|À payer\nAli|100|5|\nZoé|10|20|\nMarc|60|10|`), cible: "D2:D4", sol: "=LET(total;B2*C2;SI(total>=500;total*0,9;total))", must: ["LET"], var: { B2: ["99", "100", "300"] }, indice: "Regarde l'exemple : seuls le seuil et le signe changent." },
    { q: "En H2, avec LET : filtre les lignes de la zone G2 et donne le **total** de leur montant.", t: plus(VENTES, { G1: "Zone", H1: "Total", G2: "C" }), cible: "H2", sol: "=LET(m;FILTRE(E2:E7;C2:C7=G2);SOMME(m))", must: ["LET"], var: { G2: ["A", "B"] }, indice: "LET(m ; FILTRE(E2:E7;C2:C7=G2) ; SOMME(m))" }],
  memo: [["=LET(total;B2*C2;SI(total>200;total*0,9;total))", "Donner un nom à un calcul"]] },
{ titre: "Le tableau croisé, version pro", min: 25, excel: 1,
  blocs: [
    ["p", "Tu connais déjà les tableaux croisés. Voici ce qui fait la différence. À faire **dans ton Excel**."],
    ["pas", ["Copie les données ci-dessous et colle-les dans Excel, puis **Ctrl + L** pour en faire un vrai tableau", "Insertion > Tableau croisé dynamique > OK", "Glisse Produit en Lignes, Zone en Colonnes, Montant en Valeurs", "Clic droit sur un montant > Afficher les valeurs > **% du total général**", "Onglet Analyse du tableau croisé > **Insérer un segment** > coche Zone : tu as des boutons pour filtrer", "Même onglet > **Graphique croisé dynamique** : il suit les segments", "Ajoute une ligne à tes données, puis Données > **Actualiser tout**"]],
    ["copier", T(VENTES)],
    ["h", "Trois réglages utiles"],
    ["liste", ["**Grouper les dates** : clic droit sur une date > Grouper > Mois", "**Champ calculé** : Analyse > Champs, éléments et jeux", "**Actualiser à l'ouverture** : clic droit > Options du tableau croisé > Données"]],
    ["astuce", "Double-clique sur un chiffre du TCD : Excel ouvre une feuille avec toutes les lignes qui le composent."]],
  quiz: [
    { q: "Tu as ajouté des lignes, mais le TCD n'a pas bougé. Que faire ?", c: ["Le refaire", "Actualiser", "Fermer Excel"], a: 1, pourquoi: "Un TCD ne se met pas à jour tout seul. Et si la source est un vrai tableau, les nouvelles lignes sont prises." },
    { q: "À quoi sert un segment ?", c: ["À filtrer avec des boutons", "À couper une cellule", "À additionner"], a: 0, pourquoi: "Et un seul segment peut commander plusieurs TCD (Connexions de rapport)." },
    { q: "Pour comparer les zones entre elles en %, tu choisis…", c: ["un format %", "Afficher les valeurs > % du total", "ARRONDI"], a: 1, pourquoi: "Le format % ne fait que changer l'affichage du nombre." },
    { q: "Pour montrer une **évolution dans le temps**, quel graphique ?", c: ["Un camembert", "Une courbe", "Un nuage de points"], a: 1, pourquoi: "Courbe pour le temps, barres pour comparer." }],
  memo: [["Données > Actualiser tout", "Mettre à jour les TCD"], ["Insérer un segment", "Des boutons pour filtrer"], ["Double-clic sur un chiffre", "Voir les lignes derrière"]] }],
examen: { quiz: [
    { q: "Dans FILTRE, pour dire ET entre deux conditions :", c: ["[[*]]", "[[+]]", "[[&]]"], a: 0, pourquoi: "Le + veut dire OU." },
    { q: "Pour trier du plus grand au plus petit, on met…", c: ["[[0]]", "[[1]]", "[[-1]]"], a: 2, pourquoi: "1 = croissant, -1 = décroissant." },
    { q: "À quoi sert LET ?", c: ["À laisser une cellule vide", "À donner un nom à un calcul", "À lancer une macro"], a: 1, pourquoi: "On calcule une fois, on réutilise le nom." },
    { q: "[[G2#]] veut dire…", c: ["une erreur", "toute la liste créée en G2", "la cellule G2 bloquée"], a: 1, pourquoi: "Le # suit la taille de la liste." }],
  exos: [
    { q: "En G2 : la liste des produits **sans doublons**, triée de A à Z.", t: T(VENTES), cible: "G2", sol: "=TRIER(UNIQUE(B2:B7))" },
    { q: "En G2 : les lignes avec un montant **supérieur à 50** et une zone **différente de B**.", t: T(VENTES), cible: "G2", sol: `=FILTRE(A2:E7;(E2:E7>50)*(C2:C7<>"B"))`, fixe: "*", var: { E2: ["50", "51"], C5: ["A", "B"] } },
    { q: "En G2 : le montant **total** des lignes dont la quantité est d'au moins 80.", t: T(VENTES), cible: "G2", sol: `=SOMME.SI.ENS(E2:E7;D2:D7;">=80")`, fixe: "*", var: { D3: ["80", "79"], E6: ["400"] } }] } });

COURS.push({ titre: "Automatiser", but: "Mise en forme auto, Power Query, VBA, projet final", lecons: [
{ titre: "Couleurs automatiques", min: 15,
  blocs: [
    ["p", "La **mise en forme conditionnelle** colore toute seule. Avec une formule, tu peux colorer **toute la ligne**. La formule doit juste répondre [[VRAI]] ou [[FAUX]]."],
    ["feuille", T(`Pièce|Stock|Mini|Colorer ?\nVis|40|50|\nÉcrou|120|50|\nJoint|0|20|`), "D2:D4", "=$B2<=$C2"],
    ["pas", ["Dans Excel, sélectionne tes lignes **depuis la ligne 2** (A2:C100)", "Accueil > Mise en forme conditionnelle > Nouvelle règle", "Choisis « Utiliser une formule… »", "Colle ta formule écrite **pour la ligne 2**, puis choisis la couleur"]],
    ["astuce", "Bloque la **colonne**, pas la ligne : [[$B2]]. C'est ce qui colore toute la ligne."]],
  exos: [
    { q: "Écris la règle qui répond VRAI si le statut (colonne C) est [[Urgent]]. Pense au $ devant la colonne.", t: T(`Demande|Client|Statut|Règle\n1|Ali|Urgent|\n2|Zoé|Normal|\n3|Marc|Urgent|`), cible: "D2:D4", sol: `=$C2="Urgent"`, must: ["$C2"], var: { C2: ["Normal", "Urgent"] }, indice: "=$C2=\"Urgent\"" },
    { q: "La règle pour colorer les lignes **en retard** : date (B) avant aujourd'hui et statut (C) différent de [[Fait]].", t: T(`Tâche|Date|Statut|Règle\nPlan|04/01/2025|En cours|\nTest|04/01/2025|Fait|\nBilan|01/01/2090|En cours|`), cible: "D2:D4", sol: `=ET($B2<AUJOURDHUI();$C2<>"Fait")`, must: ["$B2", "$C2"], var: { B2: ["01/01/2089", "03/03/2024"] }, indice: "Pas besoin de SI : ET(…) répond déjà VRAI ou FAUX." },
    { q: "La règle pour colorer les **doublons** de la colonne A.", t: T(`Référence|Pièce|Règle\nK-1|Vis|\nK-2|Joint|\nK-1|Vis|\nK-3|Carter|`), cible: "C2:C5", sol: "=NB.SI($A$2:$A$5;$A2)>1", must: ["$A2"], var: { A2: ["K-3", "K-9"] }, indice: "NB.SI(liste ; $A2)>1" }],
  memo: [["=$B2<=$C2", "Colorer la ligne si stock sous le mini"], [`=ET($B2<AUJOURDHUI();$C2<>"Fait")`, "Colorer les retards"]] },
{ titre: "Un fichier que personne ne casse", min: 20, excel: 1,
  blocs: [
    ["p", "Un bon fichier empêche les erreurs de saisie. À faire **dans ton Excel**."],
    ["h", "Liste déroulante"],
    ["pas", ["Écris tes choix dans une colonne à part : À faire, En cours, Fait", "Sélectionne les cellules à contrôler", "Données > **Validation des données** > Autoriser : Liste", "Dans Source, sélectionne tes choix, puis OK"]],
    ["h", "Protéger les formules"],
    ["pas", ["Sélectionne les cellules que les gens **peuvent** remplir", "Ctrl + 1 > onglet Protection > décoche **Verrouillée**", "Révision > **Protéger la feuille** > OK"]],
    ["h", "Bien ranger"],
    ["liste", ["Une feuille pour les **données**, une pour les **calculs**, une pour le **résultat**", "Une ligne = une info, une colonne = un type d'info", "Pas de cellules fusionnées ni de lignes vides dans les données", "Les réglages (taux, délais) dans des cellules à part, jamais tapés dans les formules"]],
    ["astuce", "La protection de feuille évite les accidents, mais ce n'est pas un coffre-fort. Pour un fichier secret : Fichier > Informations > Protéger le classeur > Chiffrer avec mot de passe."]],
  quiz: [
    { q: "Pour éviter « Fait », « fait. » et « FAIT » dans la même colonne :", c: ["Une liste déroulante", "Une couleur", "Un filtre"], a: 0, pourquoi: "Tout le monde choisit dans la même liste." },
    { q: "Avant de protéger la feuille, il faut…", c: ["tout verrouiller", "déverrouiller les cellules à remplir", "enlever les formules"], a: 1, pourquoi: "Par défaut, toutes les cellules sont verrouillées." },
    { q: "Où mettre un taux qui peut changer ?", c: ["Dans chaque formule", "Dans une cellule à part", "Dans le nom du fichier"], a: 1, pourquoi: "On le change une fois, tout se met à jour." }],
  memo: [["Données > Validation des données", "Créer une liste déroulante"], ["Ctrl + 1 > Protection, puis Révision > Protéger", "Protéger les formules"]] },
{ titre: "Power Query", min: 30, excel: 1,
  blocs: [
    ["p", "Tu reçois un export chaque semaine et tu refais le même nettoyage ? **Power Query** retient tes étapes. La semaine d'après : un clic sur Actualiser."],
    ["pas", ["Copie les données ci-dessous dans Excel, puis **Ctrl + L**", "Données > **À partir d'un tableau ou d'une plage** : Power Query s'ouvre", "Clic droit sur la colonne Pièce > Transformer > **Supprimer les espaces**", "Clique sur le filtre de Zone et décoche les cases vides (null)", "Sélectionne Emplacement > **Fractionner la colonne** > Par délimiteur > tiret", "Regarde à droite : chaque étape est notée. La croix rouge en annule une", "Accueil > **Fermer et charger**", "Change une donnée de départ, puis Données > **Actualiser tout**"]],
    ["copier", T(`Emplacement|Pièce|Zone|Quantité\nATK-41|Vis M8|A|200\nATC-20|Carter|C|4\nATT-07|Joint||12\nATK-35|Boulon|B|80`)],
    ["h", "Ses super-pouvoirs"],
    ["liste", ["**À partir d'un dossier** : assemble tous les fichiers d'un dossier en un seul tableau", "**Fusionner** : comme une RECHERCHEV, mais sur des milliers de lignes", "**Dépivoter** : transforme des colonnes de mois en lignes propres"]],
    ["astuce", "C'est le même outil que dans Power BI (« Transformer les données »). Ce que tu apprends ici sert des deux côtés."]],
  quiz: [
    { q: "Le grand avantage de Power Query ?", c: ["Il fait des graphiques", "Il refait toutes les étapes en un clic", "Il remplace le TCD"], a: 1, pourquoi: "On nettoie une fois, puis on actualise." },
    { q: "Est-ce qu'il modifie le fichier de départ ?", c: ["Oui", "Non"], a: 1, pourquoi: "Il lit la source et crée un résultat à côté." },
    { q: "Pour assembler 12 fichiers mensuels identiques :", c: ["Copier-coller", "Données > À partir d'un dossier", "12 RECHERCHEV"], a: 1, pourquoi: "Ajoute le 13e fichier dans le dossier, actualise, et c'est fait." }],
  memo: [["Données > À partir d'un tableau", "Ouvrir Power Query"], ["Données > À partir d'un dossier", "Assembler plusieurs fichiers"]] },
{ titre: "Ta première macro VBA", min: 30, excel: 1,
  blocs: [
    ["p", "Une macro fait des actions à ta place. Commence par **vérifier que ton entreprise les autorise**, et travaille sur une copie : une macro ne s'annule pas avec Ctrl + Z."],
    ["pas", ["Fais une copie de ton fichier, enregistrée en **.xlsm**", "**Alt + F11** ouvre l'éditeur, puis Insertion > Module", "Colle le code ci-dessous", "Reviens dans Excel, puis **Alt + F8** > choisis Archiver > Exécuter", "Pour un bouton : Insertion > Formes, clic droit > **Affecter une macro**"]],
    ["code", `Sub Archiver()
    ' Copie les lignes « Fait » dans la feuille Archive
    Dim src As Worksheet, dst As Worksheet
    Dim i As Long, fin As Long

    Set src = Worksheets("Taches")
    Set dst = Worksheets("Archive")

    For i = 2 To src.Cells(src.Rows.Count, "A").End(xlUp).Row
        If src.Cells(i, "C").Value = "Fait" Then
            fin = dst.Cells(dst.Rows.Count, "A").End(xlUp).Row + 1
            src.Rows(i).Copy dst.Rows(fin)
        End If
    Next i

    MsgBox "Archivage terminé"
End Sub`],
    ["p", "Il te faut deux feuilles, [[Taches]] et [[Archive]], avec le statut en colonne C."],
    ["h", "Comment lire ce code"],
    ["liste", ["[[Dim]] : je prépare une boîte (une variable)", "[[Set]] : je donne un nom court à une feuille", "[[For … Next]] : je répète pour chaque ligne", "[[If … Then]] : c'est ton SI", "[[End(xlUp).Row]] : la dernière ligne remplie"]],
    ["astuce", "Développeur > **Enregistrer une macro** : fais les gestes à la main, Excel écrit le code. Parfait pour apprendre."]],
  quiz: [
    { q: "Dans quel format enregistrer un fichier avec macro ?", c: [".xlsx", ".xlsm", ".csv"], a: 1, pourquoi: "En .xlsx, le code est perdu." },
    { q: "[[For i = 2 To 10]] veut dire…", c: ["la ligne 2 et la ligne 10", "de la ligne 2 à la ligne 10, une par une", "210 lignes"], a: 1, pourquoi: "i prend les valeurs 2, 3, 4… jusqu'à 10." },
    { q: "Pourquoi commencer à la ligne 2 ?", c: ["La ligne 1, ce sont les titres", "Par hasard", "Excel compte à partir de 2"], a: 0, pourquoi: "On ne veut pas traiter les titres comme des données." },
    { q: "Avant de lancer une macro, il faut…", c: ["fermer les autres logiciels", "enregistrer une copie", "être en ligne"], a: 1, pourquoi: "Ctrl + Z n'annule pas une macro." }],
  memo: [["Alt + F11", "Ouvrir l'éditeur VBA"], ["Alt + F8", "Lancer une macro"], [".xlsm", "Format pour garder les macros"]] },
{ titre: "Projet : calcul de réappro", min: 30,
  blocs: [
    ["p", "On assemble tout : un petit fichier qui calcule **à partir de quel stock** il faut commander."],
    ["p", "L'idée : pendant que la livraison arrive, on continue de consommer. Le seuil, c'est la **consommation par jour × délai ÷ minutes de travail par jour**, arrondi au-dessus."],
    ["feuille", T(`Pièce|Conso/jour|Contenant|Délai||Type|Délai\nVis|900|L|||L|60\nCarter|12|K|||K|90\nJoint|150|L|||Minutes/jour|450`), "D2:D4", "=RECHERCHEX(C2;$F$2:$F$3;$G$2:$G$3)"],
    ["p", "Les réglages (délais, minutes) sont à part, à droite. Les nombres sont des **exemples** : tu mettras les tiens. Fais les exercices dans l'ordre."]],
  exos: [
    { q: "**Étape 1.** En D2, trouve le seuil : conso × délai ÷ minutes (H2), arrondi au-dessus.", t: T(`Pièce|Conso/jour|Délai|Seuil||||Minutes/jour\nVis|900|60|||||450\nCarter|12|90|||||\nJoint|150|60|||||`), cible: "D2:D4", sol: "=ARRONDI.SUP(B2*C2/$H$2;0)", var: { H2: ["400", "480"] }, indice: "ARRONDI.SUP( B2*C2/$H$2 ; 0 )" },
    { q: "**Étape 2.** Même calcul, mais le seuil doit être d'**au moins 1**, même sans consommation.", t: T(`Pièce|Conso/jour|Délai|Seuil||||Minutes/jour\nVis|900|60|||||450\nCarter|0|90|||||\nJoint|2|60|||||`), cible: "D2:D4", sol: "=MAX(1;ARRONDI.SUP(B2*C2/$H$2;0))", var: { H2: ["400", "480"] }, indice: "MAX(1 ; ton calcul) garde le plus grand des deux." },
    { q: "**Étape 3.** En D2, compare le seuil en place (B) au seuil calculé (C) : [[OK]] s'ils sont égaux, sinon [[De 4 à 8]] avec les vrais nombres.", t: T(`Pièce|En place|Calculé|Contrôle\nVis|4|8|\nCarter|3|3|\nJoint|20|12|`), cible: "D2:D4", sol: `=SI(B2=C2;"OK";"De "&B2&" à "&C2)`, indice: "Le « sinon » : \"De \"&B2&\" à \"&C2" },
    { q: "**Étape 4.** En F2, la liste des lignes **à corriger** (contrôle différent de OK), ou [[Tout est bon]].", t: T(`Pièce|En place|Calculé|Contrôle\nVis|4|8|De 4 à 8\nCarter|3|3|OK\nJoint|20|12|De 20 à 12\nBoulon|2|2|OK`), cible: "F2", sol: `=FILTRE(A2:D5;D2:D5<>"OK";"Tout est bon")`, var: { D2: ["OK", "De 1 à 2"], D4: ["OK", "OK", "De 3 à 4"] }, indice: "FILTRE(tableau ; D2:D5<>\"OK\" ; \"Tout est bon\")" }],
  memo: [["=MAX(1;ARRONDI.SUP(B2*C2/$H$2;0))", "Seuil de commande, au moins 1"], [`=SI(B2=C2;"OK";"De "&B2&" à "&C2)`, "Montrer la correction"]] }],
examen: { quiz: [
    { q: "Pour colorer toute la ligne selon la colonne B, la règle utilise…", c: ["[[B$2]]", "[[$B2]]", "[[$B$2]]"], a: 1, pourquoi: "La colonne est bloquée, la ligne avance." },
    { q: "Un nettoyage à refaire chaque semaine. Le meilleur outil ?", c: ["Power Query", "Copier-coller", "Un graphique"], a: 0, pourquoi: "Tu actualises, c'est tout." },
    { q: "Une macro peut-elle s'annuler avec Ctrl + Z ?", c: ["Oui", "Non"], a: 1, pourquoi: "D'où la copie avant de lancer." },
    { q: "Un collègue doit choisir un statut sans faute de frappe :", c: ["Validation des données", "NBCAR", "Protection"], a: 0, pourquoi: "La liste déroulante est dans Validation des données." }],
  exos: [
    { q: "En D2 : trouve le prix de la pièce (F:G) et multiplie par la quantité. Si la pièce est absente, affiche [[Sans prix]].", t: T(`N°|Pièce|Quantité|Montant||Pièce|Prix\n1|Vis|100|||Joint|3,5\n2|Turbo|1|||Vis|0,2\n3|Joint|6|||Carter|42`), cible: "D2:D4", sol: `=SIERREUR(C2*RECHERCHEV(B2;$F$2:$G$4;2;FAUX);"Sans prix")`, var: { B2: ["Carter", "Écran"], B4: ["Vis", "Carter"] } },
    { q: "En G2 : total des montants de la zone C entre le 05/01/2027 et le 07/01/2027 (compris). Les dates sont en F2 et F3.", t: plus(VENTES, { F1: "Dates", G1: "Total", F2: "05/01/2027", F3: "07/01/2027" }), cible: "G2", sol: `=SOMME.SI.ENS(E2:E7;C2:C7;"C";A2:A7;">="&F2;A2:A7;"<="&F3)`, fixe: "*", var: { F2: ["04/01/2027", "06/01/2027"], C2: ["C"], C7: ["C"], F3: ["08/01/2027", "05/01/2027"] } },
    { q: "En D2 : [[Rupture]] si stock 0 ; [[Retard]] si le stock est sous le mini **et** la livraison (C) avant aujourd'hui ; sinon [[OK]]. Le mini est en F2.", t: T(`Pièce|Stock|Livraison|État||Mini\nVis|0|04/01/2025|||20\nJoint|5|04/01/2025||| \nCarter|5|01/01/2090|||\nBoulon|80|04/01/2025|||`), cible: "D2:D5", sol: `=SI(B2=0;"Rupture";SI(ET(B2<$F$2;C2<AUJOURDHUI());"Retard";"OK"))`, var: { F2: ["5", "100"], B2: ["0", "3"] } },
    { q: "En G2 : les produits différents de la zone A, triés de A à Z.", t: T(VENTES), cible: "G2", sol: `=TRIER(UNIQUE(FILTRE(B2:B7;C2:C7="A")))` }] } });
}
