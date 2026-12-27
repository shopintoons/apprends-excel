/* Modules 1 à 3. Un bloc : ["p"|"h"|"liste"|"astuce"|"pas"|"feuille", contenu…]. [[ ]] = formule. */
window.COURS = [];
{
const T = Excel.table;
const STOCK = `Référence|Pièce|Zone|Stock|Mini|Prix
V-101|Vis M8|A|40|50|0,2
V-102|Écrou M8|A|120|50|0,1
B-201|Boulon M10|B|0|30|0,5
C-301|Carter|C|6|6|42
C-302|Joint|C|15|20|3,5
B-202|Rondelle|B|300|100|0,05`;
const MVT = `Date|Pièce|Zone|Type|Quantité
04/01/2027|Vis M8|A|Entrée|200
04/01/2027|Carter|C|Sortie|4
05/01/2027|Vis M8|A|Sortie|60
05/01/2027|Joint|C|Sortie|12
06/01/2027|Boulon M10|B|Entrée|80
06/01/2027|Vis M8|A|Sortie|45
07/01/2027|Joint|C|Entrée|50
07/01/2027|Boulon M10|B|Sortie|25`;
const plus = (t, o) => { const x = T(t); for (const k in o) { const [c, l] = Excel.adr(k); Excel.pose(x, c, l, o[k]); } return x; };

COURS.push({ titre: "Les bases solides", but: "Calculer, recopier, bloquer une cellule", lecons: [
{ titre: "Calculer avec des cellules", min: 15,
  blocs: [
    ["p", "Une formule commence toujours par [[=]]. Ensuite, on ne tape pas les nombres : on donne **l'adresse** de la cellule, comme [[B2]]. Si le nombre change, le résultat change tout seul."],
    ["feuille", T(`Pièce|Quantité|Prix|Total\nVis|10|0,2|\nCarter|3|42|`), "D2:D3", "=B2*C2"],
    ["p", "Change la formule de D2 et regarde. D3 est **recopiée** : Excel décale l'adresse tout seul, [[B2]] devient [[B3]]."],
    ["liste", ["[[+]] ajouter, [[-]] enlever", "[[*]] multiplier, [[/]] diviser", "[[( )]] pour calculer cette partie en premier"]],
    ["astuce", "Pour recopier vers le bas dans Excel : double-clique sur le petit carré en bas à droite de la cellule."]],
  exos: [
    { q: "En D2, calcule ce qu'il **reste** : stock moins sorties.", t: T(`Pièce|Stock|Sorties|Reste\nVis|120|35|\nÉcrou|80|80|\nJoint|45|12|`), cible: "D2:D4", sol: "=B2-C2", indice: "Le stock est en B2, les sorties en C2." },
    { q: "En D2, calcule le nombre de **palettes** : quantité divisée par pièces par palette.", t: T(`Pièce|Quantité|Par palette|Palettes\nVis|2000|500|\nCarter|60|12|\nJoint|900|300|`), cible: "D2:D4", sol: "=B2/C2", indice: "Diviser, c'est le signe /." },
    { q: "En E2, calcule le total : (stock + arrivage) multiplié par le prix.", t: T(`Pièce|Stock|Arrivage|Prix|Valeur\nVis|100|50|0,2|\nCarter|4|6|42|\nJoint|10|20|3,5|`), cible: "E2:E4", sol: "=(B2+C2)*D2", indice: "Sans parenthèses, Excel fait la multiplication en premier." }],
  memo: [["=B2*C2", "Calcul avec des cellules"], ["=(B2+C2)*D2", "Les parenthèses d'abord"]] },
{ titre: "Bloquer une cellule avec $", min: 15,
  blocs: [
    ["p", "Quand tu recopies, Excel décale tout. Parfois, une cellule ne doit **pas bouger** : une TVA, un taux, un total. On la bloque avec [[$]]."],
    ["feuille", T(`Pièce|Prix|Avec hausse||Hausse\nVis|10||  |5%\nÉcrou|20|||\nJoint|40|||`), "C2:C4", "=B2*(1+$E$2)"],
    ["p", "Enlève les [[$]] : les lignes du dessous cherchent la hausse en E3 et E4, qui sont vides. Le calcul devient faux."],
    ["liste", ["[[$E$2]] : rien ne bouge", "[[E$2]] : la ligne 2 est bloquée", "[[$E2]] : la colonne E est bloquée"]],
    ["astuce", "Dans Excel, clique sur l'adresse dans la formule et appuie sur **F4** : les $ se mettent tout seuls (parfois Fn + F4 sur un portable)."]],
  exos: [
    { q: "En C2, calcule le prix en dirhams. Le taux est en F2. La formule est recopiée vers le bas.", t: T(`Article|Euros|Dirhams|||Taux\nThé|5||||10,8\nTapis|80||||\nLampe|25||||`).map((r, i) => i ? r : ["Article", "Euros", "Dirhams", "", "", "Taux"]), cible: "C2:C4", sol: "=B2*$F$2", var: { F2: ["10,5", "11"] }, indice: "Le taux ne doit pas bouger : $F$2." },
    { q: "En C2, calcule la **part** de chaque zone : sa quantité divisée par le total (B5).", t: T(`Zone|Quantité|Part\nA|50|\nB|30|\nC|20|\nTotal|=SOMME(B2:B4)|`), cible: "C2:C4", sol: "=B2/$B$5", fmt: "%", indice: "Chaque ligne se divise par la même cellule : B5." },
    { q: "Une seule formule pour tout le tableau : en B2, multiplie la quantité (colonne A) par le prix (ligne 1). Elle est recopiée à droite **et** en bas.", t: T(`Quantité|2|5|10\n1|||\n3|||\n8|||`), cible: "B2:D4", sol: "=$A2*B$1", fixe: "*", var: { A2: ["4", "7"], C1: ["6", "9"] }, indice: "Bloque la colonne A ($A2) et la ligne 1 (B$1)." }],
  memo: [["=B2*$F$2", "F2 ne bouge pas quand on recopie (touche F4)"], ["=$A2*B$1", "Colonne A bloquée, ligne 1 bloquée"]] },
{ titre: "Additionner, compter, moyenne", min: 15,
  blocs: [
    ["p", "Une **plage**, c'est un groupe de cellules : [[B2:B7]] veut dire « de B2 à B7 »."],
    ["feuille", plus(STOCK, { H1: "Résultat" }), "H2", "=SOMME(D2:D7)"],
    ["p", "Essaie à la place : [[=MOYENNE(D2:D7)]], [[=MAX(D2:D7)]], [[=MIN(D2:D7)]]."],
    ["liste", ["[[NB]] compte les cellules avec un **nombre**", "[[NBVAL]] compte les cellules **pas vides** (texte ou nombre)", "[[NB.VIDE]] compte les cellules vides"]],
    ["astuce", "Dans Excel, **Alt + =** écrit la somme tout seul."]],
  exos: [
    { q: "En H2, calcule le prix **moyen** des pièces (colonne F).", t: plus(STOCK, { H1: "Prix moyen" }), cible: "H2", sol: "=MOYENNE(F2:F7)", indice: "La fonction s'appelle MOYENNE.", fixe: "ABCDE", var: { F2: ["1", "3"] } },
    { q: "En D2, compte combien de personnes ont **répondu** (la colonne B n'est pas vide).", t: T(`Nom|Réponse||Réponses\nAnna|oui||\nKarim|||\nLéo|non||\nSara|||\nPaul|oui||`), cible: "D2", sol: "=NBVAL(B2:B6)", var: { B3: ["non", "", "oui"], B5: ["oui", "non", ""] }, indice: "Ce sont des textes : NB ne marche pas, prends NBVAL." },
    { q: "En D2, calcule l'**écart** entre la plus grande et la plus petite quantité.", t: T(`Jour|Pièces||Écart\nLundi|320||\nMardi|410||\nMercredi|275||\nJeudi|390||`), cible: "D2", sol: "=MAX(B2:B5)-MIN(B2:B5)", var: { B2: ["500", "100"] }, indice: "Le plus grand moins le plus petit : deux fonctions dans la même formule." }],
  memo: [["=SOMME(B2:B9)", "Additionner"], ["=MOYENNE(B2:B9)", "Moyenne"], ["=NB(B2:B9)", "Compter les nombres"], ["=NBVAL(B2:B9)", "Compter les cellules pas vides"]] },
{ titre: "Arrondir et pourcentages", min: 15,
  blocs: [
    ["p", "On ne livre pas 3,2 palettes : on en prend 4. Pour ça, Excel sait **arrondir**."],
    ["feuille", T(`Quantité|Par palette|Palettes\n1600|500|\n900|300|\n50|400|`), "C2:C4", "=ARRONDI.SUP(A2/B2;0)"],
    ["liste", ["[[ARRONDI]] : au plus proche", "[[ARRONDI.SUP]] : toujours au-dessus", "[[ARRONDI.INF]] : toujours en dessous"]],
    ["p", "Le dernier chiffre dit combien de décimales garder : [[0]] pour un nombre entier, [[2]] pour des centimes."],
    ["p", "**Évolution en %** : (nouveau - ancien) / ancien."],
    ["astuce", "Changer l'affichage (moins de décimales) ne change pas le vrai nombre. ARRONDI, si."]],
  exos: [
    { q: "En C2, calcule le nombre de cartons **complets à commander** (toujours au-dessus, sans décimale).", t: T(`Besoin|Par carton|Cartons\n130|50|\n100|25|\n7|12|`), cible: "C2:C4", sol: "=ARRONDI.SUP(A2/B2;0)", indice: "Divise d'abord, puis ARRONDI.SUP( … ;0)." },
    { q: "En C2, calcule l'évolution entre l'ancien et le nouveau prix.", t: T(`Ancien|Nouveau|Évolution\n100|120|\n80|60|\n50|52|`), cible: "C2:C4", sol: "=(B2-A2)/A2", fmt: "%", indice: "Pense aux parenthèses : (nouveau - ancien) / ancien." },
    { q: "En C2, calcule le prix après remise, arrondi à **2 décimales**.", t: T(`Prix|Remise|Prix final\n19,99|15%|\n7,45|10%|\n120|33%|`), cible: "C2:C4", sol: "=ARRONDI(A2*(1-B2);2)", must: ["ARRONDI"], indice: "Prix après remise : A2*(1-B2). Mets-le dans ARRONDI( … ;2)." }],
  memo: [["=ARRONDI(A2;2)", "Arrondir à 2 décimales"], ["=ARRONDI.SUP(A2/B2;0)", "Nombre de cartons à prendre"], ["=(B2-A2)/A2", "Évolution en %"]] },
{ titre: "Travailler vite : tableaux et raccourcis", min: 20, excel: 1,
  blocs: [
    ["p", "Cette leçon se fait **dans ton Excel**. C'est ce qui fait gagner le plus de temps au quotidien."],
    ["h", "Transformer une liste en vrai tableau"],
    ["pas", ["Copie le tableau ci-dessous et colle-le dans Excel", "Clique dedans, puis **Ctrl + L** (ou Accueil > Mettre sous forme de tableau)", "Coche « Mon tableau comporte des en-têtes », puis OK", "Écris une nouvelle ligne juste en dessous : le tableau s'agrandit tout seul", "En G1 écris Valeur, en G2 fais [[=]] puis clique sur le stock, [[*]], clique sur le prix, et Entrée : toute la colonne se remplit"]],
    ["copier", T(STOCK)],
    ["p", "Dans un vrai tableau, la formule s'écrit avec le nom des colonnes : [[=[@Stock]*[@Prix]]]. Plus besoin de recopier, et tes sommes prennent les nouvelles lignes."],
    ["h", "Les raccourcis à connaître"],
    ["liste", ["**Ctrl + flèche** : aller au bout des données", "**Ctrl + Maj + flèche** : sélectionner jusqu'au bout", "**Ctrl + Maj + L** : mettre ou enlever les filtres", "**Ctrl + ;** : la date du jour", "**F2** : modifier la cellule", "**Ctrl + Z** : annuler"]]],
  quiz: [
    { q: "Pourquoi faire un vrai tableau (Ctrl + L) ?", c: ["Juste pour les couleurs", "Il s'agrandit tout seul, et les formules suivent", "Pour protéger le fichier"], a: 1, pourquoi: "Les formules, les TCD et les graphiques reliés au tableau prennent les nouvelles lignes." },
    { q: "Quel raccourci pour les filtres ?", c: ["Ctrl + Maj + L", "Ctrl + F", "Alt + ="], a: 0, pourquoi: "Ctrl + F sert à rechercher, Alt + = à faire une somme." },
    { q: "Tu veux aller à la dernière ligne d'une longue liste :", c: ["Descendre avec la souris", "Ctrl + flèche du bas", "F4"], a: 1, pourquoi: "Ça s'arrête à la dernière cellule remplie, ou juste avant un trou." }],
  memo: [["Ctrl + L", "Créer un vrai tableau"], ["Ctrl + Maj + L", "Mettre les filtres"], ["Ctrl + flèche", "Aller au bout des données"], ["Alt + =", "Somme automatique"]] }],
examen: { quiz: [
    { q: "Dans [[=B2*$F$2]], que se passe-t-il si on recopie vers le bas ?", c: ["B2 et F2 bougent", "Seul B2 bouge", "Rien ne bouge"], a: 1, pourquoi: "Les $ bloquent F2." },
    { q: "[[NB]] compte…", c: ["les cellules avec un nombre", "toutes les cellules", "les textes"], a: 0, pourquoi: "Pour compter aussi les textes : NBVAL." },
    { q: "Combien fait [[=ARRONDI.SUP(2,1;0)]] ?", c: ["2", "2,1", "3"], a: 2, pourquoi: "Toujours au-dessus." },
    { q: "Quelle touche ajoute les $ ?", c: ["F2", "F4", "F9"], a: 1, pourquoi: "F2 sert à modifier la cellule." }],
  exos: [
    { q: "En E2, calcule la valeur du stock : stock × prix, avec une hausse (H2) à appliquer à toutes les lignes.", t: T(`Pièce|Zone|Stock|Prix|Valeur|||Hausse\nVis|A|100|0,2||||10%\nCarter|C|6|42||||\nJoint|C|20|3,5||||`), cible: "E2:E4", sol: "=C2*D2*(1+$H$2)", var: { H2: ["5%", "20%"] } },
    { q: "En D2, calcule la moyenne des quantités, arrondie à 1 décimale.", t: T(`Jour|Pièces||Moyenne\nLundi|321||\nMardi|410||\nMercredi|275||`), cible: "D2", sol: "=ARRONDI(MOYENNE(B2:B4);1)", var: { B2: ["100", "77"] } },
    { q: "En C2, calcule la part de chaque ligne dans le total de la colonne B (il n'y a pas de cellule total).", t: T(`Zone|Quantité|Part\nA|50|\nB|30|\nC|20|`), cible: "C2:C4", sol: "=B2/SOMME($B$2:$B$4)", fmt: "%" }] } });

COURS.push({ titre: "Décider avec SI", but: "SI, ET, OU, sommes et comptages avec conditions", lecons: [
{ titre: "SI : deux réponses", min: 15,
  blocs: [
    ["p", "[[SI]] pose une question. Si la réponse est oui, Excel affiche la première chose. Sinon, la deuxième."],
    ["p", "[[=SI(question ; si oui ; si non)]]"],
    ["feuille", plus(STOCK, { G1: "Action" }), "G2:G7", `=SI(D2<=E2;"À commander";"OK")`],
    ["liste", ["[[<]] plus petit, [[>]] plus grand", "[[<=]] plus petit ou égal, [[>=]] plus grand ou égal", "[[=]] égal, [[<>]] différent"]],
    ["astuce", "Le [[=]] se met toujours en dernier : [[<=]]. Et un texte est toujours entre guillemets."]],
  exos: [
    { q: "En D2 : si le réalisé (C) atteint **au moins** l'objectif (B), affiche [[Atteint]], sinon [[Raté]].", t: T(`Équipe|Objectif|Réalisé|Résultat\nMatin|100|100|\nMidi|120|95|\nNuit|80|110|`), cible: "D2:D4", sol: `=SI(C2>=B2;"Atteint";"Raté")`, fixe: "*", var: { C2: ["99", "100", "101"], C3: ["120", "130"] }, indice: "Au moins = plus grand ou égal : >=." },
    { q: "En C2 : si le statut n'est **pas** [[Fermé]], affiche [[À traiter]]. Sinon, n'affiche rien (deux guillemets vides).", t: T(`Demande|Statut|Action\n101|Ouvert|\n102|Fermé|\n103|En cours|`), cible: "C2:C4", sol: `=SI(B2<>"Fermé";"À traiter";"")`, var: { B2: ["Fermé", "Ouvert"] }, indice: "Différent s'écrit <>. Rien s'écrit \"\"." },
    { q: "En D2 : calcule la quantité à commander. Si le stock est sous le mini, c'est mini moins stock. Sinon 0.", t: T(`Pièce|Stock|Mini|À commander\nVis|40|50|\nÉcrou|120|50|\nJoint|0|20|`), cible: "D2:D4", sol: "=SI(B2<C2;C2-B2;0)", indice: "Le « si oui » peut être un calcul : C2-B2." }],
  memo: [[`=SI(B2<=C2;"À commander";"OK")`, "Deux réponses"], [`=SI(B2="";"";B2*2)`, "Ne rien afficher si c'est vide"]] },
{ titre: "Plusieurs réponses", min: 20,
  blocs: [
    ["p", "Pour trois réponses, on met un deuxième [[SI]] à la place du « sinon »."],
    ["feuille", plus(STOCK, { G1: "Action" }), "G2:G7", `=SI(D2=0;"Rupture";SI(D2<=E2;"À commander";"OK"))`],
    ["p", "Excel lit de gauche à droite et **s'arrête à la première réponse vraie**. Commence donc par le cas le plus grave."],
    ["p", "Avec Excel récent, c'est plus lisible avec [[SI.CONDITIONS]] : une condition, une réponse, une condition, une réponse… Le [[VRAI]] à la fin veut dire « dans tous les autres cas »."],
    ["feuille", plus(STOCK, { G1: "Action" }), "G2:G7", `=SI.CONDITIONS(D2=0;"Rupture";D2<=E2;"À commander";VRAI;"OK")`]],
  exos: [
    { q: "En C2 : 0 → [[Rupture]], inférieur ou égal à 10 → [[À commander]], sinon [[OK]].", t: T(`Pièce|Stock|Action\nVis|0|\nÉcrou|8|\nJoint|15|\nCarter|10|`), cible: "C2:C5", sol: `=SI(B2=0;"Rupture";SI(B2<=10;"À commander";"OK"))`, var: { B2: ["0", "10", "11"] }, indice: "=SI(B2=0;\"Rupture\";SI( … ))" },
    { q: "En B2 : note de 16 et plus → [[Très bien]], de 12 et plus → [[Bien]], de 10 et plus → [[Passable]], sinon [[À revoir]].", t: T(`Note|Mention\n17|\n12|\n10|\n6|\n16|`), cible: "B2:B6", sol: `=SI(A2>=16;"Très bien";SI(A2>=12;"Bien";SI(A2>=10;"Passable";"À revoir")))`, var: { A2: ["15", "9", "11"] }, indice: "Commence par la plus haute note." },
    { q: "En D2, le transport : gratuit (0) si le total dépasse 100 ; 5 s'il dépasse 50 ; sinon 9.", t: T(`Commande|Client|Total|Transport\n1|Ali|120|\n2|Zoé|75|\n3|Marc|50|\n4|Lina|100|`), cible: "D2:D5", sol: "=SI(C2>100;0;SI(C2>50;5;9))", fixe: "*", var: { C2: ["100", "50", "51", "101"] }, indice: "Les nombres ne prennent pas de guillemets." }],
  memo: [[`=SI(B2=0;"Rupture";SI(B2<=C2;"À commander";"OK"))`, "Trois réponses"], [`=SI.CONDITIONS(B2=0;"Rupture";B2<=C2;"À commander";VRAI;"OK")`, "Pareil, plus lisible"]] },
{ titre: "ET, OU : plusieurs conditions", min: 15,
  blocs: [
    ["p", "[[ET]] : **toutes** les conditions doivent être vraies. [[OU]] : **une seule** suffit."],
    ["feuille", plus(STOCK, { G1: "Urgent" }), "G2:G7", `=SI(ET(C2="C";D2<=E2);"Urgent";"")`],
    ["p", "Remplace [[ET]] par [[OU]] et regarde la différence."],
    ["astuce", "Pour « entre 10 et 20 », il faut deux conditions : [[ET(B2>=10;B2<=20)]]. Écrire 10<=B2<=20 ne marche pas dans Excel."]],
  exos: [
    { q: "En D2 : affiche [[Prime]] si l'ancienneté est d'au moins 2 ans **et** les absences à 0. Sinon rien.", t: T(`Nom|Années|Absences|Prime\nAnna|5|0|\nKarim|1|0|\nLéo|2|0|\nSara|8|3|`), cible: "D2:D5", sol: `=SI(ET(B2>=2;C2=0);"Prime";"")`, var: { B2: ["2", "1", "9"], C2: ["0", "1"] }, indice: "SI(ET(condition1;condition2);\"Prime\";\"\")" },
    { q: "En C2 : affiche [[Week-end]] si le jour est samedi **ou** dimanche, sinon [[Travail]].", t: T(`Date|Jour|Type\n1|samedi|\n2|lundi|\n3|dimanche|`), cible: "C2:C4", sol: `=SI(OU(B2="samedi";B2="dimanche");"Week-end";"Travail")`, var: { B2: ["dimanche", "mardi"] }, indice: "Répète B2= à chaque fois." },
    { q: "En C2 : affiche [[Conforme]] si la mesure est **entre** 9,5 et 10,5 (compris), sinon [[Rebut]].", t: T(`Pièce|Mesure|Contrôle\n1|10,2|\n2|9,5|\n3|10,6|\n4|9,1|`), cible: "C2:C5", sol: `=SI(ET(B2>=9,5;B2<=10,5);"Conforme";"Rebut")`, var: { B2: ["10,5", "10,6", "9,4"] }, indice: "Deux conditions dans ET : une pour 9,5, une pour 10,5." }],
  memo: [[`=SI(ET(B2>=2;C2=0);"Prime";"")`, "Toutes les conditions vraies"], [`=SI(OU(B2="samedi";B2="dimanche");"Week-end";"Travail")`, "Une seule suffit"]] },
{ titre: "Additionner et compter avec conditions", min: 20,
  blocs: [
    ["p", "[[SOMME.SI.ENS]] additionne seulement les lignes que tu veux. C'est l'une des formules **les plus utiles au travail**."],
    ["p", "[[=SOMME.SI.ENS(quoi additionner ; où chercher ; critère ; …)]]"],
    ["feuille", plus(MVT, { G1: "Sorties de Vis M8" }), "G2", `=SOMME.SI.ENS(E2:E9;B2:B9;"Vis M8";D2:D9;"Sortie")`],
    ["p", "[[NB.SI.ENS]] compte les lignes au lieu de les additionner : pas de première plage."],
    ["liste", ["Un critère avec un signe est entre guillemets : [[\">50\"]]", "Avec une cellule, on colle avec & : [[\">\"&G2]]", "Une date : [[\">=\"&G2]] avec la date en G2"]],
    ["astuce", "Toutes les plages doivent avoir la même taille : E2:E9 et B2:B9, pas B2:B8."]],
  exos: [
    { q: "En H2 : additionne les **Entrées** de la zone écrite en G2.", t: plus(MVT, { G1: "Zone", H1: "Entrées", G2: "C" }), cible: "H2", sol: `=SOMME.SI.ENS(E2:E9;C2:C9;G2;D2:D9;"Entrée")`, var: { G2: ["A", "B", "C"] }, indice: "On additionne E2:E9. Critère 1 : C2:C9 avec G2. Critère 2 : D2:D9 avec \"Entrée\"." },
    { q: "En G2 : compte les mouvements de type **Sortie** avec une quantité **supérieure à 20**.", t: plus(MVT, { G1: "Grosses sorties" }), cible: "G2", sol: `=NB.SI.ENS(D2:D9;"Sortie";E2:E9;">20")`, var: { E2: ["20", "21"], E3: ["20", "300"] }, indice: "Le critère \">20\" est entre guillemets." },
    { q: "En H2 : pour chaque pièce de la colonne G, total des sorties. La formule est recopiée vers le bas : bloque les plages !", t: plus(MVT, { G1: "Pièce", H1: "Sorties", G2: "Vis M8", G3: "Joint", G4: "Carter" }), cible: "H2:H4", sol: `=SOMME.SI.ENS($E$2:$E$9;$B$2:$B$9;G2;$D$2:$D$9;"Sortie")`, var: { G2: ["Boulon M10", "Joint"], E7: ["999"], E9: ["500"], E2: ["70"] }, indice: "Les plages avec des $, mais G2 sans $." }],
  memo: [[`=SOMME.SI.ENS(E2:E9;B2:B9;"Vis";D2:D9;"Sortie")`, "Additionner avec conditions"], [`=NB.SI.ENS(D2:D9;"Sortie";E2:E9;">20")`, "Compter avec conditions"], [`">="&G2`, "Critère avec une cellule"]] },
{ titre: "Doublons et jokers", min: 15,
  blocs: [
    ["p", "[[NB.SI]] compte combien de fois une valeur apparaît. Si c'est plus d'une fois, c'est un **doublon**."],
    ["feuille", T(`Référence|Doublon ?\nV-101|\nB-201|\nV-101|\nC-301|`), "B2:B5", `=SI(NB.SI($A$2:$A$5;A2)>1;"Doublon";"")`],
    ["p", "Les **jokers** cherchent un morceau de texte :"],
    ["liste", ["[[\"V*\"]] commence par V", "[[\"*M8\"]] finit par M8", "[[\"*vis*\"]] contient vis"]],
    ["astuce", "Pour enlever les doublons d'un coup : onglet Données > Supprimer les doublons. Fais une copie avant."]],
  exos: [
    { q: "En B2 : affiche [[Doublon]] si la référence apparaît plusieurs fois, sinon [[Unique]].", t: T(`Référence|Contrôle\nK-10|\nK-20|\nK-10|\nK-30|\nK-20|`), cible: "B2:B6", sol: `=SI(NB.SI($A$2:$A$6;A2)>1;"Doublon";"Unique")`, var: { A2: ["K-30", "K-99"] }, indice: "NB.SI(la plage bloquée ; A2) plus grand que 1." },
    { q: "En D2 : compte les références qui **commencent par** ATK.", t: T(`Emplacement|Pièce||Nombre\nATK41|Vis||\nATC20|Joint||\nATK35|Carter||\nB2KH|Écrou||\nATT1|Vis||`), cible: "D2", sol: `=NB.SI(A2:A6;"ATK*")`, var: { A2: ["ATK01", "ATC22"], A5: ["ATK07", "BATK"] }, indice: "Le joker * veut dire « n'importe quelle suite »." },
    { q: "En D2 : additionne les quantités des pièces qui **contiennent** le mot [[vis]].", t: T(`Pièce|Quantité||Total\nVis M8|100||\nÉcrou|50||\nGrande vis|30||\nJoint|20||`), cible: "D2", sol: `=SOMME.SI.ENS(B2:B5;A2:A5;"*vis*")`, var: { B2: ["10", "11"], B3: ["1", "2"] }, indice: "Le critère : \"*vis*\"." }],
  memo: [[`=SI(NB.SI($A$2:$A$9;A2)>1;"Doublon";"")`, "Repérer les doublons"], [`=NB.SI(A2:A9;"ATK*")`, "Commence par ATK"]] }],
examen: { quiz: [
    { q: "Comment écrit-on « différent de » ?", c: ["[[!=]]", "[[<>]]", "[[=/]]"], a: 1, pourquoi: "Plus petit collé à plus grand." },
    { q: "[[ET]] est vrai quand…", c: ["toutes les conditions sont vraies", "une seule est vraie", "aucune n'est vraie"], a: 0, pourquoi: "Pour une seule, c'est OU." },
    { q: "Dans [[SOMME.SI.ENS]], qu'est-ce qui vient en premier ?", c: ["Le critère", "La plage à additionner", "La plage où chercher"], a: 1, pourquoi: "Puis les paires plage ; critère." },
    { q: "Le critère « plus de la valeur en G2 » s'écrit…", c: ["[[\">G2\"]]", "[[>G2]]", "[[\">\"&G2]]"], a: 2, pourquoi: "Avec \">G2\", Excel cherche le texte G2." }],
  exos: [
    { q: "En D2 : stock 0 → [[Rupture]] ; sous le mini **ou égal** → [[À commander]] ; sinon [[OK]].", t: T(`Pièce|Stock|Mini|Action\nVis|40|50|\nÉcrou|0|50|\nJoint|20|20|\nCarter|9|5|`), cible: "D2:D5", sol: `=SI(B2=0;"Rupture";SI(B2<=C2;"À commander";"OK"))`, fixe: "*", var: { B2: ["0", "50", "51"] } },
    { q: "En G2 : total des **Sorties** à partir du 06/01/2027 (date en F2, comprise).", t: plus(MVT, { F1: "Depuis", G1: "Sorties", F2: "06/01/2027" }), cible: "G2", sol: `=SOMME.SI.ENS(E2:E9;D2:D9;"Sortie";A2:A9;">="&F2)`, var: { F2: ["05/01/2027", "07/01/2027"] } },
    { q: "En D2 : affiche [[Alerte]] si la zone est A **et** que le poids dépasse 12, sinon rien.", t: T(`Pièce|Zone|Poids|Contrôle\nVis|A|2|\nMoteur|A|85|\nCarter|B|15|\nBoîte|A|12|`), cible: "D2:D5", sol: `=SI(ET(B2="A";C2>12);"Alerte";"")`, var: { C2: ["12", "13"], B2: ["A", "B"] } }] } });

const PRIX = `Référence|Pièce|Fournisseur|Prix
V-101|Vis M8|Bossard|0,2
C-301|Carter|Fonderie Ain|42
J-401|Joint|Hutch|3,5
B-201|Boulon M10|Bossard|0,5
R-501|Rondelle|Bossard|0,05`;
COURS.push({ titre: "Chercher une info", but: "RECHERCHEV, RECHERCHEX, INDEX et EQUIV", lecons: [
{ titre: "RECHERCHEV et ses pièges", min: 15,
  blocs: [
    ["p", "Tu la connais déjà, alors on va droit aux **pièges**. [[=RECHERCHEV(quoi ; tableau ; n° de colonne ; FAUX)]]"],
    ["feuille", plus(PRIX, { F1: "Référence", G1: "Prix", F2: "C-301" }), "G2", "=RECHERCHEV(F2;$A$2:$D$6;4;FAUX)"],
    ["liste", ["**Oublier FAUX** : Excel prend une valeur « proche ». Le résultat est faux sans prévenir.", "**Oublier les $** : le tableau glisse quand on recopie.", "Elle cherche seulement dans la **première colonne**, et renvoie vers la droite.", "Si on ajoute une colonne au milieu, le numéro 4 n'est plus le bon."]],
    ["astuce", "Un [[#N/A]] alors que la référence existe ? Souvent, c'est un espace en trop, ou un nombre écrit comme du texte."]],
  exos: [
    { q: "En G2 : trouve le **fournisseur** de chaque référence. Formule recopiée vers le bas.", t: plus(PRIX, { F1: "Référence", G1: "Fournisseur", F2: "J-401", F3: "V-101", F4: "C-301" }), cible: "G2:G4", sol: "=RECHERCHEV(F2;$A$2:$D$6;3;FAUX)", var: { F2: ["C-301", "B-201"], F4: ["J-401", "R-501"] }, must: ["RECHERCHEV"], indice: "Le fournisseur est la 3e colonne. Bloque le tableau avec des $." },
    { q: "En D2 : calcule le montant : quantité × prix trouvé dans la liste (F à G).", t: T(`Commande|Pièce|Quantité|Montant||Pièce|Prix\n1|Joint|10|||Vis|0,2\n2|Vis|500|||Carter|42\n3|Carter|2|||Joint|3,5`), cible: "D2:D4", sol: "=C2*RECHERCHEV(B2;$F$2:$G$4;2;FAUX)", indice: "C2* puis ta RECHERCHEV." },
    { q: "Ici, on **veut** la valeur proche : en B2, trouve la remise selon le montant (paliers en D:E, triés). À partir de 100 → 5 %, de 500 → 10 %, de 1000 → 15 %.", t: T(`Montant|Remise||Palier|Remise\n120|||0|0%\n650|||100|5%\n40|||500|10%\n1000|||1000|15%`), cible: "B2:B5", sol: "=RECHERCHEV(A2;$D$2:$E$5;2;VRAI)", fixe: "DE", fmt: "%", var: { A2: ["99", "100", "4000"] }, indice: "C'est le seul cas où on met VRAI à la fin." }],
  memo: [["=RECHERCHEV(F2;$A$2:$D$6;4;FAUX)", "Toujours $ et FAUX"], ["=RECHERCHEV(A2;$D$2:$E$5;2;VRAI)", "Par paliers (liste triée)"]] },
{ titre: "RECHERCHEX, la remplaçante", min: 15,
  blocs: [
    ["p", "[[RECHERCHEX]] fait mieux que RECHERCHEV : plus de numéro de colonne, elle cherche **dans les deux sens**, et tu choisis quoi afficher si rien n'est trouvé."],
    ["p", "[[=RECHERCHEX(quoi ; où chercher ; quoi renvoyer ; si absent)]]"],
    ["feuille", plus(PRIX, { F1: "Pièce", G1: "Référence", F2: "Joint" }), "G2", `=RECHERCHEX(F2;$B$2:$B$6;$A$2:$A$6;"Inconnue")`],
    ["p", "Ici on cherche dans B et on renvoie A, **à gauche** : RECHERCHEV ne sait pas faire ça."],
    ["astuce", "Elle existe dans Excel 2021, 2024 et Microsoft 365. Si un collègue a une version plus ancienne, il verra [[#NOM?]] : utilise INDEX + EQUIV (leçon suivante)."]],
  exos: [
    { q: "En G2 : trouve le prix. Si la référence n'existe pas, affiche [[Inconnue]].", t: plus(PRIX, { F1: "Référence", G1: "Prix", F2: "R-501", F3: "Z-999", F4: "V-101" }), cible: "G2:G4", sol: `=RECHERCHEX(F2;$A$2:$A$6;$D$2:$D$6;"Inconnue")`, var: { F2: ["X-1", "C-301"], F4: ["B-201", "J-401"] }, must: ["RECHERCHEX"], indice: "Le 4e élément de RECHERCHEX, c'est le texte si absent." },
    { q: "En E2 : trouve le **matricule** de la personne en D2 (il est à gauche du nom).", t: T(`Matricule|Nom||Qui|Matricule\n1204|Anna||Léo|\n1377|Karim|||\n1518|Léo|||`), cible: "E2", sol: "=RECHERCHEX(D2;B2:B4;A2:A4)", var: { D2: ["Anna", "Karim"] }, must: ["RECHERCHEX"], indice: "On cherche dans B, on renvoie A." },
    { q: "En G2 : renvoie d'un coup la pièce, le fournisseur **et** le prix (3 cellules) de la référence en F2.", t: plus(PRIX, { F1: "Référence", G1: "Pièce", H1: "Fournisseur", I1: "Prix", F2: "B-201" }), cible: "G2", sol: "=RECHERCHEX(F2;A2:A6;B2:D6)", var: { F2: ["V-101", "R-501"] }, must: ["RECHERCHEX"], indice: "La plage à renvoyer peut avoir plusieurs colonnes : B2:D6." }],
  memo: [[`=RECHERCHEX(F2;$A$2:$A$6;$D$2:$D$6;"Inconnue")`, "Chercher, avec un texte si absent"], ["=RECHERCHEX(F2;A2:A6;B2:D6)", "Renvoyer plusieurs colonnes"]] },
{ titre: "INDEX + EQUIV", min: 20,
  blocs: [
    ["p", "C'est le duo des pros, et il marche dans **toutes les versions** d'Excel."],
    ["liste", ["[[EQUIV]] dit **à quelle position** se trouve une valeur", "[[INDEX]] donne la valeur **à cette position**"]],
    ["feuille", plus(PRIX, { F1: "Pièce", G1: "Position", F2: "Joint" }), "G2", "=EQUIV(F2;B2:B6;0)"],
    ["p", "Joint est le 3e de la liste. On met cette position dans INDEX :"],
    ["feuille", plus(PRIX, { F1: "Pièce", G1: "Référence", F2: "Joint" }), "G2", "=INDEX($A$2:$A$6;EQUIV(F2;$B$2:$B$6;0))"],
    ["astuce", "Le [[0]] à la fin d'EQUIV veut dire « exactement ». Ne l'oublie pas."]],
  exos: [
    { q: "En G2 : donne la **position** de la pièce F2 dans la liste B2:B6.", t: plus(PRIX, { F1: "Pièce", G1: "Position", F2: "Rondelle" }), cible: "G2", sol: "=EQUIV(F2;B2:B6;0)", var: { F2: ["Vis M8", "Carter"] }, must: ["EQUIV"], indice: "EQUIV(quoi ; où ; 0)" },
    { q: "En G2 : trouve la référence de chaque pièce avec INDEX et EQUIV.", t: plus(PRIX, { F1: "Pièce", G1: "Référence", F2: "Carter", F3: "Vis M8", F4: "Rondelle" }), cible: "G2:G4", sol: "=INDEX($A$2:$A$6;EQUIV(F2;$B$2:$B$6;0))", var: { F2: ["Joint", "Rondelle"], F4: ["Vis M8", "Boulon M10"] }, must: ["INDEX", "EQUIV"], indice: "INDEX(ce qu'on veut ; EQUIV(ce qu'on cherche ; où ; 0))" },
    { q: "Tableau à double entrée : en G3, trouve la quantité pour la ligne (G1) **et** le mois (G2).", t: T(`Ligne|Janvier|Février|Mars||Ligne|L2\nL1|120|140|90||Mois|Février\nL2|200|180|210||Quantité|\nL3|75|60|88|||`), cible: "G3", sol: "=INDEX(B2:D4;EQUIV(G1;A2:A4;0);EQUIV(G2;B1:D1;0))", var: { G1: ["L1", "L3", "L2"], G2: ["Mars", "Janvier"] }, fixe: "FG", indice: "Deux EQUIV : un pour la ligne (A2:A4), un pour la colonne (B1:D1)." }],
  memo: [["=INDEX($A$2:$A$6;EQUIV(F2;$B$2:$B$6;0))", "Chercher dans toutes les versions"], ["=INDEX(B2:D4;EQUIV(G1;A2:A4;0);EQUIV(G2;B1:D1;0))", "Croiser une ligne et une colonne"]] },
{ titre: "Comparer deux listes", min: 15,
  blocs: [
    ["p", "Un grand classique : qu'est-ce qui est dans la liste A et **pas** dans la liste B ? On compte avec NB.SI. Zéro = absent."],
    ["feuille", T(`Commandé|Reçu ?||Livraison\nV-101|||V-101\nC-301|||J-401\nJ-401|||R-501`), "B2:B4", `=SI(NB.SI($D$2:$D$4;A2)=0;"Manquant";"Reçu")`],
    ["p", "[[SIERREUR]] remplace une erreur par ce que tu veux. [[SI.NON.DISP]] remplace **seulement** le #N/A : c'est plus sûr, car les vraies erreurs restent visibles."],
    ["feuille", T(`Référence|Prix||Référence|Prix\nC-301|||C-301|42\nZ-9|||J-401|3,5`), "B2:B3", `=SI.NON.DISP(RECHERCHEV(A2;$D$2:$E$3;2;FAUX);"Pas de prix")`]],
  exos: [
    { q: "En B2 : affiche [[Oui]] si la référence est dans la liste D, sinon [[Non]].", t: T(`Référence|Présente ?||Magasin\nA-1|||A-3\nA-2|||A-1\nA-3|||A-7\nA-4|||A-9`), cible: "B2:B5", sol: `=SI(NB.SI($D$2:$D$5;A2)>0;"Oui";"Non")`, var: { D4: ["A-2", "A-4"], D5: ["A-4", "A-8"] }, indice: "NB.SI(liste bloquée ; A2) plus grand que 0." },
    { q: "En D2 : moyenne par commande = total / nombre. Si le nombre est 0, affiche 0 au lieu de l'erreur.", t: T(`Client|Total|Commandes|Moyenne\nAli|300|3|\nZoé|0|0|\nMarc|90|2|`), cible: "D2:D4", sol: "=SIERREUR(B2/C2;0)", fixe: "*", var: { C2: ["0", "5"], C4: ["0", "9"] }, indice: "SIERREUR(calcul;0)" },
    { q: "En D2 : écart entre le stock système (B) et le stock compté, trouvé en F:G. Si la référence n'a pas été comptée, affiche [[Non compté]].", t: T(`Référence|Système||Écart||Référence|Compté\nV-1|100||||V-2|48\nV-2|50||||V-1|97\nV-3|20||||V-4|10`), cible: "D2:D4", sol: `=SI.NON.DISP(RECHERCHEV(A2;$F$2:$G$4;2;FAUX)-B2;"Non compté")`, var: { F4: ["V-3", "V-9"], G2: ["55", "40"] }, indice: "Compté moins système : RECHERCHEV(…)-B2, le tout dans SI.NON.DISP ou SIERREUR." }],
  memo: [[`=SI(NB.SI($D$2:$D$9;A2)=0;"Manquant";"OK")`, "Présent dans l'autre liste ?"], [`=SI.NON.DISP(RECHERCHEV(…);"Absent")`, "Remplacer le #N/A"], ["=SIERREUR(B2/C2;0)", "Remplacer toute erreur"]] },
{ titre: "Chercher avec deux critères", min: 20,
  blocs: [
    ["p", "Quand une référence existe à plusieurs endroits, il faut chercher avec **deux critères**, par exemple pièce + emplacement."],
    ["p", "Si tu cherches un **nombre**, le plus simple est [[SOMME.SI.ENS]]. Si tu cherches un **texte**, colle les deux critères avec [[&]] :"],
    ["feuille", T(`Pièce|Lieu|Contenant||Pièce|Lieu|Contenant\nV-1|A1|K1||V-1|B2|\nV-1|B2|L3|||| \nV-2|A1|K2||||`), "G2", `=RECHERCHEX(E2&"|"&F2;A2:A4&"|"&B2:B4;C2:C4)`],
    ["astuce", "Le [[\"|\"]] entre les deux évite les mélanges : sans lui, « 1 » + « 12 » et « 11 » + « 2 » donnent tous les deux 112."]],
  exos: [
    { q: "En G2 : trouve la **quantité** pour la pièce E2 au lieu F2 (chaque couple est unique).", t: T(`Pièce|Lieu|Quantité||Pièce|Lieu|Quantité\nV-1|A1|40||V-1|B2|\nV-1|B2|75||||\nV-2|A1|12||||\nV-2|B2|33||||`), cible: "G2", sol: "=SOMME.SI.ENS(C2:C5;A2:A5;E2;B2:B5;F2)", fixe: "ABEF", var: { E2: ["V-2", "V-1"], F2: ["A1", "B2", "A1"] }, indice: "Un seul résultat possible : l'additionner revient à le trouver." },
    { q: "En G2 : trouve le **responsable** (un texte) pour l'atelier E2 et l'équipe F2.", t: T(`Atelier|Équipe|Responsable||Atelier|Équipe|Responsable\nNord|Matin|Anna||Sud|Nuit|\nNord|Nuit|Karim||||\nSud|Matin|Léo||||\nSud|Nuit|Sara||||`), cible: "G2", sol: `=RECHERCHEX(E2&"|"&F2;A2:A5&"|"&B2:B5;C2:C5)`, fixe: "ABEF", var: { E2: ["Nord", "Sud"], F2: ["Matin", "Nuit", "Nuit"] }, indice: "RECHERCHEX(E2&\"|\"&F2 ; A2:A5&\"|\"&B2:B5 ; C2:C5)" },
    { q: "En B2 : fabrique une **clé** pièce-lieu comme [[V-1_A1]], avec un tiret du bas.", t: T(`Pièce|Clé|Lieu\nV-1||A1\nV-2||B2\nC-9||A1`), cible: "B2:B4", sol: `=A2&"_"&C2`, indice: "Le & colle les textes : A2&\"_\"&C2." }],
  memo: [[`=RECHERCHEX(E2&"|"&F2;A2:A9&"|"&B2:B9;C2:C9)`, "Deux critères, renvoie un texte"], ["=SOMME.SI.ENS(C2:C9;A2:A9;E2;B2:B9;F2)", "Deux critères, renvoie un nombre"]] }],
examen: { quiz: [
    { q: "Pourquoi mettre [[FAUX]] à la fin de RECHERCHEV ?", c: ["Pour aller plus vite", "Pour avoir la valeur exacte", "Pour cacher les erreurs"], a: 1, pourquoi: "Sans FAUX, Excel prend une valeur proche." },
    { q: "Que donne [[EQUIV]] ?", c: ["Une position", "Un prix", "VRAI ou FAUX"], a: 0, pourquoi: "INDEX utilise ensuite cette position." },
    { q: "Un collègue avec Excel 2016 ouvre ta RECHERCHEX :", c: ["Elle marche", "Elle ne se recalcule pas chez lui", "Elle devient RECHERCHEV"], a: 1, pourquoi: "Il verra #NOM? dès que ça recalcule. INDEX + EQUIV marche partout." },
    { q: "Qu'est-ce qui remplace **seulement** le #N/A ?", c: ["[[SIERREUR]]", "[[SI.NON.DISP]]", "[[SI]]"], a: 1, pourquoi: "SIERREUR cache toutes les erreurs, même les vraies." }],
  exos: [
    { q: "En G2 : trouve la pièce de chaque référence, ou [[Inconnue]].", t: plus(PRIX, { F1: "Référence", G1: "Pièce", F2: "J-401", F3: "X-1", F4: "C-301" }), cible: "G2:G4", sol: `=RECHERCHEX(F2;$A$2:$A$6;$B$2:$B$6;"Inconnue")`, var: { F2: ["V-101", "Z"], F4: ["R-501", "J-401"] } },
    { q: "En G2 : trouve la référence de la pièce F2 (à gauche) **sans** RECHERCHEX.", t: plus(PRIX, { F1: "Pièce", G1: "Référence", F2: "Carter" }), cible: "G2", sol: "=INDEX(A2:A6;EQUIV(F2;B2:B6;0))", var: { F2: ["Joint", "Vis M8"] }, must: ["INDEX", "EQUIV"] },
    { q: "En B2 : [[Nouveau]] si la référence n'est pas dans l'ancienne liste (D), sinon rien.", t: T(`Référence|Statut||Ancienne liste\nN-1|||N-4\nN-2|||N-1\nN-3|||N-8`), cible: "B2:B4", sol: `=SI(NB.SI($D$2:$D$4;A2)=0;"Nouveau";"")`, var: { D4: ["N-2", "N-3"] } }] } });
}
