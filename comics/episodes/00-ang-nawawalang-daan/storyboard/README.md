# Découpage du pilote

Chaque lettre désigne une case de [dialogues.json](../dialogues.json). Le lecteur parcourt le bandeau du haut, les deux cases médianes de gauche à droite, puis le bandeau du bas.

| Planche | Case | Plan et action | Son et raccord |
|---|---|---|---|
| [1](../panels/01.png) | a | Vue générale du lac, enfants de dos au garde-corps | Igo croit la carte finie. Lira relève un oubli. |
| 1 | b | Gros plan du carnet, doigt et crayon sur le bleu | Lira indique le point précis hors champ. |
| 1 | c | Igo rit et montre l’eau | Le geste prolonge celui de la case b. |
| 1 | d | Le livre ouvert entre les enfants | Igo s’interroge sur le rectangle cuivré. |
| [2](../panels/02.png) | e | Pagaies et jarres au ras des flots | Le récit de Lira nous conduit en 900. |
| 2 | f | Un stylet grave le cuivre | Rappel du crayon. La voix situe la découverte bien plus tard. |
| 2 | g | Une étreinte | Lira explique ce que la quittance change pour une famille. |
| 2 | h | Igo croise les bras. Lira lève l’index. | Le garde-corps bleu ramène au présent. Igo réclame une preuve locale. |
| [3](../panels/03.png) | i | Un écolier de dos face au vapeur | Date et identité de l’enfant. |
| 3 | j | Le garçon salue de la main | Lira nomme le bateau et sa destination. |
| 3 | k | Vue plongeante sur le sillage | Silence. Préserver toute la surface de l’eau. |
| 3 | l | Du blanc du sillage au rouge de la mine | Le mot de la fin revient à Igo. |

## Coordonnées et réemploi

Les planches de base font 1 024 × 1 536 pixels. Dans le fichier de composition, chaque `rect` donne l’abscisse, l’ordonnée, la largeur et la hauteur d’une case dans la planche. La case devient ensuite l’origine locale de ses bulles. Le coin supérieur gauche vaut zéro et les ordonnées augmentent vers le bas.

Une zone `box` suit la même convention. Le point `to` indique l’extrémité de la queue. Les cartouches ont un `kind` égal à `place` ou `caption`. Une case peut avoir un tableau `lines` vide, comme la case k. Pour reprendre uniquement un dessin, ajouter un champ `art` à la case et déposer le fichier dans `panels/` avec le même rapport largeur sur hauteur que la case. Le générateur conserve son emplacement et toutes les traductions.
