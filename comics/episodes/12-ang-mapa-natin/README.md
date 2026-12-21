# 12 · Ang mapa natin

Il reste une case vide sur le plan de la Plaza Rizal. Lira et Igo voudraient y dessiner le musée et tout ce qui l’a précédé. Où trouver la place pour quatre époques ?

[Lecteur](../../index.html?episode=12) · [Tagal](ang-mapa-natin-tl.pdf) · [Anglais](ang-mapa-natin-en.pdf) · [Français](ang-mapa-natin-fr.pdf)

## Découpage et renvois au livre

| Planche | Scène | Chapitre | Page en tagal | Page en anglais |
|---|---|---|---:|---:|
| [1 · La case vide](panels/01.png) | Le musée manque au plan des enfants. | VII | 155 | 139 |
| [2 · Au musée](panels/02.png) | Une image de sacs de riz donne un indice. | VII | 157 | 141 |
| [3 · Du riz…](panels/03.png) | La main du paysan et celle de l’écolier. | VII | 158 | 142 |
| [4 · Quatre vies](panels/04.png) | De la mairie au centre culturel. | VII | 154 | 138 |
| [5 · Les anciens tracés](panels/05.png) | Le relevé de 1906–1907 laisse des traces dans les titres actuels. | XI | 205 | 188 |
| [6 · La maison Alberto](panels/06.png) | Quelles pierres sont d’origine ? | VII | 156 | 140 |
| [7 · Par transparence](panels/07.png) | Depuis le balcon, Lira imagine une carte à plusieurs épaisseurs. | VII | 158 | 142 |
| [8 · Notre carte](panels/08.png) | De retour au lac, Igo ajoute deux silhouettes. | VII | 156 | 140 |

## Sources et part d’invention

Les chapitres VII.7–8 et XI.1 du livre retracent les usages du bâtiment de la place, la reconstruction de la maison Alberto et le relevé des parcelles de l’ancienne hacienda. La ville a acheté le bâtiment pour son école en 1910. Le centre culturel y a ouvert en 2016. La maison Alberto a rouvert en décembre 2019. Le relevé de 1906–1907 concerne le domaine agricole, pas le dessin des enfants.

Les photographies 47 à 49 de Ralff Nestor Nacor (2023, CC BY-SA 4.0, Wikimedia Commons), reproduites et créditées dans le livre, servent de repères pour la façade, la cour et la vue du balcon. La [vue extérieure](../../../book/layout/images/alberto-mansion.jpg) de Bengoeswhere (photo 24, CC BY-SA 3.0, Wikimedia Commons) guide aussi la planche 6. Les intérieurs et les objets exposés sont imaginés pour le récit. Le carnet et les calques sont des dessins libres, sans précision cadastrale.

La dernière planche revient au bord du lac de De La Paz, point de départ de la [première enquête](../01-ang-lawa/README.md). Le dernier renvoi invite les jeunes lecteurs à retrouver le projet de collecte de photos familiales du livre.

## Fabrication

Les [planches sans bulles](panels/) et les [consignes de dessin](prompts.md) restent séparées des [traductions](translations/), des [emplacements des bulles](dialogues.json) et des [descriptions des cases](reader.json). Les renvois français utilisent la pagination anglaise du livre.

Depuis la racine du dépôt, lancer `uv run comics/build_comic.py comics/episodes/12-ang-mapa-natin --compact`.
