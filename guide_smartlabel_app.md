
<img src="logo_bas.png">

# Guide d'utilisation : SmartLabel

Ce guide est écrit pour être compris **sans connaissance technique**.
Suivez les étapes dans l'ordre, comme une recette.

---

## 1. À quoi sert SmartLabel ?

SmartLabel lit un fichier **Excel** et fabrique des **PDF prêts à imprimer** contenant des
**étiquettes de cotation** (un numéro de cote, une direction, un type de document, etc.).

Deux formats d'étiquettes existent :

| Format | Étiquettes par page A4 | Usage |
|---|---|---|
| **Boite** | 8 (2 colonnes × 4 lignes) | Étiquettes larges |
| **Chrono** | 14 (2 colonnes × 7 lignes) | Étiquettes plus petites |

L'application crée un PDF par format, uniquement s'il y a des étiquettes à imprimer.

---

## 2. Ce qu'il vous faut

- Un ordinateur **Windows 10 ou 11**.
- Le fichier **`smartlabel.exe`**.
- Votre fichier **Excel** (`.xlsx`).
- Facultatif : une ou deux **images** (logo) au format PNG ou JPG.

Il n'y a **rien à installer**. Placez simplement le `.exe` dans un dossier où vous avez
le droit d'écrire (par exemple sur le Bureau), pas dans `C:\Program Files`.

---

## 3. Lancer l'application

1. **Double-cliquez** sur le fichier `.exe`.
2. Si Windows affiche un message bleu du type
   « Windows a protégé votre PC » :
   cliquez sur **« Informations complémentaires »** puis sur **« Exécuter quand même »**.
   C'est normal : l'application n'est pas signée par un éditeur.
3. La fenêtre **« SmartLabel : Étiquettes de cotation »** s'ouvre.

---

## 4. Ouvrir votre fichier Excel

1. En haut à droite, cliquez sur **« Ouvrir un classeur »**.
   (Vous pouvez aussi **glisser-déposer** le fichier Excel directement dans la fenêtre.)

<img src="screenguide/1.jpg">

2. Choisissez votre fichier `.xlsx`.

<img src="screenguide/2.png">


3. En haut de la fenêtre, dans **« Feuille : »**, sélectionnez la feuille qui contient
   vos données.

<img src="screenguide/3.jpg">


4. L'application reconnaît automatiquement les colonnes.

<img src="screenguide/4.jpg">


   - Si une fenêtre **« Sélection des colonnes »** apparaît, indiquez pour chaque champ
     la bonne colonne Excel, puis cliquez sur **« Valider »**.
   - Les champs marqués d'une **étoile (\*)** sont obligatoires :
     - **Cote \***
     - **Direction \***
     - **Type documentaire \***
     - Service
     - Conditionnement (indique « Boite » ou « Chrono »)
5. Si vous vous êtes trompé de colonne, cliquez sur **« Modifier les colonnes »**
   pour recommencer.
<img src="screenguide/5.jpg">
<img src="screenguide/6.jpg">
<img src="screenguide/7.jpg">


---

## 4 bis. Saisie manuelle (sans fichier Excel)

Vous pouvez créer des étiquettes **sans aucun fichier Excel**.

1. En haut à droite, cliquez sur **« Saisie manuelle »**.
2. Remplissez les champs :
   - **Cote \*** (obligatoire) : une cote numérique est complétée par des zéros
     à gauche selon le format configuré (§5 bis), ou selon le format du fichier
     Excel ouvert (par exemple `1` devient `0001`).
   - **Direction**, **Type documentaire**, **Service** : l'autocomplétion
     propose les valeurs des **listes prédéfinies** (§5 bis) dès que vous tapez,
     et la liste complète s'affiche quand le champ est vide.
   - **Conditionnement** : choisissez **Boite** ou **Chrono**
3. Cliquez sur **« Ajouter la ligne »** (ou appuyez sur Entrée) : la ligne est
   **immédiatement ajoutée au tableau principal « Lignes »**, avec
   **« Manuel »** dans la colonne **Source**. La fenêtre de saisie reste
   ouverte et les champs se vident pour la ligne suivante. Répétez pour chaque
   étiquette, puis fermez la fenêtre lorsque vous avez terminé.
   Les lignes manuelles peuvent cohabiter avec celles d'un Excel déjà ouvert ;
   chacune garde son origine. Vous pouvez ensuite faire **« Aperçu avant
   impression »** puis générer les PDF normalement (§7 à §9).

La fenêtre de saisie ne contient volontairement ni tableau, ni validation
globale : chaque ajout est direct, et la **modification**, la **suppression** et
l'**export Excel** se font uniquement dans le tableau principal « Lignes »
(voir §5).

### Modifier, supprimer ou exporter une ligne manuelle

- **Modifier** : sélectionnez une seule ligne **Manuel**, puis cliquez sur
  **« Modifier la ligne »**. Corrigez les champs et validez.
- **Supprimer** : sélectionnez une ou plusieurs lignes **Manuel**, puis cliquez
  sur **« Supprimer la ligne »** (ou appuyez sur **Suppr**).
- **Exporter en Excel** : cliquez sur **« Exporter en Excel… »** en haut du
  tableau. Tout le tableau est enregistré dans un **nouveau** classeur, sans
  modifier le fichier Excel d'origine. Ce fichier pourra être rouvert plus tard
  avec **« Ouvrir un classeur »**.

---

## 5. Comprendre le tableau « Lignes »

Chaque ligne du tableau correspond à une ligne de votre Excel **ou** à une
ligne saisie manuellement :

<img src="screenguide/8.png">


| Colonne | Signification |
|---|---|
| **Inclure** | Case cochée = la ligne sera imprimée. Décochez pour l'exclure. |
| **Ligne** | Numéro de la ligne dans Excel ; pour une ligne manuelle : **M1**, **M2**… (ordre de saisie). |
| **Source** | **Excel** = ligne du fichier ; **Manuel** = ligne saisie dans l'application. |
| **Cote**, **Direction**, **Type documentaire**, **Service**, **Conditionnement** | Les données de la ligne. |
| **Statut** | « Rendue : Boite/Chrono » = sera imprimée ; « Non rendue : … » = ne peut pas l'être (la raison est indiquée). |

En haut du tableau :

- **Filtrer** : tapez un mot (cote, direction, type…) pour retrouver des lignes.
- **Tout sélectionner** / **Tout désélectionner** : coche ou décoche toutes les lignes.
- **Sélection pour modifier ou supprimer** : cliquez sur une ligne, puis utilisez
  **Maj+flèches**, **Maj+clic**, **Ctrl+clic** ou **Ctrl+A**, comme dans un
  tableur. La sélection (surbrillance) sert à **modifier** ou **supprimer** : elle
  ne modifie jamais la colonne **Inclure**, qui reste le choix des lignes à
  imprimer.
- **Modifier la ligne** : disponible pour une seule ligne **Manuel** à la fois.
  Ouvre une fenêtre de correction ; les lignes **Excel** se corrigent dans le
  fichier ou lors de la génération des PDF.
- **Exporter en Excel…** : enregistre tout le tableau dans un nouveau classeur
  Excel, sans toucher au fichier d'origine.
- **Supprimer la ligne** / **Supprimer les N lignes** : supprime toutes les lignes
  sélectionnées (également avec la touche **Suppr** ou un clic droit). Les lignes
  **Manuel** sont toujours supprimables et ne touchent jamais le fichier Excel.
  Les lignes **Excel** ne sont supprimables que si l'option est activée dans
  **« Préférences »** (§5 bis) ; si la sélection mélange des lignes Excel
  interdites et des lignes manuelles, rien n'est supprimé et un message explique
  pourquoi.
- Les compteurs **Boite**, **Chrono**, **Non rendues**, **Sélection** se mettent à jour
  automatiquement.

### Lignes « Non rendues »

Ce sont des lignes qui **ne peuvent pas être imprimées**. Les raisons principales sont :

- la **Cote** est vide ;
- le **Type documentaire** est vide ;
- la **Direction** ET le **Service** sont vides en même temps.

Deux solutions : corriger les données dans Excel (ligne **Excel**), ou avec
**« Modifier la ligne »** dans le tableau principal (ligne **Manuel**), ou
laisser ces lignes de côté (elles ne seront simplement pas imprimées).

> Les lignes **Excel** ne se modifient pas directement dans le tableau : leur
> contenu est celui du fichier. Pour les corriger, utilisez la fenêtre proposée
> lors de la génération des PDF (§9), ou modifiez l'Excel puis rouvrez-le. Les
> lignes **Manuel** se modifient ici avec **« Modifier la ligne »** et se
> suppriment avec **« Supprimer la ligne »** (ou **Suppr**).

---

## 5 bis. Préférences : modifier ou non le fichier Excel

Le bouton **« Préférences »** (en haut de la fenêtre) permet de choisir ce qui est
écrit dans votre fichier Excel. Les réglages sont mémorisés pour les prochaines
ouvertures.

| Option | Effet |
|---|---|
| **Enregistrer les corrections dans le fichier Excel** (activé par défaut) | La fenêtre « Corriger les données non conformes » enregistre les corrections dans le fichier Excel. Décochée : les corrections ne servent qu'à l'aperçu et aux PDF de cette session, le fichier Excel reste intact. |
| **Autoriser la suppression des lignes Excel dans le tableau** (désactivé par défaut) | Autorise le bouton **« Supprimer la ligne »** (et la touche **Suppr**) sur une ligne dont la Source est **Excel**. |
| **Écrire les suppressions dans le fichier Excel** (activé par défaut) | Coché : la ligne est réellement retirée du fichier Excel. Décoché : elle est seulement masquée pour cette session et réapparaît au prochain chargement du classeur. |

> Les lignes **Manuel** peuvent toujours être supprimées depuis le tableau, quel
> que soit le réglage, et ne sont jamais écrites dans le fichier Excel.

### Emplacements des planches

Une seule case à cocher, dans la même fenêtre **« Préférences »** :
**« Remplissage automatique des emplacements »**.

- **Cochée** (par défaut) : l'application reprend automatiquement après les
  emplacements déjà imprimés, sans rien saisir.
- **Décochée** : après le chargement du classeur, ouvrez **« Aperçu avant
  impression »** et cliquez directement sur les emplacements **déjà remplis** de
  la première planche (§7). Le PDF n'imprime que les emplacements libres ; la
  chaîne continue ensuite normalement.

Le mode actif est affiché à côté de **« Emplacements mémorisés »** en bas de la
fenêtre.

### Format de la cote

Dans la même fenêtre **« Préférences »**, le réglage **« Nombre de chiffres »**
complète les cotes composées uniquement de chiffres par des **zéros à gauche** :
avec 4, `1` devient `0001`, `45` devient `0045`, `392` devient `0392`. Une cote
plus longue que le format est conservée telle quelle ; une cote non numérique
(lettres, tirets…) n'est pas modifiée. La valeur **« Aucun format »** conserve la
cote telle que saisie.

> **Priorité au fichier Excel** : dès qu'un classeur est ouvert, la largeur des
> cotes numériques détectée dans ce fichier (y compris le format d'affichage des
> cellules, par exemple `0000`) s'applique à **toutes** les lignes, y compris la
> saisie manuelle, même si le réglage indique un autre nombre de chiffres.
> Sans fichier Excel, c'est le réglage qui s'applique.

### Listes prédéfinies

Toujours dans **« Préférences »**, les zones **Directions**, **Types
documentaires** et **Services** acceptent **une valeur par ligne**. Ces listes
sont mémorisées et proposées en autocomplétion dans la fenêtre **« Saisie
manuelle »** : tapez quelques lettres pour filtrer, ou ouvrez le champ vide pour
voir la liste complète.

---

## 6. Ajouter des images et un libellé (facultatif)

<img src="screenguide/9.png">


Par défaut, **aucune image** n'est ajoutée sur les étiquettes.

Pour ajouter une image :

1. Cochez **« Image en haut de la cote »** ou **« Image en bas »**.
2. Cliquez sur **« Parcourir… »** et choisissez votre image.

La **taille** et la **position** des images se règlent dans l'aperçu, avec
**« Changer position et taille »** (§7). Le champ
**« Libellé au-dessus de l'image du bas »** permet d'écrire un texte juste
au-dessus de l'image du bas (par exemple « Traité par »).
Laissez vide si vous ne voulez aucun texte.

<img src="screenguide/10.png">


> Si les cases sont décochées, aucune image n'est imprimée.

---

## 7. Aperçu avant impression


1. Cliquez sur **« Aperçu avant impression »**.
<img src="screenguide/11.jpg">

2. Des onglets **Boite** et **Chrono** montrent le nombre de pages prévues.
<img src="screenguide/12.png">
<img src="screenguide/13.png">

3. Sur l'aperçu :
   - les emplacements **gris « déjà imprimé »** resteront **vides** dans le PDF ;
   - les emplacements **en pointillés** sont **libres** et recevront des étiquettes.
   - **En mode manuel** (case « Remplissage automatique » décochée), cliquez sur
     un emplacement de la première planche pour le marquer **« déjà rempli »**
     ou, au contraire, le **libérer**. L'aperçu se recalcule aussitôt : les
     étiquettes se décalent dans les emplacements libres. Le bouton
     **« Tout décocher »** remet la planche à zéro.

<img src="screenguide/14.png">
<img src="screenguide/15.png">


Cela sert à **réutiliser une planche d'étiquettes déjà partiellement entamée** :
l'application laisse vides les emplacements déjà utilisés pour que vous puissiez
réinsérer la même planche.

4. Cliquez sur **« Fermer »** pour revenir, ou sur **« Générer les PDFs »** pour continuer.

### Changer la position et la taille des éléments

Les dimensions des étiquettes Boite et Chrono, le nombre de lignes/colonnes et
la mise en page d'impression sont **fixes** : ils ne se règlent pas dans
**« Préférences »**. En revanche, vous pouvez repositionner les éléments
**à l'intérieur** d'une étiquette.

1. Dans l'aperçu, cliquez sur **« Changer position et taille »**.
2. Choisissez l'onglet **Boite** ou **Chrono**. Un exemple d'étiquette s'affiche
   avec un cadre bleu autour de chaque élément : cote, direction, type
   documentaire, libellé « Traité par », image du haut et image du bas.
3. **Faites glisser** un cadre pour déplacer l'élément. Utilisez la **poignée en
   bas à droite** du cadre pour modifier sa taille.
4. Les cadres restent **à l'intérieur de l'étiquette** : il est impossible de
   placer un élément hors de la zone imprimable. Le texte s'adapte
   automatiquement à la taille du cadre (le type documentaire peut passer sur
   plusieurs lignes).
5. **« Réinitialiser cet onglet »** rétablit la disposition d'origine de
   l'onglet affiché.
6. **« Enregistrer »** applique la disposition à l'aperçu et aux prochains PDF.
   **« Annuler »** ferme l'éditeur sans rien modifier.

> La disposition est mémorisée séparément pour Boite et pour Chrono. Elle est
> utilisée à l'identique dans l'aperçu et dans les PDF générés.

---

## 8. Emplacements mémorisés (planche entamée)

En bas de la fenêtre se trouve le bloc **« Emplacements mémorisés »** :

<img src="screenguide/16.jpg">


- **Boite : X / Y** et **Chrono : X / Y** indiquent combien d'emplacements sont déjà
  occupés sur la planche en cours.
- **Mode automatique** : à chaque génération, l'application **retient** où
  l'impression s'est arrêtée ; la fois suivante, elle continue sur la même planche.
- **Mode manuel** : dans l'aperçu, vous cliquez sur les emplacements déjà remplis
  de la planche ; l'application démarre au premier emplacement libre, puis
  continue normalement à partir de là.
- **« Réinitialiser »** remet le compteur à zéro : à utiliser quand vous prenez une
  **planche neuve et vierge**.

---

## 9. Générer les PDF



1. Ouvrez l'aperçu (**« Aperçu avant impression »**) puis cliquez sur
   **« Générer les PDFs »**.
2. Si des lignes sont « Non rendues », une fenêtre **« Corriger les données non conformes »**
   s'ouvre :
<img src="screenguide/16.jpg">

   - double-cliquez sur une cellule pour la corriger ;
   - **« Enregistrer et vérifier »** : enregistre dans Excel et revérifie ;
   - **« Enregistrer et continuer »** : enregistre et génère quand même ;
   - **« Annuler »** : arrête tout, aucun PDF n'est créé.

   > Par défaut, les corrections sont écrites **directement dans votre fichier
   > Excel**. Pour les appliquer seulement à la session (sans modifier le fichier),
   > décochez **« Enregistrer les corrections dans le fichier Excel »** dans
   > **« Préférences »** (§5 bis) : les boutons deviennent « Appliquer et … ».
   > En cas de doute, travaillez sur une **copie** de votre Excel.
   >
   > La fenêtre de correction ne concerne que les lignes **Excel** ; une ligne
   > **Manuel** n'est jamais écrite dans le fichier Excel. Si des lignes
   > manuelles restent non imprimables, une simple confirmation vous prévient
   > qu'elles ne seront pas imprimées (corrigez-les avec **« Modifier la
   > ligne »** dans le tableau principal).

3. Choisissez le **dossier de destination** des PDF
   (par défaut : le dossier `output-pdfs` à côté de l'application), puis validez.
4. Une fenêtre de progression s'affiche. Vous pouvez cliquer sur **« Annuler »** :
   les PDF déjà créés sont conservés.
5. À la fin, un message indique les fichiers créés et le dossier.
   Les fichiers s'appellent :
   - **`<NomDeLaFeuille>-Boite.pdf`**
   - **`<NomDeLaFeuille>-Chrono.pdf`**

   (un seul des deux est créé s'il n'y a pas d'étiquettes de ce type)


---

## 10. Problèmes fréquents

| Problème | Solution |
|---|---|
| Windows dit « a protégé votre PC » | « Informations complémentaires » puis « Exécuter quand même ». |
| Impossible d'enregistrer les corrections | Fermez le fichier dans Excel (il ne doit pas être ouvert), vérifiez qu'il n'est pas en lecture seule, puis réessayez. |
| Les colonnes ne sont pas reconnues | Une fenêtre de sélection apparaît : choisissez les colonnes vous-même, puis « Valider ». Vous pouvez aussi utiliser « Modifier les colonnes ». |
| Le PDF est vide / aucune étiquette | Vérifiez que des lignes sont cochées dans **Inclure** et que **Sélection** est supérieur à 0. |
| Une image ne s'affiche pas | Vérifiez que la case est cochée, que le fichier existe toujours et que le format est PNG/JPG/JPEG/BMP/GIF. |
| Beaucoup de lignes « Non rendues » | Corrigez l'Excel : remplissez la Cote, le Type documentaire, ou au moins la Direction ou le Service. |
| Je ne peux pas supprimer une ligne Excel | Ouvrez **« Préférences »** et cochez « Autoriser la suppression des lignes Excel dans le tableau ». |
| Ma cote `1` s'affiche `0001`, comment changer ? | Ouvrez **« Préférences »** et réglez **« Nombre de chiffres »** (ou « Aucun format »). Si un fichier Excel est ouvert, c'est la largeur détectée dans l'Excel qui est prioritaire. |
| Les listes Direction/Type/Service n'apparaissent pas | Vérifiez qu'elles sont remplies (une valeur par ligne) dans **« Préférences »** → **Listes prédéfinies**, puis rouvrez **« Saisie manuelle »**. |
| Comment supprimer plusieurs lignes d'un coup ? | Cliquez sur la première ligne puis **Maj+flèches** (ou **Maj+clic**, **Ctrl+clic**, **Ctrl+A**), puis **« Supprimer les N lignes »** ou la touche **Suppr**. Cette sélection est indépendante de la colonne **Inclure**. |
| Les corrections ne sont pas enregistrées dans Excel | Vérifiez que « Enregistrer les corrections dans le fichier Excel » est coché dans **« Préférences »**. |
| L'application semble bloquée sur un gros fichier | Patientez : le message d'état en bas indique ce qui se passe. Ne cliquez pas plusieurs fois. |
| Je veux réutiliser une saisie manuelle plus tard | Ajoutez les lignes (elles apparaissent directement dans le tableau), puis cliquez sur « Exporter en Excel… » en haut du tableau et rouvrez ce fichier avec « Ouvrir un classeur ». |
| Certains emplacements restent vides dans le PDF | C'est normal : ce sont les emplacements « déjà imprimé ». Faites « Réinitialiser » (ou décochez-les dans l'aperçu en mode manuel) si vous utilisez une planche neuve. |

---

## 11. Bonnes pratiques

- Gardez toujours une **copie de sauvegarde** de votre Excel avant d'utiliser la correction
  automatique (l'application peut modifier le fichier).
- N'ouvrez qu'**un seul fichier Excel à la fois** dans l'application.
- Fermez votre Excel avant de générer si vous prévoyez d'utiliser les corrections.
- Placez l'application dans un dossier simple (Bureau, Documents), pas dans un dossier
  système.
- Une feuille Excel nommée **« Valeurs manquantes »**, si elle existe, est ignorée
  par l'application.

---

*Fin du guide.*
