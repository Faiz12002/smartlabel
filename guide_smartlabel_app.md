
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

### Modifier, supprimer ou exporter une ligne

- **Modifier** : sélectionnez une seule ligne, puis cliquez sur
  **« Modifier la ligne »**. Corrigez les champs et validez. La modification
  vaut pour la session et ne touche pas au fichier Excel.
- **Supprimer** : sélectionnez une ou plusieurs lignes, puis cliquez sur
  **« Supprimer la ligne »** (ou appuyez sur **Suppr**). La suppression vaut
  pour la session et ne touche pas au fichier Excel.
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
- **Modifier la ligne** : disponible pour une seule ligne à la fois, qu'elle
  vienne d'Excel ou de la saisie manuelle. Ouvre une fenêtre de correction ; les
  changements restent dans l'application et **ne modifient jamais le fichier
  Excel**.
- **Exporter en Excel…** : enregistre tout le tableau dans un nouveau classeur
  Excel, sans toucher au fichier d'origine. C'est le moyen de conserver une
  version corrigée.
- **Supprimer la ligne** / **Supprimer les N lignes** : retire toutes les lignes
  sélectionnées du tableau pour cette session (également avec la touche **Suppr**
  ou un clic droit). Les lignes **Manuel** comme les lignes **Excel** peuvent
  être retirées ; le fichier Excel d'origine reste intact.
- Les compteurs **Boite**, **Chrono**, **Non rendues**, **Sélection** se mettent à jour
  automatiquement.

### Lignes « Non rendues »

Ce sont des lignes qui **ne peuvent pas être imprimées**. Les raisons principales sont :

- la **Cote** est vide ;
- le **Type documentaire** est vide ;
- la **Direction** ET le **Service** sont vides en même temps.

Deux solutions : corriger les données avec **« Modifier la ligne »** dans le
tableau principal, ou laisser ces lignes de côté (elles ne seront simplement pas
imprimées). Lors de la génération des PDF, une fenêtre de correction est aussi
proposée pour les lignes Excel (§9).

> Toutes les corrections et suppressions sont **propres à la session** : le
> fichier Excel d'origine n'est jamais modifié. Pour conserver les changements,
> cliquez sur **« Exporter en Excel… »** : un nouveau classeur est créé avec le
> tableau corrigé.

---

## 5 bis. Préférences : cotes, planches et listes

Le bouton **« Préférences »** (en haut de la fenêtre) permet de régler le format
des cotes, le remplissage des planches et les listes de saisie. Les réglages sont
mémorisés pour les prochaines ouvertures.

> **Le fichier Excel d'origine n'est jamais modifié.** Les corrections et
> suppressions restent valables pour la session en cours ; utilisez
> **« Exporter en Excel… »** dans le tableau principal pour enregistrer une
> copie corrigée.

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
documentaires** et **Services** fonctionnent comme de petites listes :

1. Saisissez une valeur dans le champ, puis cliquez sur **« Ajouter »** (ou
   appuyez sur **Entrée**).
2. La valeur apparaît **sur sa propre ligne**, avec une séparation visible ; elle
   est automatiquement sélectionnée et un message **« Ajouté : … »** confirme
   l'ajout.
3. Une valeur trop longue est coupée avec **…** dans la ligne, mais son texte
   complet reste disponible dans l'infobulle. La ligne permet donc de voir
   clairement où se termine chaque valeur.
4. Sélectionnez une ligne puis cliquez sur **« Retirer »** pour la supprimer.
   Ajouter deux fois la même valeur ne crée pas de doublon.

Ces listes sont mémorisées et proposées en autocomplétion dans la fenêtre
**« Saisie manuelle »** : tapez quelques lettres pour filtrer, ou ouvrez le champ
vide pour voir la liste complète.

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
2. Choisissez l'onglet **Boite** ou **Chrono**. Les réglages de ces deux
   dispositions sont indépendants.
3. Choisissez l'**étiquette modèle** dans la liste : elle sert d'exemple réel
   avec sa cote, sa direction et son type documentaire. Un cadre bleu entoure
   chaque élément : cote, direction, type documentaire, libellé « Traité par »,
   image du haut et image du bas.
4. Choisissez la **portée** :
   - **Toutes les étiquettes** : le réglage s'applique à toutes les étiquettes
     Boite, ou à toutes les Chrono, selon l'onglet.
   - **Cette étiquette seulement** : une personnalisation locale est créée pour
     la cote du modèle choisi. Elle est utile quand un texte est plus long et
     demande un cadre plus grand ou déplacé.
5. **Faites glisser** un cadre pour déplacer l'élément. Utilisez la **poignée en
   bas à droite** du cadre pour modifier sa taille. Le texte s'adapte
   automatiquement à la taille du cadre (le type documentaire peut passer sur
   plusieurs lignes).
6. Les cadres restent **à l'intérieur de l'étiquette** : il est impossible de
   placer un élément hors de la zone imprimable.
7. **« Revenir au réglage global »** supprime la personnalisation locale de la
   cote affichée. **« Réinitialiser au modèle automatique »** rétablit, en mode
   global, la disposition d'origine pour l'étiquette modèle choisie.
8. **« Enregistrer »** applique les réglages à l'aperçu et aux prochains PDF.
   **« Annuler »** ferme l'éditeur sans rien modifier.

> Les réglages globaux et les personnalisations locales sont mémorisés
> séparément pour Boite et pour Chrono. Une personnalisation locale ne s'applique
> qu'à la cote choisie ; les autres étiquettes gardent le réglage global. La
> même mise en page est utilisée dans l'aperçu et dans les PDF générés.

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
   - **« Appliquer et vérifier »** : applique les corrections à la session et
     revérifie ;
   - **« Appliquer et continuer »** : applique les corrections et génère quand
     même ;
   - **« Annuler »** : arrête tout, aucun PDF n'est créé.

   > Les corrections sont appliquées **uniquement dans l'application** : votre
   > fichier Excel n'est jamais modifié. Pour conserver une version corrigée,
   > utilisez ensuite **« Exporter en Excel… »** dans le tableau principal.
   >
   > La fenêtre de correction ne concerne que les lignes **Excel** ; les lignes
   > **Manuel** se corrigent avec **« Modifier la ligne »**. Si des lignes
   > manuelles restent non imprimables, une simple confirmation vous prévient
   > qu'elles ne seront pas imprimées.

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
| Les corrections ne sont pas conservées après fermeture | C'est normal : le fichier Excel n'est jamais modifié. Cliquez sur **« Exporter en Excel… »** pour créer un classeur corrigé. |
| Les colonnes ne sont pas reconnues | Une fenêtre de sélection apparaît : choisissez les colonnes vous-même, puis « Valider ». Vous pouvez aussi utiliser « Modifier les colonnes ». |
| Le PDF est vide / aucune étiquette | Vérifiez que des lignes sont cochées dans **Inclure** et que **Sélection** est supérieur à 0. |
| Une image ne s'affiche pas | Vérifiez que la case est cochée, que le fichier existe toujours et que le format est PNG/JPG/JPEG/BMP/GIF. |
| Beaucoup de lignes « Non rendues » | Sélectionnez chaque ligne et utilisez **« Modifier la ligne »** : remplissez la Cote, le Type documentaire, ou au moins la Direction ou le Service. |
| Je veux retirer une ligne Excel sans toucher au fichier | Sélectionnez-la puis cliquez sur **« Supprimer la ligne »** : elle est masquée pour la session. Le fichier Excel reste intact. |
| Ma cote `1` s'affiche `0001`, comment changer ? | Ouvrez **« Préférences »** et réglez **« Nombre de chiffres »** (ou « Aucun format »). Si un fichier Excel est ouvert, c'est la largeur détectée dans l'Excel qui est prioritaire. |
| Les listes Direction/Type/Service n'apparaissent pas | Ajoutez les valeurs avec **« Ajouter »** dans **« Préférences »** → **Listes prédéfinies**, puis rouvrez **« Saisie manuelle »**. |
| Une étiquette longue ne tient pas dans son cadre | Dans l'aperçu, ouvrez **« Changer position et taille »**, choisissez cette étiquette comme modèle et la portée **« Cette étiquette seulement »**, puis agrandissez le cadre du type documentaire. |
| Je veux revenir au même réglage pour toutes les étiquettes | Dans l'éditeur, choisissez la portée **« Toutes les étiquettes »** et enregistrez, ou cliquez sur **« Revenir au réglage global »** pour supprimer une personnalisation locale. |
| Comment supprimer plusieurs lignes d'un coup ? | Cliquez sur la première ligne puis **Maj+flèches** (ou **Maj+clic**, **Ctrl+clic**, **Ctrl+A**), puis **« Supprimer les N lignes »** ou la touche **Suppr**. Cette sélection est indépendante de la colonne **Inclure**. |
| Comment conserver les corrections ? | Cliquez sur **« Exporter en Excel… »** dans le tableau principal : un nouveau fichier est créé, l'original reste inchangé. |
| L'application semble bloquée sur un gros fichier | Patientez : le message d'état en bas indique ce qui se passe. Ne cliquez pas plusieurs fois. |
| Je veux réutiliser une saisie manuelle plus tard | Ajoutez les lignes (elles apparaissent directement dans le tableau), puis cliquez sur « Exporter en Excel… » en haut du tableau et rouvrez ce fichier avec « Ouvrir un classeur ». |
| Certains emplacements restent vides dans le PDF | C'est normal : ce sont les emplacements « déjà imprimé ». Faites « Réinitialiser » (ou décochez-les dans l'aperçu en mode manuel) si vous utilisez une planche neuve. |

---

## 11. Bonnes pratiques

- L'application ne modifie jamais votre Excel d'origine. Après des corrections ou
  suppressions, cliquez sur **« Exporter en Excel… »** pour conserver une copie.
- N'ouvrez qu'**un seul fichier Excel à la fois** dans l'application.
- Vérifiez le tableau et l'aperçu avant d'exporter ou de générer les PDF.
- Placez l'application dans un dossier simple (Bureau, Documents), pas dans un dossier
  système.
- Une feuille Excel nommée **« Valeurs manquantes »**, si elle existe, est ignorée
  par l'application.

---

*Fin du guide.*
