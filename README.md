# Calame

Application web auto-hébergée : éditeur de documents (style Word), tableur (style Excel), lecteur PDF (style Acrobat), lecteur PowerPoint et convertisseur de fichiers.

## Apparence

Deux thèmes épurés, au choix dans les préférences : **blanc** ou **noir**. Le thème « Système » suit celui de l’appareil. Une couleur d’accent se choisit parmi bleu, violet, vert, orange, rose ou monochrome. L’interface ne contient ni dégradé ni animation superflue, et les animations peuvent être réduites.

## Préférences

Le bouton « curseurs » (en haut à droite) ouvre les préférences. Elles sont mémorisées dans ce navigateur :

- **Apparence** : thème, couleur d’accent, réduction des animations.
- **Documents et tableurs** : format proposé pour un nouveau document ou tableur, demande de confirmation avant de fermer un fichier modifié.
- **Lecteur PDF** : mise en page à l’ouverture, fond de lecture, reprise à la dernière page, vitesse de la lecture vocale.
- **Lecteur PowerPoint** : affichage des notes du présentateur.

## Ce qui est inclus

**Document (Word)**
- Styles : Normal, Titres 1 à 6, Citation, Code, Légende ; police, taille, couleurs, surlignage, exposant, indice
- Paragraphes : alignements, interligne, espace après, retraits, casse (MAJUSCULES / minuscules / initiales)
- Listes à puces, numérotées et de contrôle (cases cochables)
- Tableaux : lignes, colonnes, fond de cellule, bordures, Tab pour passer à la cellule suivante
- Images (réduites automatiquement), liens, symboles, date, heure, saut de page, ligne de séparation
- Table des matières (champ Word, mise à jour à l’ouverture dans Word)
- Mise en page : A4 ou Letter, portrait ou paysage, marges normales, étroites ou larges
- Recherche et remplacement, statistiques, lecture seule, plein écran
- Export **.docx généré directement** (couleurs, polices, tailles, styles, listes, tableaux, images et liens conservés), ODT, Markdown, HTML, TXT

**Tableur (Excel)**
- Plus de 70 fonctions : SOMME, MOYENNE, SI, SIERREUR, RECHERCHEV, EQUIV, INDEX, NB.SI, SOMME.SI, SOMMEPROD, ARRONDI, texte, dates… Les noms français et le séparateur « ; » sont acceptés
- Calcul automatique, erreurs affichées en français (#VALEUR!, #DIV/0!, #N/A…), références entre feuilles
- Insertion et suppression de lignes et colonnes : les formules sont mises à jour
- Styles (gras, couleurs, alignements), formats de nombre (standard, entier, décimal, monnaie, pourcentage, date, texte)
- Plusieurs feuilles : ajouter, renommer, dupliquer, supprimer
- Trier, figer la première ligne ou colonne, largeurs de colonnes réglables, afficher les formules, somme automatique
- Copier-coller avec décalage des références, annuler et rétablir
- Export **.xlsx** (formules, styles, largeurs et volets figés conservés), ODS, CSV, TSV, JSON

**Lecteur PDF**
- Affichage fidèle (pdf.js), zoom par préréglages (largeur, page entière, hauteur, 50 % à 300 %), molette avec Ctrl
- Mise en page : défilement continu, une page à la fois, ou deux pages côte à côte
- Fond de lecture : original, sépia ou nuit ; réglages de luminosité et de contraste (affichage seulement)
- Sommaire du PDF (signets), miniatures des pages, recherche avec résultat suivant et précédent (Entrée, Maj+Entrée)
- Lecture vocale : lit la page courante puis les suivantes, avec la voix du navigateur
- Reprise à la dernière page lue, barre de progression, plein écran
- La barre d’annotation est masquée par défaut pour une lecture sans encombrement, et s’ouvre avec le bouton « Annoter »
- Surlignage, souligné et barré de la sélection de texte
- Zones de texte, notes adhésives, rectangles, ellipses, lignes, flèches, dessin à main levée
- Images et signature dessinée à la souris
- Modification d’un mot existant (remplacement), déplacement et suppression des annotations, annuler et rétablir
- Pages : pivoter, insérer une page vierge, supprimer, monter ou descendre
- Propriétés du document (titre, auteur, sujet)
- Enregistrement, impression, et **aplatissement** (chaque page devient une image : le texte caché disparaît réellement)

**Lecteur PowerPoint (.pptx)**
- Rendu fidèle des diapositives : textes et mise en forme, puces et numérotation, formes et couleurs de thème, dégradés, images (y compris recadrées), tableaux, groupes de formes, connecteurs et flèches, arrière-plans et modèles
- Miniatures, plan (titres des diapositives), recherche dans le texte, zoom
- Notes du présentateur, diaporama plein écran (F5, flèches, Échap), impression d’une diapositive par page
- Le fichier est lu dans le navigateur : il n’est jamais envoyé au serveur, et il n’est pas modifié

**Convertisseur**
- Documents : DOCX, ODT, MD, HTML, TXT, PPTX (texte) vers les autres formats, y compris PDF simple
- Tableurs : XLSX, XLS, ODS, CSV, TSV vers XLSX, ODS, CSV, TSV, JSON, HTML, Markdown, Word
- PDF : texte extrait, pages en PNG ou JPG (archive ZIP), fusion, extraction, suppression de pages, rotation, filigrane, numérotation, réduction de taille, propriétés
- Images : PNG, JPG, WEBP, PDF (une page par image, plusieurs images dans un seul PDF)

Rien n’est conservé sur le serveur : les fichiers sont traités à la volée.

## Limites connues

- Le « Modifier le texte » d’un PDF recouvre l’ancien texte par le nouveau. L’ancien texte reste extractible tant que le PDF n’est pas **aplati** (bouton « Aplatir », dans le menu « plus d’options »).
- Le PDF n’est pas chiffré (mot de passe non géré en écriture). Les PDF protégés par mot de passe ne s’ouvrent pas.
- Le lecteur PowerPoint est en lecture seule. Les graphiques et les SmartArt s’affichent sous forme de cadre, sans leur contenu. Les formes très spécifiques sont simplifiées, et les polices absentes de l’appareil sont remplacées par une police de secours.
- La lecture vocale dépend des voix installées dans le navigateur.
- Le Word ne gère pas encore les en-têtes et pieds de page, le suivi des modifications, les commentaires ni les équations.
- Le tableur n’a pas encore de graphiques ni de tableaux croisés dynamiques.
- Les polices PDF standard (Helvetica) ne couvrent que les caractères latins courants ; les autres caractères sont remplacés par « ? ».

## Installation

Connectez-vous au serveur en SSH, puis exécutez cette unique commande :

```bash
git clone https://github.com/DaSilva129/DaSilva129-Calame.git && cd DaSilva129-Calame && docker compose up -d --build
```

L’application démarre avec Docker Compose.

## Accès

Le conteneur n’écoute que sur `127.0.0.1:3000` (voir `docker-compose.yml`) : il n’est pas exposé directement sur Internet. Le HTTPS et le nom de domaine sont assurés par un reverse proxy placé devant (nginx, Caddy…), qui transmet les requêtes à `http://127.0.0.1:3000`.

Pour vérifier que l’application répond sur le serveur :

```bash
curl -s http://127.0.0.1:3000/healthz
```

La réponse attendue est `{"ok":true}`.

## Mise à jour

Depuis le dossier du projet sur le serveur, exécutez :

```bash
git pull && docker compose up -d --build
```

`git pull` récupère les dernières modifications, et `docker compose up -d --build` reconstruit l’image puis redémarre le conteneur. Aucune donnée n’est perdue : Calame ne conserve aucun fichier sur le serveur, et les préférences de chacun restent dans son navigateur.

Si `git pull` refuse la mise à jour parce que des fichiers ont été modifiés directement sur le serveur, la commande suivante remplace ces modifications par la version du dépôt, puis reconstruit l’application :

```bash
git fetch && git reset --hard @{u} && docker compose up -d --build
```

Pour vérifier la mise à jour :

```bash
docker compose ps && curl -s http://127.0.0.1:3000/healthz
```

Pour libérer l’espace occupé par les anciennes images :

```bash
docker image prune -f
```

Si Calame a été installé à partir d’une archive ZIP (sans Git), il n’y a pas de dépôt à mettre à jour. Arrêtez d’abord l’ancienne version avec `docker compose down` dans son dossier, puis réinstallez avec la commande d’installation ci-dessus.

## Développement

```bash
npm install
npm start           # http://127.0.0.1:3000
npm test            # tests des fonctions de formules et de conversion (dossier test/)
```

Les bibliothèques de rendu (pdf.js, pdf-lib, JSZip) sont servies depuis `node_modules` : aucune ressource externe n’est chargée par le navigateur.

## Licence

MIT · © DaSilva129
