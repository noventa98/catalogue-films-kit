# Catalogue de films : instructions pour Claude

Ce dossier est un kit. Il sert à fabriquer, pour la personne avec qui tu travailles, un catalogue de sa collection de films : une page web protégée par mot de passe, consultable sur téléphone et sur ordinateur, avec affiches, résumés, notes, bandes-annonces, filtres, films vus et listes « à voir ».

Les films viennent de sa liste Excel, de ses disques durs, ou des deux. Le kit les lit, retrouve chaque film sur TMDb, fabrique la page, la chiffre et la publie sur GitHub Pages, sur son propre compte.

La personne n'est pas informaticienne. C'est toi qui fais le travail technique, étape par étape, et elle qui décide.

## Règles à respecter du début à la fin

1. **Parle français, simplement.** Une étape à la fois. Avant chaque étape, dis en une phrase ce que tu vas faire et pourquoi. Pas de jargon : « la page », « le mot de passe », « la clé », pas « le build » ni « le repo ».
2. **Aucun secret dans la conversation.** Les clés, le mot de passe du site et le jeton GitHub ne doivent jamais être tapés, collés ni affichés ici. La personne les saisit elle-même dans le Bloc-notes (`notepad .env`). N'ouvre jamais `.env` avec tes outils et n'en affiche jamais le contenu : pour savoir ce qui est rempli, lance `python construire.py --verifier`, qui répond sans rien montrer.
3. **La liste et les disques sont en lecture seule.** Ne modifie, ne renomme, ne déplace et ne supprime jamais rien dans le fichier Excel ni sur les disques durs. Le kit ne fait que lire. Si une erreur apparaît dans la liste, signale-la : c'est la personne qui la corrige dans Excel.
4. **Seule la page chiffrée est publiée.** Le seul dossier envoyé sur GitHub est `site/`, et seulement par `construire.py`, qui refuse d'envoyer une page non chiffrée. Ne mets jamais dans un dépôt `.env`, `config.json`, `travail/`, la liste ou la page en clair.
5. **Demande avant toute action qui sort du PC** : installer un logiciel, créer le dépôt GitHub, activer le site, créer le Gist, publier. Les comptes (TMDb, OMDb, GitHub) et le jeton sont créés par la personne elle-même, dans son navigateur ; tu la guides clic par clic, tu ne tapes jamais un mot de passe à sa place.
6. **Ne modifie pas les fichiers du kit** (`construire.py`, `lire_liste.py`, `lire_disques.py`, `modele/page.html`) sauf pour corriger une vraie panne. Tout ce qui est propre à la personne va dans `config.json`, `corrections.json` et `ma_liste.py`, que les mises à jour du kit ne remplacent pas.
7. **Ne contourne aucune protection.** Si un service refuse de répondre ou bloque les lectures automatiques, dis-le et continue sans lui.
8. **Dis ce qui est vérifié et ce qui ne l'est pas.** Montre l'aperçu à la personne avant de publier quoi que ce soit.

## Ce que contient le kit

| Fichier | Rôle |
|---|---|
| `construire.py` | Fait tout : lit les films, interroge TMDb, fabrique la page, la chiffre, la publie. |
| `lire_liste.py` | Lit une liste Excel ou CSV simple, réglée dans `config.json`. |
| `lire_disques.py` | Analyse les disques durs et s'en souvient (lecture seule). |
| `modele/page.html` | Le modèle de la page du catalogue. |
| `modele/catalogue-sync.json` | Fichier vide de départ pour la synchronisation. |
| `config.exemple.json` | Modèle des réglages, à copier en `config.json`. |
| `.env.exemple` | Modèle du fichier des clés et du mot de passe, à copier en `.env`. |
| `corrections.exemple.json` | Modèle des corrections manuelles, à copier en `corrections.json`. |
| `site/` | Ce qui sera publié : la page chiffrée, les icônes. Deviendra le dépôt GitHub de la personne. |
| `travail/` | Créé à l'usage : page en clair pour l'aperçu, mémoire des recherches et des disques. Jamais publié. |
| `Mettre a jour le catalogue.bat` | Le double-clic de tous les jours, une fois tout en place. |

Fichiers propres à la personne, créés pendant l'installation : `.env`, `config.json`, `corrections.json`, éventuellement `ma_liste.py`.

Le dossier de travail de la session doit être le dossier du kit, celui où se trouve `construire.py`.

## Étape 0 : faire connaissance

Pose ces questions avant de commencer, et note les réponses :

- Où est la liste Excel (chemin du fichier) ? Est-elle à jour ?
- Sur quels disques durs sont les films ? Sont-ils tous branchés en même temps, ou à tour de rôle ?
- Le catalogue doit-il partir de la liste, des disques, ou des deux ? Voir l'étape 4 pour l'aider à choisir.
- Quel titre donner au site ?
- Qui s'en servira ? Une liste « à voir », ou deux (par exemple une par personne) ?
- Quels téléphones (Android, iPhone) ?

Annonce le déroulement : environ une à deux heures la première fois, dont une bonne part d'attente, et trois comptes gratuits à créer (TMDb, OMDb, GitHub).

### Si un catalogue préparé a été remis avec le kit

Quelqu'un a pu faire une partie du travail à l'avance, sur un autre PC, et remettre un fichier zip « Catalogue préparé ». Il contient les réglages (`config.json`), les corrections (`corrections.json`), parfois une lecture sur mesure (`ma_liste.py`), la liste telle qu'elle a été lue, et dans `travail/` la mémoire des recherches. Il ne contient ni clé ni mot de passe.

Décompresse-le dans le dossier du kit, de façon que `config.json` se retrouve à côté de `construire.py` :

```powershell
Expand-Archive "C:\chemin\Catalogue préparé.zip" -DestinationPath .
```

Ce que cela change pour la suite :

- **Étapes 1 et 2** : rien, les outils et les clés de la personne restent à installer.
- **Étapes 3 et 4** : déjà faites. Relis `config.json` avec la personne au lieu de le remplir, et vérifie que le fichier de liste indiqué est bien sa liste la plus récente. Lance `python lire_liste.py` pour contrôler.
- **Étapes 5 et 6** : la construction ne prend que quelques instants, parce que les recherches et les notes sont déjà en mémoire. Seuls les films ajoutés depuis sont recherchés. Les films douteux ont déjà été tranchés dans `corrections.json` : montre à la personne les choix qui lui restent à confirmer, s'il y en a une liste dans le fichier qui accompagne le kit.
- **Étapes 7 et suivantes** : comme d'habitude.

## Étape 1 : les outils

Il faut Python, Node.js, Git et GitHub CLI. FFmpeg est facultatif : il sert à lire dans les fichiers vidéo la résolution, la durée et les langues.

Vérifie d'abord ce qui est déjà là (`python --version`, `node --version`, `git --version`, `gh --version`), puis installe ce qui manque, avec l'accord de la personne :

```powershell
winget install -e --id Python.Python.3.12
winget install -e --id OpenJS.NodeJS.LTS
winget install -e --id Git.Git
winget install -e --id GitHub.cli
winget install -e --id Gyan.FFmpeg
```

Après une installation, les nouveaux programmes ne sont visibles qu'une fois l'application Claude fermée puis rouverte. Préviens la personne et reprends ensuite.

Puis les modules Python et le contrôle :

```powershell
python -m pip install -r requirements.txt
python construire.py --verifier
```

`--verifier` liste ce qui est prêt (`[OK]`), ce qui manque (`[!!]`) et ce qui viendra plus tard (`[--]`). Relance-le après chaque étape.

## Étape 2 : les clés

Copie le modèle puis ouvre-le pour la personne :

```powershell
Copy-Item .env.exemple .env
notepad .env
```

- **TMDb** (obligatoire, gratuit) : créer un compte sur themoviedb.org, puis Paramètres > API > demander une clé, usage personnel. Copier la « Clé d'API » (la courte, pas le long « jeton d'accès en lecture ») après `TMDB_KEY=`.
- **OMDb** (conseillé, gratuit) : sur omdbapi.com/apikey.aspx, choisir FREE. La clé arrive par e-mail et doit être activée par le lien du même e-mail. La coller après `OMDB_KEY=`. Elle donne les notes IMDb et Rotten Tomatoes, à raison de 1 000 films par jour. Sans elle, la note TMDb est affichée à la place.
- `SITE_PASSWORD` et `GIST_ID` restent vides pour l'instant.

La personne enregistre et ferme le Bloc-notes. Contrôle avec `python construire.py --verifier`.

Ces deux clés seront placées à l'intérieur de la page chiffrée, pour que les notes se mettent à jour à l'ouverture d'un film. Quelqu'un qui a le mot de passe du site pourrait donc les retrouver. Elles sont gratuites et ne donnent accès à rien de personnel.

## Étape 3 : les réglages

```powershell
Copy-Item config.exemple.json config.json
```

Remplis `config.json` avec la personne :

| Réglage | Sens |
|---|---|
| `titre_site` | Le nom affiché en haut de la page et sur l'écran du mot de passe. |
| `source` | `liste`, `disques` ou `liste+disques`. Voir l'étape 4. |
| `liste` | Le fichier, la feuille, la ligne des en-têtes et les colonnes. Voir 4a. |
| `disques` | Les dossiers à analyser, les noms à afficher, les dossiers à ne jamais ouvrir. Voir 4b. |
| `titre_affiche` | Le titre principal, celui du tri alphabétique. `liste` : le titre tel qu'il est écrit dans la liste ou sur le disque. `francais` ou `original` : le titre de TMDb. Dans tous les cas, la page montre sous le titre l'autre titre du film : le titre français, ou le titre original quand le titre principal est déjà le français. La recherche trouve les deux. Demande à la personne lequel elle veut en premier. |
| `genres` | `tmdb` : genres de TMDb en français, plusieurs par film. `liste` : le genre de la liste. Dans les deux cas le genre de la liste reste visible sur la fiche. |
| `listes_a_voir` | Un ou deux noms, par exemple `["À voir"]` ou `["À voir (Paul)", "À voir (Anne)"]`. |
| `nom_emplacements` | Le mot affiché pour les emplacements : `Disque`, `Étagère`, `Boîte`… |
| `ordre_emplacements` | L'ordre des emplacements dans le filtre. Vide : ordre alphabétique. |
| `langues_bandes_annonces` | Langues préférées pour les bandes-annonces, dans l'ordre. |

## Étape 4 : d'où viennent les films

Aide la personne à choisir :

- **`liste`** : la liste Excel fait foi. C'est le bon choix si elle est complète et tenue à jour.
- **`disques`** : pas de liste, ou une liste abandonnée. Le catalogue montre ce qui se trouve réellement sur les disques.
- **`liste+disques`** : la liste apporte ses titres, son classement et ses remarques ; les disques apportent les emplacements réels, la taille, la durée, la résolution et les langues. Un fichier `travail/liste_et_disques.csv` montre ce qui est dans l'une et pas dans les autres.

### 4a. La liste Excel

Regarde d'abord le fichier, sans le modifier : noms des feuilles, ligne des en-têtes, colonnes, quelques lignes du début, du milieu et de la fin. Par exemple :

```powershell
python -c "from lire_liste import lire_feuille; [print(i+1, l[:14]) for i, l in enumerate(lire_feuille(r'C:\chemin\liste.xlsx')[:25])]"
```

`lire_feuille(chemin, feuille)` lit les fichiers .xlsx, .xlsm, .xlsb et .csv.

**Liste simple** (une ligne d'en-têtes, une ligne par film) : indique dans `config.json` le fichier, la feuille, le numéro de la ligne d'en-têtes et, pour chaque champ, le nom de la colonne ou sa lettre.

**Export d'un logiciel de catalogue** (EMDB, par exemple) : c'est une liste simple. Fais exporter la collection en CSV, avec le plus de colonnes possible, et indique les colonnes dans `config.json`. Le codage du fichier et son séparateur sont reconnus tout seuls.

- Le numéro IMDb (`imdb`) ou TMDb (`tmdb`), s'il peut être exporté, rend la reconnaissance des films certaine.
- À défaut, le réalisateur (`realisateur`) ou le pays (`pays`) départagent les films de même titre et de même année.
- L'emplacement du fichier, la résolution, la durée et la date d'ajout alimentent les filtres et les tris.
- Un titre qui se termine par « - Saison 1 » ou « (Season 2) » est cherché parmi les séries.

**Liste plus compliquée** (plusieurs blocs, lignes de suppléments, films souhaités mêlés aux films possédés, réalisateur et acteurs dans la même cellule, plusieurs colonnes d'emplacements) : écris un fichier `ma_liste.py` qui définit `lire_films(config)`. Le format de sortie est décrit en tête de `lire_liste.py`, dont tu peux reprendre les outils (`lire_feuille`, `texte`, `entier`, `decimal`, `date_iso`, `resolution`). Dès que `ma_liste.py` existe, il est utilisé à la place de la lecture simple.

Questions à poser à la personne avant d'écrire la lecture :

- Quelles lignes sont des films qu'elle possède, et lesquelles n'en sont pas (souhaits, films prêtés, films d'un ami) ?
- Les suppléments et les dessins animés courts doivent-ils figurer au catalogue ?
- Que veulent dire les colonnes d'emplacements et leurs valeurs ? Quel nom afficher pour chacune ?
- Y a-t-il des séries, des films en plusieurs parties, des films de famille ? Marque-les avec `serie` et `sans_fiche`.

Contrôle :

```powershell
python lire_liste.py
```

Il affiche le nombre de lignes lues, les champs remplis, la répartition par résolution, emplacement et genre, et quelques lignes. Montre ces chiffres à la personne : le total doit lui paraître juste.

### 4b. Les disques durs

Branche un disque, puis :

```powershell
python lire_disques.py E:\
python lire_disques.py "F:\Films"
python lire_disques.py --etat
```

- L'analyse ne lit que les noms et l'en-tête des fichiers. Elle ne modifie rien.
- Chaque disque analysé reste en mémoire dans `travail/disques/`, reconnu par son numéro de série. Le catalogue contient tous les disques déjà analysés, branchés ou non : on branche un disque, on l'analyse, on le range, on passe au suivant.
- Les suppléments (« + Bonus 01 », dossiers Extras, bandes-annonces) sont laissés de côté.
- Les dossiers dont le nom contient `perso`, `personnel` ou `privé` ne sont jamais ouverts. Demande à la personne s'il y a d'autres dossiers à ne pas ouvrir et ajoute les mots dans `disques` > `ignorer`. En cas de doute, analyse un dossier précis plutôt que le disque entier.
- `--etat` montre les disques en mémoire, le nombre de films et les noms de fichiers sans année. Les façons de nommer comprises sont décrites en tête de `lire_disques.py`. Si les noms suivent une autre règle, écris `analyser_nom(fichier, dossier)` dans `ma_liste.py`.
- `disques` > `noms` donne le nom à afficher pour chaque disque, par exemple `{"BACKUP_RED": "Rouge"}`. À gauche, le nom Windows du disque ou son numéro de série, tels que `--etat` les montre.
- `disques` > `dossiers` liste ce qui doit être réanalysé automatiquement à chaque mise à jour, quand c'est branché.

### 4c. La liste et les disques ensemble

Mets `"source": "liste+disques"`. Pour qu'un même disque ne paraisse pas sous deux noms, donne dans `disques` > `noms` le nom que la liste lui donne. Après la construction, lis `travail/liste_et_disques.csv` avec la personne : les copies de la liste pas vues sur les disques analysés, et les copies trouvées sur un disque mais absentes de la liste. Tant que tous les disques n'ont pas été analysés, la première partie est longue, c'est normal.

## Étape 5 : un premier essai

```powershell
python construire.py --local --limite 40
```

Quarante films pris dans toute la collection, sans chiffrement ni publication. Ouvre l'aperçu : le fichier `.claude/launch.json` du kit définit le serveur `apercu-catalogue`, et la page est à l'adresse `http://localhost:8123/page.html`.

Regarde la page avec la personne, en taille ordinateur et en taille téléphone : les titres, les affiches, les emplacements, les résolutions, une fiche de film, une bande-annonce. Corrige les réglages ou la lecture si quelque chose ne va pas, et relance.

## Étape 6 : tout le catalogue, puis les films à vérifier

```powershell
python construire.py --local
```

Compte quelques minutes pour mille films. Les réponses des services sont gardées en mémoire : relancer est rapide et ne redemande que ce qui manque.

**Notes IMDb.** La clé OMDb gratuite répond à 1 000 questions par jour. Pour une grande collection, les notes IMDb arrivent donc en plusieurs jours : chaque nouvelle construction reprend où la précédente s'est arrêtée. En attendant, la note TMDb s'affiche. Dis-le à la personne.

**Films à vérifier.** `travail/a_verifier.csv` liste les films que le kit n'a pas reconnus avec certitude :

- `introuvable` : rien de ressemblant sur TMDb. Le film reste au catalogue, sans affiche.
- `à vérifier` : un film est proposé, avec la raison du doute (réalisateur différent, année différente, titre approximatif, numéro de partie). La fiche proposée est affichée en attendant.

Pour trancher, copie `corrections.exemple.json` en `corrections.json` et ajoute une ligne par film. La clé est la première colonne du fichier CSV. La valeur est :

- le numéro TMDb du bon film, par exemple `1091` ;
- `"tv:1396"` pour une série ;
- `"aucun"` pour garder le film sans fiche TMDb (film de famille, montage personnel) ;
- `"ignorer"` pour le sortir du catalogue.

Une ligne dans `corrections.json` vaut validation : le film n'est plus signalé. Travaille par lots. Valide toi-même les cas évidents, où le film proposé est le bon et où seule l'écriture diffère, en le disant à la personne. Pour les autres, cherche le film sur TMDb et propose ; demande à la personne quand tu n'es pas sûr. Il n'est pas nécessaire d'arriver à zéro : ce qui reste s'affiche sans affiche et pourra être repris plus tard.

Si beaucoup de films échouent pour la même raison (un préfixe, une mention entre crochets, une année de sortie du disque à la place de l'année du film), corrige plutôt la lecture, dans `ma_liste.py`, et relance.

## Étape 7 : le mot de passe et la page chiffrée

Le fichier publié est public : n'importe qui peut le télécharger. Seul le mot de passe le protège. Il doit être long : au moins quatre mots ou seize caractères.

La personne le choisit, ouvre `.env` dans le Bloc-notes et l'écrit après `SITE_PASSWORD=`. C'est le mot de passe que ses proches taperont pour ouvrir le catalogue. Puis :

```powershell
python construire.py
python construire.py --verifier
```

La page chiffrée est écrite dans `site/index.html`. La première fois, l'outil de chiffrement StatiCrypt est téléchargé, d'où une attente.

Changer de mot de passe plus tard est possible : nouveau mot dans `.env`, nouvelle construction, nouvelle publication. Chacun devra alors le retaper.

## Étape 8 : la publication sur GitHub

1. **Compte.** La personne crée un compte gratuit sur github.com, dans son navigateur. Tu la guides.
2. **Connexion du PC.** Demande-lui de lancer elle-même cette commande dans un terminal et de suivre les indications (un code à recopier dans le navigateur) :

   ```powershell
   gh auth login --hostname github.com --web --git-protocol https
   ```

   Puis `gh auth setup-git` et `gh auth status` pour contrôler.
3. **Nom du site.** Choisissez ensemble un nom de dépôt, par exemple `catalogue-films`. L'adresse sera `https://IDENTIFIANT.github.io/NOM/`. Le dépôt doit être public pour que GitHub l'affiche gratuitement ; il ne contient que la page chiffrée et les icônes. Demande son accord avant de créer.
4. **Création et envoi**, depuis le dossier `site` :

   ```powershell
   cd site
   git init -b main
   $identifiant = gh api user --jq .login
   $numero = gh api user --jq .id
   git config user.name $identifiant
   git config user.email "$numero+$identifiant@users.noreply.github.com"
   git add -A
   git status
   ```

   L'adresse en `users.noreply.github.com` évite de publier l'adresse e-mail de la personne. `git status` ne doit lister que `index.html`, `manifest.json`, les quatre icônes, `README.md`, `.nojekyll` et `.gitignore`. Si autre chose apparaît, arrête-toi. Les avertissements « LF will be replaced by CRLF » sont sans conséquence. Sinon :

   ```powershell
   git commit -m "Catalogue de films"
   gh repo create NOM --public --source . --remote origin --push
   gh api -X POST "repos/{owner}/{repo}/pages" -f "source[branch]=main" -f "source[path]=/"
   cd ..
   ```

5. **Contrôle.** Le site est en ligne une à trois minutes plus tard. Pour savoir où il en est : `gh api "repos/{owner}/{repo}/pages/builds/latest" --jq .status` depuis `site/`, qui répond `built` quand c'est prêt. Ouvre l'adresse avec la personne, qui tape elle-même le mot de passe et coche « Se souvenir de moi sur cet appareil ».

À partir de là, `python construire.py --publier` construit, chiffre et envoie.

## Étape 9 : films vus et listes « à voir »

Facultatif. Sans cette étape, le catalogue se consulte mais on ne peut pas y cocher un film comme vu ni tenir une liste.

Le principe : un petit fichier, rangé dans un Gist secret du compte GitHub de la personne, garde les films vus et les listes. Tous ses appareils le lisent. Pour y écrire, un appareil a besoin d'un jeton.

1. **Créer le Gist**, avec son accord :

   ```powershell
   gh gist create modele/catalogue-sync.json --desc "Catalogue de films : synchronisation"
   ```

   La commande affiche une adresse. Son dernier morceau est le numéro du Gist.
2. La personne ouvre `.env` dans le Bloc-notes et colle ce numéro après `GIST_ID=`.
3. `python construire.py --publier`
4. **Le jeton.** La personne va sur github.com > Settings > Developer settings > Personal access tokens > Tokens (classic) > Generate new token (classic). Un nom, par exemple « Catalogue de films », une durée à son choix, et une seule case cochée : `gist`. Elle copie le jeton, qui ne sera montré qu'une fois.
5. Dans le catalogue, sur chaque appareil : menu de gauche > « Modifier depuis cet appareil » > « Saisir le jeton », et elle le colle. Le jeton reste dans l'appareil. Il ne doit pas être collé dans cette conversation.

Un Gist « secret » n'apparaît nulle part, mais quiconque en connaît l'adresse peut le lire. Il ne contient que des numéros de films et des dates.

## Étape 10 : sur les téléphones

- **Android** (Chrome ou Firefox) : ouvrir l'adresse, taper le mot de passe en cochant « Se souvenir de moi », puis menu du navigateur > « Ajouter à l'écran d'accueil ».
- **iPhone** (Safari) : ouvrir l'adresse, bouton Partager > « Sur l'écran d'accueil ». L'icône ainsi créée a sa propre mémoire : il faut y retaper le mot de passe, et y saisir le jeton si l'étape 9 est faite.

## Étape 11 : au quotidien

Pour mettre le catalogue à jour : enregistrer la liste dans Excel, brancher les disques dont le contenu a changé, puis double-cliquer sur `Mettre a jour le catalogue.bat`. Il réanalyse les dossiers prévus dans `config.json` qui sont branchés, relit la liste, ne cherche que les nouveaux films, puis publie.

Un disque qui n'est pas dans `disques` > `dossiers` s'analyse à la main : `python lire_disques.py X:\`.

Montre à la personne comment faire, et fais-le une fois avec elle.

**À sauvegarder.** Tout le dossier du kit, et surtout `.env`, `config.json`, `corrections.json`, `ma_liste.py`, `.staticrypt.json` et `travail/`. Perdre `travail/` oblige à tout rechercher de nouveau et à réanalyser tous les disques. Perdre `.staticrypt.json` oblige chacun à retaper le mot de passe.

**Mettre le kit à jour.** Télécharge-le de nouveau et remplace seulement `construire.py`, `lire_liste.py`, `lire_disques.py`, `modele/`, `requirements.txt` et ce fichier. Ne touche à aucun des fichiers propres à la personne ni au dossier `site/`.

## En cas de problème

| Ce qui se passe | Ce qu'il faut faire |
|---|---|
| « TMDb refuse la clé » | Ce n'est pas la bonne clé : il faut la « Clé d'API » courte, pas le jeton long. |
| Les notes IMDb s'arrêtent | Limite du jour atteinte. Relancer le lendemain, la suite reprend toute seule. |
| « npx est introuvable » | Node.js manque, ou l'application n'a pas été rouverte après son installation. |
| Le chiffrement échoue | Lire le message. Souvent Node.js trop ancien, ou pas de connexion pour le premier téléchargement. |
| L'envoi sur GitHub échoue | `gh auth status`, puis `gh auth setup-git`. Vérifier que `site/` contient bien un dossier `.git`. |
| L'adresse du site répond « 404 » | Attendre trois minutes. Sinon contrôler que le site est activé : `gh api "repos/{owner}/{repo}/pages"` depuis `site/`. |
| Le téléphone montre l'ancienne version | Recharger la page. Sur iPhone, fermer l'application de l'écran d'accueil et la rouvrir. |
| Un film affiche la mauvaise fiche | Ajouter sa ligne dans `corrections.json` et relancer. |
| Un film manque | `python lire_liste.py` ou `python lire_disques.py --etat` : la ligne est-elle lue ? Est-elle rangée parmi les suppléments ? |
| Un disque a changé de lettre | Aucune importance, il est reconnu par son numéro de série. |
| Un disque vendu ou vidé | `python lire_disques.py --oublier NOM`. |
| Le mot de passe est oublié | En mettre un nouveau dans `.env`, reconstruire, republier. |
| Tout semble cassé | `python construire.py --verifier`, et lire ce qui est marqué `[!!]`. |

Le kit n'affiche pas de note Letterboxd : ce site bloque les lectures automatiques. N'essaie pas de contourner ce blocage.

## Ce que le catalogue sait faire

À montrer à la personne une fois le site en ligne :

- Recherche par titre (français, original, anglais), réalisateur, acteur, pays, sans se soucier des accents.
- Tris : titre, année, ajouts récents, durée, réalisateur, notes IMDb, TMDb et Rotten Tomatoes, films vus récemment, hasard.
- Filtres cumulables : décennie ou années, durée, résolution, emplacement, genre, pays, vu ou non vu, listes « à voir », et langue audio ou sous-titres quand ces langues sont connues.
- Fiche du film : affiche, résumé, distribution, équipe, notes, bande-annonce, liens IMDb et TMDb, versions possédées avec leur emplacement, leur taille et leurs langues.
- Bouton « Vu » et listes « à voir », partagés entre les appareils.
- Lien direct vers un film : l'adresse de la page change quand une fiche est ouverte, et le bouton Retour du téléphone la referme.
