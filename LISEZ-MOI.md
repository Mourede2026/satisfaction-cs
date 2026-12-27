## v109
- **Bande latérale repliable** (toutes les pages d'administration, sur ordinateur) : bouton « ‹ » en haut de la bande pour la replier, bouton ☰ en haut à gauche pour la déplier. Quand elle est repliée, le contenu (par exemple l'aperçu de l'attestation en paysage) prend toute la largeur de l'écran. Le choix est mémorisé d'une page à l'autre. Sur téléphone et tablette, le fonctionnement reste celui d'avant (menu ☰ qui s'ouvre par-dessus la page). Fichiers : `sidebar.js`, `sw.js` (cache `sat-v109`).

## v121
- **PowerPoint hôpital, « Environnement de séjour » (usagers)** : 2 diapositives au plus (au lieu de 4), avec les 13 variables. Colonne des libellés élargie et police ajustée.
- **Installation** : déposez `rapport_modele_pptx.js` et `sw.js` (cache `sat-v121`). `Code.gs` est inchangé depuis la v120.

## v120
- **Rapport hôpital, « Environnement de séjour » (usagers)** : les 13 variables sont prises en compte, avec les mêmes libellés dans le Word et le PowerPoint. PowerPoint : diapositive 31 (8 variables des conditions de séjour), diapositive 32 (5 variables d'accès et d'orientation + taux du domaine). Libellés répétés corrigés dans les tableaux.
- **Installation** : remplacez `Code.gs` dans Apps Script et déployez une **nouvelle version**, puis déposez `rapport_modele_pptx.js` et `sw.js` (cache `sat-v120`).

## v108
- **Rapport Word, page « Résumé » : le texte remplit le cadre arrondi.** La taille de police (10 à 14 pt) s'ajuste automatiquement à la longueur du résumé et des mots-clés, le texte démarre juste sous la pastille « RESUME » (plus de grand vide) et s'étend jusqu'en bas du cadre, dans les marges. Fichiers : `rapport.js`, `sw.js` (cache `sat-v108`).

## v107
- **Mot « RESUME » dans une pastille à biseau** (rectangle arrondi gris clair, contour rouge, ombre et relief) posée en haut, à l'intérieur du cadre, comme dans les rapports 2026.
- **Rapport Word : le cadre de la page « Résumé » est maintenant un rectangle à bords arrondis** (bordure rouge), comme dans les rapports 2026, au lieu d'un rectangle à angles droits. Fichiers : `rapport.js`, `sw.js` (cache `sat-v107`).

## v106
- **Rapport Word : page de garde refaite d'après vos rapports 2026** (ZS-DAA, HZ Mènontin, HZ Bassila). Les éléments sont désormais **placés à position fixe sur la page** (cadres), donc la page de garde ne se déforme plus et reste sur une seule page : adresse en haut à droite, direction / zone sanitaire / hôpital en petites capitales espacées, **cadre de titre arrondi** (fond bleu clair, bordure rouge), « Réalisée par l'Ets… », photo de la structure (hôpitaux, si elle est renseignée), bloc « Commanditée par », date (« © Réalisation : … » pour les hôpitaux), bandeaux tricolores haut et bas.
- **Intitulés conformes au canevas** : zone sanitaire → « EVALUATION DE LA SATISFACTION DES USAGERS DE LA ZONE SANITAIRE … » (l'ancien « Rapport d'enquête … formations sanitaires » est supprimé) ; hôpital → « Évaluation de la satisfaction des clients de l'hôpital de zone de X (Zone sanitaire) » (corrige aussi « Cotonou v » mal écrit).
- Bordure de page décorative uniquement pour la zone sanitaire (comme ZS-DAA). Le PowerPoint n'est pas modifié.
- Fichiers : `rapport.js`, `sw.js` (cache `sat-v106`).

## v105
- **Attestation : cadre de l'enquête au choix** (Attestations → Paramètres) : l'administrateur choisit **Zone sanitaire, Hôpital de zone, Centre hospitalier départemental (CHD), Centre de santé** ou **Autre structure** (type saisi avec son article, ex. « du Centre Médical Communal »). Par défaut, le cadre est déduit du niveau de l'activité (zone ou hôpital), donc les anciennes attestations ne changent pas.
- **Français correct automatiquement** : articles et élisions gérés (« de l’Hôpital de zone de Kandi », « du Centre Hospitalier Départemental du Borgou », « du Centre de Santé d’Agla »…). Une **phrase d'aperçu** s'affiche en direct sous le formulaire ; pour « Autre structure », le type doit commencer par « du », « de la », « de l’ » ou « des » (contrôlé).
- Le nom du fichier PDF suit le cadre (`Attestation_CHD_…`, `Attestation_Centre_de_Sante_…`).
- Mise à jour : `Code.gs` (nouvelle version à déployer ; deux colonnes `Cadre` et `CadreAutre` s'ajoutent d'elles-mêmes à la feuille `AttestParams`), `attestation.js`, `AdminAttestations.html`, `Facture.html`, `sw.js` (cache `sat-v105`).

## v104
- **Quota de section jamais dépassé** : quand une section a reçu son quota pour une cible (usagers, communauté), le serveur **refuse** les questionnaires suivants de cette cible dans cette section (`SECTION_COMPLETE`), quel que soit le nombre d'enquêteurs affectés. Le contrôle se fait sous verrou : deux envois simultanés ne peuvent pas dépasser le quota. Pas de quota pour une cible = pas de plafond.
- **Plusieurs sections** : le questionnaire va dans la première section de l'enquêteur dont le quota de la cible n'est pas atteint ; si toutes sont atteintes, il est refusé.
- **Résultats (onglet Sections)** : par section et par cible, **reçus / quota / reste** (et validés entre parenthèses) ; reste total par cible ; badge « ⛔ Complète : plus aucune réponse acceptée ».
- **Enquêteurs informés** : sur leur tableau de bord, un encadré « 🧩 Ma section » indique le **reste à enquêter** par cible, ou « ⛔ Quota atteint » avec l'invitation à attendre une nouvelle affectation. Dans le formulaire, un questionnaire refusé reste sur le téléphone avec un message clair ; il est envoyé automatiquement dès que l'administrateur affecte l'enquêteur à une section qui a encore de la place (ou relève le quota).
- Le quota compte les questionnaires **reçus** (y compris ceux qu'un contrôle de durée ou d'intervalle rejetterait plus tard). Si des rejets laissent une section sous son quota de validés, l'administrateur peut relever le quota.
- Mise à jour : `Code.gs` (nouvelle version à déployer), `AdminSuivi.html`, `index.html`, `hform.js`, `sw.js` (cache `sat-v104`).

## v103
- **Sections d'un hôpital** (Suivi de la collecte → nouvel onglet **🧩 Sections**, activités hôpital) : l'administrateur crée des sections (ex. Maternité, Urgences), fixe un **quota par section et par cible** (usagers, communauté) et **affecte chaque enquêteur à une section**. Le **quota total est la somme des sections**.
- **L'enquêteur ne choisit rien** : le serveur inscrit la section de l'enquêteur dans la colonne `Section` de chaque questionnaire à l'envoi. Si l'administrateur change l'affectation (par exemple quand le quota est atteint), les anciens questionnaires restent dans l'ancienne section.
- **Résultats par section** : quota, validés, pourcentage, et atteinte de chaque enquêteur. Un enquêteur n'apparaît dans une section que s'il y a des questionnaires validés ou s'il y est actuellement affecté. Badges « ✅ Quota atteint » et « ⚠️ À réaffecter ». Les questionnaires rejetés (durée, intervalle, plafond) ne comptent pas, comme ailleurs dans le suivi. Le personnel n'est pas concerné (pas de quota par section).
- **Plusieurs sections pour un même enquêteur** : cochez-en autant que nécessaire. Chaque questionnaire (usagers ou communauté) est rangé automatiquement dans la **première section de la liste (de haut en bas, bouton ⬆️ pour changer la priorité) dont le quota de cette cible n'est pas atteint** ; si toutes sont atteintes, dans la dernière. Le décompte pour ce choix porte sur les questionnaires reçus (les rejetés éventuels n'y sont pas retirés).
- Le paiement des enquêteurs et l'objectif unique par cible sont **inchangés**.
- **Installation** : remplacez `Code.gs`, exécutez une fois `setupSuivi` (crée les feuilles `Sections` et `SectionsEnq`), déployez une **nouvelle version**, puis déposez `AdminSuivi.html` et `sw.js` (cache `sat-v103`).

## v102
- **Reprise d'un ancien rapport Word** : la structure de l'ancien fichier n'est pas appliquée (le canevas actuel fait foi). Sont repris : la **page de garde** (intitulés, cabinet, commanditaire, adresses ; la date reste celle de la période), le **résumé** (paragraphes sans chiffres repris tels quels ; Méthodes, Résultats, Conclusion et tout paragraphe à chiffres recalculés avec la collecte actuelle) et, tels quels, les chapitres **Introduction, Généralités, Cadre conceptuel, Cadre d'étude, Annexes** (sous-titres, paragraphes, puces, tableaux). Méthodes d'étude, résultats et le reste suivent le canevas zone ou hôpital.
- Un chapitre absent du nouveau canevas (ex. « Généralités » dans le rapport de zone) n'est pas ajouté ; les images de ces chapitres ne sont pas reprises (carte, photo : onglet Images).
- Ces chapitres sont **enregistrés avec le rapport** (30 000 caractères maximum ; au-delà, réimporter à chaque session). Case « Reprendre tels quels ces chapitres » (cochée par défaut). Le bouton « ↺ Reprendre les informations du dernier rapport de cette structure » reprend aussi ces chapitres.
- Mise à jour : `rapport_import.js`, `rapport.js`, `AdminRapport.html`, `sw.js` (cache `sat-v102`). Aucun changement de `Code.gs`.

## v101
- **Rapports** : la liste des hôpitaux est maintenant construite à partir des trois cibles (usagers, personnel, communauté). Un hôpital qui n'a qu'un seul questionnaire personnel (ou communauté) apparaît donc dans « Type de structure : Hôpital ». Redéployer `Code.gs`.

## v100
- **Téléphones** (Suivi → Téléphones) : bouton « 🗑️ Supprimer » sur chaque ligne, y compris un téléphone autorisé et déjà connecté ; il disparaît totalement de la liste (ses anciennes réponses restent comptées). Redéployer `Code.gs`.
- **Graphiques de satisfaction** (Word, PowerPoint, aperçu) : noms des domaines à l'horizontale (à la ligne, plus en oblique), valeurs dans un petit cadre blanc au pied de chaque barre, ligne de moyenne noire sans légende, petite bulle « Moyenne : xx,x% » sur la ligne ; légende réduite à « Domaine non satisfait / satisfait ».

## Analyse par service et reprise d'un ancien rapport (v99)
- **Analyse par service (hôpitaux)** : dans *Administration → Rapports*, onglet 1, cocher « Analyse par service ». Le niveau de satisfaction des usagers en cours de séjour est alors présenté service par service (service consulté = question A1a), avec la même présentation pour chaque service : tableaux de domaine (hospitalisés / ambulatoires), verbatims par domaine, graphique des domaines, plus un tableau et un graphique comparant les services. Personnel, communautés, pratiques parallèles, verbatims, recommandations et conclusion restent faits pour l'ensemble de l'hôpital. Un service ayant moins d'usagers que l'« effectif minimum » (10 par défaut) n'est pas présenté à part ; ses réponses restent dans le global.
- **Reprise d'un ancien fichier** : même onglet, « Reprendre la forme d'un ancien rapport ».
  - Word (.docx) : le nouveau rapport reprend les sections de l'ancien dans le même ordre (une section absente de l'ancien est retirée ; un titre de l'ancien que l'application ne sait pas produire est signalé et ignoré). Si l'ancien fichier porte les styles du canevas, ses styles, listes et pied de page sont réutilisés. La couverture et les graphiques sont regénérés.
  - PowerPoint (.pptx, hôpital) : l'ancienne présentation sert de canevas (doit suivre le canevas HZ ; l'application le vérifie). Mise en page et images conservées, chiffres/tableaux/graphiques remplacés.
- **À faire** : remplacer `Code.gs` dans Apps Script puis *Déployer → nouvelle version* (nouveau calcul `parService`). Mise à jour : `Code.gs`, `rapport.js`, `rapport_modele_pptx.js`, `rapport_import.js` (nouveau), `AdminRapport.html`, `sw.js` (cache `sat-v99`).

## Tableaux de domaine sur plusieurs slides (v98)
- Un tableau qui dépasse la page continue sur la slide suivante (nombre de slides variable). La ligne du score du domaine reste toujours affichée, avec au moins 2 questions.
- Mise à jour : `rapport_modele_pptx.js`, `sw.js` (cache `sat-v98`).

## Pratiques parallèles : moins de 4 services (v97)
- Moins de 4 services cités : la slide du tableau n'est pas créée ; le tableau (services × pratiques, rang) remplace le commentaire sous le graphique.
- 4 services ou plus : inchangé. Mise à jour : `rapport_modele_pptx.js`, `sw.js` (cache `sat-v97`).

## Slide des pratiques parallèles : commentaire concordant avec le graphique (v96)
- Graphique en %, commentaire avec effectif et % pour chacune des 4 pratiques, à partir des mêmes données.
- Le total des victimes compte chaque patient une seule fois (nouveau champ `pratNb` dans `Code.gs`).
- Mise à jour : **`Code.gs` (Apps Script : Gérer les déploiements → Modifier → Nouvelle version)**, puis sur GitHub `rapport_modele_pptx.js` et `sw.js` (cache `sat-v96`).

## Tenues et pratiques parallèles (v95)
- **Tenue des agents** : tenues en lignes, services en colonnes, total par ligne et par colonne. Seuls les tenues et services réellement cités apparaissent (tous les services, pas seulement ceux de l'exemple).
- **Pratiques parallèles** : un seul graphique (le second, « ne sait pas », est retiré), puis une nouvelle slide avec le tableau croisé services × types de pratiques (% en colonne) et le rang de chaque service (1 = le plus de cas), en ordre croissant. Lignes et colonnes entièrement à 0 retirées.
- Mêmes tableaux dans le rapport Word.
- Mise à jour sur GitHub : `rapport_modele_pptx.js`, `rapport.js`, `sw.js` (cache `sat-v95`). Rien à changer dans `Code.gs`.

## PowerPoint hôpital généré à partir du canevas Kandi 2026 (v94)
- Le PowerPoint hôpital n'est plus reconstruit : l'application ouvre le canevas `modele/modele_hopital.pptx` (rapport HZ-Kandi 2026) et ne remplace que les **données** — textes, chiffres des tableaux, valeurs et couleurs des graphiques (rouge = domaine non satisfait, vert = satisfait, ligne = moyenne). Polices, images, encadrés, positions : ceux du canevas.
- Les slides sans données sont supprimées (pas de personnel, pas de comparaison, pas de verbatims, pas de tenue d'agents…).
- Nouveau fichier `rapport_modele_pptx.js` (chargé par `AdminRapport.html` et `AdminSuivi.html`). Si le canevas est introuvable, l'ancienne génération reste en repli.
- Pour changer l'apparence : modifier `modele/modele_hopital.pptx` (garder l'ordre et le nombre de slides, les tableaux et graphiques).

## Rapport hôpital aligné sur le modèle Word « Djidja 2026 » (v93)
- **Domaines** : usagers en cours de séjour **9**, usagers professionnels (personnel) **5**, usagers exéatés (communauté) **9**, avec les questions et libellés du modèle (tableaux IV à XXV). Le tableau de bord garde sa configuration (`HOSP_CFG`) ; seul le rapport utilise `HOSP_RCFG`.
- **Calcul** : score d'une question = moyenne des réponses cotées 0–1 ; domaine = moyenne de ses questions (poids égal) ; usagers « Moyenne » = moyenne hospitalisés / ambulatoires (colonne vide = NA) ; cible = moyenne de ses domaines ; global = moyenne des 3 cibles ; domaine non satisfait = inférieur à la moyenne de sa cible.
- **Structure Word** : ordre usagers → professionnels → exéatés, figures par cible, comparaison usagers/exéatés avec test t de Welch par domaine, évaluation globale, évolution (internes / externes / global), verbatims, pratiques parallèles par service, adoption, raisons du choix et du retour.
- Mise à jour : `Code.gs` (nouvelle version du déploiement), `rapport.js`, `hz_textes.js`, `sw.js` (cache `sat-v93`).

## Exports Excel par activité et par cible (v84)
- Nouvelle page **📥 Exports Excel** (`AdminExport.html`), réservée au compte **administrateur** (lien dans le menu latéral et dans Administration).
- Pour chaque activité : le nombre d'enregistrements par cible (Usagers, COGECS ou Communauté selon le niveau, et Personnel) avec un bouton **⬇️ Excel** par cible, et **⬇️ Classeur complet** (une feuille « Résumé » puis une feuille par cible).
- Règles : Usagers, COGECS et Communauté = questionnaires envoyés avec le QR de l'activité (colonne `IdActivité`). Personnel (formulaire sans code) = réponses reçues pendant la période de l'activité et, pour un hôpital, celles de la formation sanitaire de l'activité (même règle que le Suivi).
- Toutes les colonnes de la feuille Google Sheets sont exportées, avec un filtre automatique sur la ligne d'en-tête. En-têtes au choix : **libellés des questions** (formulaires hôpital) ou noms des colonnes de Google Sheets.
- Le fichier est fabriqué dans le navigateur (SheetJS chargé depuis un CDN) : connexion Internet nécessaire.
- Mise à jour : `Code.gs` (nouvelle version du déploiement ; nouvelles actions `exportInfo`, `exportData`), puis sur GitHub `AdminExport.html` (nouveau), `sidebar.js`, `AdminQR.html`, `sw.js` (cache `sat-v84`).

## Formulaires hôpital : un seul appui sur Enregistrer suffit (v83)
- **Enregistrement d'abord sur le téléphone**, envoi ensuite en arrière-plan : l'enquêteur n'attend plus le serveur (parfois lent), le formulaire se vide tout de suite pour la personne suivante, et la réponse est renvoyée automatiquement jusqu'à réussite. Plus de réponse perdue ni de questions à remplir deux fois. Une réponse que le serveur refuse ne bloque plus celles qui suivent ; les messages sont plus clairs et restent 6 secondes.
- **Surlignage rouge** : il disparaît dès que la question reçoit sa réponse (il restait affiché et laissait croire qu'elle n'était pas remplie). Le message indique le nombre de questions à compléter ; si une liste dépend d'une question précédente vide (ex. zone sanitaire → formation sanitaire), cette question-là est aussi surlignée.
- **Changer puis rétablir une réponse « parent »** (appui par erreur) ne fait plus perdre les réponses des questions qui avaient disparu : elles reviennent.
- **Brouillon** : le questionnaire en cours est conservé sur le téléphone (rechargement de la page, appli mise en veille, coupure) pendant 6 heures et restauré à la réouverture.
- Mise à jour : `hform.js` et `sw.js` (cache `sat-v83`). Rien à changer dans `Code.gs`.

## Téléphone principal / téléphones associés, badge redessiné (v82)
- **Téléphone principal** d'un compte = le premier téléphone qui s'est connecté. Les téléphones ajoutés ensuite (« Se connecter à un compte existant ») sont **associés**.
- Un téléphone associé **ne peut rien modifier** : ni nom, prénom, numéro d'enquêteur ni numéro MoMo (refusé aussi côté serveur, pas seulement masqué). Le lien « modifier » disparaît et un message explique pourquoi. Un téléphone qui tape les nom/prénom/numéro d'un compte existant est invité à utiliser « Se connecter à un compte existant ».
- **Tableau de bord** : le téléphone associé voit seulement ses propres questionnaires (validés / rejetés par cible), sans objectifs, centres, paiement ni MoMo. Le téléphone principal garde le tableau complet : le travail de **tous** les téléphones du compte, objectifs, centres, gain, paiement.
- Si le téléphone principal est refusé par l'administrateur, le plus ancien téléphone restant devient principal.
- **Badge** : en-tête bleu clair avec logo large, nom et prénom, numéro, « ENQUÊTEUR » en gros, titre de l'activité (sans mot « Activité »), période avec icône de calendrier, puis « La Directrice », cachet et signature, et le nom de la directrice comme sur les attestations. Plus de cibles ni de bandeau « Autorisé ».
- Mise à jour : `Code.gs` (nouvelle version du déploiement), `Facture.html`, `index.html`, `badge.js`, `sw.js` (cache `sat-v82`).

## Formulaire usagers hôpital : le service choisi apparaît dans les questions (v81)
- Les libellés contenaient le repère `${A1a}` (affiché tel quel). Le formulaire le remplace désormais par le **service choisi à la question « Quel service de l'hôpital consultez-vous »** (ex. « …accueil à la consultation au service de Maternité ? », « …service d'Ophtalmologie »), avec l'élision (d') quand il faut, et se met à jour si l'enquêteur change de service.
- Concerne : section A (2, 4), section B (1, 3, 4, 7, 8, 9, 25, 26, 28) et section « I » (3). Les questions « précisez le service » (corruption, justificatif, etc.) restent à choix libre : le service peut différer de celui de la consultation.
- Mise à jour : `hform.js` et `sw.js` (cache `sat-v81`). Rien à changer dans `Code.gs`.

## Badge de l'enquêteur (v80)
- Sur l'écran « cibles de l'enquête » (`index.html`), un bouton **🪪 Mon badge** apparaît pour tout enquêteur inscrit, **admis par l'administrateur** et dont le téléphone est autorisé. Il ouvre le badge : logo, nom et prénom, numéro d'enquêteur, activité (cible, période), cibles autorisées pour cette activité et mention « Autorisé à participer ».
- Bouton **Télécharger le badge (image)** : fichier PNG `Badge_NOM_Prenom.png`, généré sur le téléphone (aucun changement de `Code.gs`).
- Mise à jour : `badge.js` (nouveau), `index.html`, `sw.js` (cache `sat-v80`).

## Téléphone supplémentaire sur un compte existant, GPS en arrière-plan (v79)
- **Facture et attestation (inscription)** : tant que le téléphone n'est pas identifié, la page propose deux boutons : **Première connexion** (inscription habituelle : nom, prénom, numéro, MoMo) et **Se connecter à un compte existant**. Le second affiche la liste des comptes de l'activité (N° — nom prénom, avec recherche si la liste est longue) ; l'enquêteur choisit le sien.
- Dès le choix, le téléphone est mis « en attente » : l'administrateur reçoit le **badge** et l'onglet **Suivi → Téléphones** (comme pour un nouveau téléphone) ainsi qu'un **courriel** (`ALERT_EMAILS`). Les formulaires s'ouvrent dès son autorisation (la page se met à jour toute seule). 2 téléphones autorisés au maximum par enquêteur ; un téléphone déjà autorisé sur un autre compte de l'activité est refusé.
- **Formulaire usagers hôpital** : la question « Coordonnées GPS » n'existe plus (plus de champ, plus d'obligation). La position est relevée **en arrière-plan** (au chargement, à chaque nouveau questionnaire et à l'envoi), sans bloquer : refus ou GPS indisponible = le questionnaire part quand même, sans coordonnées.
- Mise à jour : `Code.gs` (nouvelle version du déploiement ; nouvelles actions `enqLinkList`, `enqLink`), `Facture.html`, `hform.js`, `sw.js` (cache `sat-v79`).

## Nombre d'enquêteurs de l'activité et numéro en liste déroulante (v77)
- **Administration → activité** : la plage « de … à … » est remplacée par un seul champ **Nombre d'enquêteurs** (ex. 20 = numéros 1 à 20). Les activités déjà réglées avec une plage différente (ex. 5 à 25) sont conservées telles quelles.
- **Facture et attestation (inscription)** : l'enquêteur choisit son numéro dans une **liste déroulante** ; dès qu'un numéro est pris, il **disparaît de la liste** pour les suivants (le serveur refuse aussi un numéro hors plage ou déjà attribué). Sans nombre défini, le numéro reste en saisie libre.
- Mise à jour : `Code.gs` (nouvelle version du déploiement), `AdminQR.html`, `sw.js` (cache `sat-v77`).

## Correction : Suivi → Configuration d'une activité hôpital (v76)
- Message d'erreur « Cannot set properties of null (setting 'oninput') » : la configuration d'une activité **hôpital** n'a pas le bloc « Quota et montant par centre » (réservé aux zones sanitaires), mais le code essayait d'y brancher ses champs. Les deux champs sont désormais branchés seulement s'ils existent : la page se charge normalement pour une zone sanitaire comme pour un hôpital.
- Mise à jour : `AdminSuivi.html`, `sw.js` (cache `sat-v76`).

## Première ouverture : seul le scan du QR est proposé (v75)
- Sur la page « Enquêtes de satisfaction » (`index.html`), tant que personne n'est identifié (aucun compte connecté, aucune activité scannée), **seul le bouton « Scanner le code QR de mon activité » s'affiche**. Les rubriques « Collecter des données » et « Facture et attestation » n'apparaissent qu'après le scan (ou après connexion d'un compte). L'accès direct à `#niveau`, `#zone`, `#hopital` est renvoyé vers cet écran.
- Après le scan, le parcours existant continue : l'enquêteur s'inscrit (nom, prénom, numéro) puis, une fois admis, accède à ses formulaires ; un superviseur ou un compte à QR personnel arrive directement sur sa plateforme.
- **Bouton d'identification** (petite icône de personne en haut à droite) : mène à `Connexion.html`. L'administrateur s'y connecte avec son identifiant et son mot de passe, sans scanner de QR, et entre dans sa plateforme.
- Mise à jour : `index.html`, `sw.js` (cache `sat-v75`).

## Années antérieures saisies à la main pour le rapport, effectif du superviseur simplifié (v74)
- **Rapport (AdminRapport)** : sous « Comparer à », nouveau bloc **Années antérieures** avec les 5 années précédant l'édition (cases à cocher ; l'année de référence est celle du champ « Édition », sinon l'année en cours). Pour chaque année cochée, un formulaire de saisie (en %) apparaît selon le type de collecte :
  - **Zone sanitaire** : niveau global de la zone + usagers + personnel + COGECS (communauté) pour la zone ; puis, **pour chaque commune**, usagers, personnel et COGECS.
  - **Hôpital** : niveau global + usagers + personnel + communauté.
  - Un champ laissé vide n'est pas inventé ; le niveau global (ou communal) manquant est calculé comme la moyenne des cibles renseignées.
- Ces données alimentent les tableaux, graphiques et textes de comparaison du **Word** et du **PowerPoint** (nouvelle colonne par année, évolution en points ; zone : nouveau tableau « Évolution par commune et par cible enquêtée »). Elles sont enregistrées avec le rapport (aucun changement de `Code.gs`).
- **Suivi → Effectif (superviseur)** : plus d'ajout de structure ni de bouton « structures ayant déjà répondu » ; le superviseur saisit uniquement l'**effectif total** du personnel et l'enregistre. Un éventuel détail par structure défini par l'administrateur est conservé.
- Mise à jour : `rapport.js`, `AdminRapport.html`, `AdminSuivi.html`, `sw.js` (cache `sat-v74`).

## Attestations par fonction : enquêteur, superviseur de proximité, coordonnateur (v63)
- **Trois modèles, une seule présentation** (cadre, logo, signature, tampon identiques). Le texte « A ce titre… » et l'intitulé changent selon la fonction ; « Hôpital de zone de … » ou « Zone Sanitaire … » vient de l'activité. Le modèle **enquêteur est inchangé** (rendu identique à la v62). Les textes des modèles Word « Superviseur » et « Coordonnateur » sont repris ; seule correction : « encadré et accompagner » devient « encadré et accompagné ».
- **Page Attestations** : chaque personne a un menu **Fonction** (Enquêteur / Superviseur de proximité / Coordonnateur) ; les comptes qui déposent leur facture depuis « Ma facture » sont automatiquement « Superviseur » (modifiable). Un nouveau bloc « Attestations des superviseurs et des coordonnateurs » règle, par activité, l'**intitulé** et les **dates** propres à ces fonctions (vides = dates de la collecte), avec un aperçu pour chacune. Le nom de la zone ou de l'hôpital, l'année, le lieu et la date de signature restent communs.
- Les personnes téléchargent leur attestation (page Facture) avec le modèle de leur fonction ; le ZIP de l'administrateur aussi. Fichiers : `Attestation_Superviseur_Hopital_NOM_Prenom.pdf`, etc.
- Si le texte est plus long (coordonnateur), la police du corps est réduite par pas de 0,5 pt pour rester au-dessus de la signature.
- Nouvelles feuilles créées automatiquement : `AttestFonctions`, `AttestParamsF`.
- Mise à jour : `Code.gs` (nouvelle version du déploiement) ; `attestation.js`, `AdminAttestations.html`, `Facture.html`, `sw.js` (cache `sat-v63`).

## Droits détaillés usagers / personnel / communauté (zone sanitaire ou hôpital) et effectif saisi par le superviseur (v62)
- **Comptes → cases à cocher** : les choix du tableau de bord distinguent désormais la **zone sanitaire** (Usagers, Personnel, Communauté = COGECS, vue globale) et l'**hôpital** (Usagers, Personnel, Communauté, Comparer les hôpitaux), plus Carte et Évolution. Chaque onglet n'apparaît que si son droit est coché ; le serveur masque aussi les données non accordées (y compris dans « Évolution »). L'ancien droit unique « Hôpitaux » est converti automatiquement en ces quatre droits : aucun compte existant n'est modifié.
- **Nouveau droit « Saisir l'effectif du personnel attendu »** (rubrique Suivi) : le superviseur concerné voit un onglet **🧑‍⚕️ Effectif** dans la page Suivi (total et/ou détail par structure, bouton pour reprendre les structures ayant déjà répondu). À l'enregistrement, le **point du personnel** (effectif, ont répondu, reste à enquêter, taux) est recalculé. L'activité (zone sanitaire ou hôpital) détermine le type de personnel concerné. Le modèle « Superviseur d'activité » coche ce droit par défaut (décochable).
- Nouveaux modèles : Analyste zones sanitaires, Analyste hôpitaux, Analyste tout le tableau de bord.
- Mise à jour : `Code.gs` (nouvelle version du déploiement) ; `AdminComptes.html`, `AdminDashboard.html`, `AdminSuivi.html`, `sw.js` (cache `sat-v62`).

## Périmètre par activité, tableau de bord zone/hôpital, page Enquêtes filtrée, facture du superviseur (v60)
- **Activités assignées (obligatoire)** : tout compte autre que l'administrateur principal (superviseur, comptable, responsable, national, département, zone, commune, hôpital) ne voit que les données des activités qui lui sont assignées (case à cocher « Activités assignées » dans Comptes). Appliqué par le serveur au tableau de bord (zone **et** hôpital), à la carte, au suivi, à la comptabilité. Les formulaires libres (personnel, sans QR) sont rattachés à l'activité par leur date et par la zone ou l'hôpital de l'activité. **Les comptes existants n'ont aucune activité tant que l'administrateur ne les a pas cochées : ils ne voient aucune donnée jusque-là.** Un compte hôpital reste limité à son hôpital, en plus de son activité.
- **Tableau de bord** : onglets distincts « Usagers · centres de santé », « Personnel · centres de santé », « COGECS · centres de santé » et « Usagers · hôpital », « Personnel · hôpital », « Communauté · hôpital », « Comparer les hôpitaux ».
- **Page Enquêtes (index.html)** : uniquement les boutons de collecte (scanner, collecter, facture enquêteur). Tableau de bord, suivi et administration ne sont plus dupliqués : ils sont dans le menu latéral. Le rubrique « Enquêtes » du menu est réservée à l'administrateur ; un compte connecté non administrateur est renvoyé vers sa première rubrique.
- **Ma facture** (`FactureSuperviseur.html`, menu des superviseurs) : le superviseur dépose sa facture PDF avec son nom et prénom pour une activité qui lui est assignée (actions serveur `supFactureActs`, `submitFactureSup`). L'attestation des superviseurs sera paramétrée ensuite.
- Mise à jour : `Code.gs` (nouvelle version du déploiement) ; `AdminComptes.html`, `AdminDashboard.html`, `index.html`, `sidebar.js`, `sw.js` (cache `sat-v60`), nouvelle page `FactureSuperviseur.html`.

## Titre, tâches cochées, QR personnel et menu de connexion (v59)
- **Titre du compte** (Comptes → champ « Titre / fonction ») : affiché dans le menu latéral et dans la liste des comptes. Colonne `Titre` créée automatiquement dans la feuille `Comptes`.
- **Activités et tâches confiées** : le bloc de cases à cocher est proposé pour **tous les comptes** sauf administrateur et hôpital. Dès qu'une tâche est cochée sur un compte d'un autre niveau, il est enregistré comme « Responsable » (portée géographique conservée). Nouvelle tâche cochable : **Gérer la page d'accueil**. Les droits sont vérifiés par le serveur (`requireRight_`). Le serveur accepte déjà aussi les tâches `rapports`, `attest` et `codes` (rapports, attestations, codes d'accès et activités) ; elles seront proposées dans la liste quand `AdminRapport.html`, `AdminAttestations.html` et `AdminQR.html` accepteront les comptes « responsable ». Les **Comptes** restent réservés à l'administrateur.
- **QR personnel** : chaque compte non administrateur a une clé secrète (colonne `CleQR`, créée automatiquement). Bouton **🔳 QR** sur chaque compte (affiché aussi à la création) : image, partage, impression, copie du lien, **renouvellement** (l'ancien QR cesse de fonctionner et les sessions ouvertes sont fermées). Le scan ouvre `Page.html?k=CLE` ; `config.js` l'échange contre une session puis recharge la page connectée : **les données s'affichent directement**. Le mot de passe reste valable. Le QR équivaut à un mot de passe : à remettre uniquement à la personne concernée. Les administrateurs n'ont pas de QR.
- **Menu latéral dès l'ouverture** (`sidebar.js`) : avant connexion, tout le monde voit « Accueil » et **« Connexion »** (nouvelle page `Connexion.html`) ; après connexion, seuls les onglets du compte s'affichent. Pas de menu pour un enquêteur qui a déjà scanné le QR de son activité. Présent sur Accueil, Enquêtes et les pages d'administration.
- **Logo** : la page d'accueil utilise le logo déjà présent dans l'application, arrière-plan uni retiré automatiquement (ordre de recherche : `att/logo.png`, `inv/mourede.png`, `icon-512.png`), tant qu'aucun logo n'est importé dans « Gérer l'accueil ».
- Mise à jour : remplacer `Code.gs` (nouvelle version du déploiement) ; déposer `Connexion.html`, `Accueil.html`, `AdminAccueil.html`, `AdminComptes.html`, `index.html`, `config.js`, `sidebar.js`, `sw.js` (cache `sat-v59`).

## Page d'accueil de l'établissement (v58)
- **Accueil.html** s'ouvre au démarrage (une fois par session ; l'installation PWA démarre dessus) : logo sans fond qui scintille et se balance en va-et-vient, titre « Ets MOUREDE & Associés » animé en boucle, bande d'images défilante, présentation, rubriques « L'application » qui s'ouvrent au toucher, documents à télécharger, et pied de page avec les informations générales (RCCM, IFU, adresse…). Bouton « Accéder aux enquêtes » vers l'ancienne page d'accueil (`index.html?hub=1`).
- **AdminAccueil.html** (administrateur) : import du logo (retrait automatique du fond uni, ou PNG transparent), textes, rubriques, informations légales, images (réduites automatiquement) et documents (1,3 Mo max).
- Contenu stocké dans les feuilles `Accueil_Contenu` et `Accueil_Medias` (créées automatiquement) ; lecture publique, écriture réservée à l'administrateur.
- Mise à jour : `Code.gs` (nouvelle version du déploiement) + `Accueil.html`, `AdminAccueil.html`, `index.html`, `manifest.json`, `sidebar.js`, `sw.js` (cache `sat-v58`) + les fichiers de la v57.

## Responsabilités à cocher (v57) — niveau « Responsable »
Dans **Comptes**, le niveau **Responsable (droits personnalisés)** permet de créer un compte pour n'importe quel utilisateur (superviseur ou autre) et de lui confier une responsabilité sur mesure :
- **Modèle de départ** (Superviseur d'activité, Observateur, Comptable, Analyste tableau de bord) puis cases à cocher :
  - 📈 Suivi : avancement · rejets et téléphones · satisfaction · configuration (objectifs, montants, validation) ;
  - 💳 Comptabilité : consulter · enregistrer les paiements ;
  - 📊 Tableau de bord : vue globale/commune, usagers, personnel, COGECS, hôpitaux, carte, évolution.
- **Activités confiées** : cases par activité, ou « Toutes les activités ». Elles limitent le suivi et la comptabilité.
- **Portée géographique** (facultative) : département / zone / commune pour le tableau de bord ; vide = toutes les données.
- Les droits sont stockés dans la colonne `Droits` de la feuille `Comptes` (créée toute seule) et **vérifiés par le serveur à chaque appel** ; le menu latéral et les onglets n'affichent que ce qui est accordé. Un droit « enfant » coche automatiquement son parent (ex. Configuration ⇒ Suivi).
- Une modification des droits s'applique côté serveur immédiatement ; le menu de la personne se met à jour à sa prochaine connexion.
- Hors périmètre (réservés à l'administrateur) : Comptes, Administration/codes d'accès, Rapports, Attestations.
- Mise à jour : remplacer `Code.gs` dans Apps Script et déployer une **nouvelle version** ; déposer sur GitHub `AdminComptes.html`, `AdminSuivi.html`, `Compta.html`, `AdminDashboard.html`, `sidebar.js`, `config.js`, `sw.js` (cache `sat-v57`).

# Version v56 — nouveautés
- **Analyse thématique des verbatims** (nouveau fichier `verbatims.js`), comme dans vos rapports HZ Kandi / Malanville / Pobè / Djidja : les réponses libres sont regroupées par motif, avec l'effectif, un **verbatim représentatif** et les **services concernés** (tableau « Motif d'insatisfaction | Effectif | Verbatim représentatif | Services concernés »).
- **Rapport hôpital** (Word et PowerPoint) : tableau « Ce qu'ils n'ont pas aimé vis-à-vis de … » sous chaque domaine des patients ; puis « Ce que les patients n'ont pas aimé », « Ce que suggèrent les patients », « Ce qui frustre le personnel », « Ce que propose le personnel », « Ce que proposent les communautés ».
- **Rapport zone sanitaire** : mêmes tableaux pour les usagers et les membres des COGECS (frustrations, défis, propositions), par commune et pour la zone.
- Le thème d'un motif se règle dans `verbatims.js` (listes `NEG` et `SUG`, une ligne par thème). Le serveur conserve désormais jusqu'à 400 réponses libres par question.
- Mise à jour : remplacer `Code.gs` (nouvelle version du déploiement) ; déposer sur GitHub `verbatims.js`, `rapport.js`, `AdminRapport.html`, `sw.js` (cache `sat-v56`).

# Version v55 — nouveautés
- **Nouvelle page « 👥 Comptes » (`AdminComptes.html`, réservée à l'administrateur)** : liste de **tous** les comptes (administrateurs, superviseurs, superviseurs d'activité, comptables, gestionnaires département / zone sanitaire / commune / hôpital), actifs ou désactivés, avec recherche et filtres par niveau. Entrée « Comptes » dans le panneau latéral et lien dans la page Administration.
- **Création de comptes de tout niveau** depuis la plateforme (identifiant, nom affiché, mot de passe saisi ou généré, portée géographique selon le niveau). À la création, un message prêt à envoyer (lien + identifiant + mot de passe) s'affiche une seule fois : copier ou partager.
- Par compte : **Modifier** (niveau, nom, département / zone / commune ou hôpital), **Mot de passe** (réinitialisation), **Lien** de connexion, **Désactiver / Activer**, **Supprimer**. Mot de passe de l'administrateur : section « Mon mot de passe » en bas de page.
- Garde-fous : on ne peut ni désactiver, ni supprimer, ni rétrograder son propre compte connecté, ni retirer le dernier administrateur actif. Changer le niveau d'un compte ou le désactiver ferme ses sessions ouvertes. Les mots de passe ne sont jamais renvoyés à la page.
- La section « Gestionnaires » de la page Administration ne liste plus que les comptes qui ont un tableau de bord (les superviseurs d'activité et comptables se gèrent dans « Comptes »).
- Mise à jour : remplacer `Code.gs` dans Apps Script et déployer une **nouvelle version** ; déposer sur GitHub `AdminComptes.html`, `AdminQR.html`, `sidebar.js`, `sw.js` (cache `sat-v55`).

# Version v54 — nouveautés
- **Comptabilité : paiement coché centre par centre.** Dans `Compta.html`, chaque enquêteur affiche la liste des centres où il a travaillé avec une **case à cocher** (montant du centre à côté) ; le comptable coche au fur et à mesure des paiements. Un second onglet **« 🏥 Par centre »** liste, centre par centre, les enquêteurs qui y ont travaillé (cocher un par un ou **« Cocher tout le centre »**). Boutons « Tout cocher / Tout décocher » par enquêteur. Statuts : *Payé* (tous les centres cochés), *Partiel* (x / y centres), *À payer*.
- Les montants cochés alimentent aussi **Suivi** (colonne Paiement : ✅ Payé / 🟠 Partiel), le **Tableau de bord → Paiements** (montants payés et reste à payer), l'export CSV (une ligne par enquêteur et par centre) et l'écran de l'enquêteur (« 💰 Payé » sous chaque centre payé).
- Nouvelle feuille `PaiementsCentres` créée automatiquement (IdActivité, IdEnquêteur, Centre, Montant, Statut, Date, Par). Un décochage garde la trace (statut ANNULE). Le paiement global existant (« Transfert effectué » / « Déjà payé ») continue de fonctionner pour les activités sans montant par centre.
- Mise à jour : remplacer `Code.gs` dans Apps Script et déployer une **nouvelle version** ; déposer sur GitHub `Compta.html`, `AdminSuivi.html`, `index.html`, `sw.js` (cache `sat-v54`).

# Version v52 — nouveautés
- **Comptes gestionnaires (département, zone sanitaire, commune, hôpital)** : l'identifiant n'est plus sensible aux majuscules (le clavier du téléphone en met souvent une), un espace en fin de mot de passe est toléré, le niveau écrit dans la feuille `Comptes` est reconnu avec accents/majuscules (`Zone sanitaire`, `Hôpital`, `Département`…). Les communes, zones et départements sont comparés sans accents ni majuscules, et les 3 zones connues (DAA, ZoBoZa, CoZO ; département Zou) fonctionnent même sans compte « commune » dans la feuille.
- Chaque gestionnaire voit ses données à jour (rafraîchissement automatique toutes les 30 s dans le tableau de bord).
- **Diagnostic** : dans Apps Script, exécuter `diagnostiquerComptes` puis lire Affichage > Journaux : chaque compte est marqué ✅ ou ⚠️ avec la cause (niveau inconnu, zone introuvable, compte désactivé, mot de passe absent…).
- Mise à jour : remplacer `Code.gs` (nouvelle version du déploiement) ; GitHub : `AdminDashboard.html`, `AdminQR.html`, `AdminRapport.html`, `AdminAttestations.html`, `sw.js` (cache `sat-v52`).

# Version v51 — nouveautés
- **Session d'administration partagée** : une fois connecté, on passe d'une page d'administration à l'autre (et d'un onglet à l'autre) sans ressaisir identifiant et mot de passe. La session s'arrête : par **Déconnexion** (elle déconnecte aussi les autres onglets), après **2 h d'inactivité** (`ADM_IDLE_MS` à la fin de `config.js`), ou à l'expiration du jeton serveur (12 h). Une page réservée à un autre niveau de compte (ex. Rapports pour un superviseur) redemande la connexion.
- Mise à jour : déposer sur GitHub `config.js`, `AdminQR.html`, `AdminSuivi.html`, `AdminRapport.html`, `AdminAttestations.html`, `AdminDashboard.html`, `Compta.html`, `sw.js` (cache `sat-v51`). `Code.gs` inchangé par rapport à v50.

# Version v50 — nouveautés
- **Rapports → onglet « 5. Avancement »** : tableau d'avancement présenté **commune par commune** (1re, 2e, 3e commune), avec usagers / personnel / COGECS par centre, situation 🟢 complet · 🟠 incomplet · 🔴 aucune enquête, liste des **centres jamais enquêtés**, et **une image par commune** (📷 télécharger, 📤 partager, ou toutes d'un coup) à envoyer au commanditaire.
- Mise à jour : remplacer `Code.gs` (nouvelle version du déploiement) et déposer `AdminRapport.html` et `sw.js` sur GitHub (cache `sat-v50`).

# Version v49 — nouveautés
- **Panneau latéral gauche** (`sidebar.js`) sur les pages d'administration : apparaît après la connexion, rubriques selon le niveau du compte.
- **Comptabilité** : bouton « Déjà payé » (montant et date libres) ; **Suivi** : niveau de paiement par enquêteur ; **Tableau de bord** : onglet « Paiements » par activité.
- **Rapports** : cadre conceptuel et cadre d'étude dans le PowerPoint ; téléchargement du .pptx corrigé ; 8 structures préremplies dans `cadres_structures.js`.
- Mise à jour : remplacer `Code.gs` dans Apps Script et déployer une **nouvelle version** ; déposer sur GitHub tous les autres fichiers (cache `sat-v49`).

# Déploiement
**URL du déploiement Apps Script actuel** (déjà intégrée dans `config.js`) :
`https://script.google.com/macros/s/AKfycbxY-sGm3CvMKZd8tt5vMWdVJ8TUROwU9Wctk0swuHOZUccfKz3wgt_c9o0Gpk2YzY3o/exec`

Après un redéploiement, les appareils qui avaient une adresse corrigée à la main depuis la page Administration reviennent automatiquement à cette adresse.

1. **Apps Script** : remplacez tout le contenu de `Code.gs`, enregistrez, déployez une **nouvelle version**. Si c'est une première installation, exécutez aussi `setupComptesEtQrTokens` (crée la feuille `CodesAcces`) et `setupFeuillesHopitaux` (crée les 3 feuilles hôpital). Rien à exécuter pour les activités : la feuille `Activites` se crée toute seule. Si une feuille `ACTEURS_COM_HOPITAL` existe, supprimez-la : elle n'est plus utilisée. Ne rééxécutez pas `effacerMotsDePasse` si déjà fait.
2. **GitHub** : déposez à la racine tous les fichiers sauf `Code.gs` et `LISEZ-MOI.md`, puis attendez 1-2 min (le cache `sat-v14` se met à jour tout seul).
3. **Utilisation** : l'accueil propose *Collecter des données* (Zone sanitaire / Hôpital) et *Administration*.
4. **Codes** : `AdminQR.html` (connexion admin, depuis téléphone ou tablette) permet de créer un code général ou un code par zone sanitaire / par hôpital, de le partager, imprimer, changer, désactiver ou supprimer.
5. Le personnel (CS et hôpital) n'a jamais besoin de code. Un enquêteur saisit son code une seule fois par niveau.
6. Ne publiez jamais `Code.gs` dans le dépôt public.

## Créer ou réinitialiser un compte directement dans Google Sheets
Feuille `Comptes` : ajoutez **à droite de la dernière colonne utilisée** une colonne dont le titre (ligne 1) est exactement `MotDePasseInitial`. Puis, sur la ligne du compte (ex. `admin`, Niveau `admin`, Actif `OUI`), tapez le mot de passe choisi dans cette colonne.
À la première connexion, l'application vérifie ce mot de passe, le transforme en empreinte sécurisée et **efface la cellule**. Seule cette colonne (repérée par son titre) est lue ; aucune autre colonne n'est jamais prise pour un mot de passe.

## Formulaires hôpital (3)
`FormUsagersHopital.html`, `FormPersonnelHopital.html` (libre, sans code) et `FormCommunauteHopital.html`, générés à partir de vos fichiers XLSForm, avec `hform.js` (moteur commun). Les acteurs communautaires ont été retirés (formulaire, feuille, route serveur).
Les réponses à choix sont enregistrées avec leur **libellé** ; pour enregistrer les codes, mettre `STORE_LABELS = false` en haut de `hform.js`.

## Liens directs pour le personnel
Dans `AdminQR.html` (connecté en administrateur), la section **Liens directs pour le personnel** donne deux liens à copier ou partager dans les forums : `FormPersonnels.html?solo=1` (personnel du centre de santé) et `FormPersonnelHopital.html?solo=1` (personnel de l'hôpital). Chaque lien ouvre uniquement son formulaire, sans lien de retour vers l'accueil, et les réponses vont dans la base correspondante.

## Enregistrement et synchronisation automatique
Dans chaque formulaire, « Enregistrer la réponse » envoie directement les données au serveur. Hors connexion (ou si le serveur ne répond pas), la réponse est conservée sur l'appareil, puis envoyée automatiquement : dès le retour de la connexion et par nouvelle tentative toutes les 30 secondes tant qu'il reste des réponses en attente. Chaque réponse porte un identifiant unique (anti-doublon côté serveur) et une réponse ajoutée pendant une synchronisation ne peut plus être perdue.

## Tableau de bord par compte, hôpitaux et périodes (`AdminDashboard.html`)
**Qui voit quoi** (compte dans la feuille `Comptes`) :
- `admin`, `national`, `superviseur` : toutes les données (centres de santé et hôpitaux), sur toutes les années.
- `departement` / `zone` : les données de leur département ou de leur zone sanitaire, y compris les hôpitaux de cette zone.
- `commune` : les données de leur commune (centres de santé).
- `hopital` (manager d'hôpital) : uniquement son hôpital. Dans la colonne **Commune** de la feuille `Comptes`, écrire le nom de l'hôpital tel qu'il apparaît dans le formulaire hôpital (ex. `HZ Kandi`). Les accents et majuscules sont ignorés.

**Périodes** : l'administrateur définit les périodes dans l'onglet **⚙️ Périodes** du tableau de bord (année, 2 semestres, 4 trimestres en un clic, ou dates libres, sur plusieurs années). La feuille `Periodes` est créée automatiquement. Chaque utilisateur choisit la période en haut de son tableau de bord ou « Toutes les périodes ». À l'ouverture, la période en cours est choisie automatiquement. L'onglet **📈 Évolution** compare toutes les périodes pour revenir en arrière.

**Rattachement d'une réponse à une période** : par sa date d'envoi. Une colonne `DateEnvoi` est ajoutée automatiquement à l'extrême droite de chaque feuille de réponses à la première réponse reçue après redéploiement. Les anciennes réponses utilisent leur date `today` (centres de santé) ; celles des feuilles hôpital sans date apparaissent dans « Sans date » (visibles en cumul).

**Satisfaction des hôpitaux** : calculée directement à partir des réponses (pourcentage de 0 à 100 par rubrique, moyenne des réponses notées). « Oui » = 1, « Non » = 0 ; Excellent, Bon, Passable, Mauvais ; Très satisfait, etc. répartis de 1 à 0 ; « Ne sait pas » et « Non concerné » sont ignorés. Pour les questions où « Oui » est négatif (sollicitation de cadeaux, difficultés, etc.), le score est inversé. Le barème est dans `HOSP_SCALES` et `HOSP_CFG` de `Code.gs`.

## Activités : un code QR par activité (nouveau)
**Pour l'enquêteur** : il ouvre l'application (ou simplement l'appareil photo du téléphone), **scanne le QR de son activité**, et c'est tout : ses formulaires s'ouvrent directement, sans code à saisir. Sur l'accueil, la carte **📷 Scanner le code QR de mon activité** ouvre la caméra intégrée à l'application (utile quand l'application est déjà installée). La saisie manuelle du code reste possible sur la même page (« Saisir le code d'accès »). Le scan n'est demandé qu'une fois ; hors connexion, les réponses sont gardées sur l'appareil puis envoyées.

**Pour l'administrateur** (`AdminQR.html` → section **📅 Activités**) : créez une activité avec son nom, son niveau (zone sanitaire / hôpital), la zone ou l'hôpital concerné, les formulaires ouverts (aucun coché = tous les formulaires à code), éventuellement des dates de début / fin (pas de choix de commune : les activités ne sont pas limitées à des communes). Le QR s'affiche seul (le code texte est replié sous « Code de secours ») : **⬇️ Image du QR** (PNG haute qualité avec le titre de l'activité), **📤 Partager l'image** (WhatsApp, e-mail…), **📋 Copier le lien**, **Imprimer** (une page par activité, QR seul), **Modifier** (le QR ne change pas), **Nouveau code**, **Désactiver**, **Supprimer**.

**Ce que fait le serveur** : chaque réponse reçue avec le QR d'une activité reçoit automatiquement, dans Google Sheets, les colonnes **Activité** et **IdActivité** (ajoutées à droite à la première réponse). Elles sont posées par le serveur et ne peuvent pas être falsifiées par l'application. Une activité n'ouvre que les formulaires prévus ; avant la date de début ou après la date de fin, le scan est refusé (les réponses d'un enquêteur hors connexion restent acceptées 1 jour après la fin, puis il faut prolonger la date de fin dans l'administration). Désactiver ou supprimer une activité coupe l'accès dans la minute qui suit ; les réponses en attente sur l'appareil sont conservées.

**Gestionnaires et administrateur** : rien ne change, ils continuent d'utiliser le lien de la plateforme (ou l'application installée) avec leur compte. Les codes généraux et les codes par zone / hôpital restent disponibles pour les enquêteurs qui n'ont pas d'activité.

**Limites actuelles** : le scan exige une connexion Internet (le serveur vérifie le code) ; le scanner intégré demande l'autorisation de la caméra et un site en HTTPS (GitHub Pages l'est). Dans les formulaires hôpital, la formation sanitaire reste à choisir dans le formulaire : seule l'étiquette d'activité est automatique.

## Personnel et gestionnaires : QR et liens (v9)
**Personnel** (`AdminQR.html` → « Personnel — un QR par formulaire ») : deux QR séparés, un pour le personnel des **centres de santé (zone sanitaire)** et un pour le personnel des **hôpitaux**. Chacun se télécharge en image PNG haute qualité, se partage ou s'imprime ; le lien correspondant se copie aussi. Le scan (ou le lien) ouvre directement le formulaire, sans code ni identifiant.

**Gestionnaires** (« Gestionnaires — un lien par gestionnaire ») : un lien par compte actif (hors administrateur), de la forme `AdminDashboard.html?u=identifiant`. Le gestionnaire ouvre le lien, son identifiant est déjà rempli, il saisit son mot de passe et accède à son tableau de bord. Le mot de passe n'apparaît jamais dans le lien. Un QR du lien est disponible (à afficher, télécharger en image ou imprimer).

## Factures des enquêteurs et attestations de bonne fin d'exécution (v10)
**Installation (une seule fois)** : dans Apps Script, remplacez `Code.gs`, puis exécutez la fonction **`setupEnqueteursEtFactures`**. **Aucune autorisation Google Drive n'est nécessaire** : les PDF sont enregistrés directement dans Google Sheets (feuille `FacturesFichiers`, découpés en morceaux). Déployez ensuite une **nouvelle version**. Quatre feuilles se créent : `Enqueteurs`, `Factures`, `FacturesFichiers`, `AttestParams`. Ne modifiez ni ne triez la feuille `FacturesFichiers` à la main. Les anciennes factures déjà stockées sur Drive (s'il y en a) restent lisibles. Dans GitHub, ajoutez aussi le dossier `att/` (polices, logo, tampon) et les fichiers `Facture.html`, `AdminAttestations.html`, `attestation.js`.

**Pour l'enquêteur** (`Facture.html`, carte **🧾 Facture et attestation** de l'accueil) : il identifie son activité (QR ou code ; l'activité peut être terminée depuis moins de 60 jours), saisit **nom** et **prénom**, ajoute une ou plusieurs factures normalisées en **PDF** (5 Mo maximum chacune) et envoie. Il peut revenir ajouter d'autres factures : elles se rattachent à la même personne (même nom et prénom, même activité).

**Pour l'administrateur principal seulement** (`AdminAttestations.html`, lien « 🎓 Attestations » dans Administration ; compte de niveau `admin`) :
1. Choisir l'activité (période de collecte) : la liste de tous les enquêteurs s'affiche avec leurs factures (boutons *Ouvrir* et ⬇️ *Télécharger*, et **🧾 Télécharger toutes les factures (ZIP)** pour l'activité), modification possible du nom/prénom, suppression.
2. **Paramètres de l'attestation** (par activité) : zone sanitaire ou hôpital affiché, dates de collecte, année, lieu et **date de signature**. Les champs sont préremplis depuis l'activité ; la date de signature est obligatoire.
3. Pour chaque enquêteur, un **bouton bascule « Attestation validée »** (ou *Valider tous ceux qui ont déposé une facture*).
4. Pour les seuls enquêteurs validés : **⬇️ Attestation PDF** (une personne) ou **ZIP** (toutes les attestations validées de l'activité).

**Le PDF** : une page A4 paysage fidèle au canevas (cadre, logo, tampon et signature), type *Zone Sanitaire* ou *Hôpital* selon l'activité. Le contenu est aplati en image et le fichier est protégé (impression autorisée, modification et copie interdites). La génération se fait dans le navigateur (connexion Internet requise pour charger jsPDF et JSZip).

**Attestation côté enquêteur (v12)** : dans `Facture.html`, la carte **🎓 Mon attestation** vérifie automatiquement l'état du dossier (nom + prénom + code de l'activité). Tant que l'administrateur n'a pas validé, l'enquêteur voit « en attente ». Dès la validation (bouton bascule dans `AdminAttestations.html`, avec les paramètres de l'attestation enregistrés dont la date de signature), le bouton **⬇️ Télécharger mon attestation (PDF)** apparaît. Côté administrateur, **Ouvrir** affiche un aperçu intégré de la facture, avec bouton Télécharger.

## Suivi de la collecte, superviseurs d'activité, objectifs et effectif du personnel (v13)
**Installation** : remplacez `Code.gs`, exécutez une fois **`setupSuivi`** (crée les feuilles `Affectations`, `Objectifs`, `Effectifs`), déployez une nouvelle version, puis déposez les fichiers sur GitHub (nouvelle page `AdminSuivi.html`, liens ajoutés dans l'accueil, Administration, Tableau de bord et Attestations).

**Administrateur** (`AdminSuivi.html` → onglet **Configuration**, pour l'activité choisie) :
1. **Superviseurs** : créer un compte (identifiant, nom, mot de passe), cocher ceux qui suivent l'activité, copier leur lien de connexion, changer le mot de passe, désactiver ou supprimer. Un superviseur d'activité (niveau `superviseur_act`) ne voit que le suivi des activités qui lui sont affectées.
2. **Objectifs** : nombre de questionnaires attendu par enquêteur et par cible (Usagers, COGECS ou Communauté selon le niveau), avec « même objectif pour tous ». Les enquêteurs sont détectés à partir des réponses de l'activité ; on peut en ajouter à l'avance.
3. **Effectif du personnel** : total et/ou détail par structure.
Penser à **Enregistrer la configuration**.

**Suivi (administrateur et superviseurs)** : évolution cumulée par enquêteur jour après jour avec le **niveau moyen attendu** (objectif moyen étalé linéairement sur la période), tableau par enquêteur (réalisé, objectif, attendu à ce jour, écart, avancement, statut, rythme réel et requis, dernière saisie) et **point du personnel** (effectif, réponses reçues, reste à enquêter, taux de participation, détail par structure). Actualisation automatique toutes les minutes. **📷 Exporter en image** produit un PNG (partage direct possible sur téléphone).

**Règles de calcul** : le réalisé est compté par le code QR de l'activité (colonne `IdActivité`), l'enquêteur par la colonne « Identification de l'enquêteur » (ou « Enqueteur » en hôpital), sans tenir compte des accents ni des majuscules. Le personnel n'utilisant pas de code, ses réponses sont comptées sur la période de l'activité (et, pour un hôpital, sur la formation sanitaire correspondant au nom de l'activité).


## Inscription des enquêteurs, objectif unique et montant à payer (v14)
**Installation** : remplacez `Code.gs`, exécutez une fois **`setupSuivi`** (crée la feuille `SuiviParams` et ajoute la colonne `Numéro` à la feuille `Enqueteurs`), déployez une **nouvelle version**, puis déposez les fichiers sur GitHub (nouvelle page `Enqueteur.html`).

**1. Inscription à la première connexion** : après le scan du code QR de l'activité, l'enquêteur renseigne **nom, prénom et numéro d'enquêteur** (`Enqueteur.html`). Le numéro est unique dans l'activité (« 07 » et « 7 » sont le même numéro) ; un numéro déjà pris par une autre personne est refusé. Ensuite, dans tous les formulaires d'enquête, le champ « Identification de l'enquêteur » n'est plus une liste « Enquêteur 1, 2… » : il est rempli **automatiquement avec le prénom**, et le serveur ajoute les colonnes `IdEnquêteur` et `N° enquêteur` (non falsifiables). Le lien « Ce n'est pas moi » du bandeau permet de changer d'enquêteur sur un appareil. Sans activité (simple code d'accès), l'ancienne liste déroulante reste en place.

**2. Facture et attestation** : la page `Facture.html` reprend l'identité de l'inscription (nom, prénom, numéro). L'enquêteur y dépose sa facture normalisée à la fin du travail, puis télécharge son attestation après validation. Les enquêteurs déjà enregistrés avant la v14 (sans numéro) sont retrouvés par nom et prénom, et leur numéro est complété à leur prochaine inscription ou dépôt.

**3. Suivi** (`AdminSuivi.html`) : la liste des enquêteurs est celle des **inscrits** (même sans aucune réponse). Les réponses sont rattachées à chaque enquêteur par son identifiant ; les réponses sans inscription (anciennes, ou code sans activité) apparaissent à part, marquées « non inscrit ».

**4. Objectif unique** (onglet Configuration) : un seul nombre de questionnaires **par cible**, identique pour tous les enquêteurs ; il s'applique automatiquement à chaque inscrit, y compris à ceux qui s'inscrivent après. D'anciens objectifs individuels (v13) sont repris comme objectif commun (valeur la plus fréquente) puis remplacés à l'enregistrement.

**5. Montant total à payer** (onglet Configuration, en FCFA) : réparti à parts égales entre les enquêteurs inscrits. Tarif par questionnaire = montant ÷ (nombre d'inscrits × objectif). Le per diem de chacun = tarif × questionnaires réalisés, **plafonnés à l'objectif de chaque cible** ; un enquêteur qui atteint son objectif perçoit sa part complète, sinon elle est réduite au prorata. La page de suivi affiche la section **💰 Paiement des enquêteurs** (montant total, part, tarif, total dû, reste non versé, montant par enquêteur) et l'inclut dans l'export en image.

**Droits** : l'administrateur configure tout. Un superviseur d'activité peut désormais régler l'objectif et le montant des activités qui lui sont affectées ; seuls l'administrateur gère les comptes superviseurs, leurs affectations et l'effectif du personnel.


## Compteur par cible et inscription obligatoire (v15)
**Installation** : remplacez `Code.gs` (nouvelle action `myCounts`), déployez une **nouvelle version**, puis déposez `index.html` et `sw.js` sur GitHub. Rien à exécuter.

**Compteur** : sur l'accueil, chaque bouton de cible (Usagers, COGECS, Communauté) affiche « 📊 N enregistrements » : le nombre de questionnaires déjà reçus par le serveur pour cet enquêteur dans son activité, plus ceux encore en attente de synchronisation sur son appareil. Hors connexion, la dernière valeur connue est affichée.

**Inscription obligatoire** : dès qu'une activité est scannée, l'enquêteur est redirigé vers `Enqueteur.html` (nom, prénom, numéro) avant de voir les cibles ou d'ouvrir un formulaire. Le superviseur voit tous les inscrits, même sans réponse, dans `AdminSuivi.html`.

## Identité seule depuis la page Facture (v16)
Dans `Facture.html`, le bouton **✅ M'enregistrer (sans facture)** envoie uniquement nom, prénom et numéro d'enquêteur : l'enquêteur apparaît aussitôt dans la liste de l'administrateur et des superviseurs (`AdminSuivi.html`, `AdminAttestations.html`), sans déposer de facture. La facture s'ajoute plus tard avec les mêmes informations. L'objectif par cible défini dans la configuration du suivi s'applique automatiquement à chaque inscrit. Aucun changement de `Code.gs` : déposez seulement `Facture.html` et `sw.js`.

(v17) Dans `Facture.html`, un enquêteur déjà enregistré voit son identité en rappel (prénom, nom, numéro) au lieu des champs : il ajoute seulement ses factures. Le lien « Ce n'est pas moi / modifier » rouvre les champs. Seuls `Facture.html` et `sw.js` changent.

(v18) Navigation : avec une activité scannée, « Collecter des données » ouvre directement les cibles de son niveau (zone ou hôpital), la flèche retour des cibles ramène à l'accueil, et `Facture.html` renvoie vers les cibles de l'enquêteur. `index.html`, `Facture.html` et `sw.js` changent.

## Validation des questionnaires et tableau de bord enquêteur (v19)
**Installation** : remplacez `Code.gs` et déployez une **nouvelle version** ; déposez sur GitHub `index.html`, `AdminSuivi.html`, `FormUsagers.html`, `FormCogecs.html`, `FormPersonnels.html`, `hform.js` et `sw.js` (ou le zip complet). Aucune fonction à exécuter : la feuille `SuiviParams` reçoit seule ses deux nouvelles colonnes, et les réponses reçoivent deux colonnes `Début saisie` et `Fin saisie`.

- **Réglage** : `AdminSuivi.html` → Configuration → « Validation des questionnaires » : durée minimale (début → fin) et intervalle minimal (fin du précédent → début du suivant), en minutes, par activité. 0 ou vide = pas de contrôle.
- **Règle** : un questionnaire est *rejeté* s'il est trop court, ou s'il commence trop tôt après la fin du précédent du même enquêteur (toutes cibles confondues). Il reste enregistré mais ne compte ni pour l'objectif ni pour le montant à payer. Le calcul est refait à chaque consultation : changer les minimums s'applique aussi aux réponses déjà reçues.
- **Réponses déjà collectées sans heures** (avant cette version) : non évaluables, elles restent valides.
- **Enquêteur** : sur les cibles, un tableau de bord montre, par cible, validés, rejetés, objectif et reste à atteindre, avec la période et les jours restants ; chaque bouton affiche « ✅ N validés · ❌ N rejetés ».
- **Admin** : deux indicateurs « Validés » et « Rejetés » s'ajoutent au suivi ; le montant à payer ne compte que les validés.

## Rapports et présentations (ajout) — `AdminRapport.html`, réservé au compte administrateur
Nouvelle page (lien « 📑 Rapports » dans les pages admin) qui rédige le **rapport Word** et la **présentation PowerPoint** à partir de la base, pendant et après la collecte, **dans le canevas des rapports 2026**.
- **Zone sanitaire** : fidèle au rapport et à la présentation ZoBoZa 2026 (couverture à logos, résumé, sommaire, listes des tableaux et figures, introduction, justification, cadre conceptuel, objectifs, cadre d'étude, méthodologie, résultats par commune et par domaine, résultats de la zone, classement des centres, comparaison, conclusion, recommandations). **Hôpital** : canevas 2026 des hôpitaux de zone (couverture « Hôpital de zone de… », usagers hospitalisés / ambulatoires, personnel, communauté, résultats question par question).
- **Mise en forme** : Arial Narrow, titres, tableaux à en-tête bleu et ligne de total bleu clair, légendes « Tableau I : … » / « Figure 1 : … » numérotées par champs Word, pieds de page « Page x | N ». Tout est **modifiable dans Word** : les tableaux sont de vrais tableaux Word et les graphiques de vrais graphiques Word (barres vertes ≥ moyenne, rouges < moyenne, ligne de moyenne). La présentation PowerPoint (couverture, plan, diapositives par domaine et par centre) contient des graphiques PowerPoint modifiables.
- **Page à onglets** : 1 Rapport et période · 2 Structure · 3 Images · 4 Textes · 5 Avancement · 6 Aperçu. Les boutons Enregistrer, Actualiser, Word et PowerPoint restent toujours visibles.
- **Chiffres clés** : population totale, population cible et superficie sont saisies une fois ; la **densité (hab./km²) se calcule automatiquement** et s'insère dans le chapitre « Cadre d'étude » du Word et dans la présentation.
- **Images** : l'onglet Images permet d'importer le logo (couverture), la carte de la zone et la photo de l'hôpital, qui se positionnent automatiquement dans le Word et le PowerPoint. Jusqu'à 4 **figures supplémentaires** avec légende, au choix dans Cadre d'étude, Méthodes, Résultats ou Annexes (légende « Figure N » et liste des figures mises à jour). Elles sont stockées dans la feuille `RapportFigures` (créée automatiquement).
- **Informations de la structure** : logo du centre (PNG ou JPEG, réduit automatiquement), nom, taille de la population, superficie, département, nombre de formations sanitaires, cabinet, commanditaire. Elles sont enregistrées avec le rapport et **reprises automatiquement** pour la même structure (bouton « Reprendre les informations du dernier rapport »).
- **Période et activité** : cocher une ou plusieurs périodes (Semestre 1 ; Semestre 1 + Semestre 2 = rapport annuel avec comparaison des périodes), éventuellement une ou plusieurs activités, et une période de référence pour la comparaison (ex. année précédente).
- **Brouillon** : chaque rapport est enregistré (feuille `Rapports`, créée automatiquement, colonnes `Logo`, `Carte` et `Photo` comprises ; figures supplémentaires dans `RapportFigures`) et recalculé à chaque ouverture ; l'écran « Avancement de la collecte » montre les effectifs par centre face à l'objectif. Le statut « Brouillon » ajoute la mention « Version provisoire » sur le Word et le PowerPoint.
- **Accès** : actions `reportOptions`, `reportData`, `reportList`, `reportSave`, `reportDelete` ajoutées dans `Code.gs`, toutes refusées sans session du compte `admin`. Aucun rapport n'est publié.
- **Hôpital** : le Word suit le plan des rapports HZ 2026 (Introduction, 1. Cadre conceptuel, 2. Objectifs, 3. Généralités, 4. Cadre et méthodes d'étude, 5. Résultats avec 5.1 description, 5.2.1 à 5.2.8 mesure et évaluation globale par cible, évolution, 5.3 autres paramètres : pratiques parallèles, adoption, raisons du choix ; 6. Recommandations, Conclusion, Annexes). Les textes généraux viennent du rapport Kandi 2026 (`hz_textes.js`). La présentation suit le plan des présentations HZ 2026 (plan, introduction, objectifs, méthodes, un tableau par domaine, évaluation globale, comparaison, adoption, verbatims, recommandations, conclusion). Champs propres à l'hôpital : zone sanitaire, présentation de la zone et de l'hôpital, carte de la zone, photo de l'hôpital.
- **Fichiers du modèle** (dossier `modele/`, à déposer avec le site) : `modele-2026.docx` (styles, numérotation, thème et pied de page extraits du rapport ZoBoZa 2026), `ministere.png`, `bandeau.png`, `fond.jpg`, `cabinet.png`.
- Les fichiers sont fabriqués dans le navigateur (JSZip 3.10.1 et pptxgenjs 3.12.0 chargés depuis un CDN) : connexion Internet nécessaire pour télécharger. À l'ouverture du Word, répondre **Oui** à « mettre à jour les champs » pour afficher les numéros de page du sommaire.
- Déploiement : remplacer `Code.gs` par la version fournie (nouvelle version du déploiement) ; déposer sur GitHub `AdminRapport.html`, `rapport.js`, `hlabels.js`, `hz_textes.js`, `sw.js`, le dossier `modele/` et les pages admin modifiées (cache `sat-v28`).
- Barème d'appréciation : très satisfaisant ≥ 85 % ; satisfaisant 70–84,9 % ; moyennement satisfaisant 50–69,9 % ; insatisfaisant < 50 %. Commune = moyenne des centres ; zone = moyenne des communes ; score global = moyenne des cibles.


## Rapport : cadre conceptuel en image et verbatims (v44)
**Fichiers à remplacer / ajouter** : `Code.gs` (Apps Script, nouvelle version), puis sur GitHub `rapport.js`, `AdminRapport.html`, `sw.js` et le nouveau fichier `cadre_img.js` (schémas du cadre conceptuel).
- **Cadre conceptuel** : rapport zone sanitaire = section « Cadre conceptuel » avec 2.1 *Chaîne de production de la satisfaction* (schéma en image, Figure 1) et 2.2 *Description du cadre conceptuel* (texte du canevas ZoBoZa 2026). Rapport hôpital = section *Chaîne de production de la satisfaction* (schéma hôpital, Figure 1) placée après l'introduction, comme dans le canevas Djidja 2026.
- **Verbatims** : zone sanitaire = sous-titre « Verbatims : ce que … n'ont pas aimé » après l'appréciation globale de chaque cible, par commune puis pour la zone (usagers : champ *Verbatims* ; COGECS : frustrations, défis et propositions). Le formulaire du personnel soignant de zone n'a pas de question ouverte : aucun verbatim possible pour cette cible. Hôpital = verbatims pour patients, personnel et communautés (I4, Q24 et autres questions « pas aimé » ; recommandations I5).

## Bibliothèque des présentations de structures (v46)
`cadres_structures.js` conserve la présentation (cadre d'étude, carte, photo) des structures déjà rédigées : ZoBoZa (zone), Djidja-Abomey-Agbangnizoun (zone et hôpital). Dans AdminRapport, quand aucun rapport n'a été enregistré pour la structure choisie, ces informations sont reprises automatiquement ; le bouton « Reprendre les informations… » les recharge à la demande. Après le premier rapport enregistré d'une structure, c'est ce rapport qui sert de référence. Pour ajouter une nouvelle structure, fournir son rapport : son entrée est ajoutée au fichier (ajouter `cadres_structures.js` sur GitHub).

## Carte des positions des questionnaires (v53)
**Fichiers à remplacer** : `Code.gs` (Apps Script, nouvelle version du déploiement), puis sur GitHub `AdminDashboard.html`, `config.js`, `sw.js`.
- **Cibles cartographiées** : usagers (centres de santé), hôpital : usagers, hôpital : communauté. Pas de carte pour le personnel ni pour les COGECS. La position est déjà enregistrée par ces formulaires ; une colonne manquante (communauté hôpital) est créée automatiquement.
- **Tableau de bord, onglet 🗺️ Carte** : une carte par cible ; **couleur = téléphone** (4 derniers caractères de l'identifiant, avec l'enquêteur le plus fréquent), **forme = cible** (● usagers, ◆ hôpital usagers, ⬢ hôpital communauté). Filtres activité et centre ; clic sur la légende pour masquer un téléphone.
- **Zone recommandée** : un point est **cerclé de rouge** s'il est à plus de X km (5 par défaut, modifiable) du centre de la zone. Le centre de référence est le point défini dans `CENTRE_REF` (`config.js`, avec rayon en km, dessiné en cercle 📌) ; sans point défini, c'est le centre de gravité des positions du centre.
- Les anciennes réponses sans position ou sans identifiant de téléphone apparaissent respectivement comme « sans position » ou « Téléphone inconnu » (gris).

## v73 — Maximum par jour visible, centre exclusif en zone, hôpital sans quota par centre

- **Enquêteur** : le tableau de bord affiche le maximum de questionnaires par jour fixé par l'administrateur (par téléphone).
- **Zones sanitaires** : un centre ne peut être collecté que par un seul enquêteur. Les centres déjà pris disparaissent de la liste « Structure » des formulaires Usagers et COGECS, et le serveur refuse (`CENTRE_PRIS`) tout envoi pour un centre déjà pris. Une réponse mise en file hors connexion et refusée est mise de côté sur le téléphone (clé `queue_..._centre_pris`) sans bloquer les autres.
- **Hôpital** : une activité hôpital n'a qu'un seul centre ; la section « Quota et montant par centre » et le suivi des centres n'apparaissent plus, et aucun quota par centre n'est appliqué. Tous les enquêteurs collectent le même hôpital.
- **Administrateur** : l'onglet Suivi affiche déjà, dans « Point du personnel », l'effectif saisi par le superviseur (onglet Effectif).
- Correction : erreur « isAdm is not a function » dans l'onglet Configuration de AdminSuivi.
- Suivi de la collecte > Configuration : la création de comptes superviseur et comptable est retirée (page et serveur). Tous les comptes se créent dans « Comptes utilisateurs » ; la Configuration ne sert plus qu'à cocher les superviseurs d'activité affectés à l'activité.

**Redéploiement** : republier `Code.gs` (nouvelle version du déploiement Apps Script) et remplacer les fichiers sur GitHub.

## v71 — Inscription, admission et numéros d'enquêteurs

- Après la connexion (code QR ou code saisi), l'enquêteur arrive sur **Facture et attestation** : il renseigne nom, prénom, numéro d'enquêteur (liste déroulante) et numéro MoMo, puis attend.
- Les **formulaires restent fermés** tant que l'administrateur n'a pas activé « Admis aux formulaires » (page Attestations, ligne de l'enquêteur). Le serveur refuse aussi les réponses d'un enquêteur non admis (elles restent gardées sur son téléphone).
- Les enquêteurs déjà inscrits avant cette version sont considérés comme admis.
- **Plage des numéros** : dans Administration → activité, champs « Numéros d'enquêteurs : de … à … » (ex. 1 à 20). Un numéro déjà pris disparaît de la liste. Sans plage, la saisie reste libre.
- `Code.gs` : à redéployer ; les nouvelles colonnes (NumMin, NumMax, Admis) sont ajoutées automatiquement aux feuilles existantes.

## Hôpitaux : verbatims multiples et recommandations prioritaires (v122)
- Verbatims regroupés par domaine d'insatisfaction, avec plusieurs citations numérotées (Word et PowerPoint ; diapositives de suite au besoin).
- Recommandations automatiques : une par domaine prioritaire (scores, questions les plus faibles, plaintes, actions, responsable proposé). Si le champ « Recommandations » est rempli, c'est lui qui est utilisé : le vider pour obtenir les nouvelles.
- À déposer sur GitHub : `verbatims.js`, `rapport.js`, `rapport_modele_pptx.js`, `sw.js`. `Code.gs` est inchangé.

## PowerPoint hôpital plus dense (v123)
- Police Arial, interligne 1,5 pour les tableaux et les recommandations ; la police est réduite (14 pt, exceptionnellement 12 pt) avant d'ajouter une diapositive.
- À déposer sur GitHub : `rapport_modele_pptx.js`, `sw.js`.

## CHD et recommandations (v124)
- Un CHD est nommé « CHD … » / « Centre Hospitalier Départemental … », jamais « hôpital de zone ».
- Recommandations formulées en actions, regroupées par destinataire.
- À déposer sur GitHub : `rapport.js`, `rapport_modele_pptx.js`, `AdminRapport.html`, `sw.js`.

## Recommandations synthétiques (v125)
- Liste sans destinataire ; chaque recommandation regroupe plusieurs améliorations tirées des plaintes, des propositions et des domaines faibles.
- À déposer sur GitHub : `rapport.js`, `sw.js`.

## Type de structure, commanditaire, titres (v126)
- Onglet « Structure évaluée » : choisir le type (centre de santé, hôpital de zone, CHD, CHUD) puis écrire le nom sans le type.
- Commanditaire sans doublon ; titres ajustés à leur cadre.
- À déposer sur GitHub : `rapport.js`, `rapport_modele_pptx.js`, `AdminRapport.html`, `sw.js`.
