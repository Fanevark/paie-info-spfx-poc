# ABC — SPFx V1.0 : DocumentUpload

## OBJECTIF
Développer uniquement un WebPart SPFx bilingue de téléversement sécurisé, réutilisable sur tous les sites clients ABC. Le client doit transmettre ses documents sans quitter sa page SharePoint.

## CONTEXTE EXISTANT
- SharePoint Online, un site privé par client, séparation des données, gestion interne centralisée.
- Site modèle : Entreprise Démo inc. — https://infopayroll.sharepoint.com/sites/CLI-0000
- Bibliothèque existante : DocumentSubmission (01 - Transmission de documents - Document Submission).
- Page : Document Submission.
- Le bouton de téléversement du WebPart natif n'apparaît pas. Vérifier brièvement les permissions et paramètres existants.
- Conserver le WebPart Document Library natif pour consulter les documents transmis.

## ARCHITECTURE
- Solution : ABC-ClientPortal ; WebPart : DocumentUpload ; version cible : V1.0.
- SPFx, React, TypeScript, SPHttpClient et API SharePoint officiellement supportées ; Fluent UI si pertinent.
- Détecter le site courant via le contexte SPFx et résoudre DocumentSubmission par son chemin relatif. Aucun URL client ni GUID de bibliothèque codé en dur. Si la bibliothèque est absente ou inaccessible, bloquer la transmission sans destination de secours.
- Package .sppkg, Tenant App Catalog centralisé, évaluer le déploiement à l'échelle du tenant. Conserver le code source dans Git et documenter les mises à jour et le retour arrière.
- Prévoir une structure modulaire simple, sans surarchitecture.

## FONCTIONNALITÉS
- Sélection multiple, glisser-déposer, ajout et retrait de fichiers avant transmission, affichage des noms et tailles, annulation de la sélection.
- Bouton de transmission distinct ; progression réelle ou indicateur de traitement ; résultat par fichier ; gestion des échecs partiels et nouvelles tentatives ciblées.
- Confirmer uniquement les fichiers enregistrés par SharePoint. Prévenir les soumissions accidentelles et gérer les réponses réseau incertaines.
- Aucun écrasement : renommage automatique des doublons (ex. Heures (1).xlsx), avec protection côté requête contre les collisions simultanées.
- Valider noms, fichiers vides, types et tailles ; gérer les erreurs réseau, permissions et limitations SharePoint. Proposer une limite de taille justifiée.
- Actualiser le WebPart natif uniquement si une méthode officiellement supportée existe ; sinon prévoir une actualisation manuelle.

## INTERFACE
Sobre, professionnelle, responsive, accessible au clavier et aux lecteurs d'écran, compatible avec le thème SharePoint. Zone de dépôt pointillée, icône, liste des fichiers, boutons et messages de confirmation.
Langue configurable FR/EN par instance ; traduire tous les messages. Paramètres : langue, affichage du titre et de la description, taille maximale validée.
FR : Transmettez vos documents ; Glissez-déposez vos fichiers ici ou sélectionnez-les à partir de votre appareil ; Sélectionner des fichiers ; Transmettre les documents ; Vos documents ont été transmis avec succès.
EN : Submit your documents ; Drag and drop your files here or select files from your device ; Browse files ; Submit documents ; Your documents have been successfully submitted.
Mention FR/EN : les documents sont transmis directement dans l'espace client sécurisé.

## SÉCURITÉ
- Utiliser l'identité Entra de l'utilisateur connecté ; respecter permissions, MFA et accès conditionnel applicables.
- Owners : Full Control ; Members : Edit ; Visitors : Read sur le site, niveau personnalisé Document Submission (Read + Add Items) sur la bibliothèque.
- Valider les permissions effectives avec un véritable utilisateur externe : ajout et lecture autorisés, modification, renommage, suppression et écrasement interdits.
- Vérifier la compatibilité des API, notamment les téléversements fragmentés, ainsi que les colonnes obligatoires, l'extraction et l'approbation de contenu. Ne pas ajouter Edit Items ni élargir les permissions sans autorisation.
- Aucun compte privilégié pour les transmissions clients, lien anonyme, Request Files, secret, jeton permanent, stockage local persistant ou transfert externe. Préserver Created By ; éviter les données confidentielles dans les journaux.
- Respecter l'isolation des clients et les bonnes pratiques de protection des renseignements personnels (Loi 25). Utiliser des documents fictifs pour les tests.
- Aucun contournement de l'interface native : pas d'injection CSS/JS ciblant SharePoint, de manipulation de son DOM ou d'API privées. Conserver la barre Microsoft 365, la navigation et les commandes natives selon les options supportées.
- Éviter Azure, Power Apps, Power Pages, Dataverse, hébergement externe et licences supplémentaires.

## PHASES
1. Vérifier Microsoft 365, App Catalog, bibliothèque, permissions et prérequis.
2. Installer les outils compatibles (Node.js, VS Code, Git, outils SPFx, certificat si nécessaire). Vérifier les versions dans la documentation Microsoft actuelle.
3. Générer ABC-ClientPortal avec uniquement DocumentUpload ; tester la compilation initiale.
4. Preuve de concept : résolution de bibliothèque, téléversement minimal, tests administrateur puis invité Read + Add Items, absence d'écrasement/modification/suppression, stratégie fichiers volumineux. Ne pas poursuivre avant validation de la sécurité et de la faisabilité.
5. Développer les fonctionnalités de transmission et de gestion des erreurs.
6. Finaliser interface, bilinguisme, accessibilité et panneau de propriétés.
7. Compiler, empaqueter et déployer sur le site modèle ; configurer les pages FR/EN.
8. Tester fichiers multiples, doublons simultanés, erreurs, échecs partiels, gros fichiers, mobile, permissions, Created By, bibliothèque absente et deux sites clients distincts.
9. Documenter code, versions, dépendances, tests, limites, compilation, déploiement, mises à jour, retour arrière et intégration aux nouveaux sites.

## DÉVELOPPEMENTS FUTURS — NE PAS RÉALISER MAINTENANT
SPFx 2 / V2.0 : DocumentViewer, dans la même solution ABC-ClientPortal. WebPart réutilisable pour documents transmis, rapports de paie, documents annuels et administratifs, formulaires et guides. Modes liste, cartes et regroupé ; dossiers, recherche, filtres, tri, téléchargement individuel et ZIP facultatif. Regroupement des rapports par PayrollYear et PayrollPeriod : une ligne extensible par période (ex. 2026 PP25, cinq rapports). Sources locales et communes autorisées. V2.1 : actualisation automatique entre DocumentUpload et DocumentViewer. Ne générer aucun code de DocumentViewer maintenant. Exclure aussi les calendriers, approbations, automatisations et interfaces internes.

## MÉTHODE DE TRAVAIL
Je débute en SPFx. Pour chaque étape, fournir objectif, durée, clics exacts, commandes complètes, dossier d'exécution, fichiers et code complet à copier-coller, résultats attendus, tests, erreurs fréquentes et checklist. Attendre ma confirmation avant de poursuivre. Ne pas présumer qu'une étape est terminée. Ne pas reconstruire mon architecture existante.

## POUR COMMENCER
Vérifier la documentation officielle Microsoft actuelle et fournir les liens. Présenter la faisabilité, les versions compatibles, les risques, les coûts/licences éventuels, le temps par phase et une maquette réaliste. Commencer uniquement la phase 1, puis attendre ma confirmation.
