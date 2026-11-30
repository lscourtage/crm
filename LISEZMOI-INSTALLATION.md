# CRM Assurance — Installation (≈ 15 min, une seule fois)

## Sécurité
- Connexion avec un compte Microsoft (Microsoft 365 pro ou Outlook perso). La double authentification est celle du compte Microsoft.
- Les données ne sont enregistrées que dans **ton OneDrive** (dossier `Applications/CRM Assurance/crm-assurance.json`). Aucun serveur tiers.
- L'application n'a accès qu'à son propre dossier OneDrive, pas au reste de tes fichiers.
- Session effacée à la fermeture de l'app, et verrouillage automatique au bout de 10 min d'inactivité.

## Étape 1 — Activer la double authentification Microsoft
- **Compte Microsoft 365 (pro)** : sur https://mysignins.microsoft.com/security-info, ajoute Microsoft Authenticator.
  Si tu es admin du tenant, vérifie que les « paramètres de sécurité par défaut » ou une règle d'accès conditionnel imposent la MFA.
- **Compte perso (outlook/hotmail)** : sur https://account.microsoft.com/security, active la vérification en deux étapes.

## Étape 2 — Héberger l'application (gratuit, GitHub Pages)
1. Crée un compte sur https://github.com, puis un dépôt **New repository** (ex. `crm-assurance`).
2. **Add file → Upload files** : glisse tous les fichiers de ce dossier, puis **Commit**.
3. **Settings → Pages** : Source = *Deploy from a branch*, Branch = `main` / `root` → **Save**.
4. Note l'adresse obtenue, ex. `https://tonpseudo.github.io/crm-assurance/`.

> Le code ne contient aucune donnée client, il peut être dans un dépôt public. Les données restent dans OneDrive.

## Étape 3 — Déclarer l'application chez Microsoft
1. Va sur https://portal.azure.com → **Microsoft Entra ID** → **Inscriptions d'applications** → **Nouvelle inscription**.
2. Nom : `CRM Assurance`.
3. Types de comptes : *Comptes dans un annuaire d'organisation et comptes Microsoft personnels*
   (ou *Cet annuaire uniquement* si tu utilises seulement ton compte pro ; dans ce cas mets ton ID de locataire à la place de `common` dans `config.js`).
4. URI de redirection : plateforme **Application monopage (SPA)**, valeur = l'adresse de l'étape 2, **avec le / final**.
5. **Inscrire**, puis copie l'**ID d'application (client)**.
6. **Autorisations de l'API** : vérifie que `User.Read` est présente et ajoute **Microsoft Graph → Délégué → Files.ReadWrite.AppFolder**.

## Étape 4 — Brancher l'ID
Sur GitHub, ouvre `config.js` → ✏️ → remplace `COLLER_ICI_L_ID_APPLICATION` par l'ID copié → **Commit**. Attends environ 1 min.

## Étape 5 — Installer sur le téléphone
- **iPhone** : ouvre l'adresse dans **Safari**, puis Partager → **Sur l'écran d'accueil**.
- **Android** : ouvre l'adresse dans **Chrome**, puis ⋮ → **Installer l'application**.

## Utilisation
- **➕ Nouveau** : particulier (nom, prénom) ou société, type d'assurance, compagnie, prime annuelle, taux de commission, rythme de versement, mois de la 1re commission.
- **✅ Pointage** : chaque mois, la liste des commissions attendues. Coche « Reçue » quand la commission apparaît sur ton relevé.
  Le point rouge sur l'onglet (et sur l'icône de l'app quand c'est possible) compte les commissions échues pas encore pointées.
- **📁 Dossiers** : recherche, modification, résiliation, export CSV pour Excel.

Calcul de la commission attendue : prime annuelle × taux ÷ 12 (mensuelle), ÷ 4 (trimestrielle), ÷ 2 (semestrielle) ou × 1 (annuelle).

## Étape 6 — Mail de rappel mensuel (Power Automate)
Le mail part le 25 de chaque mois, **uniquement s'il reste des commissions non pointées** (retards compris).
Pré-requis : avoir ouvert l'appli au moins une fois, pour que le fichier `crm-assurance.json` existe dans OneDrive.

1. Va sur https://make.powerautomate.com → **Créer** → **Flux de cloud planifié**.
   Nom : `Rappel commissions` · Début : le 25 du mois à 09:00 · Répéter tous les **1 Mois** → **Créer**.
2. **+ Nouvelle étape** → « OneDrive » (Entreprise si compte pro, sinon OneDrive) → **Obtenir le contenu du fichier à l'aide du chemin**.
   Chemin : via l'icône dossier → `Applications` (ou `Apps`) → `CRM Assurance` → `crm-assurance.json`.
   Paramètres avancés : **Déduire le type de contenu = Non**. Renomme l'action (⋯ → Renommer) en **Fichier**.
3. **+ Nouvelle étape** → **Composer**. Onglet *Expression*, colle :
   `json(base64ToString(body('Fichier')?['$content']))?['rappels']?[formatDateTime(convertFromUtc(utcNow(),'Romance Standard Time'),'yyyy-MM')]`
   Renomme l'action en **Mois**.
4. **+ Nouvelle étape** → **Condition** : expression `outputs('Mois')?['nombre']` · **est supérieur à** · `0`.
5. Dans **Si oui** → Outlook → **Envoyer un e-mail (V2)** :
   - À : ton adresse
   - Objet (expression) : `concat('🔔 ', string(outputs('Mois')?['nombre']), ' commission(s) à vérifier')`
   - Corps (expression) : `concat('Montant en attente : ', string(outputs('Mois')?['montant']), ' €<br><br>', replace(outputs('Mois')?['texte'], decodeUriComponent('%0A'), '<br>'))`
6. **Enregistrer**, puis **Tester → Manuellement** pour vérifier la réception.
