# PILOT-CABINET : application Windows (.exe)

## Méthode A (recommandée, sans rien installer chez vous) : GitHub construit l'installateur
1. Copiez tout le contenu de ce dossier à la racine de votre dépôt GitHub (`app.py`, `lanceur.py`, `icone.ico`, `requirements.txt`, `installateur.iss`, `construire.bat`, dossier `.github`).
2. Sur GitHub : onglet **Actions** > « Construire l'installateur Windows » > **Run workflow**.
3. Au bout de 8 à 15 minutes, ouvrez l'exécution terminée, section **Artifacts** : téléchargez `PILOT-CABINET-Installateur`. Décompressez : vous obtenez `PILOT-CABINET-Installateur.exe`.

## Méthode B : sur un PC Windows
Installez Python 3.12 (cochez « Add to PATH ») et Inno Setup 6, puis double-cliquez sur `construire.bat`. L'installateur apparaît dans `sortie\`.

## Pour l'utilisateur final
- Double-clic sur `PILOT-CABINET-Installateur.exe` > Suivant > cochez « icône sur le bureau ».
- L'icône **PILOT-CABINET** ouvre une fenêtre noire (le moteur : ne la fermez pas pendant le travail) puis le navigateur sur l'outil.
- Windows SmartScreen peut afficher « éditeur inconnu » : **Informations complémentaires > Exécuter quand même**. (Une signature de code payante supprime cet avertissement.)

## Où sont les données ?
`%APPDATA%\PILOT-CABINET` (copiez-collez ce chemin dans l'Explorateur) : `donnees_cabinet.xlsx`, photos, documents, `sauvegardes\`, `.streamlit\secrets.toml` (mot de passe e-mail, Google Sheets...). Une mise à jour ou une désinstallation ne les supprime jamais : **sauvegardez ce dossier régulièrement**.

## Limites à connaître
- L'outil tourne sur UN ordinateur : les autres collaborateurs ne l'atteignent pas. Pour travailler à plusieurs (équipe, clients, intervenants externes), il faut l'héberger (serveur ou Streamlit Cloud).
- Mise à jour : remplacez `app.py`, relancez la construction, réinstallez par-dessus.
- Le code source est embarqué dans le programme : ne le diffusez pas à des tiers si vous voulez le garder privé.

## Code d'activation (réserver l'outil à vos clients)
Avant de pouvoir créer un compte, toute personne qui installe l'outil doit saisir un **code d'activation** (une seule fois par ordinateur).
1. Sur votre PC : `python generer_licence.py` : donnez un nom et un code (12 caractères minimum) par cabinet. Le fichier `licence.json` ne contient que des empreintes, jamais les codes.
2. Sur GitHub : **Settings > Secrets and variables > Actions > New repository secret**, nom `LICENCE_JSON`, valeur = tout le contenu de `licence.json`.
3. N'ajoutez JAMAIS `licence.json` au dépôt (ajoutez `licence.json` dans `.gitignore`).
4. Lancez la construction : l'installateur exige alors le code. Sans le secret, la construction échoue volontairement.
Pour retirer un cabinet : régénérez `licence.json` sans lui, mettez à jour le secret et reconstruisez (les anciens installateurs restent activés).
