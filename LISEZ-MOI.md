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
