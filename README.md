# PILOT-CABINET

**Outil numérique de pilotage pour un cabinet d'ingénierie en bâtiment** : clients, devis, chantiers, finance, achats, portail client et sécurité, dans une seule application web.

Projet réalisé dans le cadre de la formation ISE (Ingénieur Statisticien Économiste, Data Science) pour un cabinet d'ingénierie du bâtiment au Burkina Faso. Stack : **Python · Streamlit · Excel / Google Sheets**.

---

## Pourquoi ce projet

Un cabinet de bâtiment jongle entre devis, chantiers, paiements, fournisseurs et clients, souvent dans des fichiers dispersés. PILOT-CABINET centralise ces données dans une **source unique de vérité** et donne à la direction des indicateurs fiables pour décider : marge réelle, trésorerie prévisionnelle, dérives budgétaires, retards de chantier, créances en souffrance.

## Fonctionnalités

| Domaine | Contenu |
|---|---|
| **Pilotage** | Tableau de bord stratégique (sélecteur de mois, KPI, actions prioritaires, alertes), prévisions, reporting PDF / Excel / Word |
| **Commercial** | CRM clients, interactions, devis, relances, marketing |
| **Chantiers** | Planning, fiche chantier complète (phases, jalons, journal, situations de travaux, ordres de service, avenants, risques, photos datées, réception), prévision de fin |
| **Finance** | Facturation (acompte / intermédiaire / solde, numérotation `FA-AAAA-NNNN`, PDF), trésorerie (solde initial, entrées, sorties, prévision, besoin de financement), budgets (initial, révisé, engagements, reste à engager), rentabilité (marge réelle et estimée) |
| **Achats** | Demandes de prix, comparatif d'offres, bons de commande validés, réceptions, stock, factures et règlements fournisseurs, dettes, historique par chantier |
| **Portail client** | Chaque client ne voit que ses devis (acceptation / refus), factures, échéances, paiements, avancement, documents partagés ; demandes d'information et notifications |
| **Équipe et documents** | Équipe avec photos, documents par chantier, fiches fournisseurs exportables |
| **Administration** | Utilisateurs, rôles et droits, sauvegardes, restauration, journal d'activité, sécurité, données personnelles |

**Règle d'or des données** : les écritures de dépenses sont la source unique ; `chantiers.depenses` et `fournisseurs.solde` sont recalculés, jamais saisis à la main.

## Rôles

| Rôle | Périmètre |
|---|---|
| Administrateur | Accès complet, utilisateurs, sécurité, sauvegardes |
| Gestionnaire | Toute l'activité, sans administration ni paramètres |
| Chef de projet | Clients, devis, chantiers, tâches, achats (sans validation ni paiement) |
| Comptable | Facturation, paiements, trésorerie, budgets, règlements |
| Lecture seule | Consultation du tableau de bord, budget, prévisions, rapports |
| Client | Uniquement son propre portail |

## Sécurité

Tous les contrôles sont faits **côté serveur**, à chaque opération : masquer une page dans le menu ne protège rien.

- Mots de passe hachés (PBKDF2-SHA256, 200 000 itérations), politique de mot de passe fort
- **Vérification de l'e-mail** à l'inscription (code à usage unique, 15 min, 5 essais)
- **Réinitialisation du mot de passe** par code, sans révéler si le compte existe
- **Verrouillage persistant** des connexions (5 échecs : 15 min ; 10 en 24 h : 1 h)
- **Sessions** : expiration sur inactivité et durée maximale, fermeture à distance
- **Double authentification TOTP** (RFC 6238) obligatoire pour les administrateurs, codes de secours, secrets chiffrés
- **Permissions nommées par opération** ; `ignorer_droits=True` est impossible sans permission explicite
- **Modifications concurrentes** : verrou de fichier et détection d'une fiche modifiée par un autre utilisateur
- **Données personnelles** : durées de conservation, export et anonymisation d'un client, purge des traces techniques
- Les exports et sauvegardes n'incluent jamais mots de passe, secrets MFA ni journal de connexion

## Installation

```bash
git clone https://github.com/KarimBamos/PILOT-CABINET-BATIMENT.git
cd PILOT-CABINET-BATIMENT
python -m venv .venv
.venv\Scripts\activate          # Windows  (Linux/Mac : source .venv/bin/activate)
pip install streamlit pandas numpy openpyxl plotly fpdf2 python-docx pillow scikit-learn gspread qrcode
streamlit run app.py
```

Au premier lancement en mode réel, l'application demande de créer le **compte administrateur** puis d'activer sa double authentification.
Le **mode démonstration** (données fictives en mémoire, jamais enregistrées) permet de tout essayer sans risque.

## Configuration

Créer `.streamlit/secrets.toml` (ne jamais le publier sur GitHub) :

```toml
cle_chiffrement = "une phrase longue et secrète"   # chiffre les secrets MFA
demo_autorise = false                              # masque le mode démonstration en production

[smtp]                                             # vérification e-mail, réinitialisation, notifications
host = "smtp.gmail.com"
port = 587
user = "compte@exemple.com"
password = "mot de passe d'application"
security = "starttls"
notify_to = "direction@exemple.com"

[securite]                                         # facultatif
inactivite_min = 30
duree_max_h = 12
mfa_roles = ["Administrateur"]

# Google Sheets au lieu d'Excel (facultatif)
sheet_id = "..."
[gcp_service_account]
# clés du compte de service
```

> Ajouter à `.gitignore` : `.streamlit/secrets.toml`, `donnees_cabinet.xlsx`, `sauvegardes/`, `DOCUMENTS/`, `PHOTO_CHANTIER/`, `PHOTOS_EQUIPE/`, `*.lock`.

## Stockage

- **Excel local** par défaut (`donnees_cabinet.xlsx`), sauvegardes quotidiennes dans `sauvegardes/`
- **Google Sheets** en option
- 41 tables définies dans un schéma typé unique (`SCHEMA`) ; validation stricte de chaque champ (téléphone, e-mail, montants, dates)

## Architecture

```
app.py                 application complète (Streamlit multipage)
├─ Schéma et données   SCHEMA, lecture / écriture Excel ou Sheets, recalcul des agrégats
├─ Sécurité            permissions, jetons, verrouillage, sessions, TOTP, concurrence
├─ Pages métier        tableau de bord, clients, devis, chantiers, finance, achats, portail...
└─ Administration      utilisateurs, sécurité, sauvegardes, journal, données personnelles
```

Toute écriture passe par une fonction unique `modifier(...)` : contrôle des permissions, copie de travail, recalcul des tables dérivées, écriture sous verrou, journalisation.

## Tests

Le comportement a été vérifié avec le framework de test de Streamlit (`AppTest`) : toutes les pages dans les deux modes pour chaque rôle, calculs financiers et achats, isolation entre deux clients du portail, attaques simulées (accès au dossier d'un autre client, opération sans droit), parcours MFA, e-mail, réinitialisation, verrouillage, expiration de session, concurrence et anonymisation.

## Feuille de route

- Tests de l'envoi d'e-mails et de Google Sheets en conditions réelles
- Migration du stockage vers une base de données (PostgreSQL) pour un usage multi-utilisateurs intensif
- Intégration du paiement mobile (Orange Money, Moov Money)
- Application mobile pour le suivi de chantier

## Auteur

**Karim Bamos**, étudiant ISE Data Science. Contact : bamkar016@gmail.com
